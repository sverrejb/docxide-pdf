mod cache;
pub(crate) mod composition;
mod discovery;
mod embed;
mod encoding;
mod hinted_widths;
pub(crate) mod memory;
pub(crate) mod missing;
mod resolve;

use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap};
use std::path::PathBuf;

use pdf_writer::{Name, Pdf, Ref};

use crate::fast_hash::{FastMap, FastSet};
use crate::model::{FontFamily, FontTable, Run};

pub(crate) use discovery::{FontIndex, FontSetup};
pub(crate) use encoding::{
    drawn_char_count, encode_as_gids, is_non_drawing_format_char, to_winansi_bytes, winansi_to_char,
};
pub(crate) use resolve::{
    FontContext, FontRefs, family_fallback, hhea_box, is_cjk_family, plain_complex_fonts,
    register_font, rescue_fonts, text_width_em,
};

/// Metrics extracted from a font file during embedding. Does not include font resolution
/// metadata (path, face index, synthetic bold) which is tracked separately.
pub(crate) struct FontMetrics {
    pub(crate) widths_1000: Vec<f32>,
    pub(crate) line_h_ratio: f32,
    pub(crate) ascender_ratio: f32,
    /// The height Word counts docGrid cells with (`embed::compute_line_metrics`).
    pub(crate) grid_line_ratio: Option<f32>,
    /// Latin-rule metrics without the East Asian 1.3× leading (`embed::compute_line_metrics`).
    pub(crate) plain_line_h_ratio: f32,
    pub(crate) plain_ascender_ratio: f32,
    /// External leading per em, above the win box (`embed::external_leading`).
    pub(crate) leading_ratio: f32,
    /// How far a lowered run can drop in a top-aligned line before the line
    /// grows, per em (`embed::compute_line_metrics`).
    pub(crate) drop_slack_ratio: f32,
    pub(crate) grid_baseline_shift: f32,
    /// OS/2 ySuperscriptYSize / ySubscriptYSize per em (`pdf::layout::effective_font_size`).
    pub(crate) superscript_ratio: Option<f32>,
    pub(crate) subscript_ratio: Option<f32>,
    /// See `FontEntry::script_offsets`.
    pub(crate) script_offsets: Option<(f32, f32)>,
    /// post underlinePosition (below the baseline), underlineThickness and the
    /// descent the underline stays inside, per em.
    pub(crate) underline: Option<(f32, f32, f32)>,
    /// OS/2 yStrikeoutPosition (above the baseline) and yStrikeoutSize, per em.
    pub(crate) strikeout: Option<(f32, f32)>,
    pub(crate) east_asian: bool,
    /// See `FontEntry::avg_char_width`.
    pub(crate) avg_char_width: Option<(u16, u16)>,
    /// See `FontEntry::hinted_widths`.
    pub(crate) hinted_widths: &'static [hinted_widths::HintedSize],
    pub(crate) char_to_gid: FastMap<char, u16>,
    /// See `FontEntry::notdef_codes`.
    pub(crate) notdef_codes: FastMap<char, u16>,
    pub(crate) char_widths_1000: FastMap<char, f32>,
    /// Each used character's ink above and below the baseline, per 1000 em.
    pub(crate) char_ink_1000: FastMap<char, (f32, f32)>,
    pub(crate) kern_pairs: FastMap<(u16, u16), f32>,
    /// See `FontEntry::mark_anchors`.
    pub(crate) mark_anchors: FastMap<(char, char), (f32, f32)>,
    /// See `FontEntry::space_advances_1000`.
    pub(crate) space_advances_1000: FastMap<char, f32>,
    /// See `FontEntry::ligatures`.
    pub(crate) ligatures: Ligatures,
    /// See `FontEntry::compositions`.
    pub(crate) compositions: Ligatures,
    /// See `FontEntry::figures`.
    pub(crate) figures: Vec<(crate::model::NumberForms, Ligatures)>,
    /// See `FontEntry::code_glyphs`.
    pub(crate) code_glyphs: FastMap<u16, CodeGlyph>,
    /// The name the PDF gives the font (`BaseFont`).
    pub(crate) ps_name: String,
    /// Subset ids of `FontContext::extra_glyphs`, by original id.
    pub(crate) gid_remap: FastMap<u16, u16>,
    /// Characters drawn with a stand-in glyph (U+2011 as the font's hyphen):
    /// a rescue font with the real glyph draws them first, as Word does.
    pub(crate) stand_ins: FastSet<char>,
}

/// What one code of an embedded font's content-stream text stands for.
#[derive(Debug, Clone)]
pub(crate) struct CodeGlyph {
    /// The glyph id in the font file (not the subset's).
    pub(crate) gid: u16,
    /// The text the PDF's `ToUnicode` CMap maps the code to.
    pub(crate) text: String,
    /// The advance the PDF's `/W` gives the code, in thousandths of an em.
    pub(crate) width_1000: f32,
}

/// Where an installed or supplied face's program is.
#[derive(Clone, Debug)]
pub(crate) enum FontSource {
    File(PathBuf),
    /// Supplied with `ConvertOptions::font`.
    Data(std::sync::Arc<Vec<u8>>),
}

impl FontSource {
    pub(crate) fn read(&self) -> Option<std::borrow::Cow<'_, [u8]>> {
        match self {
            Self::File(path) => std::fs::read(path).ok().map(Into::into),
            Self::Data(data) => Some(data.as_slice().into()),
        }
    }
}

pub(crate) struct FontEntry {
    /// `char_width_1000` of each ASCII char, once fallback widths are in.
    pub(crate) ascii_widths: Option<Box<[f32; 128]>>,
    pub(crate) pdf_name: String,
    pub(crate) font_ref: Ref,
    pub(crate) widths_1000: Vec<f32>,
    pub(crate) line_h_ratio: Option<f32>,
    pub(crate) ascender_ratio: Option<f32>,
    /// The height Word counts docGrid cells with (`embed::compute_line_metrics`).
    pub(crate) grid_line_ratio: Option<f32>,
    /// Metrics without the East Asian 1.3× leading, for whitespace-only runs and
    /// empty paragraph marks (`pdf::layout::run_line_metrics`).
    pub(crate) plain_line_h_ratio: Option<f32>,
    pub(crate) plain_ascender_ratio: Option<f32>,
    pub(crate) leading_ratio: Option<f32>,
    pub(crate) drop_slack_ratio: Option<f32>,
    /// See `embed::LineMetrics::grid_baseline_shift`.
    pub(crate) grid_baseline_shift: Option<f32>,
    /// OS/2 ySuperscriptYSize / ySubscriptYSize per em, sizing raised and
    /// lowered runs (`pdf::layout::effective_font_size`).
    pub(crate) superscript_ratio: Option<f32>,
    pub(crate) subscript_ratio: Option<f32>,
    /// OS/2 ySuperscriptYOffset (up) and ySubscriptYOffset (down) per em, how
    /// far the font asks its scripts to move (`pdf::layout::script_shift`).
    pub(crate) script_offsets: Option<(f32, f32)>,
    /// post underlinePosition (below the baseline), underlineThickness and the
    /// descent the underline stays inside, per em.
    pub(crate) underline: Option<(f32, f32, f32)>,
    /// OS/2 yStrikeoutPosition (above the baseline) and yStrikeoutSize, per em.
    pub(crate) strikeout: Option<(f32, f32)>,
    /// See `embed::LineMetrics::east_asian`.
    pub(crate) east_asian: bool,
    /// Units per em and OS/2 xAvgCharWidth, what Word scales a `w:w` run's
    /// advances by (`FontEntry::scaled_word_width`).
    pub(crate) avg_char_width: Option<(u16, u16)>,
    /// The same for each character a fallback face draws, that face's.
    pub(crate) fallback_avg_char_width: FastMap<char, Option<(u16, u16)>>,
    /// The face's glyphs whose hinting moves their device width, by size.
    pub(crate) hinted_widths: &'static [hinted_widths::HintedSize],
    pub(crate) char_to_gid: Option<FastMap<char, u16>>,
    /// The code of each character no face has, which draws this face's
    /// .notdef as Word does without writing code 0 (`embed::embed_truetype`).
    pub(crate) notdef_codes: FastMap<char, u16>,
    pub(crate) char_widths_1000: Option<FastMap<char, f32>>,
    /// See `FontMetrics::char_ink_1000`.
    pub(crate) char_ink_1000: Option<FastMap<char, (f32, f32)>>,
    pub(crate) kern_pairs: Option<FastMap<(u16, u16), f32>>,
    /// Where a combining mark sits on a base letter (GPOS mark-to-base): its
    /// origin's offset from the base's, per 1000 em, keyed (base, mark).
    pub(crate) mark_anchors: FastMap<(char, char), (f32, f32)>,
    /// En and em spaces Word lays out at the en and em dash's width while
    /// drawing the space glyph (`embed::embed_truetype`); the PDF's widths
    /// stay the glyph's own.
    pub(crate) space_advances_1000: FastMap<char, f32>,
    /// The standard ligatures of the ligated runs' text, each drawn as a
    /// stand-in character the font tables above hold like any other
    /// (`FontEntry::ligate`).
    pub(crate) ligatures: Ligatures,
    /// Each letter and combining mark of the text that the font has a
    /// precomposed glyph for, drawn as a stand-in the same way
    /// (`FontEntry::compose`).
    pub(crate) compositions: Ligatures,
    /// The figures the font substitutes for each set of number features
    /// runs ask for, each digit's glyph drawn as a stand-in the same way.
    pub(crate) figures: Vec<(crate::model::NumberForms, Ligatures)>,
    pub(crate) synthetic_bold: bool,
    /// The face found has no italic: Word shears it (`pdf::layout`).
    pub(crate) synthetic_italic: bool,
    /// CJK chars requested but not present in this font (need fallback rendering).
    pub(crate) missing_chars: FastSet<char>,
    /// Set when text was encoded with a character the font lacks, which draws
    /// the .notdef glyph (PDF/UA 7.21.8); the document then can't claim PDF/UA.
    pub(crate) drew_notdef: std::cell::Cell<bool>,
    /// The installed or supplied face, for reading it again (text warping,
    /// line boxes, the display list).
    pub(crate) font_source: Option<FontSource>,
    pub(crate) face_index: u32,
    /// Subset ids of glyphs embedded by id (`FontContext::extra_glyphs`).
    pub(crate) gid_remap: FastMap<u16, u16>,
    /// What each code an embedded font's text is written with stands for
    /// (`embed::code_glyphs`); empty for a standard-14 font.
    pub(crate) code_glyphs: FastMap<u16, CodeGlyph>,
    /// The name the PDF gives an embedded font.
    pub(crate) ps_name: Option<String>,
    /// The font program when it comes from the document, not a file.
    pub(crate) embedded_data: Option<std::sync::Arc<Vec<u8>>>,
    /// The standard-14 font drawn when no font file resolved.
    pub(crate) standard_font: Option<&'static str>,
    /// The math font's laid-out Office Math zones, by `MathZone` address
    /// (`pdf::fonts::register_math_font`), drawing subset ids.
    pub(crate) math_boxes: HashMap<usize, std::sync::Arc<crate::math::MathBox>>,
    /// The requested face when no embedded, supplied or installed file has it.
    pub(crate) missing: Option<missing::MissingFont>,
}

#[cfg(test)]
impl FontEntry {
    /// A face with no metrics and every glyph 500 units wide, for unit tests.
    pub(crate) fn stub() -> Self {
        FontEntry {
            widths_1000: vec![500.0; 224],
            ..Self::unresolved("F1".into(), Ref::new(1), FastSet::default())
        }
    }
}

impl FontEntry {
    /// The entry for a font no file was found for: standard-14 Helvetica
    /// widths, no measured metrics and no per-character tables.
    fn unresolved(pdf_name: String, font_ref: Ref, missing_chars: FastSet<char>) -> Self {
        FontEntry {
            pdf_name,
            font_ref,
            widths_1000: encoding::helvetica_widths(),
            line_h_ratio: None,
            ascender_ratio: None,
            grid_line_ratio: None,
            plain_line_h_ratio: None,
            grid_baseline_shift: None,
            superscript_ratio: None,
            subscript_ratio: None,
            script_offsets: None,
            underline: None,
            strikeout: None,
            east_asian: false,
            avg_char_width: None,
            hinted_widths: &[],
            fallback_avg_char_width: Default::default(),
            plain_ascender_ratio: None,
            leading_ratio: None,
            drop_slack_ratio: None,
            ascii_widths: None,
            char_to_gid: None,
            notdef_codes: FastMap::default(),
            char_widths_1000: None,
            char_ink_1000: None,
            kern_pairs: None,
            mark_anchors: FastMap::default(),
            space_advances_1000: FastMap::default(),
            ligatures: Ligatures::default(),
            compositions: Ligatures::default(),
            figures: Vec::new(),
            synthetic_bold: false,
            synthetic_italic: false,
            missing_chars,
            drew_notdef: Default::default(),
            font_source: None,
            face_index: 0,
            gid_remap: FastMap::default(),
            code_glyphs: FastMap::default(),
            ps_name: None,
            embedded_data: None,
            standard_font: None,
            math_boxes: HashMap::new(),
            missing: None,
        }
    }

    /// `text` with each standard ligature this font has for it replaced by its
    /// stand-in character, which every width, kerning and encoding lookup
    /// then treats as one glyph.
    pub(crate) fn ligate<'t>(&self, text: &'t str) -> std::borrow::Cow<'t, str> {
        substitute(&self.ligatures, text)
    }

    /// `text` with each letter and combining mark the font has a precomposed
    /// glyph for replaced by its stand-in. Word draws "o" U+0301 as the
    /// font's oacute, the code still reading as both characters
    /// (lead_service_line_replacement_notice), where the mark's own glyph
    /// sits after the letter and too high.
    pub(crate) fn compose<'t>(&self, text: &'t str) -> std::borrow::Cow<'t, str> {
        // Every composition holds a mark: plain text skips the table walk.
        if !text.chars().any(composition::is_combining_mark) {
            return text.into();
        }
        substitute(&self.compositions, text)
    }

    /// `text` with each figure `forms` substitutes replaced by its stand-in.
    pub(crate) fn figures<'t>(
        &self,
        text: &'t str,
        forms: crate::model::NumberForms,
    ) -> std::borrow::Cow<'t, str> {
        match self.figures.iter().find(|(f, _)| *f == forms) {
            Some((_, table)) => substitute(table, text),
            None => text.into(),
        }
    }

    /// The letters a ligature stand-in joins.
    /// `text` with each ligature stand-in back as its letters, for text a
    /// reader gets rather than glyphs to draw (a link's description).
    pub(crate) fn unligated<'t>(&self, text: &'t str) -> std::borrow::Cow<'t, str> {
        if !text.chars().any(is_ligature_stand_in) {
            return text.into();
        }
        text.chars()
            .fold(String::with_capacity(text.len()), |mut out, c| {
                match self.ligature_letters(c) {
                    Some(letters) => out.push_str(letters),
                    None => out.push(c),
                }
                out
            })
            .into()
    }

    pub(crate) fn ligature_letters(&self, ch: char) -> Option<&str> {
        if !is_ligature_stand_in(ch) {
            return None;
        }
        self.ligatures
            .values()
            .chain(self.compositions.values())
            .chain(self.figures.iter().flat_map(|(_, table)| table.values()))
            .flatten()
            .find(|&&(_, stand_in)| stand_in == ch)
            .map(|(letters, _)| &**letters)
    }

    /// Lay lines out with another face's box: Word measures some faces with
    /// metrics other than the file's (`register_font`, `pdf::fonts`).
    pub(crate) fn set_line_box(&mut self, ascent: f32, line_h: f32) {
        self.line_h_ratio = Some(line_h);
        self.plain_line_h_ratio = Some(line_h);
        self.ascender_ratio = Some(ascent);
        self.plain_ascender_ratio = Some(ascent);
    }

    /// Snapshot only after the fallback faces have contributed their widths.
    pub(crate) fn prepare_ascii(&mut self) {
        if self.char_to_gid.is_some() {
            self.ascii_widths = Some(Box::new(std::array::from_fn(|i| {
                self.lookup_width(char::from(i as u8))
            })));
        }
    }

    /// Width of a single character in 1000-units. Uses the per-char cache (covers
    /// all Unicode chars seen in the document), falls back to the WinAnsi table.
    pub(crate) fn char_width_1000(&self, ch: char) -> f32 {
        match &self.ascii_widths {
            Some(widths) if ch.is_ascii() => widths[ch as usize],
            _ => self.lookup_width(ch),
        }
    }

    fn lookup_width(&self, ch: char) -> f32 {
        let width = self
            .space_advances_1000
            .get(&ch)
            .copied()
            .unwrap_or_else(|| self.glyph_width_1000(ch));
        // Word's emboldened glyphs are one font unit wider: 1/256 em in MS
        // Mincho, MS Gothic, SimHei and HGMaruGothicM, nothing to see in Calibri
        // Light's 2048 (japanese_interlibrary_loan, wenzhou_job_application_form).
        match self.avg_char_width {
            Some((units, _)) if self.synthetic_bold && width > 0.0 => {
                width + 1000.0 / f32::from(units)
            }
            _ => width,
        }
    }

    /// The width of the glyph `ch` draws, as the PDF's font dictionary holds it.
    fn glyph_width_1000(&self, ch: char) -> f32 {
        if let Some(w) = self.char_widths_1000.as_ref().and_then(|m| m.get(&ch)) {
            return *w;
        }
        let byte = encoding::char_to_winansi(ch);
        if byte >= 32 {
            self.widths_1000[(byte - 32) as usize]
        } else {
            0.0
        }
    }

    /// How far the pen moves after `ch` in the PDF: an embedded font's
    /// widths are written as whole numbers, the measured width is not one.
    pub(crate) fn pen_width_1000(&self, ch: char) -> f32 {
        let width = self.glyph_width_1000(ch);
        if self.char_to_gid.is_some() {
            width.round()
        } else {
            width
        }
    }

    /// The characters whose device width at `size` points their hinting moves
    /// off the scaled one, with it in 288 dpi pixels (`tools/hinted_widths.py`).
    pub(crate) fn hinted_at(&self, size: f32) -> &'static [(char, u8)] {
        // 14.03pt text is hinted as 14pt.
        self.hinted_widths
            .iter()
            .find(|(ppem, _)| (size * 4.0 - f32::from(*ppem)).abs() < 0.15)
            .map_or(&[], |(_, glyphs)| glyphs)
    }

    /// Encode text for a PDF show operator: glyph IDs when this font carries a
    /// char→gid map (embedded subset), else WinAnsi bytes (standard font).
    pub(crate) fn encode(&self, text: &str) -> Vec<u8> {
        let mut out = Vec::with_capacity(text.len() * 2);
        self.encode_into(text, &mut out);
        out
    }

    /// `encode`, appending to `out`.
    pub(crate) fn encode_into(&self, text: &str, out: &mut Vec<u8>) {
        match &self.char_to_gid {
            Some(map) => {
                encoding::push_gids_noting(text, map, &self.notdef_codes, &self.drew_notdef, out)
            }
            None => encoding::push_winansi_bytes(text, out),
        }
    }

    pub(crate) fn word_width(&self, word: &str, font_size: f32, kern: bool) -> f32 {
        if !kern || self.kern_pairs.is_none() {
            return word
                .chars()
                .map(|ch| self.char_width_1000(ch) * font_size / 1000.0)
                .sum();
        }
        let scale = font_size / 1000.0;
        let mut prev: Option<char> = None;
        let mut w = 0.0;
        for ch in word.chars().filter(|&c| !is_non_drawing_format_char(c)) {
            if let Some(p) = prev {
                w += self.kern_1000(p, ch) * scale;
            }
            w += self.char_width_1000(ch) * scale;
            prev = Some(ch);
        }
        w
    }

    /// Width of `word` in a run Word scales horizontally (`w:w`, `text_scale`
    /// in percent). Word scales each face by its average character width
    /// rounded down to whole font units, ⌊text_scale × xAvgCharWidth / 100⌋ /
    /// xAvgCharWidth, and rounds each scaled advance to whole font units.
    /// Word examples (60-glyph words, left-aligned, 0.0025pt steps):
    /// Arial "n" at 66, 80, 85, 90, 95, 120 and 150% is 751, 911, 968, 1024,
    /// 1081, 1366 and 1709 units wide, Calibri at 85 and 90% 914 and 968,
    /// Times New Roman 869 and 920, the same at 8, 11 and 14pt and in bold
    /// and italic faces; scaling the advance alone is up to 1.15 units off.
    /// Arial Bold (xAvgCharWidth 980) at 90 and 95% scales by exactly 882 and
    /// 931, and a fallback glyph by its own face's metrics: Arial "⇒" from
    /// Cambria Math at 85% is 1507 units, not Arial's 1506 (examples).
    pub(crate) fn scaled_word_width(
        &self,
        word: &str,
        font_size: f32,
        kern: bool,
        text_scale: f32,
    ) -> f32 {
        if text_scale == 100.0 {
            return self.word_width(word, font_size, kern);
        }
        self.scaled_advances(word, font_size, kern, text_scale)
            .map(|(advance, _)| advance)
            .sum()
    }

    /// The factor Word scales this face by at `text_scale` percent: its
    /// xAvgCharWidth scaled and rounded down to whole font units
    /// (`scaled_word_width`), plain `text_scale` without the metric. Word
    /// counts `firstLineChars` in it too (online probes 2026-12-22,
    /// first-line-chars-scaled-runs: MS Mincho, xAvgCharWidth 128, at 99% is
    /// 126/128 of the size a character, at 95% 121/128, at 67% 85/128).
    pub(crate) fn face_scale(&self, text_scale: f32) -> f32 {
        match self.avg_char_width {
            Some((_, avg)) if avg > 0 && text_scale != 100.0 => {
                let avg = u64::from(avg);
                (text_scale.round() as u64 * avg / 100) as f32 / avg as f32
            }
            _ => text_scale / 100.0,
        }
    }

    /// Each glyph's advance in points in a run scaled to `text_scale`
    /// percent (`scaled_word_width`) and the kerning in it, a kerned pair's
    /// adjustment on its first glyph.
    pub(crate) fn scaled_advances<'a>(
        &'a self,
        word: &'a str,
        font_size: f32,
        kern: bool,
        text_scale: f32,
    ) -> impl Iterator<Item = (f32, f32)> + 'a {
        let scale = text_scale / 100.0;
        let percent = text_scale.round() as u64;
        let mut chars = word
            .chars()
            .filter(|&c| !is_non_drawing_format_char(c))
            .peekable();
        std::iter::from_fn(move || {
            let ch = chars.next()?;
            let k = match chars.peek() {
                Some(&next) if kern => self.kern_1000(ch, next),
                _ => 0.0,
            };
            let kerning = k * (font_size / 1000.0);
            let metrics = if text_scale != 100.0 {
                self.fallback_avg_char_width
                    .get(&ch)
                    .copied()
                    .unwrap_or(self.avg_char_width)
            } else {
                None
            };
            let advance = match metrics {
                Some((units, avg)) => {
                    let avg = u64::from(avg);
                    let scaled_avg = percent * avg / 100;
                    let adv = (f64::from(self.char_width_1000(ch)) * f64::from(units) / 1000.0)
                        .round() as u64;
                    let scaled = (2 * adv * scaled_avg + avg) / (2 * avg);
                    scaled as f32 * font_size / f32::from(units) + kerning * scale
                }
                None => (self.char_width_1000(ch) + k) * (font_size / 1000.0) * scale,
            };
            Some((advance, kerning))
        })
    }

    pub(crate) fn kern_1000(&self, left: char, right: char) -> f32 {
        let (Some(pairs), Some(c2g)) = (&self.kern_pairs, &self.char_to_gid) else {
            return 0.0;
        };
        c2g.get(&left)
            .zip(c2g.get(&right))
            .and_then(|(&l, &r)| pairs.get(&(l, r)))
            .copied()
            .unwrap_or(0.0)
    }

    pub(crate) fn space_width(&self, font_size: f32) -> f32 {
        self.char_width_1000(' ') * font_size / 1000.0
    }

    /// Whether `encode` draws `ch` (embedded fonts map only what they hold).
    pub(crate) fn has_char(&self, ch: char) -> bool {
        self.char_to_gid
            .as_ref()
            .is_none_or(|m| m.contains_key(&ch))
    }
}

/// The bytes and face index of a font the document embeds or the system has,
/// for reading tables the PDF side lays out with (Office Math).
pub(crate) fn font_file(
    name: &str,
    embedded: &EmbeddedFonts,
    font_index: &FontIndex,
) -> Option<(Vec<u8>, u32)> {
    // As for text (`resolve::resolve_font`): the installed family wins. A
    // document's own copy is a subset of what its author typed, and Word
    // draws bold and script math alphabets that copy never held.
    if let Some((source, index, ..)) = font_index.find_font_file(name, false, false) {
        return Some((source.read()?.into_owned(), index));
    }
    let data = embedded.get(&(name.to_lowercase(), false, false))?;
    Some((data.to_vec(), 0))
}

pub(crate) fn primary_font_name(name: &str) -> &str {
    first_css_name(name.split(';').next().unwrap_or(name))
}

/// Web editors write CSS font lists into `w:rFonts` ("Verdana, Geneva,
/// sans-serif"); Word draws the name before the first comma, quotes and all,
/// so `"Calibri", Arial` is a missing font to it.
fn first_css_name(name: &str) -> &str {
    name.split(',').next().unwrap_or(name).trim()
}

/// Write the font key for a run into the provided buffer, returning it as a `&str`.
/// Avoids per-call heap allocation when callers reuse the buffer.
pub(crate) fn font_key_buf<'a>(run: &Run, buf: &'a mut String) -> &'a str {
    buf.clear();
    push_font_key(buf, &run.font_name, run.bold, run.italic);
    buf.as_str()
}

/// The PDF resource name of the run's font among `fonts`, empty when it is
/// not registered; `buf` as for `font_key_buf`.
pub(crate) fn pdf_font_name(
    run: &Run,
    fonts: &HashMap<String, FontEntry>,
    buf: &mut String,
) -> String {
    fonts
        .get(font_key_buf(run, buf))
        .map_or_else(String::new, |e| e.pdf_name.clone())
}

fn push_font_key(buf: &mut String, font_name: &str, bold: bool, italic: bool) {
    buf.push_str(primary_font_name(font_name));
    match (bold, italic) {
        (true, true) => buf.push_str("/BI"),
        (true, false) => buf.push_str("/B"),
        (false, true) => buf.push_str("/I"),
        (false, false) => {}
    }
}

pub(crate) fn font_key(run: &Run) -> String {
    font_key_for(&run.font_name, run.bold, run.italic)
}

/// The key of a face named outside any run (list labels, SmartArt, EMF).
pub(crate) fn font_key_for(font_name: &str, bold: bool, italic: bool) -> String {
    let mut buf = String::new();
    push_font_key(&mut buf, font_name, bold, italic);
    buf
}

/// Ligatures by their first letter, longest first: the letters each joins
/// and what stands for it (a stand-in character, or the glyph while the font
/// is embedded).
pub(crate) type LigatureTable<V> = FastMap<char, Vec<(Box<str>, V)>>;
pub(crate) type Ligatures = LigatureTable<char>;

/// Where ligature stand-ins start: Supplementary Private Use Area-A, clear of
/// the U+F000 codes symbol fonts are written with.
const LIGATURE_STAND_INS: u32 = 0xF0000;

/// Whether `ch` may be a ligature stand-in (`FontEntry::ligate`).
pub(crate) fn is_ligature_stand_in(ch: char) -> bool {
    ('\u{F0000}'..='\u{FFFFD}').contains(&ch)
}

fn ligature_table<V>(ligatures: impl Iterator<Item = (String, V)>) -> LigatureTable<V> {
    let mut table: LigatureTable<V> = FastMap::default();
    for (letters, v) in ligatures {
        if let Some(first) = letters.chars().next() {
            table.entry(first).or_default().push((letters.into(), v));
        }
    }
    // A longer ligature wins where a shorter one also matches (Calibri "ffi"
    // over "ff"), as the fonts order their ligature sets.
    for entries in table.values_mut() {
        entries.sort_by_key(|(letters, _)| std::cmp::Reverse(letters.chars().count()));
    }
    table
}

/// `text` with each of `table`'s letter sequences replaced by its stand-in.
fn substitute<'t>(table: &Ligatures, text: &'t str) -> std::borrow::Cow<'t, str> {
    if table.is_empty() {
        return text.into();
    }
    let mut out: Option<String> = None;
    let mut i = 0;
    while let Some(ch) = text[i..].chars().next() {
        match ligature_at(table, &text[i..]) {
            Some((letters, stand_in)) => {
                out.get_or_insert_with(|| text[..i].to_string())
                    .push(*stand_in);
                i += letters.len();
            }
            None => {
                if let Some(out) = &mut out {
                    out.push(ch);
                }
                i += ch.len_utf8();
            }
        }
    }
    out.map_or(text.into(), Into::into)
}

/// The ligature `text` starts with, if any.
fn ligature_at<'t, V>(table: &'t LigatureTable<V>, text: &str) -> Option<&'t (Box<str>, V)> {
    let first = text.chars().next()?;
    table
        .get(&first)?
        .iter()
        .find(|(letters, _)| text.starts_with(&**letters))
}

pub(crate) type EmbeddedFonts = HashMap<(String, bool, bool), std::sync::Arc<Vec<u8>>>;

pub(crate) type FontFiles = RefCell<HashMap<Vec<u8>, Ref>>;

#[cfg(test)]
mod tests {

    use super::*;

    #[test]
    fn an_installed_math_font_wins_over_the_documents_subset() {
        let index = discovery::test_index();
        let subset = std::sync::Arc::new(b"subset".to_vec());
        let embedded: EmbeddedFonts = [
            (("cambria math".to_string(), false, false), subset.clone()),
            (("no such family".to_string(), false, false), subset.clone()),
        ]
        .into();
        if index.find_font_file("Cambria Math", false, false).is_some() {
            let (data, _) = font_file("Cambria Math", &embedded, index).unwrap();
            assert_ne!(data, *subset);
        }
        let (data, face) = font_file("No Such Family", &embedded, index).unwrap();
        assert_eq!((data, face), (subset.to_vec(), 0));
    }

    #[test]
    fn emboldened_glyphs_are_one_font_unit_wider() {
        let entry = |synthetic_bold| FontEntry {
            synthetic_bold,
            avg_char_width: Some((256, 128)),
            char_widths_1000: Some([('国', 1000.0), ('\u{300}', 0.0)].into_iter().collect()),
            ..FontEntry::stub()
        };
        assert_eq!(entry(false).char_width_1000('国'), 1000.0);
        assert_eq!(entry(true).char_width_1000('国'), 1003.90625);
        assert_eq!(entry(true).char_width_1000('\u{300}'), 0.0);
        // The PDF's font dictionary keeps the font's own width.
        assert_eq!(entry(true).pen_width_1000('国'), 1000.0);
    }

    #[test]
    fn ascii_widths_match_primary_and_fallback_lookups() {
        let mut entry = FontEntry {
            char_to_gid: Some(FastMap::from_iter([('A', 0), ('Z', 42)])),
            char_widths_1000: Some(FastMap::from_iter([('Z', 455.5), ('B', 720.0)])),
            ..FontEntry::stub()
        };
        let widths = |face: &FontEntry| {
            (0..=127u8)
                .map(|b| face.char_width_1000(b.into()))
                .collect::<Vec<_>>()
        };
        let before = widths(&entry);
        entry.prepare_ascii();
        assert!(entry.ascii_widths.is_some());
        assert_eq!(widths(&entry), before);
        // A fallback's width for a char the primary face lacks.
        assert_eq!(entry.char_width_1000('B'), 720.0);
    }

    #[test]
    fn face_scale_counts_in_the_scaled_average_width() {
        // MS Mincho: 256 units per em, xAvgCharWidth 128 (online probes
        // 2026-12-22, first-line-chars-scaled-runs).
        let mincho = FontEntry {
            avg_char_width: Some((256, 128)),
            ..FontEntry::stub()
        };
        for (scale, units) in [
            (99.0, 126.0),
            (95.0, 121.0),
            (67.0, 85.0),
            (33.0, 42.0),
            (150.0, 192.0),
        ] {
            assert_eq!(mincho.face_scale(scale), units / 128.0, "{scale}");
        }
        assert_eq!(FontEntry::stub().face_scale(99.0), 0.99);
    }

    #[test]
    fn scaled_widths_match_word_probes() {
        // "n" advances (units per 2048 em) and OS/2 xAvgCharWidth of Arial,
        // Calibri, Times New Roman and Arial Bold; Word's scaled advances
        // from examples.
        for (adv, avg, scale, word_units) in [
            (1139.0, 904, 66.0, 751),
            (1139.0, 904, 80.0, 911),
            (1139.0, 904, 85.0, 968),
            (1139.0, 904, 90.0, 1024),
            (1139.0, 904, 95.0, 1081),
            (1139.0, 904, 120.0, 1366),
            (1139.0, 904, 150.0, 1709),
            (1076.0, 1067, 85.0, 914),
            (1076.0, 1067, 90.0, 968),
            (1024.0, 821, 85.0, 869),
            (1024.0, 821, 90.0, 920),
            (1251.0, 980, 90.0, 1126),
            (1251.0, 980, 95.0, 1188),
        ] {
            let entry = FontEntry {
                char_widths_1000: Some(FastMap::from_iter([('n', adv * 1000.0 / 2048.0)])),
                avg_char_width: Some((2048, avg)),
                ..FontEntry::stub()
            };
            let w = entry.scaled_word_width("nnnn", 11.0, false, scale);
            assert!(
                (w - 4.0 * word_units as f32 * 11.0 / 2048.0).abs() < 1e-4,
                "{adv} {scale}"
            );
        }
    }

    #[test]
    fn ligated_text_measures_with_the_ligature_advance() {
        // Calibri 12pt: "ti" (1141 units of 2048) is 0.088pt narrower than
        // t + i (686 + 470), what kept czech_health_statement_form's line.
        let (lig, unit) = ('\u{F0000}', 1000.0 / 2048.0);
        let entry = FontEntry {
            char_widths_1000: Some(FastMap::from_iter([
                ('t', 686.0 * unit),
                ('i', 470.0 * unit),
                ('v', 925.0 * unit),
                (lig, 1141.0 * unit),
            ])),
            ligatures: ligature_table([("ti".to_string(), lig)].into_iter()),
            ..FontEntry::stub()
        };
        assert_eq!(entry.ligate("tivti"), "\u{F0000}v\u{F0000}");
        assert!(matches!(entry.ligate("vvt"), std::borrow::Cow::Borrowed(_)));
        assert_eq!(entry.ligature_letters(lig), Some("ti"));
        // A reader's text (a link's description) gets the letters back.
        assert_eq!(entry.unligated(&entry.ligate("tivti")), "tivti");
        let saved = entry.word_width("ti", 12.0, false)
            - entry.word_width(&entry.ligate("ti"), 12.0, false);
        assert!((saved - 0.0879).abs() < 1e-3, "{saved}");
    }

    #[test]
    fn composed_text_reads_as_the_letter_and_its_mark() {
        let composed = '\u{F0000}';
        let entry = FontEntry {
            compositions: ligature_table([("o\u{301}".to_string(), composed)].into_iter()),
            ..FontEntry::stub()
        };
        assert_eq!(entry.compose("informacio\u{301}n"), "informaci\u{F0000}n");
        assert!(matches!(
            entry.compose("o\u{302}"),
            std::borrow::Cow::Borrowed(_)
        ));
        assert_eq!(entry.ligature_letters(composed), Some("o\u{301}"));
        assert_eq!(entry.unligated(&entry.compose("io\u{301}n")), "io\u{301}n");
    }

    #[test]
    fn the_longest_ligature_wins() {
        let table = ligature_table(
            [("ff", 'a'), ("ffi", 'b'), ("fi", 'c')]
                .into_iter()
                .map(|(l, c)| (l.to_string(), c)),
        );
        assert_eq!(ligature_at(&table, "ffia").map(|e| e.1), Some('b'));
        assert_eq!(ligature_at(&table, "ffa").map(|e| e.1), Some('a'));
        assert_eq!(ligature_at(&table, "fa"), None);
    }

    #[test]
    fn a_fallback_glyph_scales_by_its_own_face() {
        // Arial text, "⇒" from Cambria Math (1773 units, xAvgCharWidth 1260):
        // Word draws it 1507 units wide at 85%, by Arial's 904 it would be 1506.
        let entry = FontEntry {
            char_widths_1000: Some(FastMap::from_iter([
                ('n', 1139.0 * 1000.0 / 2048.0),
                ('⇒', 1773.0 * 1000.0 / 2048.0),
            ])),
            avg_char_width: Some((2048, 904)),
            fallback_avg_char_width: FastMap::from_iter([('⇒', Some((2048, 1260)))]),
            ..FontEntry::stub()
        };
        let w = entry.scaled_word_width("n⇒⇒", 11.0, false, 85.0);
        assert!(
            (w - (968.0 + 2.0 * 1507.0) * 11.0 / 2048.0).abs() < 1e-4,
            "{w}"
        );
    }

    #[test]
    fn test_primary_font_name() {
        for (name, primary) in [
            ("Arial", "Arial"),
            ("Times New Roman", "Times New Roman"),
            ("Arial; Helvetica", "Arial"),
            ("Calibri; sans-serif", "Calibri"),
            ("  Arial  ; Helvetica", "Arial"),
            ("Verdana, Geneva, sans-serif", "Verdana"),
            ("\"Calibri\", Arial", "\"Calibri\""),
            ("", ""),
        ] {
            assert_eq!(primary_font_name(name), primary);
        }
    }

    fn make_run(font: &str, bold: bool, italic: bool) -> Run {
        Run {
            font_name: font.to_string(),
            font_size: 12.0,
            bold,
            italic,
            text_scale: 100.0,
            ..Run::default()
        }
    }

    #[test]
    fn test_font_key() {
        for (font, bold, italic, key) in [
            ("Arial", false, false, "Arial"),
            ("Arial", true, false, "Arial/B"),
            ("Arial", false, true, "Arial/I"),
            ("Arial", true, true, "Arial/BI"),
            ("Calibri; sans-serif", false, false, "Calibri"),
        ] {
            let run = make_run(font, bold, italic);
            let mut buf = String::new();
            assert_eq!(font_key_buf(&run, &mut buf), key);
        }
    }
}
