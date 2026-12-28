use std::collections::BTreeMap;

use pdf_writer::types::{CidFontType, FontFlags, SystemInfo, UnicodeCmap};
use pdf_writer::{Filter, Name, Pdf, Rect, Ref, Str};
use ttf_parser::Face;
use ttf_parser::gpos::{MarkToBaseAdjustment, PairAdjustment, PositioningSubtable};

use super::encoding::winansi_to_char;
use super::{CodeGlyph, FontContext, FontMetrics, FontRefs};
use crate::fast_hash::{FastMap, FastSet};

pub(super) fn embed_truetype(
    pdf: &mut Pdf,
    refs: FontRefs,
    font_name: &str,
    font_data: &[u8],
    face_index: u32,
    win_box: bool,
    ctx: &FontContext,
    alloc: &mut impl FnMut() -> Ref,
) -> Option<FontMetrics> {
    let used_chars = ctx.used_chars;
    let face = Face::parse(font_data, face_index).ok()?;
    let units = face.units_per_em() as f32;
    let to_1000 = |v: f32| v / units * 1000.0;

    let ascent = to_1000(face.ascender() as f32);
    let descent = to_1000(face.descender() as f32);
    let cap_height = face
        .capital_height()
        .map(|h| to_1000(h as f32))
        .unwrap_or(700.0);

    let bb = face.global_bounding_box();
    let bbox = Rect::new(
        to_1000(bb.x_min as f32),
        to_1000(bb.y_min as f32),
        to_1000(bb.x_max as f32),
        to_1000(bb.y_max as f32),
    );

    let advance_1000 = |gid: ttf_parser::GlyphId| -> f32 {
        face.glyph_hor_advance(gid)
            .map(|adv| to_1000(adv as f32))
            .unwrap_or(0.0)
    };

    let widths_1000 = (32u8..=255u8)
        .map(|byte| {
            face.glyph_index(winansi_to_char(byte))
                .map(&advance_1000)
                .unwrap_or(0.0)
        })
        .collect();

    let mut remapper = subsetter::GlyphRemapper::new();
    let mut char_to_gid = FastMap::with_capacity_and_hasher(used_chars.len(), Default::default());
    let mut char_widths_1000 =
        FastMap::with_capacity_and_hasher(used_chars.len(), Default::default());
    let mut char_ink_1000 = FastMap::with_capacity_and_hasher(used_chars.len(), Default::default());
    // The font file's own glyph id of each character, for `FontMetrics::code_glyphs`.
    let mut char_glyph = FastMap::with_capacity_and_hasher(used_chars.len(), Default::default());

    // HashSet order differs per process, and the remapper numbers glyphs in visit order:
    // sorting keeps the subset, and so the PDF bytes, the same from run to run.
    let mut chars: Vec<char> = used_chars
        .iter()
        .copied()
        .filter(|&c| !super::encoding::is_non_drawing_format_char(c))
        .collect();
    chars.sort_unstable();
    // A macro, not a closure: the ligature pass reads `char_glyph` between
    // registrations.
    macro_rules! register {
        ($ch:expr, $gid:expr) => {{
            let (ch, gid) = ($ch, $gid);
            char_to_gid.insert(ch, remapper.remap(gid.0));
            char_glyph.insert(ch, gid.0);
            char_widths_1000.insert(ch, advance_1000(gid));
            if let Some(r) = face.glyph_bounding_box(gid) {
                char_ink_1000.insert(ch, (to_1000(r.y_max as f32), to_1000(-r.y_min as f32)));
            }
        }};
    }
    let mut lacking = FastSet::default();
    let mut space_advances_1000 = FastMap::default();
    for ch in chars {
        // Word draws an en or em space the font has as its space glyph,
        // advancing the en or em dash's width (en-space probes 2026-12-18:
        // Tahoma 0.546 and 0.909 em, Tahoma Bold 0.637, Calibri 0.498 and
        // 0.905, Arial 0.556 and 1.0, where hmtx says 0.5 and 1.0).
        let dash = match ch {
            '\u{2002}' => Some('\u{2013}'),
            '\u{2003}' => Some('\u{2014}'),
            _ => None,
        };
        if let Some(dash) = dash
            && face.glyph_index(ch).is_some()
            && let (Some(space), Some(dash)) = (face.glyph_index(' '), face.glyph_index(dash))
        {
            register!(ch, space);
            space_advances_1000.insert(ch, advance_1000(dash));
            continue;
        }
        match resolve_glyph(&face, ch) {
            Some(gid) => register!(ch, gid),
            None => {
                lacking.insert(ch);
            }
        }
    }
    // A character no face has draws this face's .notdef, as in Word's PDFs,
    // through a code of its own that the CIDToGIDMap sends to glyph 0 and
    // ToUnicode reads as the character: emilia_romagna's Symbol U+F095 boxes,
    // which stand for the form's checkboxes. Kept out of `char_to_gid`, so
    // the per-character fallback still sees the face lacks it.
    let mut notdef_chars: Vec<char> = if lacking.is_empty() {
        Vec::new()
    } else {
        super::resolve::unrescuable(&lacking, ctx.font_index)
            .into_iter()
            .collect()
    };
    notdef_chars.sort_unstable();
    for &ch in &notdef_chars {
        let notdef = ttf_parser::GlyphId(0);
        char_to_gid.insert(ch, remapper.remap(notdef.0));
        char_glyph.insert(ch, notdef.0);
        char_widths_1000.insert(ch, advance_1000(notdef));
    }

    // Each ligature the ligated runs hold becomes a stand-in character with
    // the ligature glyph's id, advance and ink (`FontEntry::ligate`).
    let mut ligature_glyphs: Vec<(char, String, ttf_parser::GlyphId)> = Vec::new();
    let mut stand_ins = (super::LIGATURE_STAND_INS..)
        .filter_map(char::from_u32)
        .filter(|c| !used_chars.contains(c));
    if !ctx.ligature_text.is_empty() {
        let table = super::ligature_table(standard_ligatures(&face, used_chars).into_iter());
        let mut found: BTreeMap<&str, ttf_parser::GlyphId> = BTreeMap::new();
        let text = ctx.ligature_text;
        let mut i = 0;
        while let Some(ch) = text[i..].chars().next() {
            match super::ligature_at(&table, &text[i..]) {
                Some((letters, gid)) => {
                    found.entry(letters).or_insert(*gid);
                    i += letters.len();
                }
                None => i += ch.len_utf8(),
            }
        }
        for (letters, gid) in found {
            // ponytail: a ligature whose glyph the text also uses as a
            // character (U+FB01 beside "fi") would share its code and read as
            // that character; it stays unligated instead of getting a code of
            // its own.
            if char_glyph.values().any(|&g| g == gid.0) {
                continue;
            }
            let Some(stand_in) = stand_ins.next() else {
                break;
            };
            register!(stand_in, gid);
            ligature_glyphs.push((stand_in, letters.to_string(), gid));
        }
    }
    // Each letter and combining mark the composition text holds that the font
    // has a precomposed glyph for becomes a stand-in the same way
    // (`FontEntry::compose`).
    let mut composition_glyphs: Vec<(char, String, ttf_parser::GlyphId)> = Vec::new();
    let mut compositions: BTreeMap<String, ttf_parser::GlyphId> = BTreeMap::new();
    let mut prev = '\n';
    for ch in ctx.composition_text.chars() {
        if super::composition::is_combining_mark(ch)
            && let Some(composed) = super::composition::compose(prev, ch)
            && let Some(gid) = face.glyph_index(composed)
        {
            compositions.entry(format!("{prev}{ch}")).or_insert(gid);
        }
        prev = ch;
    }
    for (letters, gid) in compositions {
        let Some(stand_in) = stand_ins.next() else {
            break;
        };
        register!(stand_in, gid);
        composition_glyphs.push((stand_in, letters, gid));
    }
    // Each figure the number-feature runs hold that their features change
    // becomes a stand-in the same way (`FontEntry::figures`): Word draws
    // Times New Roman 7's proportional "1" 705 units wide, not 1024
    // (swedish_family_economic_security_bill).
    let mut figure_glyphs: Vec<(char, String, ttf_parser::GlyphId)> = Vec::new();
    let mut figures = Vec::new();
    for (forms, text) in ctx.figure_text {
        let lookups = feature_lookups(&face, forms.features());
        let mut chars: Vec<char> = text.chars().collect();
        chars.sort_unstable();
        chars.dedup();
        let mut table = Vec::new();
        for ch in chars {
            let Some(gid) = face.glyph_index(ch) else {
                continue;
            };
            let figure = single_substitutions(&face, &lookups, gid);
            if figure == gid {
                continue;
            }
            let stand_in = match figure_glyphs.iter().find(|&&(.., g)| g == figure) {
                Some(&(stand_in, ..)) => stand_in,
                // As for ligatures: a glyph the text uses as a character
                // stays that character's.
                None if char_glyph.values().any(|&g| g == figure.0) => continue,
                None => {
                    let Some(stand_in) = stand_ins.next() else {
                        break;
                    };
                    register!(stand_in, figure);
                    figure_glyphs.push((stand_in, ch.to_string(), figure));
                    stand_in
                }
            };
            table.push((ch.to_string(), stand_in));
        }
        figures.push((*forms, super::ligature_table(table.into_iter())));
    }
    let ligature_glyph = |ch: char| {
        ligature_glyphs
            .iter()
            .chain(&composition_glyphs)
            .chain(&figure_glyphs)
            .find(|&&(c, ..)| c == ch)
            .map(|&(.., gid)| gid)
    };

    let mut gid_remap = FastMap::default();
    let mut extra_widths = Vec::new();
    for (&gid, &ch) in ctx.extra_glyphs.into_iter().flatten() {
        let new_gid = remapper.remap(gid);
        gid_remap.insert(gid, new_gid);
        extra_widths.push((new_gid, advance_1000(ttf_parser::GlyphId(gid)), ch));
    }

    let hyphen_fallback = char_to_gid
        .get(&'\u{2011}')
        .copied()
        .filter(|_| face.glyph_index('\u{2011}').is_none());
    if hyphen_fallback.is_some() {
        log::info!("Font glyph substitution: {font_name}: U+2011 uses an available hyphen glyph");
    }
    // Keep U+2011 in the text when its glyph also draws '-' or U+2010, the
    // stand-in above or a font mapping both to one glyph (Cambria Math): Word's
    // PDF keeps both, and Identity CIDs would merge them into one CID.
    // A composition reads as its letter and mark, as Word's PDFs read "si"
    // U+0301 "dlo" (air_pollution_permit_form), also where the text uses its
    // precomposed character: it then takes a code of its own.
    let mut aliases: Vec<(u16, u16)> = Vec::new();
    for ch in std::iter::once('\u{2011}')
        .chain(composition_glyphs.iter().map(|&(c, ..)| c))
        .chain(notdef_chars.iter().copied())
    {
        let Some(&gid) = char_to_gid.get(&ch) else {
            continue;
        };
        // Code 0 itself would read as .notdef (PDF/UA 7.21.8).
        if gid == 0 || char_to_gid.values().filter(|&&g| g == gid).count() > 1 {
            // The first CID past every remapped glyph, extra glyphs included.
            let cid = remapper.num_gids() + aliases.len() as u16;
            char_to_gid.insert(ch, cid);
            aliases.push((cid, gid));
        }
    }

    // From here on the ids are the codes the content stream writes, mapped
    // back to glyphs by the CIDToGIDMap. A subset glyph id's bytes are mostly
    // control characters, written as a four-character octal escape each.
    let id_count = remapper.num_gids() + aliases.len() as u16;
    let printable = usize::from(id_count) <= PRINTABLE_CODES;
    let code = |id: u16| if printable { printable_code(id) } else { id };
    for id in char_to_gid.values_mut().chain(gid_remap.values_mut()) {
        *id = code(*id);
    }
    for (id, ..) in &mut extra_widths {
        *id = code(*id);
    }

    let char_gids: Vec<(ttf_parser::GlyphId, u16)> = char_to_gid
        .iter()
        .filter_map(|(&ch, &cid)| {
            // resolve_glyph tries U+2011 itself first, then its hyphen fallback.
            // A ligature kerns as its own glyph: Calibri's k + "ti" pair moves
            // the ligature 10 units closer in Word's PDFs (czech_health_statement_form).
            let glyph = if ch == '\u{2011}' {
                resolve_glyph(&face, ch)
            } else {
                ligature_glyph(ch).or_else(|| face.glyph_index(ch))
            };
            glyph.map(|original| (original, cid))
        })
        .collect();

    let kern_pairs = kern_pairs(&face, &char_gids, &to_1000, ctx.shaped);
    let mark_anchors = extract_mark_anchors(&face, char_to_gid.keys().copied(), &to_1000);

    if !kern_pairs.is_empty() {
        log::info!(
            "Kerning for {font_name}: {} pairs from {} chars",
            kern_pairs.len(),
            char_gids.len(),
        );
    }

    let subset_data = subsetter::subset(font_data, face_index, &remapper).unwrap_or_else(|e| {
        log::warn!("Font subsetting failed for {font_name}: {e} — embedding full font");
        font_data.to_vec()
    });

    let data_len = i32::try_from(subset_data.len()).ok()?;
    let compressed = crate::compression::zlib(&subset_data, 6);
    let font_file = *ctx
        .font_files
        .borrow_mut()
        .entry(compressed)
        .or_insert_with_key(|compressed| {
            let reference = alloc();
            let mut stream = pdf.stream(reference, compressed);
            stream.filter(Filter::FlateDecode);
            stream.pair(Name(b"Length1"), data_len);
            reference
        });

    let ps_name = font_name.replace(' ', "");
    let ps_name_ref = Name(ps_name.as_bytes());
    let system_info = SystemInfo {
        registry: Str(b"Adobe"),
        ordering: Str(b"Identity"),
        supplement: 0,
    };

    pdf.font_descriptor(refs.descriptor)
        .name(ps_name_ref)
        .flags(FontFlags::NON_SYMBOLIC)
        .bbox(bbox)
        .italic_angle(0.0)
        .ascent(ascent)
        .descent(descent)
        .cap_height(cap_height)
        .stem_v(80.0)
        .font_file2(font_file);

    let cid_to_gid_ref = (printable || !aliases.is_empty()).then(|| {
        let mut mapping = vec![0u16; usize::from(code(id_count - 1)) + 1];
        for (id, gid) in (0..remapper.num_gids())
            .map(|gid| (gid, gid))
            .chain(aliases.iter().copied())
        {
            mapping[usize::from(code(id))] = gid;
        }
        let bytes: Vec<u8> = mapping.into_iter().flat_map(u16::to_be_bytes).collect();
        let reference = alloc();
        pdf.stream(reference, &crate::compression::zlib(&bytes, 6))
            .filter(Filter::FlateDecode);
        reference
    });
    let cid_font_ref = alloc();
    {
        let mut cid = pdf.cid_font(cid_font_ref);
        cid.subtype(CidFontType::Type2);
        cid.base_font(ps_name_ref);
        cid.system_info(system_info);
        cid.font_descriptor(refs.descriptor);
        cid.default_width(0.0);
        if let Some(reference) = cid_to_gid_ref {
            cid.cid_to_gid_map_stream(reference);
        } else {
            cid.cid_to_gid_map_predefined(Name(b"Identity"));
        }

        // The width of the glyph each character maps to (`resolve_glyph`): a
        // symbol font's character missing here got /DW 0 while drawn at its
        // real width (7.21.5).
        let mut gid_widths: Vec<(u16, f32)> = char_to_gid
            .iter()
            .map(|(&ch, &new_gid)| (new_gid, char_widths_1000[&ch]))
            .chain(extra_widths.iter().map(|&(gid, w, _)| (gid, w)))
            .collect();
        gid_widths.sort_by_key(|&(gid, _)| gid);
        gid_widths.dedup_by_key(|&mut (gid, _)| gid);
        if !gid_widths.is_empty() {
            let mut w = cid.widths();
            // Whole numbers, as Word writes them: MuPDF reads a width as an
            // integer, so only then is the pen in the same place in every
            // viewer (`FontEntry::pen_width_1000`).
            for &(gid, width) in &gid_widths {
                w.consecutive(gid, [width.round()]);
            }
        }
    }

    let tounicode_ref = alloc();
    let cmap_name = format!("{}-UTF16", ps_name);
    let mut cmap = UnicodeCmap::new(Name(cmap_name.as_bytes()), system_info);
    let pua_unicode: fn(u32) -> Option<char> = if font_name.eq_ignore_ascii_case("symbol") {
        symbol_font_unicode
    } else if font_name.eq_ignore_ascii_case("wingdings") {
        wingdings_unicode
    } else if font_name.eq_ignore_ascii_case("wingdings 3") {
        wingdings3_unicode
    } else {
        |_| None
    };
    // Several characters can share a glyph (hyphen variants, no-break space)
    // but a CID maps to one character: keep the lowest code point, the plain
    // form, instead of whichever the FastMap happened to yield last.
    let mut cid_unicode: BTreeMap<u16, char> = BTreeMap::new();
    for (&ch, &new_gid) in &char_to_gid {
        if ligature_glyph(ch).is_some() {
            continue;
        }
        let uni = pua_unicode(symbol_code(ch)).unwrap_or(ch);
        cid_unicode
            .entry(new_gid)
            .and_modify(|c| *c = (*c).min(uni))
            .or_insert(uni);
    }
    for &(cid, _, ch) in &extra_widths {
        cid_unicode.entry(cid).or_insert(ch);
    }
    let mut code_text: BTreeMap<u16, Vec<char>> = BTreeMap::new();
    for (cid, uni) in cid_unicode {
        let chars = match crate::docx::arabic::source_letters(uni) {
            Some((letter, None)) => vec![letter],
            Some((lam, Some(alef))) => vec![lam, alef],
            None => vec![uni],
        };
        code_text.insert(cid, chars);
    }
    // A ligature's one code reads as the letters it joins, as Word writes it.
    for (stand_in, letters, _) in ligature_glyphs
        .iter()
        .chain(&composition_glyphs)
        .chain(&figure_glyphs)
    {
        code_text
            .entry(char_to_gid[stand_in])
            .or_insert_with(|| letters.chars().collect());
    }
    for (&cid, chars) in &code_text {
        match chars.as_slice() {
            [single] => cmap.pair(cid, *single),
            _ => cmap.pair_with_multiple(cid, chars.iter().copied()),
        }
    }
    pdf.stream(tounicode_ref, cmap.finish().as_slice());
    let code_glyphs = code_glyphs(
        &char_to_gid,
        &char_glyph,
        &char_widths_1000,
        &gid_remap,
        &extra_widths,
        code_text,
    );

    pdf.type0_font(refs.font)
        .base_font(ps_name_ref)
        .encoding_predefined(Name(b"Identity-H"))
        .descendant_font(cid_font_ref)
        .to_unicode(tounicode_ref);

    let lm = compute_line_metrics(&face, units, win_box);
    let notdef_codes = notdef_chars
        .iter()
        .filter_map(|ch| {
            char_widths_1000.remove(ch);
            Some((*ch, char_to_gid.remove(ch)?))
        })
        .collect();

    Some(FontMetrics {
        widths_1000,
        line_h_ratio: lm.line_h_ratio,
        ascender_ratio: lm.ascender_ratio,
        grid_line_ratio: lm.grid_line_ratio,
        plain_line_h_ratio: lm.plain_line_h_ratio,
        grid_baseline_shift: lm.grid_baseline_shift,
        superscript_ratio: face
            .superscript_metrics()
            .map(|m| m.y_size as f32 / units)
            .filter(|r| *r > 0.0),
        subscript_ratio: face
            .subscript_metrics()
            .map(|m| m.y_size as f32 / units)
            .filter(|r| *r > 0.0),
        script_offsets: face
            .superscript_metrics()
            .zip(face.subscript_metrics())
            .map(|(up, down)| (up.y_offset as f32 / units, down.y_offset as f32 / units)),
        underline: face
            .underline_metrics()
            .map(|m| {
                let descent = face
                    .tables()
                    .os2
                    .map(|os2| -os2.windows_descender())
                    .filter(|&d| d > 0)
                    .unwrap_or(-face.descender());
                (
                    -(m.position as f32) / units,
                    m.thickness as f32 / units,
                    descent as f32 / units,
                )
            })
            .filter(|&(_, t, _)| t > 0.0),
        strikeout: face
            .strikeout_metrics()
            .map(|m| (m.position as f32 / units, m.thickness as f32 / units))
            .filter(|&(_, t)| t > 0.0),
        east_asian: lm.east_asian,
        avg_char_width: face
            .raw_face()
            .table(ttf_parser::Tag::from_bytes(b"OS/2"))
            .and_then(|os2| Some(i16::from_be_bytes([*os2.get(2)?, *os2.get(3)?])))
            .filter(|&w| w > 0)
            .map(|w| (face.units_per_em(), w as u16)),
        hinted_widths: super::hinted_widths::of_face(&face),
        plain_ascender_ratio: lm.plain_ascender_ratio,
        leading_ratio: lm.leading_ratio,
        // A top-aligned line's lowered run drops into the external leading
        // and one font unit before the line grows (Word for Mac probes:
        // Calibri 11 and 14pt lowered 0.5pt step 13.92 and 17.58, not 13.93
        // and 17.59; Arial 11 lowered 0.5pt 12.78, its 67-unit leading spent
        // first).
        drop_slack_ratio: lm.leading_ratio + 1.0 / units,
        ligatures: super::ligature_table(
            ligature_glyphs
                .iter()
                .map(|(stand_in, letters, _)| (letters.clone(), *stand_in)),
        ),
        compositions: super::ligature_table(
            composition_glyphs
                .iter()
                .map(|(stand_in, letters, _)| (letters.clone(), *stand_in)),
        ),
        figures,
        char_to_gid,
        notdef_codes,
        char_widths_1000,
        char_ink_1000,
        kern_pairs,
        mark_anchors,
        space_advances_1000,
        gid_remap,
        code_glyphs,
        ps_name: ps_name.clone(),
        stand_ins: hyphen_fallback.map(|_| '\u{2011}').into_iter().collect(),
    })
}

/// What each code the content streams write stands for: the font file's
/// glyph, the text the `ToUnicode` CMap gives it and the width `/W` gives it.
fn code_glyphs(
    char_to_gid: &FastMap<char, u16>,
    char_glyph: &FastMap<char, u16>,
    char_widths_1000: &FastMap<char, f32>,
    gid_remap: &FastMap<u16, u16>,
    extra_widths: &[(u16, f32, char)],
    code_text: BTreeMap<u16, Vec<char>>,
) -> FastMap<u16, CodeGlyph> {
    let mut glyphs =
        FastMap::with_capacity_and_hasher(char_to_gid.len() + gid_remap.len(), Default::default());
    for (&ch, &code) in char_to_gid {
        let (Some(&gid), Some(width)) = (char_glyph.get(&ch), char_widths_1000.get(&ch)) else {
            continue;
        };
        glyphs.entry(code).or_insert(CodeGlyph {
            gid,
            text: String::new(),
            width_1000: width.round(),
        });
    }
    for (&gid, &code) in gid_remap {
        let width = extra_widths
            .iter()
            .find(|&&(c, ..)| c == code)
            .map_or(0.0, |&(_, w, _)| w.round());
        glyphs.entry(code).or_insert(CodeGlyph {
            gid,
            text: String::new(),
            width_1000: width,
        });
    }
    for (code, chars) in code_text {
        if let Some(glyph) = glyphs.get_mut(&code) {
            glyph.text = chars.into_iter().collect();
        }
    }
    glyphs
}

/// How many ids `printable_code` has codes for: id 0 and every pair of
/// `PRINTABLE` bytes.
const PRINTABLE_CODES: usize = 1 + PRINTABLE.len() * PRINTABLE.len();

/// The bytes a literal string holds as themselves: visible ASCII without the
/// parentheses and backslash, which need an escape.
const PRINTABLE: [u8; 91] = {
    let mut bytes = [0; 91];
    let (mut i, mut b) = (0, b'!');
    while b <= b'~' {
        if !matches!(b, b'(' | b')' | b'\\') {
            bytes[i] = b;
            i += 1;
        }
        b += 1;
    }
    bytes
};

/// The two-byte code of a subset glyph id, both bytes from `PRINTABLE`. Id 0
/// stays 0: .notdef is drawn as code 0 whatever the font.
fn printable_code(id: u16) -> u16 {
    let Some(n) = usize::from(id).checked_sub(1) else {
        return 0;
    };
    let n = (n / PRINTABLE.len(), n % PRINTABLE.len());
    u16::from_be_bytes([PRINTABLE[n.0], PRINTABLE[n.1]])
}

/// A symbol font's private-use code (U+F0xx) for `ch`. Runs can hold the low
/// byte itself (welsh_palliative's U+00B7 bullet); the font maps both to one glyph.
fn symbol_code(ch: char) -> u32 {
    match ch as u32 {
        c @ 0x20..=0xFF => c | 0xF000,
        c => c,
    }
}

/// Adobe Symbol encoding for the Symbol font's codes that documents use as
/// bullets and signs. Word's export maps them the same way, so extracted text
/// reads "•" rather than U+F0B7 or "·".
// ponytail: common bullets/signs only; the full Symbol encoding when Greek/math text needs it
fn symbol_font_unicode(code: u32) -> Option<char> {
    Some(match code {
        0xF0B7 => '•',
        0xF02D => '−',
        0xF0B0 => '°',
        0xF0B1 => '±',
        0xF0B4 => '×',
        0xF0B8 => '÷',
        0xF0A3 => '≤',
        0xF0B3 => '≥',
        0xF0B9 => '≠',
        0xF0AB => '↔',
        0xF0AC => '←',
        0xF0AD => '↑',
        0xF0AE => '→',
        0xF0AF => '↓',
        0xF0A7 => '♣',
        0xF0A8 => '♦',
        0xF0A9 => '♥',
        0xF0AA => '♠',
        0xF0D7 => '⋅',
        0xF0D8 => '¬',
        0xF0E0 => '◊',
        _ => return None,
    })
}

/// Unicode for the Wingdings codes documents use as bullets and signs, from
/// the font's own glyph names (0xA7 `square4` → ▪). Word's export keeps the
/// private-use code in some documents (irish_school's U+F0A8 checkboxes),
/// which a screen reader skips, and maps to Unicode in others (samtale's ☺).
// ponytail: the corpus's codes only (no Wingdings 2/3, Webdings); add the
// full table when other symbols show up
fn wingdings_unicode(code: u32) -> Option<char> {
    Some(match code {
        0xF021 => '✏',
        0xF026 => '📖',
        0xF04A => '☺',
        0xF06C => '●',
        0xF06E => '■',
        0xF06F => '□',
        0xF071 => '❑',
        0xF076 => '❖',
        0xF09E => '·',
        0xF09F => '•',
        0xF0A7 => '▪',
        0xF0A8 => '◻',
        0xF0B2 => '⟡',
        0xF0D8 => '➢',
        0xF0E0 | 0xF0E8 => '→',
        0xF0E4 => '↗',
        0xF0FC => '✔',
        0xF0FE => '☑',
        _ => return None,
    })
}

/// Wingdings 3's triangles, by the font's glyph names (0x84 `trianglecentrt`
/// → ►), for the list bullets that use them (bosch_software); Word's export
/// keeps the private-use code.
// ponytail: the triangles only; its arrows when a document uses them
fn wingdings3_unicode(code: u32) -> Option<char> {
    Some(match code {
        0xF070 => '▲',
        0xF071 => '▼',
        0xF072 => '△',
        0xF073 => '▽',
        0xF074 => '◀',
        0xF075 => '▶',
        0xF076 => '◁',
        0xF077 => '▷',
        0xF081 => '▲',
        0xF082 => '▼',
        0xF083 => '◄',
        0xF084 => '►',
        _ => return None,
    })
}

fn resolve_glyph(face: &Face, ch: char) -> Option<ttf_parser::GlyphId> {
    face.glyph_index(ch)
        .or_else(|| {
            // Symbol fonts use Private Use Area (0xF000-0xF0FF); try the low byte
            let cp = ch as u32;
            if (0xF000..=0xF0FF).contains(&cp) {
                face.glyph_index(char::from_u32(cp - 0xF000)?)
            } else {
                None
            }
        })
        .or_else(|| {
            // Fallback: direct cmap subtable lookup for symbol fonts
            face.tables()
                .cmap?
                .subtables
                .into_iter()
                .find_map(|st| st.glyph_index(ch as u32))
        })
        // U+2011 keeps its no-break semantics in the source text. Older fonts
        // can lack it while still providing the same visible hyphen shape.
        .or_else(|| {
            (ch == '\u{2011}')
                .then(|| {
                    face.glyph_index('\u{2010}')
                        .or_else(|| face.glyph_index('-'))
                })
                .flatten()
        })
        // A Unicode space the font lacks (U+202F in macOS Arial 5.01 and Aptos
        // Italic) takes the font's own space instead of drawing .notdef.
        // ponytail: spaces only, at U+0020's width; Word rescues any missing
        // glyph from another font at its real width (Arial Italic in
        // learning_cultures): widen the CJK rescue in `register_font` to
        // non-CJK characters when other glyphs go missing
        .or_else(|| {
            matches!(ch, '\u{2000}'..='\u{200A}' | '\u{202F}' | '\u{205F}')
                .then(|| face.glyph_index(' '))
                .flatten()
        })
        // An Arabic form the font lacks draws its plain letter (see
        // `docx::arabic`); a lam-alef ligature draws only the lam.
        .or_else(|| face.glyph_index(crate::docx::arabic::source_letters(ch)?.0))
}

/// The GSUB lookups of `features` in the face's Latin (or default) script's
/// default language system, in the order they apply.
fn feature_lookups(face: &Face, features: impl IntoIterator<Item = [u8; 4]>) -> Vec<u16> {
    use ttf_parser::Tag;
    let Some(gsub) = face.tables().gsub else {
        return Vec::new();
    };
    let Some(lang) = [b"latn", b"DFLT"]
        .into_iter()
        .find_map(|tag| gsub.scripts.find(Tag::from_bytes(tag)))
        .and_then(|script| script.default_language)
    else {
        return Vec::new();
    };
    let tags: Vec<Tag> = features.into_iter().map(|t| Tag::from_bytes(&t)).collect();
    let mut lookups: Vec<u16> = lang
        .feature_indices
        .into_iter()
        .filter_map(|i| gsub.features.get(i))
        .filter(|f| tags.contains(&f.tag))
        .flat_map(|f| f.lookup_indices)
        .collect();
    // Lookups apply in LookupList order, whatever order the features list them.
    lookups.sort_unstable();
    lookups.dedup();
    lookups
}

/// `gid` after the single substitutions of `lookups`, in turn.
fn single_substitutions(
    face: &Face,
    lookups: &[u16],
    gid: ttf_parser::GlyphId,
) -> ttf_parser::GlyphId {
    use ttf_parser::gsub::{SingleSubstitution, SubstitutionSubtable};
    let Some(gsub) = face.tables().gsub else {
        return gid;
    };
    lookups
        .iter()
        .filter_map(|&i| gsub.lookups.get(i))
        .fold(gid, |gid, lookup| {
            lookup
                .subtables
                .into_iter::<SubstitutionSubtable>()
                .find_map(|subtable| match subtable {
                    SubstitutionSubtable::Single(SingleSubstitution::Format1 {
                        coverage,
                        delta,
                    }) => {
                        coverage.get(gid)?;
                        Some(ttf_parser::GlyphId(gid.0.wrapping_add_signed(delta)))
                    }
                    SubstitutionSubtable::Single(SingleSubstitution::Format2 {
                        coverage,
                        substitutes,
                    }) => substitutes.get(coverage.get(gid)?),
                    _ => None,
                })
                .unwrap_or(gid)
        })
}

/// The standard ligatures (`liga`) of the face's Latin script, as the letters
/// each joins and its glyph, in lookup order, for the characters in `used`.
/// Only plain ligature lookups count: Word drew none of Cambria's, whose
/// "fi" comes from a contextual lookup, while Calibri's "ti" and Aptos's "ff"
/// (plain ones) were drawn (Word online probes 2026-12-03). The default
/// language system serves every language: Word ligated Calibri's "fi" in
/// tr-TR text as in cs-CZ.
fn standard_ligatures(
    face: &Face,
    used: &crate::fast_hash::FastSet<char>,
) -> Vec<(String, ttf_parser::GlyphId)> {
    use ttf_parser::gsub::SubstitutionSubtable;
    let Some(gsub) = face.tables().gsub else {
        return Vec::new();
    };
    let lookups = feature_lookups(face, [*b"liga"]);

    // The text each glyph reads as: the used characters', then each
    // ligature's once an earlier lookup made it.
    let mut glyph_text: BTreeMap<u16, Vec<String>> = BTreeMap::new();
    let mut chars: Vec<char> = used.iter().copied().collect();
    chars.sort_unstable();
    for ch in chars {
        if let Some(gid) = face.glyph_index(ch) {
            glyph_text.entry(gid.0).or_default().push(ch.to_string());
        }
    }
    let mut out = Vec::new();
    for lookup in lookups.into_iter().filter_map(|i| gsub.lookups.get(i)) {
        let mut made: Vec<(u16, String)> = Vec::new();
        for subtable in lookup.subtables.into_iter::<SubstitutionSubtable>() {
            let SubstitutionSubtable::Ligature(liga) = subtable else {
                continue;
            };
            for (&first, first_texts) in &glyph_text {
                let Some(set) = liga
                    .coverage
                    .get(ttf_parser::GlyphId(first))
                    .and_then(|i| liga.ligature_sets.get(i))
                else {
                    continue;
                };
                for lig in set {
                    let mut texts = first_texts.clone();
                    for component in lig.components {
                        let Some(next) = glyph_text.get(&component.0) else {
                            texts.clear();
                            break;
                        };
                        texts = texts
                            .iter()
                            .flat_map(|t| next.iter().map(move |n| format!("{t}{n}")))
                            .collect();
                    }
                    for text in texts {
                        made.push((lig.glyph.0, text.clone()));
                        out.push((text, lig.glyph));
                    }
                }
            }
        }
        for (gid, text) in made {
            glyph_text.entry(gid).or_default().push(text);
        }
    }
    out
}

/// The kerning of each pair of `char_gids`, per 1000 em. Text Word does not
/// shape is kerned by GDI, which reads the `kern` table alone: Aptos's has no
/// "es", "ll" or "ss", pairs its GPOS holds, and Word's unshaped lines run
/// that much wider (learning_cultures_dissertation and 20 more fixtures).
/// A font without the table keeps its GPOS pairs: no reference tells.
fn kern_pairs(
    face: &Face,
    char_gids: &[(ttf_parser::GlyphId, u16)],
    to_1000: &impl Fn(f32) -> f32,
    shaped: bool,
) -> FastMap<(u16, u16), f32> {
    let mut pairs = FastMap::default();
    extract_kern_pairs(face, char_gids, to_1000, &mut pairs);
    if shaped || pairs.is_empty() {
        extract_gpos_pairs(face, char_gids, to_1000, &mut pairs);
    }
    pairs
}

fn extract_kern_pairs(
    face: &Face,
    char_gids: &[(ttf_parser::GlyphId, u16)],
    to_1000: &impl Fn(f32) -> f32,
    kern_pairs: &mut FastMap<(u16, u16), f32>,
) {
    let Some(kern) = face.tables().kern else {
        return;
    };
    let subtables: Vec<_> = kern
        .subtables
        .into_iter()
        .filter(|st| st.horizontal && !st.variable)
        .collect();
    for &(l_orig, l_new) in char_gids {
        for &(r_orig, r_new) in char_gids {
            let total: i16 = subtables
                .iter()
                .filter_map(|st| st.glyphs_kerning(l_orig, r_orig))
                .sum();
            if total != 0 {
                kern_pairs.insert((l_new, r_new), to_1000(total as f32));
            }
        }
    }
}

/// Each (base, mark) pair of `chars` the font's GPOS mark-to-base lookups
/// attach: the mark's origin offset from the base's, per 1000 em (MV Boli's
/// Thaana vowels, which draw right of their origin and need the anchor to
/// land on their letter).
fn extract_mark_anchors(
    face: &Face,
    chars: impl Iterator<Item = char>,
    to_1000: &impl Fn(f32) -> f32,
) -> FastMap<(char, char), (f32, f32)> {
    let mut out = FastMap::default();
    let Some(gpos) = face.tables().gpos else {
        return out;
    };
    let glyphs: Vec<(char, ttf_parser::GlyphId)> = chars
        .filter_map(|c| Some((c, face.glyph_index(c)?)))
        .collect();
    let attach = |t: &MarkToBaseAdjustment, out: &mut FastMap<_, _>| {
        for &(mark, mg) in &glyphs {
            let Some((class, ma)) = t.mark_coverage.get(mg).and_then(|i| t.marks.get(i)) else {
                continue;
            };
            for &(base, bg) in &glyphs {
                let Some(ba) = t
                    .base_coverage
                    .get(bg)
                    .and_then(|i| t.anchors.get(i, class))
                else {
                    continue;
                };
                let offset = (
                    to_1000(f32::from(ba.x - ma.x)),
                    to_1000(f32::from(ba.y - ma.y)),
                );
                out.entry((base, mark)).or_insert(offset);
            }
        }
    };
    for lookup in gpos.lookups {
        for st in lookup.subtables.into_iter::<PositioningSubtable>() {
            if let PositioningSubtable::MarkToBase(t) = st {
                attach(&t, &mut out);
            }
        }
    }
    out
}

fn extract_gpos_pairs(
    face: &Face,
    char_gids: &[(ttf_parser::GlyphId, u16)],
    to_1000: &impl Fn(f32) -> f32,
    kern_pairs: &mut FastMap<(u16, u16), f32>,
) {
    let Some(gpos) = face.tables().gpos else {
        return;
    };
    for lookup_idx in 0..gpos.lookups.len() {
        let Some(lookup) = gpos.lookups.get(lookup_idx) else {
            continue;
        };
        for st_idx in 0..lookup.subtables.len() {
            let Some(PositioningSubtable::Pair(pair)) =
                lookup.subtables.get::<PositioningSubtable>(st_idx)
            else {
                continue;
            };
            match pair {
                PairAdjustment::Format1 { coverage, sets } => {
                    for &(l_orig, l_new) in char_gids {
                        let Some(cov_idx) = coverage.get(l_orig) else {
                            continue;
                        };
                        let Some(pair_set) = sets.get(cov_idx) else {
                            continue;
                        };
                        for &(r_orig, r_new) in char_gids {
                            if let Some((val1, _)) = pair_set.get(r_orig)
                                && val1.x_advance != 0
                            {
                                kern_pairs
                                    .entry((l_new, r_new))
                                    .or_insert(to_1000(val1.x_advance as f32));
                            }
                        }
                    }
                }
                PairAdjustment::Format2 {
                    coverage,
                    classes,
                    matrix,
                } => {
                    for &(l_orig, l_new) in char_gids {
                        if coverage.get(l_orig).is_none() {
                            continue;
                        }
                        let c1 = classes.0.get(l_orig);
                        for &(r_orig, r_new) in char_gids {
                            let c2 = classes.1.get(r_orig);
                            if let Some((val1, _)) = matrix.get((c1, c2))
                                && val1.x_advance != 0
                            {
                                kern_pairs
                                    .entry((l_new, r_new))
                                    .or_insert(to_1000(val1.x_advance as f32));
                            }
                        }
                    }
                }
            }
        }
    }
}

pub(super) struct LineMetrics {
    pub(super) line_h_ratio: f32,
    pub(super) ascender_ratio: f32,
    /// What Word counts docGrid cells with: sTypo metrics for Latin fonts (win +
    /// hhea lineGap would put Yu Mincho's 18pt-grid lines into two cells), the
    /// 1.3× line height for East Asian fonts.
    pub(super) grid_line_ratio: Option<f32>,
    /// The Latin-rule values, for whitespace-only runs and empty paragraph marks
    /// in an East Asian font (`pdf::layout::run_line_metrics`).
    pub(super) plain_line_h_ratio: f32,
    pub(super) plain_ascender_ratio: f32,
    pub(super) leading_ratio: f32,
    /// How far below a docGrid cell's centre Word puts the baseline, per em.
    pub(super) grid_baseline_shift: f32,
    /// Laid out by Word's East Asian rules (1.3× leading, see above).
    pub(super) east_asian: bool,
}

/// Has glyphs for CJK ideographs, Hangul or kana — what Word treats as an East Asian font.
fn is_east_asian_font(face: &Face) -> bool {
    ['一', '가', 'あ']
        .iter()
        .any(|&c| face.glyph_index(c).is_some())
}

/// Word lays out an East Asian font 1.3× taller than its glyph box, the hhea
/// ascent + descent (no lineGap), the extra leading split evenly above and
/// below the glyphs. Yu Gothic, whose hhea box is smaller than its win box,
/// steps 15.0/17.25 at 10.5/12pt in Word, not 17.6/20.1 (online export probe
/// 2026-10-05; Word's Yu Mincho and MS Mincho have hhea = win).
/// Whitespace-only runs keep the plain values. Measurements: roadmap, "CJK
/// Rendering Polish" item 3.
fn compute_line_metrics(face: &Face, units: f32, win_box: bool) -> LineMetrics {
    let (plain_line_h_ratio, plain_ascender_ratio) = plain_line_metrics(face, units, win_box);
    let hhea = face.tables().hhea;
    let east_asian = (face.tables().os2.is_some() && is_east_asian_font(face)).then(|| {
        let desc = -(hhea.descender as f32) / units;
        let box_units = i32::from(hhea.ascender) - i32::from(hhea.descender);
        let box_h = box_units as f32 / units;
        // Word adds the 0.3 box of leading as two halves in whole font units:
        // 256-unit MS Gothic, SimSun and MS Mincho step 332/256 em, not 1.3;
        // Yu Gothic and Malgun Gothic land within a hundredth of a point
        // (online probe eaprobe 2026-12-05: 30-line paragraphs at 10.5-12pt).
        let half_leading = (box_units as f32 * 0.15).round() as i32;
        let line_h = (box_units + 2 * half_leading) as f32 / units;
        // The extra leading is split evenly above and below the glyphs:
        // online exports put SimSun/YaHei baselines (10.5-36pt) 0.15/0.19
        // em above where all-leading-above would (local Mac Word's way).
        (line_h, line_h - desc - (line_h - box_h) / 2.0)
    });
    // Word centres a grid-snapped line's glyph box (ascent + descent) in its
    // cell. A Latin font keeps its line gap above the ascent, as in its normal
    // lines; an East Asian font has none (its 1.3× leading is dropped too).
    let grid_baseline_shift = match face.tables().os2 {
        Some(os2) => {
            let typo = os2.use_typographic_metrics() && east_asian.is_none();
            let (asc, desc, gap) = if typo {
                (os2.typographic_ascender(), os2.typographic_descender(), 0)
            } else if east_asian.is_some() {
                (hhea.ascender, hhea.descender, 0)
            } else {
                latin_box(face, os2, win_box)
            };
            ((asc + desc) as f32 / 2.0 + gap as f32) / units
        }
        None => (face.ascender() + face.descender()) as f32 / 2.0 / units,
    };
    // ponytail: East Asian faces report none; their 1.3× leading is split
    // around the glyphs, so probe them before top alignment relies on it.
    let leading_ratio = match face.tables().os2 {
        Some(os2) if !os2.use_typographic_metrics() && east_asian.is_none() => {
            latin_box(face, os2, win_box).2 as f32 / units
        }
        _ => 0.0,
    };
    LineMetrics {
        leading_ratio,
        line_h_ratio: east_asian.map_or(plain_line_h_ratio, |(h, _)| h),
        ascender_ratio: east_asian.map_or(plain_ascender_ratio, |(_, a)| a),
        // A Latin face fills its docGrid cells with its normal line (the hhea
        // box and gap), not its sTypo box: Times New Roman 14 under a 312-twip
        // grid takes two cells in Word (16.1pt > 15.6), where sTypo's 14.8
        // would be one; 12pt (13.8) is one (Word for Mac probe hint_grid).
        grid_line_ratio: east_asian.map(|(h, _)| h).or(Some(plain_line_h_ratio)),
        plain_line_h_ratio,
        plain_ascender_ratio,
        grid_baseline_shift,
        east_asian: east_asian.is_some(),
    }
}

/// The leading Word adds above the win box: what the hhea box plus lineGap
/// reaches past the win box, never negative (the OpenType OS/2 definition of
/// GDI's tmExternalLeading). Arial and Times New Roman get their whole lineGap
/// (67, 87); Calibri, Constantia, Candara and Palatino Linotype, whose hhea is
/// the typo box plus a gap that exactly fills the win box, get none. Measured
/// 2026-10-21 on 13 faces exported through Word's online service, with the
/// builds it embeds. An earlier form ignored the descents to fit a local Book
/// Antiqua Bold whose hhea descent exceeds its win descent; the build Word uses
/// has no such excess, and that form was wrong for Constantia.
fn external_leading(face: &Face, os2: ttf_parser::os2::Table) -> i16 {
    let hhea_box = face.ascender() as i32 - face.descender() as i32 + face.line_gap() as i32;
    // ttf-parser hands back usWinDescent negated, like hhea's descender.
    let win_box = os2.windows_ascender() as i32 - os2.windows_descender() as i32;
    (hhea_box - win_box).max(0) as i16
}

/// The ascent, descent (negative) and leading above it of a Latin face that
/// does not ask for its sTypo metrics, in font units. Word lays lines out by
/// the hhea ascender, descender and line gap: of 28 faces whose hhea and win
/// boxes differ, 25 put their first baseline and their pitch by hhea
/// (Constantia, Sylfaen, Stencil, Old English Text MT, Elephant, Roboto, and
/// Calibri where it stands in for a missing Carlito). `win_box` is for the
/// names that keep usWinAscent and usWinDescent (`resolve::keeps_win_box`).
/// Most faces have one box under both names (probe first_baseline3: 265
/// font names, 36pt at a page top).
///
/// A build made for another platform has its hhea box rewritten and its win
/// box left alone: 30 of the 129 files here differ from the ones Word embeds,
/// all in hhea only, and 27 of Word's have hhea equal to win there (Lucida
/// Sans 1980/432 here, 1900/432 in both boxes of Word's). So an hhea box that
/// is neither the win box nor the sTypo box (as Calibri's and Constantia's
/// are) is taken for rewritten, and the win box stands in with no leading.
fn latin_box(face: &Face, os2: ttf_parser::os2::Table, win_box: bool) -> (i16, i16, i16) {
    let hhea = face.tables().hhea;
    // A math face's win box is sized for its tallest operators and is never a
    // line: Cambria Math (hhea 1946/-455, win 6383/-5045) typed as a run's
    // font keeps an Arial line's pitch in Word, where the win box made each
    // such line 67pt at 12pt (chest_pain_perception_questionnaire: 20 pages
    // for Word's 6).
    if face.tables().math.is_some() {
        return (hhea.ascender, hhea.descender, hhea.line_gap.max(0));
    }
    let win = (os2.windows_ascender(), os2.windows_descender());
    if win_box {
        return (win.0, win.1, external_leading(face, os2));
    }
    let typo = (
        os2.typographic_ascender(),
        os2.typographic_descender(),
        os2.typographic_line_gap(),
    );
    hhea_or_win_box((hhea.ascender, hhea.descender, hhea.line_gap), win, typo)
}

/// `latin_box` for a face laid out by its hhea box: that box, or the win box
/// without leading where the hhea one is neither the win nor the sTypo box.
fn hhea_or_win_box(
    hhea: (i16, i16, i16),
    win: (i16, i16),
    typo: (i16, i16, i16),
) -> (i16, i16, i16) {
    if (hhea.0, hhea.1) == win || hhea == typo {
        (hhea.0, hhea.1, hhea.2.max(0))
    } else {
        (win.0, win.1, 0)
    }
}

/// A line's height and its baseline's depth under the line top, per em, of a
/// box of ascent, descent (negative) and leading. Word counts the leading in
/// both, above the ascent, also for a face that asks for its sTypo metrics:
/// Gabriola 36pt (2800/-1296/2867 of 4096) has its first baseline 49.75pt
/// under the top, Grandview (1626/-422/410 of 2048) 35.75pt.
fn line_ratios((asc, desc, gap): (i16, i16, i16), units: f32) -> (f32, f32) {
    let (asc, desc, gap) = (asc as f32, desc as f32, gap as f32);
    ((asc - desc + gap) / units, (asc + gap) / units)
}

/// Returns (line_h_ratio, ascender_ratio) by the Latin rules.
fn plain_line_metrics(face: &Face, units: f32, win_box: bool) -> (f32, f32) {
    if let Some(os2) = face.tables().os2 {
        let line_box = if os2.use_typographic_metrics() {
            (
                os2.typographic_ascender(),
                os2.typographic_descender(),
                os2.typographic_line_gap(),
            )
        } else {
            latin_box(face, os2, win_box)
        };
        return line_ratios(line_box, units);
    }

    let line_gap = face.line_gap() as f32;
    (
        (face.ascender() as f32 - face.descender() as f32 + line_gap) / units,
        face.ascender() as f32 / units,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    const HYPHEN_ASCII: &[u8] = include_bytes!("testdata/nb-hyphen-ascii.ttf");
    const HYPHEN_UNICODE: &[u8] = include_bytes!("testdata/nb-hyphen-unicode.ttf");
    const HYPHEN_NATIVE: &[u8] = include_bytes!("testdata/nb-hyphen-native.ttf");
    const HYPHEN_NONE: &[u8] = include_bytes!("testdata/nb-hyphen-none.ttf");

    #[test]
    fn a_line_has_the_hhea_box_unless_the_build_rewrote_it() {
        // Constantia: hhea and sTypo 1538/-510/452, win 1950/-550. Word puts
        // the baseline 0.972 em under the line top, hhea ascender and gap.
        let constantia = hhea_or_win_box((1538, -510, 452), (1950, -550), (1538, -510, 452));
        assert_eq!(constantia, (1538, -510, 452));
        // Times New Roman: one box under both names, with hhea's gap.
        let times = hhea_or_win_box((1825, -443, 87), (1825, -443), (1420, -442, 307));
        assert_eq!(times, (1825, -443, 87));
        // Lucida Sans as Office for Mac ships it: hhea 1980/-432 where Word's
        // build has 1900/-432 in both boxes and no gap.
        let lucida = hhea_or_win_box((1980, -432, 0), (1900, -432), (1549, -420, 137));
        assert_eq!(lucida, (1900, -432, 0));
    }

    #[test]
    fn a_math_face_lines_up_by_its_hhea_box() {
        let data =
            std::fs::read(concat!(env!("CARGO_MANIFEST_DIR"), "/fonts/Cambria.ttc")).unwrap();
        let face = Face::parse(&data, 1).unwrap();
        let (line, baseline) = plain_line_metrics(&face, face.units_per_em() as f32, false);
        assert!((line - 2401.0 / 2048.0).abs() < 1e-4, "{line}");
        assert!((baseline - 1946.0 / 2048.0).abs() < 1e-4, "{baseline}");
    }

    #[test]
    fn the_leading_of_a_typo_face_is_above_its_ascent() {
        let (line, baseline) = line_ratios((2800, -1296, 2867), 4096.0);
        assert!((baseline * 36.0 - 49.8).abs() < 0.05, "{baseline}");
        assert!((line * 36.0 - 61.2).abs() < 0.05, "{line}");
    }

    fn embed_hyphens(data: &[u8], chars: &str) -> (FontMetrics, String) {
        embed(data, chars, "")
    }

    fn embed(data: &[u8], chars: &str, ligature_text: &str) -> (FontMetrics, String) {
        embed_texts(data, chars, ligature_text, "")
    }

    fn embed_texts(
        data: &[u8],
        chars: &str,
        ligature_text: &str,
        composition_text: &str,
    ) -> (FontMetrics, String) {
        embed_with_figures(data, chars, ligature_text, composition_text, &[])
    }

    fn embed_with_figures(
        data: &[u8],
        chars: &str,
        ligature_text: &str,
        composition_text: &str,
        figure_text: &[(crate::model::NumberForms, String)],
    ) -> (FontMetrics, String) {
        let mut pdf = Pdf::new();
        let refs = FontRefs {
            font: Ref::new(1),
            descriptor: Ref::new(2),
        };
        let mut next = 3;
        let metrics = embed_truetype(
            &mut pdf,
            refs,
            "Synthetic hyphen",
            data,
            0,
            false,
            &FontContext {
                embedded_fonts: &Default::default(),
                font_table: &Default::default(),
                used_chars: &chars.chars().collect(),
                word_text: true,
                shaped: true,
                extra_glyphs: None,
                ligature_text,
                figure_text,
                composition_text,
                font_index: crate::fonts::discovery::test_index(),
                font_files: &Default::default(),
            },
            &mut || {
                let r = Ref::new(next);
                next += 1;
                r
            },
        )
        .unwrap();
        (metrics, String::from_utf8_lossy(&pdf.finish()).into_owned())
    }

    #[test]
    fn missing_nb_hyphen_prefers_unicode_hyphen_then_ascii() {
        for (data, expected) in [
            (HYPHEN_ASCII, '-'),
            (HYPHEN_UNICODE, '\u{2010}'),
            (HYPHEN_NATIVE, '\u{2011}'),
        ] {
            let face = Face::parse(data, 0).unwrap();
            assert_eq!(resolve_glyph(&face, '\u{2011}'), face.glyph_index(expected));
        }
        let face = Face::parse(HYPHEN_NONE, 0).unwrap();
        assert!(resolve_glyph(&face, '\u{2011}').is_none());
    }

    #[test]
    fn fallback_nb_hyphen_has_own_cid_and_advance() {
        for (data, chars, other, width, kern) in [
            (HYPHEN_ASCII, "1-2\u{2011}1", '-', 400.0, -50.0),
            (
                HYPHEN_UNICODE,
                "1-2\u{2010}1\u{2011}2",
                '\u{2010}',
                500.0,
                -75.0,
            ),
        ] {
            let (metrics, pdf) = embed_hyphens(data, chars);
            assert_ne!(
                metrics.char_to_gid[&'\u{2011}'],
                metrics.char_to_gid[&other]
            );
            assert_eq!(metrics.char_widths_1000[&'\u{2011}'], width);
            assert_eq!(
                metrics.kern_pairs[&(metrics.char_to_gid[&'\u{2011}'], metrics.char_to_gid[&'1'])],
                kern
            );
            assert!(pdf.contains("2011"));
            assert!(!pdf.contains("/CIDToGIDMap /Identity"));
        }
    }

    #[test]
    fn native_hyphen_keeps_its_glyph_and_advance() {
        let (native, _) = embed_hyphens(HYPHEN_NATIVE, "1-2\u{2010}1\u{2011}2");
        assert_eq!(native.char_widths_1000[&'\u{2011}'], 700.0);
        let codes: std::collections::HashSet<u16> = native.char_to_gid.values().copied().collect();
        assert_eq!(codes.len(), native.char_to_gid.len());
    }

    #[test]
    fn printable_codes_are_distinct_and_need_no_escape() {
        let codes: std::collections::HashSet<u16> =
            (0..PRINTABLE_CODES as u16).map(printable_code).collect();
        assert_eq!(codes.len(), PRINTABLE_CODES);
        assert_eq!(printable_code(0), 0);
        assert_eq!(printable_code(1), 0x2121);
        for code in (1..PRINTABLE_CODES as u16).map(printable_code) {
            for byte in code.to_be_bytes() {
                assert!(byte.is_ascii_graphic() && !b"()\\".contains(&byte));
            }
        }
    }

    #[test]
    fn wingdings_bullets_extract_as_unicode() {
        assert_eq!(wingdings_unicode(0xF0A7), Some('▪'));
        assert_eq!(wingdings_unicode(0xF0FC), Some('✔'));
        assert_eq!(wingdings_unicode(symbol_code('§')), Some('▪'));
        assert_eq!(wingdings_unicode(symbol_code(' ')), None);
        assert_eq!(wingdings_unicode(0xF0FA), None);
    }

    #[test]
    fn wingdings3_triangles_extract_as_unicode() {
        assert_eq!(wingdings3_unicode(0xF084), Some('►'));
        assert_eq!(wingdings3_unicode(0xF0FA), None);
    }

    #[test]
    fn symbol_low_bytes_extract_as_unicode() {
        assert_eq!(symbol_font_unicode(0xF0B7), Some('•'));
        assert_eq!(symbol_font_unicode(symbol_code('·')), Some('•'));
        assert_eq!(symbol_font_unicode(symbol_code('a')), None);
    }

    const LIGA: &[u8] = include_bytes!("testdata/liga.ttf");

    /// The stand-in, code and advance of the ligature joining `letters`.
    fn ligature(m: &FontMetrics, letters: &str) -> (char, u16, f32) {
        let first = letters.chars().next().unwrap();
        let &(_, stand_in) = m.ligatures[&first]
            .iter()
            .find(|(l, _)| &**l == letters)
            .unwrap();
        (
            stand_in,
            m.char_to_gid[&stand_in],
            m.char_widths_1000[&stand_in],
        )
    }

    #[test]
    fn ligatures_of_the_ligated_text_get_codes_of_their_own() {
        let (m, pdf) = embed(LIGA, "fiktv", "kti office\n");
        let (stand_in, code, width) = ligature(&m, "ti");
        assert!(crate::fonts::is_ligature_stand_in(stand_in));
        assert_eq!(width, 580.0);
        // One code that reads as both letters, as in Word's PDFs.
        assert_eq!(m.code_glyphs[&code].text, "ti");
        assert!(pdf.contains("<00740069>"));
        // The ligature kerns as its own glyph.
        assert_eq!(m.kern_pairs[&(m.char_to_gid[&'k'], code)], -20.0);
        // "ffi" wins over "ff" and "fi"; those never occur, so stay out.
        assert_eq!(ligature(&m, "ffi").2, 780.0);
        assert_eq!(m.ligatures[&'f'].len(), 1);
    }

    #[test]
    fn unshaped_text_kerns_by_the_kern_table_alone() {
        let pairs = |data: &[u8], shaped| {
            let face = Face::parse(data, 0).unwrap();
            let gids: Vec<_> = "fikt"
                .chars()
                .map(|c| (face.glyph_index(c).unwrap(), c as u16))
                .collect();
            let mut found: Vec<_> = kern_pairs(&face, &gids, &|v| v, shaped)
                .into_iter()
                .map(|((l, r), k)| (l as u8 as char, r as u8 as char, k))
                .collect();
            found.sort_by_key(|&(l, r, _)| (l, r));
            found
        };
        // f + i in the kern table, k + t in GPOS.
        let both = include_bytes!("testdata/kern-and-gpos.ttf");
        assert_eq!(pairs(both, false), [('f', 'i', -30.0)]);
        assert_eq!(pairs(both, true), [('f', 'i', -30.0), ('k', 't', -20.0)]);
        assert_eq!(pairs(LIGA, false), [('k', 't', -20.0)]);
    }

    #[test]
    fn no_ligated_text_embeds_no_ligatures() {
        let (m, _) = embed(LIGA, "fiktv", "");
        assert!(m.ligatures.is_empty());
        assert!(
            m.char_to_gid
                .keys()
                .all(|&c| !crate::fonts::is_ligature_stand_in(c))
        );
    }

    const FIGURES: &[u8] = include_bytes!("testdata/figures.ttf");

    #[test]
    fn number_features_draw_the_figures_they_substitute() {
        use crate::model::NumberForms;
        let pnum = NumberForms {
            spacing: Some(*b"pnum"),
            form: None,
        };
        let onum = NumberForms {
            spacing: None,
            form: Some(*b"onum"),
        };
        let (m, pdf) = embed_with_figures(
            FIGURES,
            "2010",
            "",
            "",
            &[(pnum, "2010".into()), (onum, "1".into())],
        );
        let figure = |forms: NumberForms, ch: char| {
            let (_, table) = m.figures.iter().find(|(f, _)| *f == forms)?;
            table.get(&ch).map(|entries| entries[0].1)
        };
        let one = figure(pnum, '1').unwrap();
        assert!(crate::fonts::is_ligature_stand_in(one));
        assert_eq!(m.char_widths_1000[&one], 300.0);
        assert_eq!(m.char_widths_1000[&figure(pnum, '0').unwrap()], 550.0);
        assert_eq!(m.char_widths_1000[&figure(onum, '1').unwrap()], 400.0);
        // A figure the feature has no substitute for stays the character.
        assert_eq!(figure(pnum, '2'), None);
        assert_eq!(m.char_widths_1000[&'1'], 500.0);
        // The figure's code reads as its digit.
        assert_eq!(m.code_glyphs[&m.char_to_gid[&one]].text, "1");
        assert!(pdf.contains("<0031>"));
    }

    const COMPOSE: &[u8] = include_bytes!("testdata/compose.ttf");

    #[test]
    fn a_letter_and_its_mark_draw_as_the_precomposed_glyph() {
        let text = "co\u{301}c\u{317}\n";
        let (m, pdf) = embed_texts(COMPOSE, text, "", text);
        let &(_, stand_in) = m.compositions[&'o']
            .iter()
            .find(|(l, _)| &**l == "o\u{301}")
            .unwrap();
        let code = m.char_to_gid[&stand_in];
        assert_eq!(m.char_widths_1000[&stand_in], 500.0);
        // oacute's glyph, read as the letter and the mark, as in Word's PDFs.
        let face = Face::parse(COMPOSE, 0).unwrap();
        assert_eq!(m.code_glyphs[&code].gid, face.glyph_index('ó').unwrap().0);
        assert_eq!(m.code_glyphs[&code].text, "o\u{301}");
        assert!(pdf.contains("<006F0301>"));
        // No precomposed c with an acute below: the mark keeps its own glyph.
        assert_eq!(m.compositions.len(), 1);
    }

    #[test]
    fn a_composition_beside_its_precomposed_character_gets_a_code_of_its_own() {
        let (m, _) = embed_texts(COMPOSE, "o\u{301}ó", "", "o\u{301}\n");
        let &(_, stand_in) = &m.compositions[&'o'][0];
        let (code, precomposed) = (m.char_to_gid[&stand_in], m.char_to_gid[&'ó']);
        assert_ne!(code, precomposed);
        assert_eq!(m.code_glyphs[&code].gid, m.code_glyphs[&precomposed].gid);
        assert_eq!(m.code_glyphs[&code].text, "o\u{301}");
        assert_eq!(m.code_glyphs[&precomposed].text, "ó");
    }
}
