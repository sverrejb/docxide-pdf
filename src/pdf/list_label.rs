use std::borrow::Cow;
use std::collections::HashMap;

use super::canvas::Content;
use pdf_writer::{Name, Str};

use crate::fonts::{FontEntry, font_key, font_key_for};
use crate::model::{Alignment, LabelSuffix, Paragraph, Run};

use super::color::fill_rgb;
use super::line_render::quarter_pt;
use super::line_sizing::{drawn_text_x, rtl_device_x, writer_text_x};

pub(super) fn label_font_key(para: &Paragraph) -> Option<String> {
    // Parsed labels carry the paragraph mark's font; paragraphs built by hand
    // without one take the first run's.
    Some(match &para.list_label_font {
        Some(f) => font_key_for(f, para.list_label_bold, para.list_label_italic),
        None => {
            let run = para.runs.first()?;
            font_key_for(&run.font_name, para.list_label_bold || run.bold, run.italic)
        }
    })
}

/// The label split by font: East Asian characters go in the paragraph mark's
/// East Asian font, like run text (Word draws "第 1 章" in SimSun around a
/// Times New Roman "1"). Spaces stay with the text before them.
pub(super) fn label_pieces(para: &Paragraph) -> Vec<(Option<String>, &str)> {
    let key = label_font_key(para);
    let label = para.list_label.as_str();
    let Some(ea) = para.list_label_east_asia_font.as_deref() else {
        return vec![(key, label)];
    };
    let ea_key = Some(font_key_for(
        ea,
        para.list_label_bold,
        para.list_label_italic,
    ));
    if ea_key == key {
        return vec![(key, label)];
    }
    let piece_key = |is_ea: bool| if is_ea { ea_key.clone() } else { key.clone() };
    let mut pieces = Vec::new();
    let (mut start, mut in_ea) = (0, false);
    // A label's space beside an East Asian character on either side takes
    // that font: Word sets both spaces of "第 %1 章" 6pt wide in 12pt text
    // (styleref-number-only), where the same text in a body run gets 3pt ones.
    let next_is_ea = |i: usize| {
        label[i..]
            .chars()
            .find(|c| !c.is_whitespace())
            .is_some_and(crate::docx::is_east_asian_char)
    };
    for (i, c) in label.char_indices() {
        let is_ea = if c.is_whitespace() {
            in_ea || next_is_ea(i)
        } else {
            crate::docx::is_east_asian_char(c)
        };
        if i > 0 && is_ea != in_ea {
            pieces.push((piece_key(in_ea), &label[start..i]));
            start = i;
        }
        in_ea = is_ea;
    }
    pieces.push((piece_key(in_ea), &label[start..]));
    pieces
}

/// Shows a label of several fonts in an open text object, ending with a
/// space like `encode_label`.
pub(super) fn show_label_pieces<S: AsRef<str>>(
    content: &mut Content,
    pieces: &[(Option<String>, S)],
    body_key: Option<&str>,
    fonts: &HashMap<String, FontEntry>,
    size: f32,
) {
    for (i, (key, text)) in pieces.iter().enumerate() {
        let Some((entry, text)) = label_face(text.as_ref(), key.as_deref(), body_key, fonts) else {
            continue;
        };
        let mut bytes = entry.encode(&text);
        if i + 1 == pieces.len() && entry.has_char(' ') {
            bytes.extend(entry.encode(" "));
        }
        content
            .set_font(Name(entry.pdf_name.as_bytes()), size)
            .show(Str(&bytes));
    }
}

/// The page-resource name of `Document::picture_bullets[index]`: derived
/// from the index so no name map has to reach every label site.
pub(super) fn picture_bullet_name(index: usize) -> String {
    format!("Pb{index}")
}

/// The paragraph's picture bullet as (index, drawn width, drawn height).
/// Word scales the picture's natural height to the label's size less 2pt
/// (the level's `w:sz`, else the paragraph mark's; the fonts and the runs'
/// sizes change nothing) and its shape's own scale with it. Word online probe
/// 2026-12-27: a 150 px square is 9, 10 and 18pt beside 11, 12 and 20pt
/// labels, a 15×30 px picture 5×10pt at 12pt, a 15 px square 8 and 9pt at 10
/// and 11pt; pupil_digital_leader_role_poster's 15 px GIF is 18pt beside a
/// 20pt mark.
// ponytail: the probe's opaque 15 px pictures are a grid step or two off from
// 12pt up (9.75, 17.75 and 33.5pt at 12, 20 and 36pt; 20.25 and 36.25pt in a
// shape of twice their size, where this gives 20 and 36); cause not found.
pub(super) fn label_picture(para: &Paragraph) -> Option<(usize, f32, f32)> {
    let pic = para.list_label_picture?;
    let size = (label_font_size(para) - 2.0).max(0.0);
    let on_grid = |ratio: f32| super::line_render::quarter_pt(size * ratio);
    Some((pic.bullet, on_grid(pic.width), on_grid(pic.height)))
}

/// Draws a picture bullet with its bottom on the baseline. Word leaves a
/// picture where the layout put it, on the device grid, unlike the text
/// beside it (`drawn_text_x`): pupil_digital_leader_role_poster's bullets
/// start at 93.0, their items' text boxes at 93.05.
pub(super) fn draw_label_picture(
    content: &mut Content,
    (bullet, width, height): (usize, f32, f32),
    x: f32,
    baseline_y: f32,
) {
    let x = super::line_render::quarter_pt(x);
    let name = picture_bullet_name(bullet);
    super::color::draw_xobject(content, &name, [width, 0.0, 0.0, height, x, baseline_y]);
}

/// Symbol-font PUA bullet codepoints map to Unicode equivalents that any
/// general-purpose font can render. When the labeled font is missing or
/// can't encode the PUA char, fall back to these.
pub(super) fn symbol_pua_to_unicode(c: char) -> Option<char> {
    match c {
        '\u{F0B7}' => Some('\u{2022}'), // •  Symbol bullet
        '\u{F0A7}' => Some('\u{25AA}'), // ▪  Symbol filled square
        '\u{F0D8}' => Some('\u{2192}'), // →  Symbol right arrow
        '\u{F0FC}' => Some('\u{2713}'), // ✓  Symbol checkmark
        _ => None,
    }
}

fn map_symbol_pua(text: &str) -> Option<String> {
    if !text.chars().any(|c| symbol_pua_to_unicode(c).is_some()) {
        return None;
    }
    Some(
        text.chars()
            .map(|c| symbol_pua_to_unicode(c).unwrap_or(c))
            .collect(),
    )
}

/// The label's glyphs and a space, so text extraction and screen readers
/// don't run the label into the paragraph text ("1.01SECTION"); invisible,
/// as nothing follows it in its text object. Fonts without a space get none.
/// None when the font draws none of the label (all `.notdef`).
pub(super) fn encode_label(entry: &FontEntry, label: &str) -> Option<Vec<u8>> {
    let mut bytes = entry.encode(label);
    if is_all_notdef(&bytes) {
        return None;
    }
    if entry.has_char(' ') {
        bytes.extend(entry.encode(" "));
    }
    Some(bytes)
}

/// The first run's font key: the text font a Symbol bullet falls back to.
pub(super) fn body_font_key(para: &Paragraph) -> Option<String> {
    para.runs.first().map(font_key)
}

/// The face that draws a label, or one piece of it, and the text shown in it.
/// None when no font draws it.
pub(super) fn label_face<'a, 't>(
    label: &'t str,
    key: Option<&str>,
    body_key: Option<&str>,
    fonts: &'a HashMap<String, FontEntry>,
) -> Option<(&'a FontEntry, Cow<'t, str>)> {
    // A piece of spaces draws nothing in any font but still has to advance.
    let draws =
        |e: &FontEntry, text: &str| text.trim().is_empty() || !is_all_notdef(&e.encode(text));
    if let Some(entry) = key.and_then(|k| fonts.get(k))
        && draws(entry, label)
    {
        return Some((entry, Cow::Borrowed(label)));
    }

    // Either the labeled font is missing, or it produced only .notdef
    // glyphs (typical for Symbol-PUA chars when the font's cmap can't
    // round-trip them). Fall back to the surrounding body-run font with
    // Symbol-PUA chars mapped to their Unicode equivalents.
    let mapped = map_symbol_pua(label);
    if let Some(mapped) = &mapped
        && let Some(body_entry) = body_key.and_then(|k| fonts.get(k))
        && draws(body_entry, mapped)
    {
        return Some((body_entry, Cow::Owned(mapped.clone())));
    }

    // Like run text: the face registered for the glyphs the document's own
    // fonts lack (a "●" bullet whose font and substitute both miss it, or a
    // Symbol check mark whose "✓" the text font lacks).
    let fallbacks = super::line_sizing::glyph_fallbacks(fonts);
    mapped
        .map(Cow::Owned)
        .into_iter()
        .chain([Cow::Borrowed(label)])
        .find_map(|text| {
            let has = |e: &FontEntry, c| e.char_to_gid.as_ref().is_some_and(|m| m.contains_key(&c));
            let face = fallbacks.iter().find(|e| {
                text.chars()
                    .all(|c| crate::fonts::is_non_drawing_format_char(c) || has(e, c))
            })?;
            Some((*face, text))
        })
}

/// `encode_as_gids` writes the .notdef glyph (gid 0) for any char missing
/// from the map. A run of pure-zero output means the font couldn't render
/// anything — treat that as a miss and fall through to substitution.
fn is_all_notdef(bytes: &[u8]) -> bool {
    !bytes.is_empty() && bytes.chunks_exact(2).all(|c| c == [0, 0])
}

/// Under `textAlignment="center"` Word centres the marker on the first
/// run's box: a 14pt Symbol bullet beside Times New Roman sits 0.75pt below
/// the text's baseline (center-body-list-height-center-*).
fn centred_label_drop(para: &Paragraph, fonts: &HashMap<String, FontEntry>, text_fs: f32) -> f32 {
    if para.text_alignment != crate::model::TextAlignment::Center {
        return 0.0;
    }
    // The glyph box, without the line gap our ascent carries.
    let centre = |e: &FontEntry, fs: f32| {
        let ar = e.ascender_ratio.unwrap_or(0.75);
        let descent = super::layout::descender_ratio(e.line_h_ratio, Some(ar));
        fs * (ar - e.leading_ratio.unwrap_or(0.0) - descent) / 2.0
    };
    let label = label_font_key(para).and_then(|k| fonts.get(&k));
    match (label, text_face(para, fonts)) {
        (Some(l), Some((t, run))) => {
            centre(l, drawn_label_size(para).unwrap_or(text_fs)) - centre(t, run.font_size)
        }
        _ => 0.0,
    }
}

/// The item's text as its first run with visible text, and that run's face.
fn text_face<'f, 'p>(
    para: &'p Paragraph,
    fonts: &'f HashMap<String, FontEntry>,
) -> Option<(&'f FontEntry, &'p Run)> {
    let run = para.runs.iter().find(|r| !r.text.trim().is_empty())?;
    Some((fonts.get(&font_key(run))?, run))
}

/// A highlighted paragraph mark highlights its label: Word fills from the
/// label through its tab to the text (welsh_palliative_care_abstract_form's
/// cyan bullets) over the single-spaced box the text's highlight fills
/// (`line_text_box`), whose top the label's ascent can raise. Drawn here, under
/// the label, because the line's own highlights come after it.
fn fill_label_highlight(
    content: &mut Content,
    para: &Paragraph,
    fonts: &HashMap<String, FontEntry>,
    color: [u8; 3],
    label_x: f32,
    baseline_y: f32,
    fallback_font_size: f32,
) {
    let label_fs = drawn_label_size(para).unwrap_or(fallback_font_size);
    let key = label_font_key(para);
    let body_key = body_font_key(para);
    let fallbacks = super::line_sizing::glyph_fallbacks(fonts);
    let text_box =
        |e: &FontEntry, text: &str, fs: f32| super::line_sizing::text_box(e, text, fs, &fallbacks);
    let label = label_face(&para.list_label, key.as_deref(), body_key.as_deref(), fonts)
        .map(|(e, t)| text_box(e, &t, label_fs));
    let text = text_face(para, fonts).map(|(e, run)| text_box(e, &run.text, run.font_size));
    // The label raises the line box's top only; its descent is the text's.
    let (above, below) = match (label, text) {
        (Some((la, _)), Some((ta, td))) => (la.max(ta), td),
        (Some(m), None) | (None, Some(m)) => m,
        (None, None) => return,
    };
    // The text starts a hanging indent after the label, or at the next tab
    // when the label is wider.
    let end = (label_x + para.indent_hanging).max(label_x + label_width(para, fonts));
    content.save_state();
    fill_rgb(content, color);
    content.rect(label_x, baseline_y - below, end - label_x, above + below);
    content.fill_nonzero();
    content.restore_state();
}

pub(super) fn render_list_label(
    content: &mut Content,
    para: &Paragraph,
    fonts: &HashMap<String, FontEntry>,
    label_x: f32,
    baseline_y: f32,
    fallback_font_size: f32,
    // The width as `RenderOpts::page_width`, and the height.
    (page_width, page_height): (f32, f32),
) {
    if para.list_label.is_empty() {
        return;
    }
    let baseline_y =
        baseline_y + para.list_label_rise - centred_label_drop(para, fonts, fallback_font_size);
    let shift = label_shift(para, fonts);
    let x = drawn_text_x(label_x + shift, page_width);
    if let Some(color) = para.list_label_highlight
        && !para.bidi
    {
        fill_label_highlight(
            content,
            para,
            fonts,
            color,
            x - shift,
            baseline_y,
            fallback_font_size,
        );
    }
    if let Some(picture) = label_picture(para) {
        let left = if para.bidi { label_x } else { label_x + shift };
        // Its bottom is the baseline before the writer's stretch (probe: 92.0
        // under text at 91.775, 710.5 under 710.47).
        let bottom = super::line_sizing::unstretched_y(baseline_y, page_height);
        draw_label_picture(content, picture, left, bottom);
        return;
    }
    let pieces = label_pieces(para);
    let body_key = body_font_key(para);
    if pieces.len() > 1 && !para.bidi {
        let label_fs = drawn_label_size(para).unwrap_or(fallback_font_size);
        if let Some(c) = para.list_label_color {
            fill_rgb(content, c);
        }
        content.begin_text().next_line(x, baseline_y);
        show_label_pieces(content, &pieces, body_key.as_deref(), fonts, label_fs);
        content.end_text();
        if para.list_label_color.is_some() {
            content.set_fill_gray(0.0);
        }
        return;
    }
    // No font draws the label (its font is missing and nothing substitutes):
    // a text object naming no font is invalid PDF, so nothing is written.
    let key = label_font_key(para);
    let Some((entry, label)) =
        label_face(&para.list_label, key.as_deref(), body_key.as_deref(), fonts)
    else {
        return;
    };
    let label_color = para.list_label_color;
    if let Some(c) = label_color {
        fill_rgb(content, c);
    }
    let label_fs = drawn_label_size(para).unwrap_or(fallback_font_size);
    // A bold label in a face without a bold style is stroked like run text
    // (tokyo_startup's "1." headings: YuMincho-Regular, bold from the
    // paragraph mark, stroked in Word's PDF as its "目的" is).
    // Bullets stay unstroked: Word's dreher_student_achievement_awards and
    // student_seizure_information_sheet draw their bold-marked bullets plain.
    let synthetic_bold =
        para.list_label_bold && entry.synthetic_bold && label.chars().any(char::is_alphanumeric);
    if synthetic_bold {
        content.set_line_width(label_fs * 0.02);
        super::color::stroke_color_or_black(content, label_color);
    }
    content
        .begin_text()
        .set_font(Name(entry.pdf_name.as_bytes()), label_fs);
    if synthetic_bold {
        content.set_text_rendering_mode(pdf_writer::types::TextRenderingMode::FillStroke);
    }
    if para.bidi {
        // Laid out right to left ("3." draws ".3"), read in logical order,
        // and drawn as the line's text is (case220: the "1" of "1." at the
        // right margin ends on pixel 2161).
        let end = label_x + label_width(para, fonts);
        let x = rtl_device_x(label_x, (end, quarter_pt(end)));
        content.next_line(writer_text_x(x, page_width), baseline_y);
        super::layout::show_visual(content, entry, &label);
    } else {
        let label_bytes = encode_label(entry, &label).unwrap_or_default();
        content.next_line(x, baseline_y).show(Str(&label_bytes));
    }
    if synthetic_bold {
        content.set_text_rendering_mode(pdf_writer::types::TextRenderingMode::Fill);
    }
    content.end_text();
    let strike = |entry: &FontEntry| super::layout::strike_line(entry, label_fs, baseline_y);
    // Underlines follow the item's text font, strikes the label's own (Word
    // for Mac probe: a Symbol bullet before Calibri 12 text is underlined
    // 0.72pt like Calibri but struck 0.48pt like Symbol).
    let text_font = text_face(para, fonts).map(|(e, run)| (e, run.font_size));
    let underline_font = text_font.unwrap_or((entry, label_fs));
    let underline = |_: &FontEntry| {
        let (entry, size) = underline_font;
        super::layout::post_underline(entry, size)
            .map(|(offset, th)| (baseline_y - offset - th, th))
    };
    if let Some(rev) = para.list_label_revision {
        // Struck or underlined as a run of the same font would be (Word for
        // Mac probe p11b: 0.72pt lines, 2.16 above / 1.92 below the baseline
        // at Calibri 11), over the label's width; the tab gap to the text
        // carries a 0.48pt strike after a deleted label and the full
        // underline after an inserted one.
        let w = label_width(para, fonts);
        let line = if rev.deleted {
            strike(entry)
        } else {
            underline(entry)
        };
        if rev.moved {
            // Doubled like the moved text, one rule over label and tab gap
            // (Word for Mac probe, Arial 11 / Calibri 12 / TNR 16: the label
            // font's strike pair, the text's double underline).
            let lines = match (rev.deleted, line) {
                (true, Some((bottom, th))) => vec![(bottom - th, th), (bottom + th, th)],
                (true, None) => vec![],
                (false, _) => super::layout::underline_lines(
                    Some(underline_font.0),
                    underline_font.1,
                    crate::model::UnderlineStyle::Double,
                    false,
                    baseline_y,
                ),
            };
            for (bottom, th) in lines {
                let w_all = w.max(para.indent_hanging);
                content.rect(x, bottom, w_all, th).fill_nonzero();
            }
        } else if let Some((bottom, th)) = line {
            content.rect(x, bottom, w, th).fill_nonzero();
            let gap = para.indent_hanging - w;
            if gap > 0.5 {
                let gap_th = if rev.deleted { 0.48 } else { th };
                content.rect(x + w, bottom, gap, gap_th).fill_nonzero();
            }
        }
    }
    if let Some(split) = para.list_label_renumbered {
        // "4.2.": the original number struck, the final one underlined.
        let orig: String = para.list_label.chars().take(split).collect();
        let w_orig = label_text_width(para, fonts, label_font_key(para), &orig);
        let w_all = label_width(para, fonts);
        if para.list_label_revision.is_some() {
            // A moved-away "2.1." is already struck whole in the move colour;
            // only its final number is underlined, in the numbering-change
            // colour (Word for Mac probe 2026-11-09).
            fill_rgb(content, [0x00, 0x78, 0xD4]);
        } else if let Some((bottom, th)) = strike(entry) {
            content.rect(x, bottom, w_orig, th).fill_nonzero();
        }
        if let Some((bottom, th)) = underline(entry) {
            // On through the tab gap to the text (probe 2026-11-09: "3.1."
            // underlined from "1." to the 18pt hanging indent).
            let w_under = w_all.max(para.indent_hanging) - w_orig;
            content.rect(x + w_orig, bottom, w_under, th).fill_nonzero();
        }
    }
    if label_color.is_some() {
        content.set_fill_gray(0.0);
    }
}

fn label_width(para: &Paragraph, fonts: &HashMap<String, FontEntry>) -> f32 {
    if let Some((_, width, _)) = label_picture(para) {
        return width;
    }
    label_pieces(para)
        .into_iter()
        .map(|(key, text)| label_text_width(para, fonts, key, text))
        .sum()
}

/// The label's width as Word measures it when asking whether the number fits
/// its hanging indent: each glyph's advance on the 288 dpi device grid,
/// rounded up from 0.46 px (`glyph_grid`). "(iii)" in Courier New 12 is
/// 36.25pt there, not 36.006 (zimbabwe_broadcasting p5: Word tabs past a
/// 36pt indent); "(1)" in SimSun 12 is exactly 18 (probe p23: it fits an 18pt
/// one).
fn label_device_width(para: &Paragraph, fonts: &HashMap<String, FontEntry>) -> f32 {
    if let Some((_, width, _)) = label_picture(para) {
        return width;
    }
    let size = label_font_size(para);
    label_pieces(para)
        .into_iter()
        .filter_map(|(key, text)| key.and_then(|k| fonts.get(&k)).map(|f| (f, text)))
        .flat_map(|(f, text)| {
            text.chars().map(move |ch| {
                let px = f.char_width_1000(ch) * size / 1000.0 * 4.0;
                (px.floor() + f32::from(px.fract() >= 0.46)) / 4.0
            })
        })
        .sum()
}

fn label_space_width(para: &Paragraph, fonts: &HashMap<String, FontEntry>) -> f32 {
    label_text_width(para, fonts, label_font_key(para), " ")
}

fn label_text_width(
    para: &Paragraph,
    fonts: &HashMap<String, FontEntry>,
    key: Option<String>,
    text: &str,
) -> f32 {
    let entry = key.and_then(|k| fonts.get(&k));
    entry.map_or(0.0, |f| f.word_width(text, label_font_size(para), false))
}

/// The size the label is drawn at: a superscript or subscript one is smaller
/// than the size its line counts (swiss_materials' numbers: 11.5pt level, Word
/// draws 7.5pt, 4pt up).
// ponytail: 0.65 is the common OS/2 script size; runs use the face's own ratio,
// which needs the font loaded.
pub(super) fn drawn_label_size(para: &Paragraph) -> Option<f32> {
    para.list_label_font_size.map(|s| {
        if para.list_label_rise == 0.0 {
            s
        } else {
            (s * 0.65 * 2.0).round() / 2.0
        }
    })
}

fn label_font_size(para: &Paragraph) -> f32 {
    drawn_label_size(para).unwrap_or_else(|| para.runs.first().map_or(11.0, |r| r.font_size))
}

/// Where the label starts relative to its position: `lvlJc` right ends it
/// there (indigenous_innovation's "ii." ends at the hanging indent), centre
/// straddles it.
pub(super) fn label_shift(para: &Paragraph, fonts: &HashMap<String, FontEntry>) -> f32 {
    match para.list_label_jc {
        Alignment::Right => -label_width(para, fonts),
        Alignment::Center => -label_width(para, fonts) / 2.0,
        _ => 0.0,
    }
}

/// Text starts after the label at the next available tab position. The
/// first-line indent also moves the label; tab gaps are not label width.
pub(super) fn text_hanging(
    para: &Paragraph,
    default_tab_stop: f32,
    fonts: &HashMap<String, FontEntry>,
) -> f32 {
    if para.list_label.is_empty() {
        return if para.indent_hanging > 0.0 {
            para.indent_hanging
        } else {
            -para.indent_first_line
        };
    }
    let start = para.start_indent();
    let label_x = label_offset(para) + label_shift(para, fonts);
    let end = label_x + label_width(para, fonts);
    // suff nothing/space: no tab, the text follows the label directly
    // (chinese_costume's cell items "（1）演示…").
    match para.list_label_suff {
        LabelSuffix::Nothing => return start - end,
        LabelSuffix::Space => return start - end - label_space_width(para, fonts),
        LabelSuffix::Tab => {}
    }
    // A label that exactly fills the hanging indent, by Word's device-grid
    // measure, keeps the text on it (Word for Mac probe p23: "(1)" in SimSun
    // 12 is 18pt wide under a 360/360 indent and the text starts at 360;
    // "(10)" overshoots by 6pt and goes to the next default stop). An
    // explicit stop is taken the same way, when the label's advances end on
    // it or before it: "1." in Times New Roman 12 is 9.0pt from a 720-twip
    // indent and the text starts on the 900-twip stop, right against the
    // label (leadership_employee_performance_study p3), while "b." in Arial
    // 12 is 10.008pt, 0.008 past a 1280-twip stop, and Word tabs on to the
    // 1440 indent (indigenous_innovation p5).
    let fits_hanging = para.indent_hanging > 0.0
        && !para.no_indent_num_tab
        && start + 0.001 >= label_x + label_device_width(para, fonts);
    let next = para
        .tab_stops
        .iter()
        .map(|t| t.position)
        .chain(para.num_level_tab_stop)
        .filter(|p| *p + 0.001 >= end)
        .chain(fits_hanging.then_some(start))
        .min_by(f32::total_cmp)
        .unwrap_or_else(|| {
            let default_next = if default_tab_stop > 0.0 {
                ((end / default_tab_stop).floor() + 1.0) * default_tab_stop
            } else {
                end
            };
            // doNotUseIndentAsNumberingTabStop takes the indent's priority
            // over the default stops, not the stop itself: geneva_waste's
            // "-" tabs to the 709-twip default stop 14pt before its indent,
            // emilia_romagna_healthy_schools_form's "☐" to its 360-twip
            // indent before the 720-twip default stop.
            if para.no_indent_num_tab && para.indent_hanging > 0.0 && start > end + 0.01 {
                default_next.min(start)
            } else {
                default_next
            }
        });
    start - next
}

/// How far the label sits in from the paragraph's start edge.
fn label_offset(para: &Paragraph) -> f32 {
    para.start_indent() - para.indent_hanging + para.indent_first_line
}

/// Where the label starts in a box from `box_x`, `box_w` wide. In a
/// right-to-left paragraph its right edge sits `label_offset` in from the
/// right (Word probe: "3." of a 360/360 list ends at the right margin, text
/// 18pt in).
// ponytail: lvlJc ignored for right-to-left labels
pub(super) fn label_x(
    para: &Paragraph,
    box_x: f32,
    box_w: f32,
    fonts: &HashMap<String, FontEntry>,
) -> f32 {
    if para.bidi {
        box_x + box_w - label_offset(para) - label_width(para, fonts)
    } else {
        box_x + label_offset(para)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{TabAlignment, TabStop};

    #[test]
    fn label_tab_takes_a_stop_at_the_labels_end() {
        // A 720-twip label position, 1080-twip text indent and a 900-twip stop.
        let para = |label_font: &str| Paragraph {
            list_label: "1.".into(),
            list_label_font: Some(label_font.into()),
            list_label_font_size: Some(12.0),
            indent_left: 54.0,
            indent_hanging: 18.0,
            tab_stops: vec![TabStop {
                position: 45.0,
                alignment: TabAlignment::Left,
                leader: None,
            }],
            ..Default::default()
        };
        let font = |digit: f32| FontEntry {
            char_widths_1000: Some([('1', digit), ('.', 250.0)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let fonts = HashMap::from([
            ("Exact".to_string(), font(500.0)),
            ("Past".to_string(), font(500.7)),
            ("Short".to_string(), font(400.0)),
        ]);
        // 9.0pt of label ends on the stop: the text starts there, 9pt left
        // of its indent.
        assert_eq!(text_hanging(&para("Exact"), 36.0, &fonts), 9.0);
        assert_eq!(text_hanging(&para("Short"), 36.0, &fonts), 9.0);
        // 0.008pt past it, the tab goes on to the hanging indent.
        assert_eq!(text_hanging(&para("Past"), 36.0, &fonts), 0.0);
    }

    #[test]
    fn picture_bullet_is_drawn_in_place_of_the_glyph() {
        let para = |size: f32, (width, height): (f32, f32)| Paragraph {
            list_label: "\u{F0B7}".into(),
            list_label_font: Some("Symbol".into()),
            list_label_font_size: Some(size),
            list_label_picture: Some(crate::model::LabelPicture {
                bullet: 3,
                width,
                height,
            }),
            indent_left: 18.0,
            indent_hanging: 18.0,
            ..Default::default()
        };
        // Probe rows P8, P9, P4 and P7: squares at 12 and 20pt, a picture
        // twice as tall as wide, a square in a shape of twice its size.
        let size = |p: &Paragraph| label_picture(p).map(|(_, w, h)| (w, h));
        assert_eq!(size(&para(12.0, (1.0, 1.0))), Some((10.0, 10.0)));
        assert_eq!(size(&para(20.0, (1.0, 1.0))), Some((18.0, 18.0)));
        assert_eq!(size(&para(12.0, (0.5, 1.0))), Some((5.0, 10.0)));
        assert_eq!(size(&para(20.0, (2.0, 2.0))), Some((36.0, 36.0)));

        // pupil_digital_leader_role_poster: 18pt bullets at 93.0, beside text
        // on a baseline the writer stretched from 413.25pt down an A4 page to
        // 428.63; they fill the 18pt hanging indent.
        let item = para(20.0, (1.0, 1.0));
        let mut content = Content::new();
        let page = (595.25, 842.0);
        render_list_label(
            &mut content,
            &item,
            &HashMap::new(),
            93.05,
            428.63,
            20.0,
            page,
        );
        let stream = String::from_utf8_lossy(&content.finish()).into_owned();
        assert!(
            stream.contains("18 0 0 18 93 428.75 cm\n/Pb3 Do"),
            "{stream}"
        );
        assert!(!stream.contains("BT"), "{stream}");
        assert_eq!(text_hanging(&item, 36.0, &HashMap::new()), 0.0);
        // Probe row P1: a 20pt wide picture overshoots the indent and the
        // text goes on to the next default stop.
        let wide = para(12.0, (2.0, 1.0));
        assert_eq!(text_hanging(&wide, 36.0, &HashMap::new()), -18.0);
    }

    #[test]
    fn label_without_a_font_writes_no_text() {
        let para = Paragraph {
            list_label: "\u{F084}".into(),
            list_label_font: Some("Wingdings 3".into()),
            ..Default::default()
        };
        let mut content = Content::new();
        render_list_label(
            &mut content,
            &para,
            &HashMap::new(),
            72.0,
            700.0,
            11.0,
            (612.0, 792.0),
        );
        assert!(content.finish().is_empty());
    }

    #[test]
    fn label_missing_from_its_font_takes_the_glyph_fallback() {
        let para = Paragraph {
            list_label: "●".into(),
            list_label_font: Some("Noto Sans Symbols".into()),
            ..Default::default()
        };
        let label_font = FontEntry {
            char_to_gid: Some(Default::default()),
            ..FontEntry::stub()
        };
        let rescue = FontEntry {
            pdf_name: "F2".into(),
            char_to_gid: Some([('●', 1)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let fonts = HashMap::from([
            ("Noto Sans Symbols".to_string(), label_font),
            (format!("{}0", super::super::fonts::GLYPH_FALLBACK), rescue),
        ]);
        let mut content = Content::new();
        render_list_label(
            &mut content,
            &para,
            &fonts,
            72.0,
            700.0,
            11.0,
            (612.0, 792.0),
        );
        let stream = String::from_utf8_lossy(&content.finish()).into_owned();
        assert!(stream.contains("/F2 11 Tf"), "{stream}");
    }

    #[test]
    fn symbol_bullet_the_text_font_lacks_takes_the_glyph_fallback() {
        // Symbol's check mark maps to "✓", which Arial lacks.
        let lacks = || FontEntry {
            char_to_gid: Some(Default::default()),
            ..FontEntry::stub()
        };
        let rescue = FontEntry {
            pdf_name: "F3".into(),
            char_to_gid: Some([('✓', 1)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let fonts = HashMap::from([
            ("Symbol".to_string(), lacks()),
            ("Arial".to_string(), lacks()),
            (format!("{}0", super::super::fonts::GLYPH_FALLBACK), rescue),
        ]);
        let (face, text) = label_face("\u{F0FC}", Some("Symbol"), Some("Arial"), &fonts).unwrap();
        assert_eq!((face.pdf_name.as_str(), &*text), ("F3", "✓"));
    }

    #[test]
    fn highlighted_mark_fills_label_and_tab_under_the_glyph() {
        let bullet = FontEntry {
            pdf_name: "F1".into(),
            char_to_gid: Some([('•', 1)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let fonts = HashMap::from([("Symbol".to_string(), bullet)]);
        let para = |highlight| Paragraph {
            list_label: "•".into(),
            list_label_font: Some("Symbol".into()),
            list_label_highlight: highlight,
            indent_hanging: 18.0,
            ..Default::default()
        };
        let draw = |p: &Paragraph| {
            let mut content = Content::new();
            render_list_label(&mut content, p, &fonts, 60.0, 700.0, 11.0, (612.0, 792.0));
            String::from_utf8_lossy(&content.finish()).into_owned()
        };
        let lit = draw(&para(Some([0, 255, 255])));
        let fill = lit.find(" re").expect("label highlight");
        assert!(
            lit[..fill].contains("60.025 ") && lit[..fill].contains(" 18 "),
            "{lit}"
        );
        assert!(
            fill < lit.find("BT").unwrap(),
            "highlight under the glyph: {lit}"
        );
        // streamnet's action items: a highlighted first run, plain mark.
        assert!(!draw(&para(None)).contains(" re"));
    }
}
