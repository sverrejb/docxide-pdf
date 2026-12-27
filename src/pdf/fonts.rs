use std::collections::{BTreeMap, HashMap};

use pdf_writer::{Pdf, Ref};

use crate::ConvertOptions;
use crate::fast_hash::{FastMap, FastSet};
use crate::fonts::{FontContext, FontEntry, FontFiles, FontIndex, font_key_buf, register_font};
use crate::model::{Block, Document, FieldCode, IfPart, ImageFormat, Paragraph, Run};

use super::collect_paras;
use super::header_footer::hf_paragraphs;
use super::list_label::label_pieces;

/// The font keys the comment pane draws with: the comment text in the body
/// font, the "Commented [Rn]:" label in its bold variant. Aptos or Calibri
/// when the document has either; otherwise pick the body font from the first
/// NON-bold, NON-italic run we can find (headings are typically bold and would
/// otherwise point us at the wrong face); fall back to the first run if
/// nothing else matches. Glyph collection and the pane both ask here, so the
/// pane never draws a character its face wasn't given.
pub(super) fn comment_pane_keys(doc: &Document) -> (String, String) {
    (
        doc.comment_body_font.clone(),
        format!("{}/B", doc.comment_label_font),
    )
}

/// The registered fonts by their PDF resource name.
pub(super) fn by_pdf_name(fonts: &HashMap<String, FontEntry>) -> FastMap<&str, &FontEntry> {
    fonts.values().map(|e| (e.pdf_name.as_str(), e)).collect()
}

type ParaSets<'a> = (Vec<&'a Paragraph>, Vec<&'a Paragraph>, Vec<&'a Paragraph>);

/// Every paragraph, as (body and table cells, headers and footers, notes),
/// with the paragraphs of their textboxes at any depth.
fn collect_all_paras(doc: &Document) -> ParaSets<'_> {
    let hf_paras = doc.sections.iter().flat_map(|s| {
        [
            &s.properties.header_default,
            &s.properties.header_first,
            &s.properties.header_even,
            &s.properties.footer_default,
            &s.properties.footer_first,
            &s.properties.footer_even,
        ]
        .into_iter()
        .filter_map(|hf| hf.as_ref())
        .flat_map(|hf| hf_paragraphs(hf))
        .flat_map(|p| collect_paras(p))
    });

    let note_paras = doc
        .footnotes
        .values()
        .flat_map(|n| n.paragraphs.iter())
        .chain(doc.endnotes.values().flat_map(|n| n.paragraphs.iter()))
        .flat_map(|p| collect_paras(p));

    let body_paras: Vec<&Paragraph> = doc
        .sections
        .iter()
        .flat_map(|s| s.blocks.iter())
        .flat_map(|block| -> Vec<&Paragraph> {
            match block {
                Block::Paragraph(para) => collect_paras(para),
                Block::Table(table) => table
                    .all_paragraphs()
                    .flat_map(|para| collect_paras(para))
                    .collect(),
            }
        })
        .collect();
    (body_paras, hf_paras.collect(), note_paras.collect())
}

/// Re-measures each `Paragraph::scaled_chars_indent` by the first run as
/// laid out, once (the counts are taken): Word counts a character as that
/// run's size at its face's own scale (`FontEntry::face_scale`) plus the
/// letter spacing a fitText region gives it (`layout::fit_text_regions`),
/// where the parser had the plain `w:w` percentage and twice the saved
/// spacing (`docx::paragraph::indent_char_widths`). Online probes
/// 2026-12-22, first-line-chars-scaled-runs: "電話番号" fitted to 60pt
/// indents 16.3pt a character with or without Word's saved w:spacing 53.
pub(super) fn rescale_chars_indents(doc: &mut Document, fonts: &HashMap<String, FontEntry>) {
    super::helpers::for_each_paragraph_mut(doc, &mut |p| {
        let (Some((first, hanging, parsed_width)), Some(run)) =
            (p.scaled_chars_indent.take(), p.runs.first())
        else {
            return;
        };
        // A tcFitText region's width is the cell's, which only the cell layout knows.
        let fitted = run
            .fit_text
            .is_some_and(|f| f.width.is_some())
            .then(|| super::layout::fit_text_regions(&p.runs, fonts, 0.0));
        let laid_out = fitted.as_ref().and_then(|runs| runs.first()).unwrap_or(run);
        let Some(entry) = fonts.get(&crate::fonts::font_key(laid_out)) else {
            return;
        };
        let face_width = laid_out.font_size * entry.face_scale(laid_out.text_scale);
        let per_char = match fitted {
            // Word keeps a fitted gap as whole twips on each side of a
            // letter, rounded down, and a character of the indent counts both
            // sides (tokyo_housing's 電話番号 saves w:spacing 53 for its
            // 5.33pt gaps and indents 16.3pt a character, its ＦＡＸ番号 12
            // for 1.24pt gaps).
            Some(_) => {
                face_width + (laid_out.char_spacing * 10.0 + 1e-3).floor() / 10.0 - parsed_width
            }
            // The run's own spacing (and a character grid's pitch) the
            // parser counted already; only the face's scale is new.
            None => face_width - run.font_size * run.text_scale / 100.0,
        };
        p.indent_first_line += first * per_char;
        p.indent_hanging += hanging * per_char;
        // The hanging indent moves the body's start side, which w:bidi put on the right.
        if p.bidi {
            p.indent_right += hanging * per_char;
        } else {
            p.indent_left += hanging * per_char;
        }
    });
}

fn collect_used_chars(
    doc: &Document,
    all_runs: &[&Run],
    // Body (with table cells) and note paragraphs.
    all_paras: &[&Paragraph],
    hf_paras: &[&Paragraph],
    math_font: bool,
) -> HashMap<String, FastSet<char>> {
    let mut used: HashMap<String, FastSet<char>> = HashMap::new();
    let mut key_buf = String::new();

    // §17.11.18/.17 mark numbering formats — must mirror the render pre-pass
    // (src/pdf/mod.rs) so the subset embeds the glyphs the marks actually use.
    // Without this, a non-decimal format (e.g. upperRoman "I"/"II", lowerLetter
    // "b") whose letters never appear in body text gets dropped from the subset
    // and renders as a missing glyph.
    let fn_mark_fmt = doc
        .sections
        .iter()
        .find_map(|s| s.properties.footnote_num_fmt.as_deref())
        .unwrap_or("decimal");
    let en_mark_fmt = doc
        .sections
        .iter()
        .find_map(|s| s.properties.endnote_num_fmt.as_deref())
        .unwrap_or("lowerRoman");
    // Collect all page number formats across sections so inherited footers get
    // the right characters (e.g. footer in section 1 inherited by section 2 with lowerRoman).
    let all_page_num_formats: Vec<&str> = doc
        .sections
        .iter()
        .filter_map(|s| s.properties.page_num_format.as_deref())
        .collect();

    for ln in doc
        .sections
        .iter()
        .filter_map(|s| s.properties.line_numbering.as_ref())
    {
        used.entry(crate::fonts::font_key_for(
            &ln.font_name,
            ln.bold,
            ln.italic,
        ))
        .or_default()
        .extend('0'..='9');
    }
    let body_text = all_paras.iter().flat_map(|p| &p.runs).map(|r| (r, false));
    let hf_text = (hf_paras.iter().flat_map(|p| &p.runs)).map(|r| (r, r.field_code.is_some()));
    for (run, hf_field) in body_text.chain(hf_text) {
        let key = font_key_buf(run, &mut key_buf);
        let chars = used.entry(key.to_string()).or_default();
        // Word boundaries are drawn with the preceding word's font, which may
        // not be the font of the run that holds the space.
        chars.insert(' ');
        // A soft hyphen ending a line shows as a hyphen.
        if run.text.contains('\u{AD}') {
            chars.insert('-');
        }
        if math_font && run.math.is_some() {
            // Drawn from its box in the math font (m:nor text below).
        } else if !hf_field {
            // A header field's text is split by font below.
            extend_cased(chars, run, run.text.chars());
        }
        if let Some(ruby) = &run.ruby {
            chars.extend(ruby.text.chars());
        }
        if let Some(ref fc) = run.field_code {
            let page_chars = page_number_chars(fc, &all_page_num_formats);
            if matches!(fc, FieldCode::Page(_) | FieldCode::NumPages(_)) {
                chars.extend(page_chars.iter().copied());
            }
            extend_cased(chars, run, page_chars);
        }
        if run.footnote_id.is_some() || run.is_footnote_ref_mark {
            chars.extend('0'..='9');
            extend_chars_for_num_format(chars, fn_mark_fmt);
        }
        if run.endnote_id.is_some() || run.is_endnote_ref_mark {
            chars.extend('0'..='9');
            extend_chars_for_num_format(chars, en_mark_fmt);
        }
    }
    // m:nor text, in its own font.
    let zones = all_runs.iter().filter_map(|r| r.math.as_deref());
    for r in zones.filter(|_| math_font).flat_map(|z| z.runs()) {
        if let Some(tf) = &r.normal {
            used.entry(crate::fonts::font_key_for(&tf.name, tf.bold, tf.italic))
                .or_default()
                .extend(r.text.chars());
        }
    }

    // Headers' too: spanish_secondary's header table lists its options with
    // Wingdings boxes.
    for para in all_paras.iter().chain(hf_paras) {
        // A picture bullet draws no glyph: Word's
        // pupil_digital_leader_role_poster embeds no Symbol.
        if !para.list_label.is_empty() && para.list_label_picture.is_none() {
            // With the space `encode_label` ends the label with.
            for (key, text) in label_pieces(para) {
                if let Some(key) = key {
                    let chars = used.entry(key).or_default();
                    chars.extend(text.chars());
                    chars.insert(' ');
                }
            }
            // The label may fall back to the surrounding body font when the
            // labeled font (e.g. Symbol) can't render a PUA bullet char. Make
            // sure the body font's subset includes the Unicode substitute.
            if let Some(run) = para.runs.first() {
                let body_key = font_key_buf(run, &mut key_buf).to_string();
                let entry = used.entry(body_key).or_default();
                for c in para.list_label.chars() {
                    if let Some(sub) = super::list_label::symbol_pua_to_unicode(c) {
                        entry.insert(sub);
                    }
                }
            }
        }
    }

    // Collect SmartArt text chars into the default document font (for shapes
    // without per-run font names, which fall back to the global SmartArt font)
    if let Some(first_run) = all_runs.first() {
        let sa_key = font_key_buf(first_run, &mut key_buf).to_string();
        let chars = used.entry(sa_key).or_default();
        for para in all_paras {
            for diagram in para.smartart.iter().chain(&para.floating_smartart) {
                for shape in &diagram.shapes {
                    for sa_para in &shape.paragraphs {
                        for run in &sa_para.runs {
                            if run.font_name.is_none() {
                                chars.extend(run.text.chars());
                            }
                        }
                        if let Some(ref b) = sa_para.bullet {
                            chars.extend(b.chars());
                        }
                    }
                }
            }
        }
    }

    if !doc.comments.is_empty() {
        let (body_key, label_key) = comment_pane_keys(doc);
        let body = used.entry(body_key).or_default();
        for comment in doc.comments.values() {
            body.extend(comment.text.chars());
        }
        // The labels exactly as drawn: one without initials says "[?1]".
        let label = used.entry(label_key).or_default();
        for comment in doc.comments.values() {
            label.extend(super::comments::format_label(comment).chars());
        }
    }

    // Collect characters that may appear in STYLEREF values by scanning
    // body paragraph text (paragraph styles) and run text (character styles).
    let mut styleref_chars: FastSet<char> = FastSet::default();
    for para in all_paras {
        // `\n` values: the list number, or 0
        styleref_chars.extend(para.list_label.chars().chain(['0']));
        if para.style_id.is_some() {
            for run in &para.runs {
                styleref_chars.extend(run.text.chars());
            }
        }
        for run in &para.runs {
            if run.char_style_id.is_some() {
                styleref_chars.extend(run.text.chars());
            }
        }
    }

    let is_ea = |c: &char| crate::docx::is_east_asian_char(*c);
    let (styleref_ea, styleref_rest): (Vec<char>, Vec<char>) =
        styleref_chars.into_iter().partition(is_ea);
    let ambiguous = |c: &char| crate::docx::is_hint_ambiguous(*c);
    for run in hf_paras.iter().flat_map(|p| &p.runs) {
        let Some(fc) = &run.field_code else {
            continue;
        };
        let mut text = run.text.clone();
        // An IF shows its own text and nested PAGE digits too
        if let FieldCode::If(parts) = fc {
            text.extend('0'..='9');
            text.extend(parts.iter().filter_map(|part| match part {
                IfPart::Text(t) => Some(t.as_str()),
                _ => None,
            }));
        }
        let (mut east_asian, mut rest): (Vec<char>, Vec<char>) = text.chars().partition(is_ea);
        if matches!(
            fc,
            FieldCode::StyleRef { .. } | FieldCode::If(_) | FieldCode::Seq { .. }
        ) {
            east_asian.extend(&styleref_ea);
            rest.extend(&styleref_rest);
        }
        // By font as `split_field_result` will split the result; quotes go with
        // either, depending on the text around them.
        if !east_asian.is_empty() {
            east_asian.extend(rest.iter().copied().filter(ambiguous));
        }
        let mut add = |font: &str, chars: Vec<char>| {
            let key = crate::fonts::font_key_for(font, run.bold, run.italic);
            extend_cased(used.entry(key).or_default(), run, chars);
        };
        add(&run.font_name, rest);
        if !east_asian.is_empty() {
            let font = run.east_asia_font_name.as_ref();
            add(font.unwrap_or(&run.font_name), east_asian);
        }
    }

    // Collect characters for chart labels under the theme minor font
    {
        let mut chart_label_chars: FastSet<char> = FastSet::default();
        for para in all_paras {
            if let Some(ref ic) = para.inline_chart {
                chart_label_chars.extend('0'..='9');
                chart_label_chars.insert('.');
                chart_label_chars.insert('-');
                chart_label_chars.insert(',');
                chart_label_chars.insert('%');
                for series in &ic.chart.series {
                    chart_label_chars.extend(series.label.chars());
                }
                if let Some(ref cat_axis) = ic.chart.cat_axis {
                    for label in &cat_axis.labels {
                        chart_label_chars.extend(label.chars());
                    }
                }
                for label in &ic.chart.parent_labels {
                    chart_label_chars.extend(label.chars());
                }
                // Office 2016 charts set their title in the minor font too.
                if let crate::model::ChartType::Ex { kind, .. } = &ic.chart.chart_type {
                    chart_label_chars.extend(ic.chart.title.iter().flat_map(|t| t.chars()));
                    chart_label_chars.extend(kind.fixed_legend().concat().chars());
                }
            }
        }
        if !chart_label_chars.is_empty() {
            used.entry(doc.theme_minor_font.clone())
                .or_default()
                .extend(chart_label_chars);
        }
        let title_chars: FastSet<char> = all_paras
            .iter()
            .filter_map(|p| p.inline_chart.as_ref())
            .filter(|ic| !matches!(ic.chart.chart_type, crate::model::ChartType::Ex { .. }))
            .filter_map(|ic| ic.chart.title.as_deref())
            .flat_map(str::chars)
            .collect();
        if !title_chars.is_empty() {
            used.entry(super::charts::TITLE_FONT.to_string())
                .or_default()
                .extend(title_chars);
        }
    }

    for para in all_paras.iter().chain(hf_paras) {
        // A leader is drawn in the tab's own font, or a neighbour's for a tab
        // without one.
        let leaders: Vec<char> = para.tab_stops.iter().filter_map(|t| t.leader).collect();
        if !leaders.is_empty() {
            for run in &para.runs {
                let key = font_key_buf(run, &mut key_buf).to_string();
                used.entry(key).or_default().extend(&leaders);
            }
        }

        // Text inside EMF pictures draws with the fonts the metafile selects
        // (`pdf::emf`), registered under the same keys as SmartArt fonts.
        let images = para
            .image
            .iter()
            .chain(para.runs.iter().filter_map(|r| r.inline_image.as_ref()))
            .chain(para.floating_images.iter().map(|fi| &fi.image));
        for img in images.filter(|i| matches!(i.format, ImageFormat::Emf)) {
            for (face, bold, italic, text) in crate::docx::emf::text_with_fonts(&img.data) {
                used.entry(crate::fonts::font_key_for(&face, bold, italic))
                    .or_default()
                    .extend(text.chars());
            }
        }
    }

    for chars in used.values_mut() {
        chars.insert(' ');
    }

    used
}

/// The characters a PAGE, NUMPAGES or PAGEREF result may show: digits and
/// the letters of its own and every section's page number format.
fn page_number_chars(fc: &FieldCode, page_num_formats: &[&str]) -> FastSet<char> {
    let mut chars = FastSet::default();
    let own_format = match fc {
        FieldCode::Page(f) | FieldCode::NumPages(f) | FieldCode::SectionPages(f) => *f,
        FieldCode::PageRef(_) => None,
        _ => return chars,
    };
    chars.extend('0'..='9');
    for fmt in own_format
        .into_iter()
        .chain(page_num_formats.iter().copied())
    {
        extend_chars_for_num_format(&mut chars, fmt);
    }
    chars
}

/// Caps and small caps draw every letter as a capital.
fn extend_cased(chars: &mut impl Extend<char>, run: &Run, text: impl IntoIterator<Item = char>) {
    if run.caps || run.small_caps {
        chars.extend(text.into_iter().flat_map(char::to_uppercase));
    } else {
        chars.extend(text);
    }
}

fn extend_chars_for_num_format(chars: &mut FastSet<char>, fmt: &str) {
    match fmt {
        "lowerRoman" => chars.extend(['i', 'v', 'x', 'l', 'c', 'd', 'm']),
        "upperRoman" => chars.extend(['I', 'V', 'X', 'L', 'C', 'D', 'M']),
        "lowerLetter" => chars.extend('a'..='z'),
        "upperLetter" => chars.extend('A'..='Z'),
        "numberInDash" => chars.extend(['-', '\u{a0}']),
        _ => {}
    }
}

/// The `seen_fonts` key of the math font (`register_math_font`).
pub(super) const MATH_FONT_KEY: &str = "__math";
/// Key prefix of the fonts that draw characters their run's font lacks.
pub(super) const GLYPH_FALLBACK: &str = "__glyph_fallback";

/// The document's math font (`m:mathFont`, else Cambria Math) when there are
/// zones and it has a MATH table: its name and file.
fn math_font_file<'d>(
    doc: &'d Document,
    all_runs: &[&Run],
    font_index: &FontIndex,
) -> Option<(&'d str, (Vec<u8>, u32))> {
    all_runs.iter().find(|r| r.math.is_some())?;
    let (name, (data, index)) = [doc.math.font.as_str(), "Cambria Math"]
        .into_iter()
        .find_map(|n| {
            Some((
                n,
                crate::fonts::font_file(n, &doc.embedded_fonts, font_index)?,
            ))
        })?;
    if crate::math::MathFont::new(&data, index).is_none() {
        log::warn!("Math font {name} has no MATH table: equations stay linear");
        return None;
    }
    Some((name, (data, index)))
}

/// The ink of `text` in `entry`'s font, per em: (above the baseline, below
/// it).
fn text_ink(entry: &FontEntry, text: &str) -> Option<(f32, f32)> {
    let ink = entry.char_ink_1000.as_ref()?;
    let (top, bottom) = text
        .chars()
        .filter_map(|c| ink.get(&c))
        .fold((0.0f32, 0.0f32), |(t, b), &(a, d)| (t.max(a), b.max(d)));
    Some((top / 1000.0, bottom / 1000.0))
}

/// Lay out every Office Math zone with the math font, then embed that font
/// with the glyphs the boxes draw (by id: script-size alternates and
/// stretched variants have no characters). `m:nor` text measures in its own
/// font, registered before this.
fn register_math_font(
    doc: &Document,
    all_runs: &[&Run],
    (name, (data, index)): (&str, (Vec<u8>, u32)),
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    seen_fonts: &mut HashMap<String, FontEntry>,
    font_order: &mut Vec<String>,
    base_ctx: FontContext,
) {
    // A zone and its size (the run's), once each.
    let mut zones: Vec<(&std::sync::Arc<crate::model::MathZone>, f32)> = Vec::new();
    for run in all_runs {
        if let Some(z) = &run.math
            && !zones
                .iter()
                .any(|(seen, _)| std::sync::Arc::ptr_eq(seen, z))
        {
            zones.push((z, run.font_size));
        }
    }
    let Some(font) = crate::math::MathFont::new(&data, index) else {
        return;
    };
    // The text's ink, like any atom's: Word's math lines don't grow for the
    // text font's ascent and descent (probe `mp14_nor`).
    let measure = |tf: &crate::model::TextFont, text: &str, size: f32| {
        let e = seen_fonts.get(&crate::fonts::font_key_for(&tf.name, tf.bold, tf.italic))?;
        let (asc, desc) = text_ink(e, text).unwrap_or((e.ascender_ratio.unwrap_or(0.8), 0.2));
        Some(crate::math::TextBox {
            w: e.word_width(text, size, false),
            asc: asc * size,
            desc: desc * size,
            font: e.pdf_name.clone(),
        })
    };
    let mut boxes: Vec<crate::math::MathBox> = zones
        .iter()
        .map(|(z, size)| {
            crate::math::layout(
                &z.root,
                z.display,
                *size,
                z.structure_size,
                &font,
                &doc.math,
                &measure,
            )
        })
        .collect();
    let mut glyphs = BTreeMap::new();
    for item in boxes.iter().flat_map(|b| &b.items) {
        if let crate::math::MathItem::Glyph { gid, ch, .. } = item {
            glyphs.entry(*gid).or_insert(*ch);
        }
    }
    let pdf_name = format!("F{}", font_order.len() + 1);
    // A space marks the word boundary after a zone (`WordChunk::space_after`).
    let space = FastSet::from_iter([' ']);
    let ctx = FontContext {
        used_chars: &space,
        extra_glyphs: Some(&glyphs),
        ..base_ctx
    };
    let mut entry = register_font(pdf, name, false, false, pdf_name, alloc, &ctx);
    for item in boxes.iter_mut().flat_map(|b| &mut b.items) {
        if let crate::math::MathItem::Glyph { gid, .. } = item {
            *gid = entry.gid_remap.get(gid).copied().unwrap_or(0);
        }
    }
    entry.math_boxes = zones
        .into_iter()
        .zip(boxes)
        .map(|((z, _), b)| (std::sync::Arc::as_ptr(z).addr(), std::sync::Arc::new(b)))
        .collect();
    font_order.push(MATH_FONT_KEY.to_string());
    seen_fonts.insert(MATH_FONT_KEY.to_string(), entry);
}

pub(super) fn collect_and_register_fonts(
    doc: &Document,
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    options: &ConvertOptions,
) -> (HashMap<String, FontEntry>, Vec<String>) {
    let font_index = FontIndex::for_setup(&options.font_setup());
    let font_files = &FontFiles::default();
    let no_chars = FastSet::default();
    let base_ctx = FontContext {
        embedded_fonts: &doc.embedded_fonts,
        font_table: &doc.font_table,
        used_chars: &no_chars,
        word_text: false,
        shaped: doc.open_type_features,
        extra_glyphs: None,
        ligature_text: "",
        figure_text: &[],
        composition_text: "",
        font_index,
        font_files,
    };
    let mut seen_fonts: HashMap<String, FontEntry> = HashMap::new();
    let mut font_order: Vec<String> = Vec::new();
    let (body_paras, hf_paras, note_paras) = collect_all_paras(doc);
    // This order fixes font_order, and so the F-numbers.
    let all_paras: Vec<&Paragraph> = [&body_paras, &hf_paras, &note_paras]
        .into_iter()
        .flatten()
        .copied()
        .collect();
    let all_runs: Vec<&Run> = all_paras.iter().flat_map(|p| &p.runs).collect();
    let math_font = math_font_file(doc, &all_runs, font_index);
    let body_and_notes: Vec<&Paragraph> = body_paras.into_iter().chain(note_paras).collect();
    let mut used_chars_per_font = collect_used_chars(
        doc,
        &all_runs,
        &body_and_notes,
        &hf_paras,
        math_font.is_some(),
    );

    for section in &doc.sections {
        for block in &section.blocks {
            if let Block::Paragraph(para) = block {
                for diagram in para.smartart.iter().chain(&para.floating_smartart) {
                    for shape in &diagram.shapes {
                        for sa_para in &shape.paragraphs {
                            for (i, run) in sa_para.runs.iter().enumerate() {
                                if let Some(ref name) = run.font_name {
                                    let key =
                                        crate::fonts::font_key_for(name, run.bold, run.italic);
                                    let chars = used_chars_per_font.entry(key).or_default();
                                    chars.extend(run.text.chars());
                                    if i == 0
                                        && let Some(ref b) = sa_para.bullet
                                    {
                                        chars.extend(b.chars());
                                        chars.insert(' ');
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    let mut key_buf = String::new();
    // A line of only spaces and tabs, and the line a clearing break resumes
    // with below a float, take their height from the paragraph mark's font,
    // which no run may draw with (a Consolas mark after a Times New Roman
    // space steps Consolas's 11.71pt at 10pt, not 12pt).
    let sizing_marks: Vec<Run> = all_paras
        .iter()
        .filter(|p| {
            p.clears_floats
                || (p.runs.iter().all(|r| r.text.trim().is_empty())
                    && p.runs.iter().any(|r| r.is_tab || !r.text.is_empty()))
        })
        .filter_map(|p| p.paragraph_mark_font_name.clone())
        .map(|font_name| Run {
            font_name,
            ..Default::default()
        })
        .collect();

    // The East Asian part of a header field's result is a run only once the
    // result is split (`substitute_hf_runs`).
    let field_fonts: Vec<Run> = (hf_paras.iter().flat_map(|p| &p.runs))
        .filter(|r| r.field_code.is_some())
        .filter_map(|r| {
            Some(Run {
                font_name: r.east_asia_font_name.clone()?,
                bold: r.bold,
                italic: r.italic,
                ..Default::default()
            })
        })
        .filter(|r| used_chars_per_font.contains_key(font_key_buf(r, &mut key_buf)))
        .collect();

    let mut ligature_text: HashMap<String, String> = HashMap::new();
    let mut composition_text: HashMap<String, String> = HashMap::new();
    let mut figure_text: HashMap<String, Vec<(crate::model::NumberForms, String)>> = HashMap::new();
    for run in &all_runs {
        if !run.number_forms.is_default() && !run.text.is_empty() {
            let texts = figure_text
                .entry(font_key_buf(run, &mut key_buf).to_string())
                .or_default();
            let at = match texts.iter().position(|(f, _)| *f == run.number_forms) {
                Some(at) => at,
                None => {
                    texts.push((run.number_forms, String::new()));
                    texts.len() - 1
                }
            };
            extend_cased(&mut texts[at].1, run, run.text.chars());
        }
        let ligated = run.ligatures && !run.text.is_empty();
        let composed = run
            .text
            .chars()
            .any(crate::fonts::composition::is_combining_mark);
        for (keep, texts) in [
            (ligated, &mut ligature_text),
            (composed, &mut composition_text),
        ] {
            if keep {
                let text = texts
                    .entry(font_key_buf(run, &mut key_buf).to_string())
                    .or_default();
                extend_cased(text, run, run.text.chars());
                text.push('\n');
            }
        }
    }

    let drawn = all_runs.iter().copied();
    for run in drawn.chain(&sizing_marks).chain(&field_fonts) {
        let key = font_key_buf(run, &mut key_buf);
        if !seen_fonts.contains_key(key) {
            let key_owned = key.to_string();
            let pdf_name = format!("F{}", font_order.len() + 1);
            let used = used_chars_per_font
                .get(&key_owned)
                .cloned()
                .unwrap_or_default();
            let ctx = FontContext {
                used_chars: &used,
                ligature_text: ligature_text.get(&key_owned).map_or("", String::as_str),
                figure_text: figure_text.get(&key_owned).map_or(&[], Vec::as_slice),
                composition_text: composition_text.get(&key_owned).map_or("", String::as_str),
                word_text: true,
                ..base_ctx
            };
            let entry = register_font(
                pdf,
                &run.font_name,
                run.bold,
                run.italic,
                pdf_name,
                alloc,
                &ctx,
            );
            font_order.push(key_owned.clone());
            seen_fonts.insert(key_owned, entry);
        }
    }

    // Sorted so the font names and object order don't follow the per-process HashMap order.
    let mut leftover: Vec<_> = used_chars_per_font.iter().collect();
    leftover.sort_unstable_by(|a, b| a.0.cmp(b.0));
    for (key, used) in leftover {
        if seen_fonts.contains_key(key) {
            continue;
        }
        // SmartArt keys have style suffixes like /B, /I, /BI — extract the flags
        let (base, bold, italic) = if let Some((name, suffix)) = key.split_once('/') {
            let b = suffix.contains('B');
            let i = suffix.contains('I');
            (name, b, i)
        } else {
            (key.as_str(), false, false)
        };
        let pdf_name = format!("F{}", font_order.len() + 1);
        let ctx = FontContext {
            used_chars: used,
            ..base_ctx
        };
        let entry = register_font(pdf, base, bold, italic, pdf_name, alloc, &ctx);
        seen_fonts.insert(key.clone(), entry);
        font_order.push(key.clone());
    }

    if let Some(math_font) = math_font {
        register_math_font(
            doc,
            &all_runs,
            math_font,
            pdf,
            alloc,
            &mut seen_fonts,
            &mut font_order,
            base_ctx,
        );
    }

    // The document's fonts only: the glyph fallbacks below are ours.
    for key in &font_order {
        if let Some(missing) = &seen_fonts[key].missing {
            crate::fonts::missing::record(missing);
        }
    }

    // Collect all chars missing from their primary fonts and register the
    // fallback fonts that draw them, so the rendering code can substitute
    // per-character.
    let mut all_missing: FastSet<char> = FastSet::default();
    for entry in seen_fonts.values() {
        all_missing.extend(&entry.missing_chars);
    }
    for (i, (fallback_font_name, chars)) in crate::fonts::rescue_fonts(&all_missing, font_index)
        .into_iter()
        .enumerate()
    {
        let fallback_key = format!("{GLYPH_FALLBACK}{i}");
        let pdf_name = format!("F{}", font_order.len() + 1);
        let ctx = FontContext {
            used_chars: &chars,
            ..base_ctx
        };
        let mut entry = register_font(
            pdf,
            &fallback_font_name,
            false,
            false,
            pdf_name,
            alloc,
            &ctx,
        );
        // A line holding symbol fallbacks grows to the fallback face's hhea
        // box, whatever its win or typo metrics say: Cambria Math (hhea
        // 1946/455, win 6383/5045, USE_TYPO_METRICS) adds its 0.95 em ascent
        // and 0.22 em descent like Segoe UI Symbol adds 1.08/0.25 (online
        // probes 2026-10-29: Arial, Aptos, Calibri at 12/20/48pt, single,
        // at-least and multiple spacing). East Asian rescues keep their own
        // metrics: they never size a line (`size_lines_by_own_runs`).
        if !chars.iter().all(|&c| crate::docx::is_east_asian_char(c))
            && let Some((asc, desc)) = entry
                .font_source
                .as_ref()
                .and_then(|s| crate::fonts::hhea_box(s, entry.face_index))
        {
            entry.set_line_box(asc, asc + desc);
        }
        // Copy fallback char widths into each primary font so layout uses correct widths
        if let Some(fb_widths) = entry.char_widths_1000.clone() {
            for primary in seen_fonts.values_mut() {
                if primary.missing_chars.is_empty() {
                    continue;
                }
                let widths = primary
                    .char_widths_1000
                    .get_or_insert_with(Default::default);
                for &ch in &primary.missing_chars {
                    if let Some(&w) = fb_widths.get(&ch) {
                        widths.insert(ch, w);
                        primary
                            .fallback_avg_char_width
                            .insert(ch, entry.avg_char_width);
                    }
                }
            }
        }
        font_order.push(fallback_key.clone());
        seen_fonts.insert(fallback_key, entry);
    }

    if seen_fonts.is_empty() {
        let pdf_name = "F1".to_string();
        let entry = register_font(pdf, "Helvetica", false, false, pdf_name, alloc, &base_ctx);
        seen_fonts.insert("Helvetica".to_string(), entry);
        font_order.push("Helvetica".to_string());
    }

    for entry in seen_fonts.values_mut() {
        entry.prepare_ascii();
    }
    (seen_fonts, font_order)
}
