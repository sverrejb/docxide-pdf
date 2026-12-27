//! Passes over the parsed body: SEQ, TOC and STYLEREF fields, linked text boxes, grid pitch.

use std::collections::HashMap;
use std::io::Read;

use crate::model::{Block, Document, LabelSuffix, Run, Section, TabAlignment, TabStop};

use super::{
    ParseContext, WML_NS, field_code, is_east_asian_char, numbering, paragraph, runs, styles,
};

/// A `linesAndChars` grid adds its `charSpace` to every character a run
/// snapped to it draws, Latin or East Asian, at any size (Word probes
/// 2026-11-08: +1pt under 4096, −0.49 under −2000; tokyo_welfare's 10.5pt
/// ideographs step 10.58). ponytail: body only; `snapToChars` snaps to
/// whole cells instead and is not modelled.
pub(super) fn grid_char_pitch(doc: &mut Document, grid_deltas: &[f32]) {
    for (section, &delta) in doc.sections.iter_mut().zip(grid_deltas) {
        let grid = section.properties.grid_type;
        if delta == 0.0 || grid != crate::model::DocGridType::LinesAndChars {
            continue;
        }
        let mut paras = Vec::new();
        body_paragraphs(&mut section.blocks, &mut paras);
        for run in paras.into_iter().flat_map(|p| p.runs.iter_mut()) {
            if run.snap_to_grid {
                run.char_spacing += delta;
            }
        }
    }
}

/// Under `balanceSingleByteDoubleByteWidth` Word spaces a full-width
/// character as two bytes: its run's `w:spacing` counts twice
/// (chinese_student_union: −1.6pt in 14pt text draws 10.75pt ideographs,
/// 12.5 without the flag; Word probes 2026-11-08). ponytail: body runs of
/// East Asian characters only; mixed runs and headers keep single spacing.
pub(super) fn double_wide_char_spacing(doc: &mut Document) {
    let mut paras = Vec::new();
    for section in &mut doc.sections {
        body_paragraphs(&mut section.blocks, &mut paras);
    }
    for run in paras.into_iter().flat_map(|p| p.runs.iter_mut()) {
        if !run.text.is_empty() && run.text.chars().all(is_east_asian_char) {
            run.char_spacing *= 2.0;
        }
    }
}

/// Word draws automatic-coloured text white over a dark background: the run's
/// own shading, else its paragraph's, else its cell's. Dark means Rec. 601
/// luma under 59.5 (Word online probe of 70 fills, alike for all three:
/// 3B3B3B and C40000 turn white, 3C3C3C, C80000 and 404040 stay black;
/// florida_fast_progress's 17365D header row). Headers, footers and text
/// boxes alike, a text box's solid fill being the background of its story
/// (Word online probe 2026-12-05: header paragraph, cell and run shading,
/// footer paragraph shading, a 17365D-filled box and a shaded paragraph in a
/// white box all turn white). ponytail: a gradient box fill counts as none.
pub(super) fn whiten_auto_text_on_dark(doc: &mut Document) {
    use crate::model::{Block, Paragraph, ShapeFill, Table};
    fn dark(c: [u8; 3]) -> bool {
        0.299 * f32::from(c[0]) + 0.587 * f32::from(c[1]) + 0.114 * f32::from(c[2]) < 59.5
    }
    fn para(p: &mut Paragraph, behind: Option<[u8; 3]>) {
        let behind = p.shading.or(behind);
        for run in &mut p.runs {
            if (run.color.is_none() || run.auto_color) && run.shading.or(behind).is_some_and(dark) {
                run.color = Some([255, 255, 255]);
            }
        }
        for tb in &mut p.textboxes {
            let fill = match tb.fill {
                Some(ShapeFill::Solid(c)) => Some(c),
                _ => None,
            };
            for q in &mut tb.paragraphs {
                para(q, fill);
            }
            for (_, t) in &mut tb.tables {
                table(t, fill);
            }
        }
    }
    fn table(t: &mut Table, behind: Option<[u8; 3]>) {
        for cell in t.rows.iter_mut().flat_map(|r| r.cells.iter_mut()) {
            walk(&mut cell.content, cell.shading.or(behind));
        }
    }
    fn walk(blocks: &mut [Block], behind: Option<[u8; 3]>) {
        for block in blocks {
            match block {
                Block::Paragraph(p) => para(p, behind),
                Block::Table(t) => table(t, behind),
            }
        }
    }
    for section in &mut doc.sections {
        walk(&mut section.blocks, None);
        let sp = &mut section.properties;
        for hf in [
            &mut sp.header_default,
            &mut sp.header_first,
            &mut sp.header_even,
            &mut sp.footer_default,
            &mut sp.footer_first,
            &mut sp.footer_even,
        ]
        .into_iter()
        .flatten()
        {
            walk(&mut hf.blocks, None);
        }
    }
}

/// Number the body's SEQ fields in document order, one counter per name
/// (issue #145: a stale "old" cache shows 1). `\s n` restarts a counter
/// after a built-in "heading 1"…"heading n" paragraph that follows the
/// sequence's previous field, so a heading before an intervening `\c` does
/// not count; custom styles with an outline level never do (Word online
/// probes, 2026-11-03; issue #146). ponytail: text-box captions are not
/// counted.
pub(super) fn resolve_seq_fields(doc: &mut Document) {
    use crate::model::{FieldCode, SeqStep};
    let mut paras = Vec::new();
    for section in &mut doc.sections {
        body_paragraphs(&mut section.blocks, &mut paras);
    }
    // Per name: the count and the paragraph holding the last field.
    let mut counters: HashMap<String, (u32, usize)> = HashMap::new();
    // The latest built-in heading paragraph per 0-based level (0 = none,
    // harmless because `last` starts at 0 too).
    let mut last_heading = [0usize; 9];
    for (i, para) in paras.into_iter().enumerate() {
        if let Some(level) = para
            .style_id
            .as_deref()
            .and_then(|id| doc.style_id_to_name.get(id))
            .and_then(|name| styles::builtin_heading_level(name))
        {
            last_heading[level as usize] = i;
        }
        for run in &mut para.runs {
            let Some(FieldCode::Seq {
                name,
                format,
                step,
                hidden,
            }) = &run.field_code
            else {
                continue;
            };
            let (counter, last) = counters.entry(name.clone()).or_insert((0, 0));
            match step {
                SeqStep::Next => *counter += 1,
                // A repeat before any number shows the first.
                SeqStep::Repeat => *counter = (*counter).max(1),
                SeqStep::Restart(n) => *counter = *n,
                SeqStep::Heading(n) => {
                    let restarts = last_heading[..(*n as usize).min(9)]
                        .iter()
                        .any(|&at| at > *last);
                    *counter = if restarts { 1 } else { *counter + 1 };
                }
            }
            *last = i;
            run.text = if *hidden {
                String::new()
            } else {
                numbering::format_number(*counter, format.unwrap_or("decimal"))
            };
        }
    }
}

/// What a TOC field collects: `\o "a-b"` (and `\u`) the heading outline
/// levels, `\t "Style,level,…"` paragraphs of a style, `\c "Name"` paragraphs
/// holding a SEQ of that name; `\n` drops the page numbers. Without any of
/// them Word takes headings 1–3.
#[derive(Debug, PartialEq)]
struct TocSpec {
    outline: Option<std::ops::RangeInclusive<u8>>,
    styles: Vec<(String, u8)>,
    seq: Option<String>,
    page_numbers: bool,
    /// `\c`, with or without a name: a table of figures, whose entries all
    /// take the "table of figures" style instead of "toc N".
    figures: bool,
}

impl TocSpec {
    fn parse(instr: &str) -> TocSpec {
        let has = |s| field_code::has_switch(instr, s);
        let mut outline = toc_switch_arg(instr, "\\o")
            .and_then(|r| r.split_once('-'))
            .and_then(|(a, b)| Some(a.trim().parse().ok()?..=b.trim().parse().ok()?))
            .or_else(|| (has("\\o") || has("\\u")).then_some(1..=9));
        let styles: Vec<(String, u8)> = toc_switch_arg(instr, "\\t")
            .map(|list| {
                let items: Vec<&str> = list.split([',', ';']).map(str::trim).collect();
                items
                    .chunks(2)
                    .filter_map(|c| Some((c.first()?.to_string(), c.get(1)?.parse().ok()?)))
                    .collect()
            })
            .unwrap_or_default();
        let seq = toc_switch_arg(instr, "\\c").map(str::to_string);
        if outline.is_none() && styles.is_empty() && seq.is_none() {
            outline = Some(1..=3);
        }
        TocSpec {
            outline,
            styles,
            seq,
            page_numbers: !has("\\n"),
            figures: has("\\c"),
        }
    }

    /// The TOC level `p` enters at, if any.
    fn level_of(&self, p: &crate::model::Paragraph, names: &HashMap<String, String>) -> Option<u8> {
        use crate::model::FieldCode;
        if let (Some(range), Some(level)) = (&self.outline, p.outline_level)
            && range.contains(&(level + 1))
        {
            return Some(level + 1);
        }
        if let Some(id) = &p.style_id
            && let Some((_, level)) = self.styles.iter().find(|(name, _)| {
                id.eq_ignore_ascii_case(name)
                    || names.get(id).is_some_and(|n| n.eq_ignore_ascii_case(name))
            })
        {
            return Some(*level);
        }
        let seq = self.seq.as_deref()?;
        p.runs
            .iter()
            .any(|r| matches!(&r.field_code, Some(FieldCode::Seq { name, .. }) if name.eq_ignore_ascii_case(seq)))
            .then_some(1)
    }
}

/// The argument after a TOC switch (`\o "1-3"`), if the switch is present
/// and followed by one (not by the next switch).
fn toc_switch_arg<'a>(instr: &'a str, switch: &'a str) -> Option<&'a str> {
    field_code::switch_args(instr, switch)
        .next()
        .filter(|arg| !arg.starts_with('\\'))
}

fn xml_text(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('"', "&quot;")
}

/// Regenerate the TOC fields whose cache is a single paragraph (issue #145's
/// "Update field in Word."), as Word's field update does: one "toc N"
/// paragraph per entry with its list label (`add_toc_label_stop`) and text, a
/// dot-leader right tab 10 twips inside the margin and a PAGEREF to the
/// entry's paragraph (a bookmark added here), then the field's own paragraph
/// left empty. Later TOCs are expanded first
/// so the earlier ones' block indices hold. ponytail: `\p` separators, `\b`
/// scopes and TC fields are ignored; without a "toc N" style a level N entry
/// is indented 11pt × (N − 1).
pub(super) fn expand_toc_fields<R: Read + std::io::Seek>(
    sections: &mut [Section],
    ctx: &mut ParseContext<'_, R>,
) {
    let mut hosts = Vec::new();
    for (s, section) in sections.iter().enumerate() {
        for (b, block) in section.blocks.iter().enumerate() {
            if matches!(block, Block::Paragraph(p) if p.toc_field.is_some()) {
                hosts.push((s, b));
            }
        }
    }
    let names = &ctx.styles.style_id_to_name;
    let mut bookmarks = 0;
    for (s, b) in hosts.into_iter().rev() {
        let Block::Paragraph(host) = &mut sections[s].blocks[b] else {
            continue;
        };
        let spec = TocSpec::parse(&host.toc_field.take().unwrap_or_default());
        host.runs.clear();
        host.starts_toc_field = false;

        // (level, bookmark, list label and its suffix, text) of each entry, in
        // document order.
        let mut entries = Vec::new();
        let mut paras = Vec::new();
        for section in sections.iter_mut() {
            body_paragraphs(&mut section.blocks, &mut paras);
        }
        for p in paras {
            if p.starts_toc_field || p.toc_field.is_some() {
                continue;
            }
            let Some(level) = spec.level_of(p, names) else {
                continue;
            };
            let text: String = p.runs.iter().map(|r| r.text.as_str()).collect();
            let bookmark = format!("_Toc145_{bookmarks}");
            bookmarks += 1;
            p.bookmarks.push(bookmark.clone());
            let label = (p.list_label.clone(), p.list_label_suff);
            entries.push((level, bookmark, label, text.trim().to_string()));
        }

        let sp = &sections[s].properties;
        let text_width = sp.page_width - sp.margin_left - sp.margin_right;
        let tab_pos = (text_width * 20.0).round() as i32 - 10;
        let mut xmls: Vec<String> = entries
            .iter()
            .map(|(level, bookmark, (label, suff), text)| {
                // A table of figures styles every entry "table of figures",
                // whatever its level; a contents table "toc N". Without the
                // style Word's stock definition applies: 24pt in (issue #146,
                // Windows Word 16.0.20527), 11pt × (N − 1) (unprobed).
                let (name, stock_indent) = if spec.figures {
                    ("table of figures".to_string(), 480)
                } else {
                    (format!("toc {level}"), 220 * (*level as i32 - 1))
                };
                let style_id =
                    names.iter().find(|(_, n)| n.eq_ignore_ascii_case(&name)).map(|(id, _)| id);
                let mut ppr = match style_id {
                    Some(id) => format!(r#"<w:pStyle w:val="{}"/>"#, xml_text(id)),
                    None if stock_indent > 0 => format!(r#"<w:ind w:left="{stock_indent}"/>"#),
                    None => String::new(),
                };
                let mut body = String::new();
                if !label.is_empty() {
                    let after = match suff {
                        LabelSuffix::Tab => "</w:t></w:r><w:r><w:tab/></w:r>",
                        LabelSuffix::Space => " </w:t></w:r>",
                        LabelSuffix::Nothing => "</w:t></w:r>",
                    };
                    body += &format!(r#"<w:r><w:t xml:space="preserve">{}{after}"#, xml_text(label));
                }
                body += &format!(r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#, xml_text(text));
                if spec.page_numbers {
                    ppr += &format!(r#"<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{tab_pos}"/></w:tabs>"#);
                    body += &format!(
                        r#"<w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF {bookmark} \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                    );
                }
                format!(r#"<w:p xmlns:w="{WML_NS}"><w:pPr>{ppr}</w:pPr>{body}</w:p>"#)
            })
            .collect();
        if xmls.is_empty() {
            xmls.push(format!(
                r#"<w:p xmlns:w="{WML_NS}"><w:r><w:t>No table of contents entries found.</w:t></w:r></w:p>"#
            ));
        }
        let opts = paragraph::ParagraphOptions {
            resolve_bookmarks: false,
            resolve_outline_level: false,
            resolve_drawings: false,
            collect_extra_textboxes: false,
            style_num_id: None,
            style_num_ilvl: None,
        };
        let mut generated: Vec<Block> = xmls
            .iter()
            .enumerate()
            .filter_map(|(i, xml)| Some((i, roxmltree::Document::parse(xml).ok()?)))
            .map(|(i, doc)| {
                ctx.fields = Default::default();
                let mut lists = numbering::ListCounters::default();
                let mut entry =
                    paragraph::build_paragraph(doc.root_element(), ctx, &mut lists, &opts);
                if entries.get(i).is_some_and(|(_, _, (label, suff), _)| {
                    !label.is_empty() && *suff == LabelSuffix::Tab
                }) {
                    add_toc_label_stop(&mut entry, ctx.styles.defaults.fonts);
                }
                Block::Paragraph(entry)
            })
            .collect();
        if let Some(Block::Paragraph(first)) = generated.first_mut() {
            first.starts_toc_field = true;
        }
        sections[s].blocks.splice(b..b, generated);
    }
}

/// The left tab stop Word sets between an entry's list label and its text: the
/// first multiple of 11pt past the label's end and another 11pt (issue #206,
/// Windows Word 16.0.20625: "Chapter 1" at 12pt → 66pt, "1.1" indented 18pt →
/// 55pt; the stops saved in the corpus agree: "1.1" at 11pt → 44pt).
/// ponytail: entries saved by some older Words step by the Normal style's size
/// (12pt → 24, 48pt) instead; a "toc N" style with a left stop past the label
/// keeps it, unprobed.
fn add_toc_label_stop(
    entry: &mut crate::model::Paragraph,
    fonts: Option<&crate::fonts::FontIndex>,
) {
    const STEP: f32 = 11.0;
    let label_w: f32 = (entry.runs.iter().take_while(|r| !r.is_tab))
        .map(|r| {
            let text = if r.caps || r.small_caps {
                r.text.to_uppercase()
            } else {
                r.text.clone()
            };
            crate::fonts::text_width_em(fonts, &r.font_name, r.bold, r.italic, &text)
                .unwrap_or(0.5 * text.chars().count() as f32)
                * r.font_size
        })
        .sum();
    let end = entry.indent_left + entry.indent_first_line - entry.indent_hanging + label_w;
    if (entry.tab_stops.iter()).any(|t| t.alignment == TabAlignment::Left && t.position > end) {
        return;
    }
    let position = STEP * (((end + STEP) / STEP).floor() + 1.0);
    entry.tab_stops.push(TabStop {
        position,
        alignment: TabAlignment::Left,
        leader: None,
    });
    entry
        .tab_stops
        .sort_by(|a, b| a.position.total_cmp(&b.position));
}

/// Every body paragraph, table cells included, in document order.
fn body_paragraphs<'a>(blocks: &'a mut [Block], out: &mut Vec<&'a mut crate::model::Paragraph>) {
    for block in blocks {
        match block {
            Block::Paragraph(p) => out.push(p),
            Block::Table(t) => {
                for cell in t.rows.iter_mut().flat_map(|r| r.cells.iter_mut()) {
                    body_paragraphs(&mut cell.content, out);
                }
            }
        }
    }
}

/// Each box of a linked chain shares the story its first box holds and
/// learns the text areas of the boxes before it, from which the renderer works
/// out the part it shows. A box alone in its chain (a standalone `wps:txbx`
/// with an id) keeps its story as an unlinked box. ponytail: body text boxes
/// only, not headers or groups.
pub(super) fn link_textbox_stories(doc: &mut Document) {
    let mut paras = Vec::new();
    for section in &mut doc.sections {
        body_paragraphs(&mut section.blocks, &mut paras);
    }
    let mut boxes: Vec<(u32, u32, &mut crate::model::Textbox)> = paras
        .into_iter()
        .flat_map(|p| p.textboxes.iter_mut())
        .filter_map(|tb| Some((tb.link.as_ref()?.id, tb.link.as_ref()?.seq, tb)))
        .collect();
    boxes.sort_by_key(|&(id, seq, _)| (id, seq));
    for chain in boxes.chunk_by_mut(|a, b| a.0 == b.0) {
        if let [(_, _, tb)] = chain {
            tb.link = None;
            continue;
        }
        let story = std::sync::Arc::new(std::mem::take(&mut chain[0].2.paragraphs));
        let tables = std::sync::Arc::new(std::mem::take(&mut chain[0].2.tables));
        let mut before = Vec::new();
        for (_, _, tb) in chain.iter_mut() {
            let area = tb.text_area(tb.height_pt);
            if let Some(link) = &mut tb.link {
                link.story = story.clone();
                link.tables = tables.clone();
                link.before = before.clone();
                link.continues = true;
            }
            before.push(area);
        }
        if let Some(link) = chain.last_mut().and_then(|(_, _, tb)| tb.link.as_mut()) {
            link.continues = false;
        }
    }
}

/// Body STYLEREF fields show the nearest paragraph in the named style before
/// the field, else the first one after it (§17.16.5.59). Word updates them on
/// export, so the cached text is stale (issue #142: the body copy of a header's
/// STYLEREF kept "Heading pending"). Headers resolve theirs per page instead.
pub(super) fn resolve_body_stylerefs(doc: &mut Document) {
    use crate::model::{FieldCode, styleref_key};
    let names = std::mem::take(&mut doc.style_id_to_name);
    let mut paras = Vec::new();
    for section in &mut doc.sections {
        body_paragraphs(&mut section.blocks, &mut paras);
    }
    // Per paragraph, the keys it defines (paragraph style and character
    // styles, by id and by name) and their values.
    let defined: Vec<Vec<(String, String)>> = paras
        .iter()
        .map(|p| {
            let mut defs = Vec::new();
            let mut define = |id: &str, text: String| {
                for name in std::iter::once(id).chain(names.get(id).map(String::as_str)) {
                    for (form, value) in p.styleref_values(&text) {
                        defs.push((styleref_key(name, form), value.to_string()));
                    }
                }
            };
            if let Some(sid) = &p.style_id {
                let text: String = p.runs.iter().map(|r| r.text.as_str()).collect();
                if !text.is_empty() {
                    define(sid, text);
                }
            }
            for group in p.runs.chunk_by(|a, b| a.char_style_id == b.char_style_id) {
                if let Some(csid) = &group[0].char_style_id {
                    let text: String = group.iter().map(|r| r.text.as_str()).collect();
                    if !text.is_empty() {
                        define(csid, text);
                    }
                }
            }
            defs
        })
        .collect();
    let lookup = |key: &str, at: usize| {
        let before = (0..at).rev();
        let after = at + 1..defined.len();
        before.chain(after).find_map(|i| {
            defined[i]
                .iter()
                .find(|(k, _)| k == key)
                .map(|(_, v)| v.clone())
        })
    };
    for (i, p) in paras.iter_mut().enumerate() {
        for run in &mut p.runs {
            if let Some(FieldCode::StyleRef { name, form }) = run.field_code.clone()
                && let Some(text) = lookup(&styleref_key(&name, form), i)
            {
                run.text = text;
            }
        }
        // Results that nothing changes after this.
        let is_final = |r: &Run| {
            matches!(
                r.field_code,
                Some(FieldCode::StyleRef { .. } | FieldCode::Seq { .. } | FieldCode::If(_))
            )
        };
        if p.runs.iter().any(is_final) {
            let split = |r: Run| {
                if is_final(&r) {
                    runs::split_field_result(r)
                } else {
                    vec![r]
                }
            };
            p.runs = std::mem::take(&mut p.runs)
                .into_iter()
                .flat_map(split)
                .collect();
        }
    }
    doc.style_id_to_name = names;
}

#[cfg(test)]
mod tests {
    #[test]
    fn toc_label_stop_is_past_the_label_and_a_step() {
        use crate::model::{Paragraph, Run, TabAlignment};
        // Without fonts a character counts half an em, 6pt here.
        let stop = |label: &str, indent_left: f32| {
            let run = |text: &str, is_tab| Run {
                text: text.into(),
                is_tab,
                font_size: 12.0,
                ..Run::default()
            };
            let mut entry = Paragraph {
                runs: vec![run(label, false), run("", true), run("Title", false)],
                indent_left,
                ..Paragraph::default()
            };
            super::add_toc_label_stop(&mut entry, None);
            assert_eq!(entry.tab_stops.len(), 1);
            assert_eq!(entry.tab_stops[0].alignment, TabAlignment::Left);
            entry.tab_stops[0].position
        };
        assert_eq!(stop("1", 0.0), 22.0);
        assert_eq!(stop("1.1", 18.0), 55.0);
        assert_eq!(stop("Chapter 1", 0.0), 66.0);
        // Exactly a step past the label is not past it.
        assert_eq!(stop("1", 5.0), 33.0);
    }

    #[test]
    fn toc_spec_reads_its_switches() {
        let spec = super::TocSpec::parse(r#" TOC \o "1-3" \h \z \u "#);
        assert_eq!((spec.outline, spec.page_numbers), (Some(1..=3), true));
        let spec = super::TocSpec::parse(r#" TOC \t "Figure Caption,1,Table Caption,2" \n "#);
        let styles = [
            ("Figure Caption".to_string(), 1),
            ("Table Caption".to_string(), 2),
        ];
        assert_eq!(spec.styles, styles);
        assert!(!spec.page_numbers && spec.outline.is_none());
        let spec = super::TocSpec::parse(r#" TOC \c "Figure" "#);
        assert_eq!(spec.seq.as_deref(), Some("Figure"));
        assert!(spec.figures);
        assert!(super::TocSpec::parse(r#" TOC \t "Figure Caption,1" \h \z \c "#).figures);
        let spec = super::TocSpec::parse(" TOC \\h ");
        assert_eq!(spec.outline, Some(1..=3));
        assert!(!spec.figures);
    }
}
