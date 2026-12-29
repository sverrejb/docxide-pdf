use std::collections::HashMap;

use super::canvas::Content;
use pdf_writer::{Name, Str};

use crate::fonts::FontEntry;
use crate::model::{
    Alignment, Block, CellMargins, CellVAlign, HorizontalPosition, Paragraph, SectionProperties,
    Span, Table, TableAlignment, TableRow, TextDirection, UNSTYLED_SIDE_MARGIN, VMerge,
};

use super::cell_draw::{
    RuleGrid, beside_float_geometry, cell_label_alignment_offset, clip_fixed_cell_pictures,
    draw_border, draw_cell_borders, draw_cell_float, draw_cell_label, draw_cell_paragraph_bottom,
    draw_cell_paragraph_shading, draw_cell_shading, left_is_neighbours_right,
    render_cell_inline_image, render_simple_textbox, valign_offset,
};
use super::color::fill_rgb;
use super::header_footer::effective_slot_top;

use super::layout::{
    LinkAnnotation, LinkTagger, RenderOpts, encode_text_for_pdf, render_paragraph_lines,
};
use super::table_columns::{
    apply_table_width, auto_fit_columns, autofit_min_widths, cell_span_width, cell_x_offset,
    fixed_columns, min_content_widths, squeeze_floor_widths, squeeze_to_width,
};
use super::table_layout::{
    CellContentItem, CellFloatingImageLayout, CellLayout, CellParagraphLayout, HfSubstitution,
    RowLayout, compute_row_layouts, para_block_height,
};
use super::table_split::{
    CELL_START, CellCursor, Chunk, RowPiece, chunk_space_before, compute_merge_spans,
    continues_whole, cursor_chunks, find_cell_split, first_chunk_height, item_chunk_height,
    partial_cell_height, partial_row_height, row_pieces, skip_finished_row,
};
use super::tagging::{CellTagger, TableTags, Tags};
use super::{CellGuard, RenderContext, TableOrigin};

/// The page's behind-text layer when a table draws into the body: its cells'
/// behind-text drawings go there instead of in place.
type BehindLayer<'a> = Option<&'a mut Vec<(u32, Content)>>;

fn para_has_visible_content(para: &CellParagraphLayout) -> bool {
    !para.list_label.is_empty()
        || para.lines.iter().any(|l| !l.is_blank())
        || !para.floating_images.is_empty()
        || para.image_name.is_some()
        || para.has_textboxes
        || para.has_connectors
}

/// Total content height including trailing space_after, matching Word's vAlign calculation.
fn cell_content_h_for_valign(items: &[CellContentItem]) -> f32 {
    let mut h: f32 = 0.0;
    let mut floating_extent: f32 = 0.0;
    for item in items {
        match item {
            CellContentItem::Paragraph(p) => {
                h += p.space_before;
                // Anchored pictures do not enlarge an automatic row, but Word
                // includes their lower edge when distributing vAlign space.
                for fi in &p.floating_images {
                    floating_extent = floating_extent.max(h + fi.v_offset + fi.display_height);
                }
                h += para_block_height(p);
            }
            nested @ CellContentItem::NestedTable { .. } => h += nested.height(),
        }
    }
    // Word includes the last paragraph's space_after in the content block height
    // used for vertical alignment, so bottom/center-aligned cells position correctly.
    if let Some(CellContentItem::Paragraph(last_para)) = items.last() {
        h += last_para.space_after;
    }
    h.max(floating_extent)
}

fn cell_has_visible_content<'a>(items: impl IntoIterator<Item = &'a CellContentItem>) -> bool {
    items.into_iter().any(|item| match item {
        CellContentItem::Paragraph(p) => para_has_visible_content(p),
        CellContentItem::NestedTable { rows, .. } => rows.iter().any(|r| r.height > 0.0),
    })
}

/// Column span to tag a cell with. A row that starts late (`w:gridBefore`)
/// lends the skipped columns to its first cell and one that stops short
/// (`w:gridAfter`) the rest to its last cell, so every TR spans the table's
/// columns (PDF/UA 7.2-42/43).
fn row_tag_span(
    row: &TableRow,
    ci: usize,
    span: usize,
    grid_cols: usize,
    grid_col_after: usize,
) -> i32 {
    let lead = if ci == 0 { row.grid_before } else { 0 };
    let span = if ci + 1 == row.cells.len() {
        span + grid_cols.saturating_sub(grid_col_after)
    } else {
        span
    };
    (lead + span) as i32
}

/// The list label of a tagged cell list item goes in its Lbl, the rest of the
/// paragraph in its LBody.
fn draw_tagged_cell_label(
    content: &mut Content,
    tagger: &mut Option<CellTagger<'_>>,
    nodes: Option<(Option<usize>, usize)>,
    para: &CellParagraphLayout,
    label_x: f32,
    baseline_y: f32,
    fonts: &HashMap<String, FontEntry>,
    page_width: f32,
) {
    match (tagger.as_mut(), nodes) {
        (Some(t), Some((Some(label), body))) => {
            t.switch(content, label);
            draw_cell_label(content, para, label_x, baseline_y, fonts, page_width);
            t.switch(content, body);
        }
        _ => draw_cell_label(content, para, label_x, baseline_y, fonts, page_width),
    }
}

/// Links and footnote references in a tagged cell paragraph nest in its P.
fn cell_link_tagger<'a>(
    tagger: &'a mut Option<CellTagger<'_>>,
    para: Option<usize>,
) -> Option<LinkTagger<'a>> {
    let t = tagger.as_mut()?;
    Some(LinkTagger::new(&mut *t.tags, t.page, para?))
}

fn end_cell_tag(content: &mut Content, tagger: &Option<CellTagger<'_>>) {
    if tagger.is_some() {
        Tags::end(content);
    }
}

/// The content of a cell from `start` to `end`. `whole` cells also draw
/// their anchored shapes, layer their pictures by relativeHeight and clip
/// their text to the cell's edges; a split row's pieces never did.
fn render_cell_content(
    content: &mut Content,
    items: &[CellContentItem],
    // The cell's source blocks: compute_row_layouts lays out one item per
    // block, so item `i` came from block `i`.
    blocks: &[Block],
    start: &CellCursor,
    end: &CellCursor,
    cell_x: f32,
    col_w: f32,
    cursor_y_start: f32,
    // vAlign centering shift already folded into cursor_y_start. Word anchors
    // paragraph-relative floats to the cell's content top, unaffected by the
    // vAlign redistribution, so float anchors add this back.
    valign_off: f32,
    cm: &CellMargins,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    mut tagger: Option<CellTagger<'_>>,
    hf_sub: Option<&HfSubstitution>,
    mut behind: BehindLayer<'_>,
    floor: f32,
    whole: bool,
    // The cell's box (x, y, w, h): Word clips its inline pictures' effects to
    // the cell rather than to their paragraph (`line_render::effects_band`).
    cell_box: Option<(f32, f32, f32, f32)>,
    // The row's height is exact: what the cell's text and nested tables draw
    // past its box is cut off (`exact_row_clip`).
    exact_row: bool,
) {
    let exact_row_clip = cell_box.filter(|_| exact_row);
    let mut cursor_y = cursor_y_start;
    let mut reanchor_shift = 0.0;
    let sheet = cell_sheet(&tagger, hf_sub, ctx);
    // Word clips cell text at the cell's horizontal edges, even when a
    // negative paragraph indent puts a glyph outside it. Keep this around
    // inline text/labels only: anchored shapes and nested floating tables
    // have their own drawing bounds.
    let page_h = ctx
        .sections
        .iter()
        .map(|s| s.properties.page_height)
        .fold(cursor_y_start.max(0.0), f32::max);

    for chunk in cursor_chunks(items, start, end) {
        let (pi, l0, l1) = (chunk.item, chunk.l0, chunk.l1);
        match &items[pi] {
            CellContentItem::Paragraph(para) => {
                let source_para = match blocks.get(pi) {
                    Some(Block::Paragraph(p)) => Some(p),
                    _ => None,
                };
                let bookmarks = source_para.map_or(&[][..], |p| &p.bookmarks[..]);
                let sb = chunk_space_before(&items[pi], pi, start);

                // Word tags every cell paragraph, empty ones included.
                let cell_nodes = tagger.as_mut().map(|t| {
                    let labelled = !para.list_label.is_empty();
                    t.begin(content, pi, para.list_item, labelled, para.tag_kind())
                });
                let cell_para = cell_nodes.map(|(_, body)| body);
                let para_top = cursor_y;
                if let Some(src) = source_para {
                    let h = if para.lines.is_empty() {
                        para_block_height(para)
                    } else {
                        let l1 = l1.unwrap_or(para.lines.len());
                        super::table_layout::cell_lines_h(para, l0..l1)
                    };
                    // The gap after an equally shaded paragraph of the same
                    // group is shaded too, as in the body (Word online probe
                    // 2026-12-05: 6pt and 12pt gaps between yellow cell
                    // paragraphs leave no white band).
                    let joins_above = l0 == 0
                        && pi > 0
                        && matches!(blocks.get(pi - 1), Some(Block::Paragraph(pp))
                            if pp.shading == src.shading
                                && super::helpers::joins_border_group(pp, src));
                    let (top, h) = if joins_above {
                        (cursor_y, h + sb)
                    } else {
                        (cursor_y - sb, h)
                    };
                    draw_cell_paragraph_shading(content, src, cell_x, col_w, cm, top, h);
                }
                if !para_has_visible_content(para) {
                    cursor_y -= sb + para_block_height(para);
                    // A VML horizontal rule (o:hr) rides an otherwise empty
                    // paragraph, in cells as in the body (advocacy's story
                    // separators).
                    if whole
                        && let Some(p) = source_para
                        && let Some(hr) = &p.horizontal_rule
                    {
                        super::helpers::draw_horizontal_rule(
                            content,
                            p,
                            hr,
                            cell_x + cm.left,
                            col_w - cm.left - cm.right,
                            cursor_y,
                        );
                    }
                    draw_cell_paragraph_bottom(content, para, cell_x, col_w, cm, cursor_y);
                    super::bookmarks::mark(links, bookmarks, para_top, cursor_y);
                    end_cell_tag(content, &tagger);
                    continue;
                }

                cursor_y -= sb;
                // Word anchors paragraph-relative floats to the cell's content
                // top, unaffected by vAlign (see `valign_off`).
                let float_y = cursor_y + valign_off;

                // Word stacks anchored objects by relativeHeight: a picture
                // above the paragraph's connectors/textboxes must paint after
                // them (annotation #241: an opaque label cutting a vertical
                // arrow). Everything else keeps the picture-before-text order.
                let shape_z = source_para.filter(|_| whole).and_then(|p| {
                    p.connectors
                        .iter()
                        .map(|c| c.z_index)
                        .chain(p.textboxes.iter().map(|t| t.z_index))
                        .max()
                });
                let layered = whole && behind.is_some();
                let above_shapes = |fi: &&CellFloatingImageLayout| {
                    !(layered && fi.behind_doc) && shape_z.is_some_and(|z| fi.z_index > z)
                };
                // Anchored pictures and the list label belong to the
                // paragraph's first line; a continuation chunk has neither.
                if l0 == 0 {
                    // Tag the behind layer first, preserving the cell's reading
                    // order even when a front picture comes first in the paragraph.
                    let behind_floats = para
                        .floating_images
                        .iter()
                        .filter(|fi| layered && fi.behind_doc);
                    let front_floats = para
                        .floating_images
                        .iter()
                        .filter(|fi| !(layered && fi.behind_doc) && !above_shapes(fi));
                    for fi in behind_floats.chain(front_floats) {
                        place_cell_float(
                            content,
                            &mut behind,
                            &mut tagger,
                            cell_para,
                            fi,
                            cell_x,
                            float_y,
                            sheet,
                        );
                    }
                }

                if let Some(ref img_name) = para.image_name {
                    for fi in para.floating_images.iter().filter(above_shapes) {
                        cell_figure(content, &mut tagger, cell_para, fi.tagging(), |c| {
                            draw_cell_float(c, fi, cell_x, float_y, sheet)
                        });
                    }
                    // The paragraph's P stays empty and the picture follows
                    // it as a Figure, as in the body.
                    let picture = (para.image_alt.as_deref(), para.image_decorative);
                    cursor_y -= cell_figure(content, &mut tagger, None, picture, |c| {
                        render_cell_inline_image(
                            c, para, img_name, cell_x, col_w, cursor_y, cm, cell_box,
                        )
                    });
                    cursor_y -= para.bottom_band.1;
                    draw_cell_paragraph_bottom(content, para, cell_x, col_w, cm, cursor_y);
                    super::bookmarks::mark(links, bookmarks, para_top, cursor_y);
                    continue;
                }

                if whole {
                    let (clip_y, clip_h) = exact_row_clip.map_or((0.0, page_h), |b| (b.1, b.3));
                    content.save_state();
                    content
                        .rect(cell_x, clip_y, col_w, clip_h)
                        .clip_nonzero()
                        .end_path();
                }
                let text_x = cell_x + cm.left + para.indent_left + para.float_indent_left;
                // Must match the wrap width in table_layout.rs (incl. indent_right),
                // or centered text shifts right and justify overshoots the border.
                let text_w = (col_w
                    - cm.left
                    - cm.right
                    - para.indent_left
                    - para.indent_right
                    - para.float_indent_left)
                    .max(0.0);
                let baseline_y = cursor_y - para.font_size * para.ascender_ratio;
                if l0 == 0 && !para.list_label.is_empty() {
                    let label_x = cell_x + cm.left + para.indent_left - para.indent_hanging
                        + para.indent_first_line
                        + cell_label_alignment_offset(para, col_w - cm.left - cm.right);
                    draw_tagged_cell_label(
                        content,
                        &mut tagger,
                        cell_nodes,
                        para,
                        label_x,
                        baseline_y,
                        ctx.fonts,
                        ctx.page_width.get(),
                    );
                }

                let l1 = l1.unwrap_or(para.lines.len());
                let lines_h = super::table_layout::cell_lines_h(para, l0..l1);
                let picture_clip =
                    clip_fixed_cell_pictures(content, para, cell_x, col_w, cursor_y, lines_h);
                render_paragraph_lines(
                    content,
                    &para.lines[l0..l1],
                    &para.alignment,
                    text_x,
                    para.indent_left,
                    text_w,
                    baseline_y,
                    para.line_h,
                    para.picture_metrics(),
                    para.lines.len(),
                    links,
                    para.text_hanging,
                    ctx.fonts,
                    gradient_specs,
                    change_bars,
                    RenderOpts {
                        first_line_index: l0,
                        line_geometry: beside_float_geometry(para, text_x, text_w).as_deref(),
                        comment_anchors: Some(&mut ctx.cell_comment_anchors.borrow_mut()),
                        link_tags: cell_link_tagger(&mut tagger, cell_para),
                        line_grid: para.line_grid.map(|g| super::layout::LineGrid {
                            page_height: ctx.page_height.get(),
                            ..g
                        }),
                        exact_line: para.exact_line,
                        page_width: ctx.page_width.get(),
                        effects_band: cell_box,
                        ..Default::default()
                    },
                );
                if picture_clip {
                    content.restore_state();
                }
                if whole {
                    content.restore_state();
                }
                end_cell_tag(content, &tagger);

                cursor_y -= if para.lines.is_empty() {
                    para_block_height(para)
                } else {
                    lines_h
                };
                if l1 == para.lines.len() {
                    draw_cell_paragraph_bottom(content, para, cell_x, col_w, cm, cursor_y);
                }
                super::bookmarks::mark(links, bookmarks, para_top, cursor_y);

                if whole && let Some(src) = source_para {
                    render_cell_floating_shapes(
                        content,
                        src,
                        cell_x,
                        col_w,
                        cm.left,
                        cell_shape_top(para_top, sb, para.continuation_space_before) + valign_off,
                        ctx,
                        gradient_specs,
                        change_bars,
                        links,
                        &mut tagger,
                        hf_sub,
                        behind.as_deref_mut(),
                    );
                }
                for fi in para.floating_images.iter().filter(above_shapes) {
                    cell_figure(content, &mut tagger, None, fi.tagging(), |c| {
                        draw_cell_float(c, fi, cell_x, float_y, sheet)
                    });
                }
            }
            CellContentItem::NestedTable {
                col_widths,
                rows,
                space_before,
                floating_offset,
                floating_x_offset,
                bottom_band,
            } => {
                if let Some(Block::Table(table)) = blocks.get(pi) {
                    let saved_y = cursor_y;
                    let drop_anchor = continues_whole(&chunk, start);
                    if chunk.l0 == 0 && chunk.from.is_empty() {
                        let gap = if let Some(offset) = floating_offset {
                            super::table_split::floating_anchor_gap(
                                *space_before,
                                *offset,
                                floating_x_offset.is_some(),
                                drop_anchor,
                                &mut reanchor_shift,
                            )
                        } else if drop_anchor {
                            0.0
                        } else {
                            *space_before
                        };
                        cursor_y -= gap;
                    }
                    if let Some((x, y, w, h)) = exact_row_clip {
                        content.save_state();
                        content.rect(x, y, w, h).clip_nonzero().end_path();
                    }
                    render_nested_table(
                        table,
                        content,
                        cell_x
                            + cm.left
                            + if drop_anchor {
                                0.0
                            } else {
                                floating_x_offset.unwrap_or(0.0)
                            },
                        col_w - cm.left - cm.right,
                        floating_offset.map(|_| cm),
                        &mut cursor_y,
                        ctx,
                        gradient_specs,
                        change_bars,
                        links,
                        &mut tagger,
                        (col_widths, rows),
                        &chunk,
                        behind.as_deref_mut(),
                        floor,
                    );
                    if exact_row_clip.is_some() {
                        content.restore_state();
                    }
                    if floating_offset.is_some() {
                        cursor_y = saved_y;
                    } else if chunk.l1.is_none() && chunk.to.is_empty() {
                        cursor_y -= bottom_band;
                    }
                } else {
                    cursor_y -= item_chunk_height(&items[pi], &chunk, start, cursor_y - floor);
                }
            }
        }
    }
}

/// Draw a picture in a cell as a Figure inside the cell element, as Word tags
/// one (an artifact when decorative), then go back into the cell paragraph
/// `resume` while it is still open.
fn cell_figure<R>(
    content: &mut Content,
    tagger: &mut Option<CellTagger<'_>>,
    resume: Option<usize>,
    (alt, decorative): (Option<&str>, bool),
    draw: impl FnOnce(&mut Content) -> R,
) -> R {
    let Some(t) = tagger.as_mut() else {
        return draw(content);
    };
    if decorative {
        Tags::end(content);
    } else {
        let figure = t.figure(alt);
        t.switch(content, figure);
    }
    let drawn = draw(content);
    match resume {
        Some(para) => t.switch(content, para),
        None => Tags::end(content),
    }
    drawn
}

/// `RenderContext::sheet` of the page a cell is drawn on. Only tagged cells
/// know their page: header and footer tables place inside and outside as on
/// the first page.
/// Header and footer cells are untagged: their sheet comes with the page's
/// field values instead.
fn cell_sheet(
    tagger: &Option<CellTagger<'_>>,
    hf_sub: Option<&HfSubstitution>,
    ctx: &RenderContext,
) -> usize {
    match (tagger, hf_sub) {
        (Some(t), _) => ctx.sheet(t.page),
        (None, Some(sub)) => sub.sheet,
        (None, None) => ctx.sheet(0),
    }
}

/// A picture floating in a cell: a behind-text one drawn on its own for the
/// page's behind-text layer, any other in place.
#[allow(clippy::too_many_arguments)]
fn place_cell_float(
    content: &mut Content,
    behind: &mut BehindLayer<'_>,
    tagger: &mut Option<CellTagger<'_>>,
    cell_para: Option<usize>,
    fi: &CellFloatingImageLayout,
    cell_x: f32,
    para_y: f32,
    sheet: usize,
) {
    let draw = |c: &mut Content| draw_cell_float(c, fi, cell_x, para_y, sheet);
    match behind.as_deref_mut().filter(|_| fi.behind_doc) {
        Some(layer) => {
            let mut shape = super::tagging::artifact_content();
            cell_figure(&mut shape, tagger, None, fi.tagging(), draw);
            layer.push((fi.z_index, shape));
        }
        None => cell_figure(content, tagger, cell_para, fi.tagging(), draw),
    }
}

/// Where a cell paragraph's shapes hang from, `para_top` being the top of
/// the `gap` above its first line: above its own space before only, as in
/// the body (`ParaAnchor`). The part of the gap that is the previous
/// paragraph's space after stays above them (essential_records_questionnaire:
/// a line 10.25pt below a paragraph with 6pt before, after one with 6pt
/// after, lies 10.25pt below the line top in Word, at 173.94pt; counted from
/// the gap's top it was 6pt high).
fn cell_shape_top(para_top: f32, gap: f32, own_before: f32) -> f32 {
    para_top - gap + gap.min(own_before)
}

/// Left edge of a line shape `width` wide anchored in the cell `(x, width)`.
/// Like a picture's or a text box's, its margin or column offset counts from
/// where the cell's text starts, `text_inset` inside the cell
/// (essential_records_questionnaire: a 468pt line at column offset 0 in a
/// cell with 5.4pt padding runs 77.7..545.6pt in Word, from the cell's text
/// at 77.8pt and out past the table's right edge at 540pt).
fn cell_connector_x(
    pos: crate::model::HorizontalPosition,
    from: crate::model::HRelativeFrom,
    (cell_x, col_w): (f32, f32),
    text_inset: f32,
    width: f32,
) -> f32 {
    match pos {
        crate::model::HorizontalPosition::Offset(o)
            if from != crate::model::HRelativeFrom::Page =>
        {
            cell_x + text_inset + o
        }
        p => p.place(cell_x, col_w, width.into()),
    }
}

/// Render floating textboxes and connectors anchored to a cell paragraph.
fn render_cell_floating_shapes(
    content: &mut Content,
    para: &Paragraph,
    cell_x: f32,
    col_w: f32,
    text_inset: f32,
    para_top: f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    tagger: &mut Option<CellTagger<'_>>,
    hf_sub: Option<&HfSubstitution>,
    mut behind: BehindLayer<'_>,
) {
    use super::positioning::render_connector;

    let sheet = cell_sheet(tagger, hf_sub, ctx);
    // Positioned relative to the cell column origin and paragraph top.
    for conn in &para.connectors {
        let x = cell_connector_x(
            conn.h_position.on_page(sheet),
            conn.h_relative_from,
            (cell_x, col_w),
            text_inset,
            conn.width,
        );
        render_connector(
            conn,
            content,
            x,
            para_top
                - match conn.v_position {
                    crate::model::VerticalPosition::InGroup { y, .. } => y,
                    v => v.offset_or_zero(),
                },
        );
    }

    for tb in &para.textboxes {
        // An offset counts from where the cell's text starts, not its edge
        // (table probe 7, compat 14 and 15: a 6pt offset lands 6pt right of
        // the text for every margin and border width).
        let h_off = match tb.h_position {
            crate::model::HorizontalPosition::Offset(o) => text_inset + o,
            p => p.on_page(sheet).place(0.0, col_w, tb.h_span()),
        };
        let tb_x = cell_x + h_off;
        let tb_y_top = para_top - tb.v_offset_pt;
        let layer = behind.as_deref_mut().filter(|_| tb.behind_doc);
        let mut shape = layer.is_some().then(super::tagging::artifact_content);
        render_simple_textbox(
            shape.as_mut().unwrap_or(&mut *content),
            tb,
            tb_x,
            tb_y_top,
            ctx,
            gradient_specs,
            change_bars,
            links,
            tagger.as_mut(),
            hf_sub,
        );
        if let Some((layer, shape)) = layer.zip(shape) {
            layer.push((tb.z_index, shape));
        }
    }
}

/// Render a nested table inline within a parent cell at the given cursor position.
/// Render every row of `table` — cell backgrounds and content, then borders —
/// advancing `cursor_y`. Shared by nested and header/footer table rendering.
/// The tagger of cell `ci` (grid column `grid_col`, `span` wide) of `row`,
/// when the table is tagged.
fn cell_tagger<'a>(
    tag: Option<(&'a mut Tags, &'a mut TableTags, usize)>,
    row: &TableRow,
    row_idx: usize,
    ci: usize,
    span: usize,
    col_widths: &[f32],
    grid_col: usize,
) -> Option<CellTagger<'a>> {
    tag.map(|(tags, table, page)| CellTagger {
        tags,
        table,
        page,
        row: row_idx,
        cell: ci,
        col_span: row_tag_span(row, ci, span, col_widths.len(), grid_col + span),
    })
}

/// vAlign shift of a cell in a split row's first fragment. Word aligns what
/// the cell draws there within that fragment (a cut cell by its fitted lines,
/// a finished one as in an unsplit row) and starts every continuation at the
/// top (probes: bottom and centre cells cut after 11 one-line paragraphs
/// shift by their slack on page 1 and resume at page 2's top beside a longer
/// top-aligned cell).
fn first_fragment_valign_offset(
    v_align: CellVAlign,
    cell_layout: &CellLayout,
    end: &CellCursor,
    row_h: f32,
    room: f32,
) -> f32 {
    if v_align == CellVAlign::Top {
        return 0.0;
    }
    let cm = &cell_layout.cm;
    let content_h = if end.item >= cell_layout.items.len() {
        cell_content_h_for_valign(&cell_layout.items)
    } else {
        partial_cell_height(cell_layout, &CELL_START, end, room) - cm.top - cm.bottom
    };
    valign_offset(v_align, row_h - cm.top - cm.bottom, content_h)
}

/// A cell's content from its top margin down, shifted for vAlign; an empty
/// cell still gets its tagged empty paragraph.
fn render_cell_box(
    content: &mut Content,
    cell: &crate::model::TableCell,
    cell_layout: &CellLayout,
    cell_x: f32,
    row_top: f32,
    effective_h: f32,
    col_w: f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    tagger: Option<CellTagger<'_>>,
    hf_sub: Option<&HfSubstitution>,
    behind: BehindLayer<'_>,
    exact_row: bool,
) {
    if !cell_has_visible_content(&cell_layout.items) {
        if let Some(t) = tagger {
            t.empty_para(content);
        }
    } else if stacks_upright(cell) {
        render_vertical_cjk_cell(
            content,
            cell_layout,
            cell,
            cell_x,
            row_top,
            effective_h,
            col_w,
            &cell_layout.cm,
            ctx,
            tagger,
        );
    } else if cell_layout.text_direction != TextDirection::LrTb {
        render_turned_cell(
            content,
            cell,
            cell_layout,
            cell_x,
            row_top,
            effective_h,
            col_w,
            ctx,
            gradient_specs,
            change_bars,
            tagger,
            hf_sub,
        );
    } else {
        let ecm = &cell_layout.cm;
        let content_h = cell_content_h_for_valign(&cell_layout.items);
        let avail = effective_h - ecm.top - ecm.bottom;
        let v_offset = valign_offset(cell.v_align, avail, content_h);
        let cell_cursor_y = row_top - ecm.top - v_offset;
        render_cell_content(
            content,
            &cell_layout.items,
            &cell.content,
            &CELL_START,
            &CellCursor::at(cell_layout.items.len(), 0),
            cell_x,
            col_w,
            cell_cursor_y,
            v_offset,
            ecm,
            ctx,
            gradient_specs,
            change_bars,
            links,
            tagger,
            hf_sub,
            behind,
            f32::NEG_INFINITY,
            true,
            Some((cell_x, row_top - effective_h, col_w, effective_h)),
            exact_row,
        );
    }
}

/// The frame of a btLr cell: a matrix rotating 90° counter-clockwise that maps
/// a virtual upright cell (x from 0 along the row's height, y from 0 up to
/// the column's width) onto the physical cell, and the margins in that frame.
/// Lines then run bottom to top with their tops facing left, so the paragraph's
/// jc acts along the row's height and the cell's vAlign across the column, as
/// in Word (slovak_phd's header: "Semester" centred in its two merged rows).
fn bottom_to_top_frame(
    cell_x: f32,
    row_bottom: f32,
    col_w: f32,
    cm: &CellMargins,
) -> ([f32; 6], CellMargins) {
    let matrix = [0.0, 1.0, -1.0, 0.0, cell_x + col_w, row_bottom];
    let margins = CellMargins {
        top: cm.left,
        bottom: cm.right,
        left: cm.bottom,
        right: cm.top,
    };
    (matrix, margins)
}

/// The frame of a tbRl cell, `bottom_to_top_frame` turned the other way: 90°
/// clockwise, so lines run top to bottom with their tops facing right and
/// follow each other right to left. saudi_valuers_board_candidacy_form's
/// Arabic labels have the text matrix [0 -12 12 0] in Word's PDF.
fn top_to_bottom_frame(cell_x: f32, row_top: f32, cm: &CellMargins) -> ([f32; 6], CellMargins) {
    let matrix = [0.0, -1.0, 1.0, 0.0, cell_x, row_top];
    let margins = CellMargins {
        top: cm.right,
        bottom: cm.left,
        left: cm.top,
        right: cm.bottom,
    };
    (matrix, margins)
}

/// A tbRl cell whose text is East Asian: its characters stand upright, one
/// below the other. Any other text is turned with its line
/// (`top_to_bottom_frame`).
fn stacks_upright(cell: &crate::model::TableCell) -> bool {
    cell.text_direction == TextDirection::TbRl
        && cell
            .all_paragraphs()
            .iter()
            .flat_map(|p| &p.runs)
            .flat_map(|r| r.text.chars())
            .any(crate::docx::is_east_asian_char)
}

fn render_turned_cell(
    content: &mut Content,
    cell: &crate::model::TableCell,
    cell_layout: &CellLayout,
    cell_x: f32,
    row_top: f32,
    effective_h: f32,
    col_w: f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    tagger: Option<CellTagger<'_>>,
    hf_sub: Option<&HfSubstitution>,
) {
    let (matrix, ecm) = if cell_layout.text_direction == TextDirection::TbRl {
        top_to_bottom_frame(cell_x, row_top, &cell_layout.cm)
    } else {
        bottom_to_top_frame(cell_x, row_top - effective_h, col_w, &cell_layout.cm)
    };
    let content_h = cell_content_h_for_valign(&cell_layout.items);
    let v_offset = valign_offset(cell.v_align, col_w - ecm.top - ecm.bottom, content_h);
    content.save_state();
    // Word keeps a rotated cell's text inside the cell: a wrapped line past
    // the column's width is lost (slovak_phd's "(h/semester)").
    content
        .rect(cell_x, row_top - effective_h, col_w, effective_h)
        .clip_nonzero()
        .end_path();
    content.transform(matrix);
    // Link rectangles, bookmark positions and comment anchors would come out
    // in the rotated frame; dropped rather than placed wrongly.
    // ponytail: rotate them back if a document links from a btLr cell.
    let mut no_links = Vec::new();
    let anchors = ctx.cell_comment_anchors.borrow().len();
    let _frame = ctx.turned_frame();
    render_cell_content(
        content,
        &cell_layout.items,
        &cell.content,
        &CELL_START,
        &CellCursor::at(cell_layout.items.len(), 0),
        0.0,
        effective_h,
        col_w - ecm.top - v_offset,
        v_offset,
        &ecm,
        ctx,
        gradient_specs,
        change_bars,
        &mut no_links,
        tagger,
        hf_sub,
        None,
        f32::NEG_INFINITY,
        true,
        None,
        false,
    );
    ctx.cell_comment_anchors.borrow_mut().truncate(anchors);
    content.restore_state();
}

fn render_table_rows(
    table: &Table,
    row_layouts: &[RowLayout],
    col_widths: &[f32],
    table_left: f32,
    merge_spans: &HashMap<(usize, usize), f32>,
    content: &mut Content,
    cursor_y: &mut f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    // (tags, this table's structure, page) for a nested table in a tagged
    // cell; header/footer tables stay artifacts.
    mut tag: Option<(&mut Tags, &mut TableTags, usize)>,
    rows: std::ops::Range<usize>,
    hf_sub: Option<&HfSubstitution>,
    mut behind: BehindLayer<'_>,
    // The first row opens the page: a nested table continued in a split
    // cell (Word online probes 2026-12-05: its own top border, nil or 0.5pt,
    // with the whole band inside, as a body row at a page top).
    opens_page: bool,
) {
    for (ri, (row, layout)) in table
        .rows
        .iter()
        .zip(row_layouts.iter())
        .enumerate()
        .skip(rows.start)
        .take(rows.len())
    {
        let page_top = (opens_page && ri == rows.start).then_some(*cursor_y);
        if let Some(top) = page_top {
            let band = row
                .cells
                .iter()
                .map(|c| c.borders.page_top.band())
                .fold(0.0, f32::max);
            *cursor_y = top - (band - super::table_layout::row_half_bands(row).0);
        }
        let row_h = layout.height;
        let row_top = *cursor_y;
        let row_bottom = row_top - row_h;
        let bars_before = change_bars.mark();

        for (ci, ((grid_col, span, cell), cell_layout)) in
            row.grid_cells().zip(layout.cells.iter()).enumerate()
        {
            let col_w = cell_span_width(col_widths, grid_col, span);
            let cx = cell_x_offset(col_widths, table_left, grid_col);
            let tagger = cell_tagger(reborrow(&mut tag), row, ri, ci, span, col_widths, grid_col);

            if cell.v_merge == VMerge::Continue {
                if let Some(mut t) = tagger {
                    t.empty_cell();
                }
                continue;
            }

            let merge_extra = merge_spans.get(&(ri, grid_col)).copied().unwrap_or(0.0);
            let effective_h = row_h + merge_extra;

            draw_cell_shading(
                content,
                cell.shading,
                cell.hatch,
                &cell.borders,
                cx,
                row_top - effective_h,
                col_w,
                effective_h,
            );
            render_cell_box(
                content,
                cell,
                cell_layout,
                cx,
                row_top,
                effective_h,
                col_w,
                ctx,
                gradient_specs,
                change_bars,
                links,
                tagger,
                hf_sub,
                behind.as_deref_mut(),
                row.height_exact,
            );
        }

        let mut prev_right = None;
        for (grid_col, span, cell) in row.grid_cells() {
            let col_w = cell_span_width(col_widths, grid_col, span);
            let bx = cell_x_offset(col_widths, table_left, grid_col);

            if cell.v_merge == VMerge::Continue {
                prev_right = None;
                continue;
            }

            let merge_extra = merge_spans.get(&(ri, grid_col)).copied().unwrap_or(0.0);
            let effective_bottom = row_bottom - merge_extra;
            let top = match page_top {
                Some(top) => {
                    let edge = &cell.borders.page_top;
                    let y = top - edge.band() / 2.0;
                    draw_border(content, edge, rule_grid(ctx), bx, y, bx + col_w, y);
                    top
                }
                None => row_top,
            };

            draw_cell_borders(
                content,
                &cell.borders,
                rule_grid(ctx),
                bx,
                top,
                effective_bottom,
                col_w,
                ri == 0 && page_top.is_none(),
                true,
                !left_is_neighbours_right(prev_right, bx, &cell.borders.left),
            );
            prev_right = Some((bx + col_w, cell.borders.right));
        }

        change_bars.collapse_from(bars_before, row_bottom, row_top);

        *cursor_y = row_bottom;
    }
}

/// Reborrow a row renderer's tagging context for one more call.
fn reborrow<'a>(
    tag: &'a mut Option<(&mut Tags, &mut TableTags, usize)>,
) -> Option<(&'a mut Tags, &'a mut TableTags, usize)> {
    tag.as_mut().map(|(t, n, p)| (&mut **t, &mut **n, *p))
}

/// Makes the edge Word puts on its grid for `table` the table origin until
/// dropped (a nested, header or text box table draws in the middle of an
/// outer table, whose rules follow after): the `area_x` it is laid out
/// from, or its own `left` edge when Word 2013 layout centres or
/// right-aligns it. That edge then goes on the grid as it is, not as an
/// offset from the area's (japanese_land_development_sign_form: a margin at
/// 113.4 px and a centring offset of 160.6 put the edge at 274, not 113 + 161
/// less the half pixel the outer bands differ by;
/// usaf_sub_system_hazards_analysis: 230.4 + 4.1 is 235, not 230 + 4).
/// In that layout a right-to-left table counts from the right: its own right
/// edge, `width` on, or the area's, `area_right`
/// (saudi_valuers_board_candidacy_form: a centred table 1895.6 px wide that
/// ends 2137.4 px in has its rules on 2137 and 241, not on 242 and 2138;
/// autofit-cell-widths-spans: rules 0.5, 50.5 and 150.5pt left of an edge
/// 2154.4 px in are on 2152, 1952 and 1552, as from 2154, not on 2153, 1953
/// and 1553 as from the left margin's 284).
fn table_origin<'a>(
    ctx: &'a RenderContext,
    table: &Table,
    (area_x, area_right): (f32, f32),
    left: f32,
    width: f32,
) -> CellGuard<'a, TableOrigin> {
    use crate::model::HorizontalPosition as H;
    let aligned = match &table.position {
        Some(p) => matches!(p.h_position, H::AlignCenter | H::AlignRight),
        None => table.alignment != TableAlignment::Left,
    };
    let x = match (ctx.compat_mode >= 15, aligned, table.bidi_visual) {
        (true, true, true) => left + width,
        (true, true, false) => left,
        (true, false, true) => area_right,
        _ => area_x,
    };
    let origin = TableOrigin {
        x,
        rtl: table.bidi_visual,
    };
    CellGuard::set(&ctx.table_origin_x, origin)
}

/// What `draw_border` puts rules on the grid with: the page and the table origin.
fn rule_grid(ctx: &RenderContext) -> RuleGrid {
    (
        ctx.page_width.get(),
        ctx.page_height.get(),
        ctx.table_origin_x.get(),
    )
}

/// The origin of a table in `area_left`'s column: the page edge for one
/// floating against the page, which fits floating-table-stack's tblpX 1305
/// (the suite's only page-anchored float with column rules; unprobed).
fn area_origin(table: &Table, area_left: f32) -> f32 {
    match &table.position {
        Some(p) if p.h_anchor == "page" => 0.0,
        _ => area_left,
    }
}

/// The left grid line of a left-aligned nested `table` whose host cell's text
/// starts at `text_left`: its left border band is inside the cell in every
/// compatibility mode, the band's outer edge on the text start
/// (autofit-cell-widths-nested: a 0.5pt rule on pixels 287-288 of a cell
/// whose text starts at 287; its compat-14 sibling alike).
fn nested_left(table: &Table, text_left: f32) -> f32 {
    text_left + table.table_indent + table.left_band() / 2.0
}

/// Draw `chunk` of a nested table (all of it, or one page's piece of a row
/// split) from the cell layout's own `(col_widths, rows)`.
fn render_nested_table(
    table: &Table,
    content: &mut Content,
    available_x: f32,
    available_w: f32,
    // The host cell's margins when this table floats in it.
    floating_host: Option<&CellMargins>,
    cursor_y: &mut f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    // The parent cell's tagger: the nested table is tagged inside that cell.
    tagger: &mut Option<CellTagger<'_>>,
    (col_widths, row_layouts): (&[f32], &[RowLayout]),
    chunk: &Chunk,
    mut behind: BehindLayer<'_>,
    floor: f32,
) {
    let table_total_w: f32 = col_widths.iter().sum();
    // A margin/text-anchored float's centre or right position overrides jc.
    let anchored = table
        .position
        .as_ref()
        .filter(|p| p.h_anchor == "margin" && p.v_anchor == "text");
    let alignment = match anchored.map(|p| &p.h_position) {
        Some(crate::model::HorizontalPosition::AlignCenter) => TableAlignment::Center,
        Some(crate::model::HorizontalPosition::AlignRight) => TableAlignment::Right,
        _ => table.alignment,
    };
    // Word positions a fully over-wide, left-anchored nested float against
    // its host cell edge rather than adding the host's left padding, in
    // compat 14 as in 15 (wide-nested-float-edge-wide-m14-left-o108-*).
    let edge_shift = floating_host
        .filter(|m| {
            table.table_indent == 0.0
                && table_total_w > available_w + m.left + m.right
                && anchored.is_some_and(|p| {
                    matches!(p.h_position, crate::model::HorizontalPosition::Offset(x) if x == 0.0)
                })
        })
        .map_or(0.0, |m| m.left);
    // A positive tblpX moves it right of the cell's text start; a negative one
    // leaves it there (negative-x-nested-x142-* vs x-142-*).
    let x_offset = anchored.map_or(0.0, |p| match p.h_position {
        crate::model::HorizontalPosition::Offset(x) => x.max(0.0),
        _ => 0.0,
    });
    let span = match anchored {
        Some(_) => word2013_span(table, table_total_w, ctx.compat_mode),
        None => table_total_w.into(),
    };
    let table_left = match alignment {
        TableAlignment::Center => {
            HorizontalPosition::AlignCenter.place(available_x, available_w, span)
        }
        TableAlignment::Right => {
            HorizontalPosition::AlignRight.place(available_x, available_w, span)
        }
        TableAlignment::Left => nested_left(table, available_x + x_offset - edge_shift),
    };
    let area = (available_x, available_x + available_w);
    let _origin = table_origin(ctx, table, area, table_left, table_total_w);

    let merge_spans = compute_merge_spans(table, row_layouts);

    let mut tag = tagger.as_mut().map(|t| t.nested_table(table, chunk.item));
    let n_rows = table.rows.len().min(row_layouts.len());
    for piece in row_pieces(n_rows, chunk) {
        match piece {
            RowPiece::Rows(range) => render_table_rows(
                table,
                row_layouts,
                col_widths,
                table_left,
                &merge_spans,
                content,
                cursor_y,
                ctx,
                gradient_specs,
                change_bars,
                links,
                reborrow(&mut tag),
                range.clone(),
                None,
                behind.as_deref_mut(),
                chunk.from.is_empty() && chunk.l0 > 0 && range.start == chunk.l0,
            ),
            RowPiece::Partial { row, starts, ends } => {
                render_partial_row(
                    &table.rows[row],
                    &row_layouts[row],
                    col_widths,
                    table_left,
                    content,
                    cursor_y,
                    ctx,
                    gradient_specs,
                    change_bars,
                    links,
                    reborrow(&mut tag),
                    starts,
                    ends,
                    row,
                    behind.as_deref_mut(),
                    floor,
                    // A nested row continued from the page before opens the
                    // cell on this one with its own table's top border, the
                    // whole band inside (Word online probes 2026-12-05: a
                    // bordered nested table in a split cell, top nil and 0.5pt).
                    PageEdges {
                        page_top: starts.iter().any(|s| *s != CELL_START).then_some(*cursor_y),
                        ..PageEdges::default()
                    },
                );
            }
        }
    }
    if let Some((tags, nested, _)) = tag {
        nested.finish(tags);
    }
}

/// Note where the row's cell paragraphs land, so PAGEREFs and TOC links to
/// them follow the drawn table, not the pre-pass estimate (issue #166).
/// ponytail: every cell paragraph takes the row's top, also the ones a split
/// row carries to the next page.
fn note_cell_bookmarks(row: &TableRow, pb: &mut super::PageBuilder) {
    let pos = (pb.all_contents.len(), pb.slot_top);
    for p in row.cells.iter().flat_map(|c| c.all_paragraphs()) {
        for bm in &p.bookmarks {
            pb.cell_bookmarks.entry(bm.clone()).or_insert(pos);
        }
    }
}

/// A cell's bottom edge, held back until it is known whether the next row
/// shares the page.
pub(super) struct RowBottom {
    left: f32,
    right: f32,
    /// The row's bottom, where the edge is centred when the next row follows.
    y: f32,
    border: crate::model::CellBorder,
    /// The table's bottom border, drawn below the row's content edge
    /// (`y` plus the row's bottom half band) when the row ends the page.
    page_border: crate::model::CellBorder,
    content_edge: f32,
}

/// Draw the held-back bottom edges of the last table row: as they are when
/// the row drawn next shares its page, else as the table's bottom border on
/// the page the row ended.
fn settle_row_bottoms(pb: &mut super::PageBuilder, ctx: &RenderContext) {
    let Some((page, edges)) = pb.table_row_bottoms.take() else {
        return;
    };
    let grid = rule_grid(ctx);
    let same_page = page == pb.all_contents.len();
    let content = if same_page {
        &mut pb.content
    } else {
        &mut pb.all_contents[page]
    };
    for e in edges {
        if same_page {
            draw_border(content, &e.border, grid, e.left, e.y, e.right, e.y);
        } else {
            let y = e.content_edge - e.page_border.band() / 2.0;
            draw_border(content, &e.page_border, grid, e.left, y, e.right, y);
        }
    }
}

fn render_table_row(
    row: &TableRow,
    layout: &RowLayout,
    col_widths: &[f32],
    table_left: f32,
    pb: &mut super::PageBuilder,
    ctx: &RenderContext,
    row_idx: usize,
    merge_spans: &HashMap<(usize, usize), f32>,
) {
    settle_row_bottoms(pb, ctx);
    note_cell_bookmarks(row, pb);
    // A row that starts a page its table breaks across opens it with the
    // table's top border, the whole band inside the row.
    let page = pb.all_contents.len();
    // A header row repeated on a new page opens it the same way (Word online
    // probe 2026-12-05: a tblHeader row tops page 2 with the 1.5pt outer rule
    // band inside, its text 0.75pt below a row-0 half band).
    let page_top = ((row_idx > 0 || pb.repeating_header)
        && !pb.table_row_above.is_some_and(|(p, _, _)| p == page))
    .then_some(pb.slot_top);
    if let Some(top) = page_top {
        let band = row
            .cells
            .iter()
            .map(|c| c.borders.page_top.band())
            .fold(0.0, f32::max);
        pb.slot_top = top - (band - super::table_layout::row_half_bands(row).0);
    }
    let header_gap = repeated_header_gap(pb, row, ctx, false);
    pb.slot_top -= header_gap;
    let row_h = layout.height;
    let row_top = pb.slot_top;
    let row_bottom = row_top - row_h;
    let bottom_half_band = super::table_layout::row_half_bands(row).1;
    let bars_before = pb.change_bars.mark();

    for (ci, ((grid_col, span, cell), cell_layout)) in
        row.grid_cells().zip(layout.cells.iter()).enumerate()
    {
        let col_w = cell_span_width(col_widths, grid_col, span);
        let cell_x = cell_x_offset(col_widths, table_left, grid_col);
        // None while repeated header rows are drawn (render_header_rows).
        let page = pb.all_contents.len();
        let tagger = cell_tagger(
            pb.table_tags
                .as_mut()
                .map(|table| (&mut pb.tags, table, page)),
            row,
            row_idx,
            ci,
            span,
            col_widths,
            grid_col,
        );

        if cell.v_merge == VMerge::Continue {
            if let Some(mut t) = tagger {
                t.empty_cell();
            }
            continue;
        }

        let merge_extra = merge_spans
            .get(&(row_idx, grid_col))
            .copied()
            .unwrap_or(0.0);
        let effective_h = row_h + merge_extra;

        draw_cell_shading(
            &mut pb.content,
            cell.shading,
            cell.hatch,
            &cell.borders,
            cell_x,
            row_top - effective_h,
            col_w,
            effective_h,
        );

        // Repeated header rows are untagged artifacts: no link annotations.
        let mut no_links = Vec::new();
        let links = if tagger.is_some() {
            &mut pb.links
        } else {
            &mut no_links
        };
        render_cell_box(
            &mut pb.content,
            cell,
            cell_layout,
            cell_x,
            row_top,
            effective_h,
            col_w,
            ctx,
            &mut pb.gradient_specs,
            &mut pb.change_bars,
            links,
            tagger,
            None,
            Some(&mut pb.behind_shapes),
            row.height_exact,
        );
        if cell_has_visible_content(&cell_layout.items) {
            move_cell_comment_anchors(ctx, &mut pb.comment_anchors);
        }
    }

    // The edge this row shares with the row drawn just above it was resolved
    // into one border (`own_top` set) and stroked as that row's bottom. A
    // shaded cell strokes it again: its fill, painted after that row, covers
    // the line's antialiased edge (scottish_fundraising_awards_campaign).
    let page = pb.all_contents.len();
    let follows_row_above = row_idx > 0
        && pb
            .table_row_above
            .is_some_and(|(p, ri, y)| p == page && ri + 1 == row_idx && (y - row_top).abs() < 0.01);
    let mut prev_right = None;
    let mut bottoms = Vec::new();
    for (grid_col, span, cell) in row.grid_cells() {
        let col_w = cell_span_width(col_widths, grid_col, span);
        let bx = cell_x_offset(col_widths, table_left, grid_col);

        // Each row draws its slice of a vertically merged cell, so a span
        // that crosses a page break ends at the page bottom and resumes on
        // the next page (nabl's "Sl." column, pages 10-11).
        let span_below = merge_spans
            .get(&(row_idx, grid_col))
            .copied()
            .unwrap_or(0.0);
        // A merge that crosses the page break is closed at the new page's top.
        let draws_top = (cell.v_merge != VMerge::Continue || page_top.is_some())
            && header_gap == 0.0
            && !(follows_row_above
                && cell.borders.own_top.is_some()
                && cell.shading.is_none()
                && cell.hatch.is_none());
        let top = match page_top {
            Some(top) if draws_top => {
                let edge = &cell.borders.page_top;
                let y = top - edge.band() / 2.0;
                draw_border(&mut pb.content, edge, rule_grid(ctx), bx, y, bx + col_w, y);
                top
            }
            _ => row_top + header_gap,
        };
        draw_cell_borders(
            &mut pb.content,
            &cell.borders,
            rule_grid(ctx),
            bx,
            top,
            row_bottom,
            col_w,
            draws_top && page_top.is_none(),
            false,
            !left_is_neighbours_right(prev_right, bx, &cell.borders.left),
        );
        if span_below == 0.0 {
            bottoms.push(RowBottom {
                left: bx,
                right: bx + col_w,
                y: row_bottom,
                border: cell.borders.bottom,
                page_border: cell.borders.page_bottom,
                content_edge: row_bottom + bottom_half_band,
            });
        }
        prev_right = Some((bx + col_w, cell.borders.right));
    }
    pb.table_row_bottoms = Some((page, bottoms));
    pb.table_row_above = Some((page, row_idx, row_bottom));

    pb.change_bars
        .collapse_from(bars_before, row_bottom, row_top);

    pb.slot_top = row_bottom;
}

fn render_vertical_cjk_cell(
    content: &mut Content,
    cell_layout: &CellLayout,
    cell: &crate::model::TableCell,
    cell_x: f32,
    row_top: f32,
    row_h: f32,
    col_w: f32,
    cm: &CellMargins,
    ctx: &RenderContext,
    // Tags each paragraph as the cell's P, like a horizontal cell's.
    mut tagger: Option<CellTagger<'_>>,
) {
    let pdf_name_to_entry = super::fonts::by_pdf_name(ctx.fonts);

    let paras: Vec<&CellParagraphLayout> = cell_layout
        .items
        .iter()
        .filter_map(|item| match item {
            CellContentItem::Paragraph(p) => Some(p),
            _ => None,
        })
        .collect();
    let total_char_h: f32 = paras
        .iter()
        .flat_map(|p| &p.lines)
        .flat_map(|l| &l.chunks)
        .filter(|c| !c.text.is_empty())
        .map(|c| c.text.chars().count() as f32 * c.font_size)
        .sum();

    let avail_h = row_h - cm.top - cm.bottom;
    // In vertical text cells, paragraph jc controls vertical positioning
    let effective_v_align = if cell.v_align == CellVAlign::Top {
        match paras.first().map(|p| p.alignment) {
            Some(Alignment::Center) => CellVAlign::Center,
            Some(Alignment::Right) => CellVAlign::Bottom,
            _ => CellVAlign::Center,
        }
    } else {
        cell.v_align
    };
    let v_offset = valign_offset(effective_v_align, avail_h, total_char_h);

    let avail_w = col_w - cm.left - cm.right;
    let mut char_y = row_top - cm.top - v_offset;
    let mut char_buf = [0u8; 4];

    for (item, content_item) in cell_layout.items.iter().enumerate() {
        let CellContentItem::Paragraph(para) = content_item else {
            continue;
        };
        let nodes = tagger
            .as_mut()
            .map(|t| t.begin(content, item, para.list_item, false, para.tag_kind()));
        let mut link_tags = cell_link_tagger(&mut tagger, nodes.map(|(_, body)| body));
        for line in &para.lines {
            for chunk in &line.chunks {
                if chunk.text.is_empty() {
                    continue;
                }
                let fs = chunk.font_size;
                let entry = pdf_name_to_entry.get(chunk.pdf_font.as_str());
                let ascender_ratio = entry.and_then(|e| e.ascender_ratio).unwrap_or(0.75);
                let widths = entry.and_then(|e| e.char_widths_1000.as_ref());

                if let Some(c) = chunk.color {
                    fill_rgb(content, c);
                }

                let boundary_space = chunk.boundary_space(entry.copied());
                content.begin_text();
                // ponytail: no link annotations in vertical text, so no Link
                // elements either; add both if a document has one
                if let Some(lt) = link_tags.as_mut() {
                    lt.chunk(
                        content,
                        chunk,
                        entry.copied(),
                        None,
                        boundary_space,
                        &mut |_| {},
                    );
                }
                content.set_font(Name(chunk.pdf_font.as_bytes()), fs);

                let mut td_x = 0.0f32;
                let mut td_y = 0.0f32;
                for ch in chunk.text.chars() {
                    let baseline_y = char_y - fs * ascender_ratio;
                    let char_w = widths
                        .and_then(|m| m.get(&ch))
                        .map(|w| w * fs / 1000.0)
                        .unwrap_or(fs);
                    let cx = cell_x + cm.left + (avail_w - char_w) / 2.0;

                    let ch_str = ch.encode_utf8(&mut char_buf);
                    let bytes = encode_text_for_pdf(ch_str, &chunk.pdf_font, &pdf_name_to_entry);
                    content.next_line(cx - td_x, baseline_y - td_y);
                    td_x = cx;
                    td_y = baseline_y;
                    content.show(Str(&bytes));

                    char_y -= fs;
                }
                if boundary_space {
                    let space = encode_text_for_pdf(" ", &chunk.pdf_font, &pdf_name_to_entry);
                    content.show(Str(&space));
                }
                content.end_text();

                if chunk.color.is_some() {
                    content.set_fill_gray(0.0);
                }
            }
        }
        if let Some(lt) = link_tags {
            lt.finish(content);
        }
        end_cell_tag(content, &tagger);
    }
}

/// Render a subset of each cell's paragraphs for a split row.
/// `starts[ci]..ends[ci]` gives the paragraph range for cell `ci`.
///
/// Word closes every fragment of a split row as a complete box: the fragment
/// ends right after its last fitted item (not at the page's content bottom)
/// with the cell's bottom border drawn there, and the continuation on the
/// next page starts with the cell's top border again.
fn render_partial_row(
    row: &TableRow,
    layout: &RowLayout,
    col_widths: &[f32],
    table_left: f32,
    content: &mut Content,
    cursor_y: &mut f32,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    // (tags, this table's structure, page), as in render_table_rows.
    mut tag: Option<(&mut Tags, &mut TableTags, usize)>,
    starts: &[CellCursor],
    ends: &[CellCursor],
    row_idx: usize,
    mut behind: BehindLayer<'_>,
    floor: f32,
    edges: PageEdges,
) -> Vec<RowBottom> {
    // A chunk that starts a page opens it with the table's top border, the
    // whole band inside the row, as a whole row does.
    if let Some(top) = edges.page_top {
        let band = row
            .cells
            .iter()
            .map(|c| c.borders.page_top.band())
            .fold(0.0, f32::max);
        *cursor_y = top - (band - super::table_layout::row_half_bands(row).0);
    }
    let bottom_half_band = super::table_layout::row_half_bands(row).1;
    let row_top = *cursor_y;
    let row_h = partial_row_height(layout, starts, ends, row_top - floor);
    let row_bottom = row_top - row_h;
    let bars_before = change_bars.mark();
    let continued = starts.iter().any(|s| *s != CELL_START);

    for (ci, ((grid_col, span, cell), cell_layout)) in
        row.grid_cells().zip(layout.cells.iter()).enumerate()
    {
        let col_w = cell_span_width(col_widths, grid_col, span);
        let cell_x = cell_x_offset(col_widths, table_left, grid_col);
        let tagger = cell_tagger(
            reborrow(&mut tag),
            row,
            row_idx,
            ci,
            span,
            col_widths,
            grid_col,
        );

        if cell.v_merge == VMerge::Continue {
            if let Some(mut t) = tagger {
                t.empty_cell();
            }
            continue;
        }

        let start = starts.get(ci).unwrap_or(&CELL_START);
        let done = CellCursor::at(cell_layout.items.len(), 0);
        let end = ends.get(ci).unwrap_or(&done);

        draw_cell_shading(
            content,
            cell.shading,
            cell.hatch,
            &cell.borders,
            cell_x,
            row_bottom,
            col_w,
            row_h,
        );

        let has_content = cell_has_visible_content(
            cursor_chunks(&cell_layout.items, start, end).map(|c| &cell_layout.items[c.item]),
        );

        if has_content {
            let v_offset = if continued {
                0.0
            } else {
                first_fragment_valign_offset(cell.v_align, cell_layout, end, row_h, row_top - floor)
            };
            render_cell_content(
                content,
                &cell_layout.items,
                &cell.content,
                start,
                end,
                cell_x,
                col_w,
                row_top - cell_layout.cm.top - v_offset,
                v_offset,
                &cell_layout.cm,
                ctx,
                gradient_specs,
                change_bars,
                links,
                tagger,
                None,
                behind.as_deref_mut(),
                // Shifted with the content so nested rows keep their room.
                floor + cell_layout.cm.bottom - v_offset,
                false,
                Some((cell_x, row_top - row_h, col_w, row_h)),
                false,
            );
        } else if let Some(t) = tagger.filter(|_| *start == CELL_START) {
            t.empty_para(content);
        }
    }

    // A continued row tops its page with each cell's own top border, not the
    // edge it shares with the row above (radiographer's nested row, `nil` on
    // top, starts page 2 with no line).
    let grid = rule_grid(ctx);
    let mut prev_right = None;
    let mut bottoms = Vec::new();
    for (grid_col, span, cell) in row.grid_cells() {
        let col_w = cell_span_width(col_widths, grid_col, span);
        let bx = cell_x_offset(col_widths, table_left, grid_col);
        let mut borders = cell.borders;
        if continued && let Some(own) = borders.own_top {
            borders.top = own;
        }
        let draws_top = cell.v_merge != VMerge::Continue && edges.header_gap == 0.0;
        let top = match edges.page_top {
            Some(top) if draws_top => {
                let edge = &borders.page_top;
                let y = top - edge.band() / 2.0;
                draw_border(content, edge, grid, bx, y, bx + col_w, y);
                top
            }
            _ => row_top + edges.header_gap,
        };
        // A chunk that ends a page closes it with the table's bottom border
        // below its content edge (Word online probe 2026-12-05: an 80-line row
        // split over two pages with 1.5pt outer and 0.5pt inside borders ends
        // page 1 with the 1.5pt rule; without outer borders, with none).
        let content_edge = row_bottom + bottom_half_band;
        if edges.page_end {
            let edge = &borders.page_bottom;
            let y = content_edge - edge.band() / 2.0;
            draw_border(content, edge, grid, bx, y, bx + col_w, y);
        } else if edges.defer_bottom {
            bottoms.push(RowBottom {
                left: bx,
                right: bx + col_w,
                y: row_bottom,
                border: borders.bottom,
                page_border: borders.page_bottom,
                content_edge,
            });
        }

        // A merged cell's slice, as in render_table_row; every chunk of a
        // split row closes at its page bottom.
        draw_cell_borders(
            content,
            &borders,
            grid,
            bx,
            top,
            row_bottom,
            col_w,
            draws_top && edges.page_top.is_none(),
            !edges.page_end && !edges.defer_bottom,
            !left_is_neighbours_right(prev_right, bx, &borders.left),
        );
        prev_right = Some((bx + col_w, borders.right));
    }

    change_bars.collapse_from(bars_before, row_bottom, row_top);

    *cursor_y = row_bottom;
    bottoms
}

/// How far the border that closes a page under `row` reaches below the
/// row's bottom edge: the table's bottom border band, less the half of the
/// row's own bottom band that its height already holds.
fn page_end_extra(row: &TableRow) -> f32 {
    let band = row
        .cells
        .iter()
        .map(|c| c.borders.page_bottom.band())
        .fold(0.0f32, f32::max);
    (band - super::table_layout::row_half_bands(row).1).max(0.0)
}

/// How far a row under a repeated header moves down from the header's
/// bottom edge. Compat 14 and older move it by the part of the header's
/// bottom band its own top band does not cover, so it lies as the first body
/// row does on the table's first page. Compat 15 starts its content at the
/// header rule's centre plus its own top band, whole; a row continued from
/// the page before takes the table's top border band there, reserved but
/// not drawn (Word online probes hdrprobe, hdr15 and split15 2026-12-05,
/// each in both modes; strategi, carbon and wa_child are compat 15).
fn repeated_header_gap(
    pb: &super::PageBuilder,
    row: &TableRow,
    ctx: &RenderContext,
    continued: bool,
) -> f32 {
    let Some(header_half) = pb
        .repeated_header_end
        .filter(|&(page, y, _)| page == pb.all_contents.len() && (pb.slot_top - y).abs() < 0.01)
        .map(|(_, _, half)| half)
    else {
        return 0.0;
    };
    let own_half = super::table_layout::row_half_bands(row).0;
    if ctx.compat_mode < 15 {
        (header_half - own_half).max(0.0)
    } else if continued {
        let page_top = row
            .cells
            .iter()
            .map(|c| c.borders.page_top.band())
            .fold(0.0, f32::max);
        page_top - header_half - own_half
    } else {
        -(header_half - own_half).max(0.0)
    }
}

/// Where a split row's chunk meets a page break (`render_partial_row`).
#[derive(Clone, Copy, Default)]
struct PageEdges {
    /// The chunk opens its page, whose top is here.
    page_top: Option<f32>,
    /// The chunk ends its page.
    page_end: bool,
    /// The chunk ends the row on its page: its bottom edges wait for the next row.
    defer_bottom: bool,
    /// `repeated_header_gap` when the chunk lies under a repeated header,
    /// whose bottom band is then its top edge.
    header_gap: f32,
}

fn render_header_rows(
    table: &Table,
    row_layouts: &[RowLayout],
    col_widths: &[f32],
    table_left: f32,
    pb: &mut super::PageBuilder,
    ctx: &RenderContext,
    merge_spans: &HashMap<(usize, usize), f32>,
    header_count: usize,
) {
    // Repeated header rows are page furniture: tagged once, where they first appear.
    let table_tags = pb.table_tags.take();
    pb.repeating_header = true;
    for hi in 0..header_count {
        render_table_row(
            &table.rows[hi],
            &row_layouts[hi],
            col_widths,
            table_left,
            pb,
            ctx,
            hi,
            merge_spans,
        );
    }
    pb.repeating_header = false;
    pb.repeated_header_end = header_count.checked_sub(1).map(|last| {
        (
            pb.all_contents.len(),
            pb.slot_top,
            super::table_layout::row_half_bands(&table.rows[last]).1,
        )
    });
    pb.table_tags = table_tags;
}

/// Word 2013+ layout puts the outer edge of the table's left border band at
/// the indent, so the border grid (drawn centred) sits half a band further
/// right, and cell text follows it: rehab_centre's 2.25pt bands span
/// 72.0–74.25 from a 72pt margin and text starts 5.4 + 1.125 in.
///
/// A right-aligned table mirrors it, its right band's outer edge at the margin
/// (traditional_skills_job_form's 0.5pt border, czech_wastewater's 1.5pt one),
/// and a centred one centres both bands (japanese_land_development_sign_form).
/// A floating table's right edge is `Table::float_past_edge`. Before Word 2013
/// only the grid counts.
///
/// A right-to-left table (`w:bidiVisual`) sits half its right band further
/// left: the whole band counts on its right, its start, and none of it on the
/// left. persian_isfahan_livestock_statistics' 0.5pt right rule covers
/// 539.5-540.0 at a 540pt margin with an indent of -0.25pt (540.25 less the
/// band), and saudi_valuers_board_candidacy_form's three centred tables,
/// inline and floating, 474.85, 473.9 and 474.8pt wide in 493.2pt from 51.05,
/// have their right grid lines on pixels 2139, 2137 and 2139 (534.825, 534.35
/// and 534.8pt), not on 2140, 2138 and 2140.
pub(super) fn word2013_span(table: &Table, width: f32, compat_mode: u32) -> Span {
    if compat_mode < 15 {
        return width.into();
    }
    let lean = if table.bidi_visual {
        table.right_band() / 2.0
    } else {
        0.0
    };
    Span {
        size: width,
        before: table.left_band() / 2.0 - lean,
        after: lean
            + if table.position.is_some() {
                table.float_past_edge()
            } else {
                table.right_band() / 2.0
            },
    }
}

/// The outer border bands sit inside a table's flow height: the top band
/// starts where the previous text ends and the next paragraph starts below
/// the bottom band. The row insets hold the inner halves (docx::tables).
fn outer_band(row: Option<&TableRow>, top: bool) -> f32 {
    row.map_or(0.0, |r| {
        r.cells
            .iter()
            .map(|c| {
                if top {
                    c.borders.top.band()
                } else {
                    c.borders.bottom.band()
                }
            })
            .fold(0.0f32, f32::max)
    })
}

/// A non-floating table's left edge in the area it is aligned in.
fn aligned_table_left(
    table: &Table,
    (area_left, area_width): (f32, f32),
    total_width: f32,
    compat_mode: u32,
) -> f32 {
    let span = word2013_span(table, total_width, compat_mode);
    let left = match table.alignment {
        TableAlignment::Center => {
            HorizontalPosition::AlignCenter.place(area_left, area_width, span)
        }
        TableAlignment::Right => HorizontalPosition::AlignRight.place(area_left, area_width, span),
        // Before Word 2013 layout, tblInd positions the first cell's text, so
        // the edge sits one cell margin further out, even for an explicit
        // tblInd of 0 (chinese_costume). Word 2013+ (compat 15) never outdents:
        // the border sits at the margin and the text inside it. Nor does any
        // layout outdent a table with neither a default style nor a tblInd, even with
        // its own tblCellMar (Word probes on section-mark-after-table-inline-
        // compat14: adding tblInd 0 moves the text from 77.5 to the margin;
        // case131's second column at the margin + 300pt + its 0.5pt margin).
        TableAlignment::Left if compat_mode >= 15 => {
            // The band on the side the table starts from (mirrored below).
            let band = if table.bidi_visual {
                span.after
            } else {
                span.before
            };
            area_left + table.table_indent + band
        }
        // Before compat 15 the left border is centred on the indent (table
        // probe 6: a 1.5pt band spans 71.25–72.75 from a 72pt margin).
        TableAlignment::Left if !(table.has_default_table_style || table.table_indent_explicit) => {
            area_left + table.table_indent
        }
        TableAlignment::Left => {
            // A cell margin narrower than half its border gives way to it, in
            // whole twips: vietnamese_surveying_mapping_norms' 0.25pt rules
            // on cells without margins start 3 twips left of the indent.
            let half_band = super::helpers::ceil_twips(table.left_band() / 2.0);
            area_left + table.table_indent - table.first_cell_left_margin().max(half_band)
        }
    };
    // A right-to-left table starts at the right margin, its offset mirrored.
    if table.bidi_visual && matches!(table.alignment, TableAlignment::Left) {
        area_left + area_width - total_width - (left - area_left)
    } else {
        left
    }
}

/// How far off its first-page place Word's online export sets a table that has
/// neither a table style nor cell margins, a left border `band` wide, and
/// starts after the document's first page (probes 2026-12-25: 0.25-6pt bands
/// on 8 pages, compat 14 and 15; one that moves there from the first page keeps
/// its place, and so do floating and styled tables). The border grid then sits
/// a whole number of half points in, and before Word 2013 the table is
/// outdented by its band and side margin.
// ponytail: aligned and indented tables unprobed; 0.25pt and 2.25pt bands
// come out half a pixel off.
fn later_page_shift(band: f32, compat_mode: u32) -> f32 {
    let grid = match band {
        0.0 => 0.0,
        b if b < 1.0 => b - UNSTYLED_SIDE_MARGIN,
        b => b.round() / 2.0,
    };
    if compat_mode >= 15 {
        grid - band / 2.0
    } else {
        grid - band - UNSTYLED_SIDE_MARGIN.max(band / 2.0)
    }
}

/// The column widths a body table renders with: AutoFit and percentage
/// widths resolved against the page or newspaper column.
pub(super) fn resolved_col_widths(
    table: &Table,
    sp: &SectionProperties,
    ctx: &RenderContext,
    column_bounds: Option<(f32, f32)>,
) -> Vec<f32> {
    let available_w = column_bounds.map(|(_, w)| w);
    // Top-level table: an AutoFit-to-Window table fills the available width
    // (page text column or newspaper column), so feed the content width even
    // when no column bound is set. Passed as the dedicated fill target so it
    // only steers the window-fill path, not the nested-table shrink path.
    let fit_w = available_w.unwrap_or(sp.page_width - sp.margin_left - sp.margin_right);
    let mut col_widths = if table.fixed_layout {
        fixed_columns(table, fit_w, ctx.compat_mode)
    } else if let Some(col_w) = available_w {
        // A table in a newspaper column sizes like one on the page, then is
        // squeezed into the column (the nested-table path shrank it to content).
        let mut w = auto_fit_columns(
            table,
            ctx.fonts,
            None,
            Some(fit_w),
            table.autofit_overhang(ctx.compat_mode),
        );
        squeeze_to_width(&mut w, &min_content_widths(table, ctx.fonts), col_w);
        w
    } else {
        auto_fit_columns(
            table,
            ctx.fonts,
            available_w,
            Some(fit_w),
            table.autofit_overhang(ctx.compat_mode),
        )
    };
    apply_table_width(table, ctx.fonts, &mut col_widths, fit_w, ctx.compat_mode);
    col_widths
}

/// Where a table set `offset` below its anchor at `anchor_top` starts when the
/// offset is negative: lifted above the anchor, but no higher than the page's
/// top edge (PDF y up).
fn hoisted_top(anchor_top: f32, offset: f32, page_height: f32) -> f32 {
    (anchor_top - offset.min(0.0)).min(page_height)
}

/// `override_pos`: positioning info for floating tables.
pub(super) fn render_table(
    table: &Table,
    sp: &SectionProperties,
    ctx: &RenderContext,
    pb: &mut super::PageBuilder,
    sect_idx: usize,
    prev_space_after: f32,
    mut override_pos: Option<super::FloatingTablePos>,
    footnotes: &std::collections::HashMap<u32, crate::model::Footnote>,
    effective_margin_bottom: &mut f32,
    column_bounds: Option<(f32, f32)>,
    mut current_col: Option<&mut usize>,
    columns: Option<&[(f32, f32)]>,
) {
    let col_widths = resolved_col_widths(table, sp, ctx, column_bounds);
    let total_w: f32 = col_widths.iter().sum();
    let row_layouts = compute_row_layouts(table, &col_widths, ctx, None);
    let merge_spans = compute_merge_spans(table, &row_layouts);
    // The table's column (the page's text area in one column): where it
    // aligns and where its footnotes go.
    let area = column_bounds.unwrap_or((sp.margin_left, sp.text_width()));
    let preceding_float_zone = table
        .position
        .as_ref()
        .filter(|p| !p.allow_overlap)
        .and_then(|_| pb.float_zone.clone());
    // An overlapping floating table drawn over an earlier one does not lift
    // the text the earlier one holds down: Word clears displaced-anchor-*'s
    // "After clearing" below the tall first table, wherever the second sits.
    let overlapped_table_zone = table
        .position
        .as_ref()
        .filter(|p| p.allow_overlap)
        .and_then(|_| pb.float_zone.clone())
        .filter(|z| z.from_table);
    let mut displaced_text_anchor = None;
    if table.position.as_ref().is_some_and(|p| !p.allow_overlap)
        && let Some(ref zone) = pb.float_zone
        && let Some(ref mut fp) = override_pos
    {
        let height: f32 = row_layouts.iter().map(|r| r.height).sum();
        if fp.x < zone.obj_right
            && fp.x + total_w > zone.obj_left
            && fp.y > zone.bottom_y
            && fp.y - height < zone.top_y
        {
            fp.y = zone.bottom_y - fp.top_from_text;
            let side_room = zone.side_strip(area);
            if zone.from_table
                && fp.v_anchor_text
                && fp.v_offset_pt >= 0.0
                && side_room < super::MIN_EMPTY_STRIP
            {
                // The preceding wide float blocks the anchor paragraph too.
                // Keep the relocated anchor rather than restoring it above both
                // tables; otherwise a later clearing break loses occupied lines.
                // The table keeps its tblpY below the moved anchor (Word for Mac
                // probes: tblpY 1, 100 and 300 under a full-width float).
                displaced_text_anchor = Some(fp.y);
                fp.y -= fp.v_offset_pt;
            }
            if let Some(pos) = table.position.as_ref() {
                fp.constrain_nonoverlap_left(
                    pos,
                    sp,
                    column_bounds.map_or(sp.margin_left, |(left, _)| left),
                    ctx.compat_mode,
                );
            }
        }
    }
    let is_floating = override_pos.is_some();
    // A text-anchored floating table sitting at or below its anchor paginates like
    // an inline table: Word starts it in the room left on the page and breaks it
    // across pages, between rows (indigenous_innovation p1-2, trHeight rows) or
    // inside a row (croatian_grant_guidelines p4-5) — annotations #232 #200. Only
    // a table hoisted above its anchor (negative tblpY, pendulum_mechanics) moves
    // whole to the next page with the anchor, and only then may a row overflow be
    // split regardless of its own splittability.
    let flows_inline = override_pos
        .as_ref()
        .is_some_and(|fp| fp.v_anchor_text && fp.v_offset_pt >= 0.0);
    let keep_with_anchor = is_floating && !flows_inline;
    // A text-anchored table counts from below the previous paragraph's space
    // after; one placed against the page or margin keeps its place (Word
    // examples, fixture float-table-band-before: 24pt after the paragraph above
    // a page-top or margin-top table, 20pt above one 300pt down).
    let float_space_after = if override_pos.as_ref().is_some_and(|fp| fp.v_anchor_text) {
        prev_space_after
    } else {
        0.0
    };
    let cursor_before = pb.slot_top;
    let (table_left, saved_slot_top, text_margins) = if let Some(ref fp) = override_pos {
        // The float zone starts at the table's drawn top.
        let saved = Some((
            displaced_text_anchor.unwrap_or(pb.slot_top - prev_space_after),
            fp.y - float_space_after,
        ));
        pb.slot_top = fp.y;
        (fp.x, saved, (fp.top_from_text, fp.bottom_from_text))
    } else {
        let mut left = aligned_table_left(table, area, total_w, ctx.compat_mode);
        if !pb.all_contents.is_empty()
            && table.unstyled_margins
            && table.alignment == TableAlignment::Left
        {
            left += later_page_shift(table.left_band(), ctx.compat_mode);
        }
        (left, None, (0.0, 0.0))
    };
    let edges = (area_origin(table, area.0), area.0 + area.1);
    let _origin = table_origin(ctx, table, edges, table_left, total_w);
    if let Some(fp) = &override_pos {
        pb.float_table_extent = Some(super::FloatTableExtent {
            left: table_left,
            right: table_left + total_w,
            left_from_text: fp.left_from_text,
            right_from_text: super::positioning::table_text_gap(
                table_left + total_w,
                table.float_wrap_gap(true),
            ),
        });
    }

    // For non-floating tables, prev_space_after offsets the table start.
    // For floating tables, it was already consumed into the saved cursor position.
    // At a page top a table follows the paragraphs' rule with no space before:
    // radiographer's section 2 table starts at its header's bottom, not 10pt below.
    pb.slot_top -= if is_floating {
        float_space_after
    } else {
        pb.page_top_gap(sp, 0.0, prev_space_after)
            .unwrap_or(prev_space_after)
    };
    // An inline table retains its alignment and width instead of using the
    // paragraph's narrow wrapping strip: it starts below the floats it would
    // run into, floating tables and wrapping shapes alike.
    if !is_floating {
        let total_height: f32 = row_layouts.iter().map(|row| row.height).sum();
        let top = super::positioning::inline_table_top(
            pb.slot_top,
            total_height,
            (table_left, table_left + total_w),
            area,
            pb.float_zone.iter().chain(&pb.more_float_zones),
        );
        if top < pb.slot_top {
            pb.slot_top = top;
            pb.retire_passed_float_zones();
        }
    }
    let top_half_band = outer_band(table.rows.first(), true) / 2.0;
    pb.slot_top -= top_half_band;
    pb.keep_pending_first_page(cursor_before);

    // Count contiguous header rows from the start of the table (per OOXML spec,
    // only contiguous header rows starting from row 0 are repeated).
    let header_count = table.rows.iter().take_while(|r| r.is_header).count();

    // Pre-scan each row for footnote and endnote references so we can reserve
    // space as rows containing notes are rendered.
    let note_ids = |pick: fn(&crate::model::Run) -> Option<u32>| -> Vec<Vec<u32>> {
        table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .flat_map(|cell| cell.all_paragraphs())
                    .flat_map(|p| &p.runs)
                    .filter_map(pick)
                    .collect()
            })
            .collect()
    };
    let row_footnote_ids = note_ids(|run| run.footnote_id);
    let row_endnote_ids = note_ids(|run| run.endnote_id);

    // Word repeats no header rows above a row whose minimum does not fit
    // below them on a fresh page (examples: a 30pt header over a
    // 250pt at-least row on a 260pt body).
    let header_h: f32 = row_layouts[..header_count].iter().map(|r| r.height).sum();
    let table_x = std::cell::Cell::new(table_left);
    let column = std::cell::Cell::new(current_col.as_deref().copied().unwrap_or(0));
    let flush_and_render_headers = |pb: &mut super::PageBuilder, ri: usize, emb: &mut f32| {
        // In a multi-column section the table goes on in the next column
        // (Word online probe hcol2 2026-12-05: 90 rows fill both columns
        // of a page, header rows repeated at each column's top).
        match columns {
            Some(geometry) if !is_floating => {
                // A column ends like a page: the rows above close with the
                // table's bottom border and the next column opens with its top.
                if let Some((_, edges)) = pb.table_row_bottoms.take() {
                    for e in edges {
                        let y = e.content_edge - e.page_border.band() / 2.0;
                        draw_border(
                            &mut pb.content,
                            &e.page_border,
                            rule_grid(ctx),
                            e.left,
                            y,
                            e.right,
                            y,
                        );
                    }
                }
                pb.table_row_above = None;
                let mut col = column.get();
                let from = geometry[col].0;
                pb.advance_column_or_page(&mut col, geometry.len(), sect_idx, sp, emb, ctx);
                table_x.set(table_x.get() + geometry[col].0 - from);
                column.set(col);
            }
            _ => pb.begin_next_page(sect_idx, sp, emb, ctx),
        }
        if header_count > 0
            && ri >= header_count
            && row_layouts[ri]
                .split_min
                .is_none_or(|m| header_h + m <= pb.slot_top - *emb)
        {
            render_header_rows(
                table,
                &row_layouts,
                &col_widths,
                table_x.get(),
                pb,
                ctx,
                &merge_spans,
                header_count,
            );
        }
    };

    let mut did_flush_while_floating = false;
    // Set to the fresh page's body top when a floating table is pushed whole
    // onto it. The table's anchor paragraph flows from here even though the
    // cursor is left below the table, so its paragraph-relative shapes anchor
    // correctly. `None` while the table stays on its original page.
    let mut flushed_page_top: Option<f32> = None;
    // tblpY to apply to the render start of a vertAnchor="text" table (0 for
    // page/margin anchors). Raised before rendering, restored after, so the
    // table sits where Word puts it without shifting the following flow.
    let text_anchor_offset = override_pos
        .as_ref()
        .filter(|fp| fp.v_anchor_text)
        .map_or(0.0, |fp| fp.v_offset_pt);

    // Split an oversized row across pages, rendering partial rows and
    // flushing pages between chunks until every cell is fully emitted.
    let split_row_across_pages = |row: &TableRow,
                                  layout: &RowLayout,
                                  pb: &mut super::PageBuilder,
                                  ri: usize,
                                  did_flush: &mut bool,
                                  emb: &mut f32| {
        settle_row_bottoms(pb, ctx);
        let ncells = layout.cells.len();
        let mut starts = vec![CellCursor::default(); ncells];
        // A page that follows one nothing fitted on must take something.
        let mut force = false;
        let end_extra = page_end_extra(row);
        loop {
            let continued = starts.iter().any(|s| *s != CELL_START);
            // A continued row under the header too (hdrprobe f/g), measured
            // with it so the chunk still ends inside the page.
            let header_gap = repeated_header_gap(pb, row, ctx, continued);
            // What a chunk keeps on the page must leave room for the band
            // that closes the page under it, as a whole row must
            // (finnish_event_rescue_plan_template p7: a third 12.65pt line
            // would end 0.21pt above the bottom margin, its 0.5pt rule
            // 0.04pt past it, and Word carries the line over; so do
            // italian_academic_cv_form p2, romanian_quality_evaluation_strategy
            // p17 and stem_partnerships_guide p5 with 0.01 to 0.1pt left,
            // while the borderless cell-paragraph-bottom-split-cell keeps a
            // line with 0.03pt left).
            let floor = *emb + end_extra;
            let avail = pb.slot_top - header_gap.max(0.0) - floor;
            let mut ends = Vec::with_capacity(ncells);
            let mut all_done = true;

            for ci in 0..ncells {
                let end = find_cell_split(&layout.cells[ci], &starts[ci], avail, force);
                if end.item < layout.cells[ci].items.len() {
                    all_done = false;
                }
                ends.push(end);
            }
            force = ends == starts;
            if !force {
                note_cell_bookmarks(row, pb);
            }

            // Header rows repeated on this page wait with their bottom edges too.
            settle_row_bottoms(pb, ctx);
            let page = pb.all_contents.len();
            // A chunk opens its page unless a row of the table (a repeated
            // header) is already on it (same probe: the continued row under
            // the header keeps the shared inside edge).
            let opens_page =
                (continued || ri > 0) && !pb.table_row_above.is_some_and(|(p, _, _)| p == page);
            pb.slot_top -= header_gap;
            let edges = PageEdges {
                page_top: opens_page.then_some(pb.slot_top),
                page_end: !all_done,
                defer_bottom: all_done,
                header_gap,
            };
            let bottoms = render_partial_row(
                row,
                layout,
                &col_widths,
                table_x.get(),
                &mut pb.content,
                &mut pb.slot_top,
                ctx,
                &mut pb.gradient_specs,
                &mut pb.change_bars,
                &mut pb.links,
                pb.table_tags.as_mut().map(|t| (&mut pb.tags, t, page)),
                &starts,
                &ends,
                ri,
                Some(&mut pb.behind_shapes),
                floor,
                edges,
            );
            move_cell_comment_anchors(ctx, &mut pb.comment_anchors);

            if all_done {
                pb.table_row_bottoms = Some((page, bottoms));
                pb.table_row_above = Some((page, ri, pb.slot_top));
                break;
            }

            starts = ends
                .into_iter()
                .zip(&layout.cells)
                .map(|(e, c)| skip_finished_row(c, e))
                .collect();
            if is_floating {
                *did_flush = true;
            }
            flush_and_render_headers(pb, ri, emb);
        }
    };

    // A floating table whose first row doesn't fit in the space left on the
    // current page is pushed whole to the next page rather than overlapping the
    // bottom content. vertAnchor="text" tables flow with their anchor text, so
    // Word starts them on the next page; the per-row split path below can't
    // rescue this when the first row's cells aren't splittable (e.g. headers
    // that are OMML math). Re-anchor to the top of the fresh page. Setting
    // did_flush_while_floating leaves the cursor on the new page so the
    // following content flows below the table instead of behind it.
    // (Pendulum #172/#173: the data table was landing on page 1 over list
    // item 10, which also pushed the following illustration off-page.)
    //
    // A page- or margin-anchored table that ends on the page is drawn whole
    // where it is placed, past the bottom margin and over the footer if need
    // be (mechanical_engineering_programme_spec p7: tblpY 82.55pt, 442pt
    // tall, its last row over the footer, 1.3pt below the margin).
    let page_anchored = override_pos.as_ref().is_some_and(|fp| !fp.v_anchor_text);
    let total_h: f32 = row_layouts.iter().map(|r| r.height).sum();
    let placed_whole = page_anchored && total_h <= pb.slot_top;
    if keep_with_anchor && !row_layouts.is_empty() {
        let eff_top = effective_slot_top(
            sp,
            pb.is_first_page_of_section,
            pb.hf_page(ctx.sections),
            ctx,
        );
        let at_page_top = (pb.slot_top - eff_top).abs() < 1.0;
        let available = pb.slot_top - *effective_margin_bottom;
        // On the fresh page a hoisted table starts its tblpY above the body
        // top, at the page's top edge at most (Word: sungurlare's 786pt menu,
        // tblpY -530pt, moves whole to the next page and starts at its edge).
        let fresh_top = hoisted_top(eff_top, text_anchor_offset, sp.page_height);
        // A page- or margin-anchored table positioned above the text already on
        // its anchor's page, too tall to fit below that position, starts on the
        // next page at the same position and breaks from there; the anchor's
        // page keeps its text (Word for Mac probe p24f at compat 15 and a
        // corpus deleted table, both 1.3 pages tall at tblpY 72pt: the anchor's
        // page ends half empty, the table fills the next page and a third).
        // One that fits stays put, and Word re-flows the page's text below it
        // (p24a, p24g) — not modelled; compat 14 keeps a row or two on the
        // anchor's page (p24c, p24d) — not modelled either.
        let flow_top = saved_slot_top.map_or(pb.slot_top, |(flow, _)| flow);
        let over_placed_text =
            page_anchored && flow_top < pb.slot_top - 0.5 && (flow_top - eff_top).abs() >= 1.0;
        if over_placed_text && total_h > available {
            let table_top = pb.slot_top;
            pb.begin_next_page(sect_idx, sp, effective_margin_bottom, ctx);
            did_flush_while_floating = true;
            flushed_page_top = Some(pb.slot_top);
            pb.slot_top = table_top;
        } else if !at_page_top
            && total_h > available
            && total_h <= fresh_top - *effective_margin_bottom
            && !placed_whole
        {
            // Keep the floating table together: when it doesn't fit in the space
            // left here but would fit on a fresh page, move the whole table to the
            // next page (re-anchoring to the top). Using the full height (not just
            // the first row) is robust to short header rows. Tables taller than a
            // full page fall through to the per-row split path below.
            pb.begin_next_page(sect_idx, sp, effective_margin_bottom, ctx);
            did_flush_while_floating = true;
            // The body top is where the anchor paragraph flows (and where its
            // paragraph-relative shapes anchor). The table itself, however,
            // honors tblpY relative to that anchor — for vertAnchor="text" a
            // negative tblpY lifts it above the top margin. Render the table from
            // the offset position; the flow cursor is restored to the un-offset
            // bottom afterwards so following content is unaffected.
            flushed_page_top = Some(pb.slot_top);
            pb.slot_top =
                hoisted_top(pb.slot_top, text_anchor_offset, sp.page_height) - top_half_band;
        }
    }

    let row_notes_extra = |pb: &super::PageBuilder, ri: usize| {
        let h: f32 = row_footnote_ids[ri]
            .iter()
            .filter(|id| !pb.footnote_ids_set.contains(id))
            .map(|&id| super::footnotes::footnote_height(id, footnotes, ctx, area.1))
            .sum();
        if h > 0.0 && pb.col_fn_reserved == 0.0 {
            h + ctx.note_separator.height
        } else {
            h
        }
    };
    for (ri, (row, layout)) in table.rows.iter().zip(row_layouts.iter()).enumerate() {
        // Pre-compute extra footnote space this row introduces, so the
        // page-break check below accounts for it before rendering.
        let row_fn_extra = row_notes_extra(pb, ri);

        let row_h = layout.height;
        log::debug!(
            "TABLE row={} row_h={:.2} cells={} slot_top={:.2}",
            ri,
            row_h,
            layout.cells.len(),
            pb.slot_top
        );
        let eff_top = effective_slot_top(
            sp,
            pb.is_first_page_of_section,
            pb.hf_page(ctx.sections),
            ctx,
        );
        // A row fits only with room for the band that closes the page below
        // it, the table's bottom border (Word online probe dbl6: 2.25pt
        // double outer borders keep a row off a page its 0.5pt inside rule
        // left room for).
        let eff_bottom = *effective_margin_bottom + row_fn_extra + page_end_extra(row);
        let at_page_top = (pb.slot_top - eff_top).abs() < 1.0;
        let available_h = if placed_whole {
            f32::INFINITY
        } else {
            pb.slot_top - eff_bottom
        };
        let page_content_h = eff_top - eff_bottom;
        // A row whose first cell holds a keepNext paragraph stays on the page
        // where the next row starts, and such rows chain: italian_academic's
        // Titolo2 rows move to page 2 together although the first would fit.
        // Rows with keepNext only in later cells split as usual (a 199-page
        // corpus document's syllabus tables). ponytail: first-cell rule fits
        // the three measured documents; probe if one disagrees.
        let chain_moves = !at_page_top && row_layouts[ri].keeps_next && {
            let mut k = ri;
            let mut h = 0.0;
            while k < table.rows.len() && row_layouts[k].keeps_next {
                h += row_layouts[k].height;
                k += 1;
            }
            // ponytail: a splittable next row's start = a 14pt line, as the
            // split guard below; measure its first chunk if one misjudges.
            if let Some(next) = row_layouts.get(k) {
                h += next.split_min.map_or(next.height, |m| m.max(14.0));
            }
            h > available_h && h <= page_content_h
        };

        // Word splits any non-cantSplit row that overflows the page remainder,
        // filling the current page before continuing on the next — there is no
        // minimum row height for splitting. But a row with an explicit
        // trHeight (exact or atLeast) never breaks in Word; it migrates whole
        // (arizona_physical / traditional_skills vs isla / master_thesis).
        // A cell must have somewhere to break — several items, or a paragraph
        // of two lines or more (one may stay, one may follow) — for the split to
        // produce anything, and every cell's first chunk must genuinely fit
        // in the remaining space (otherwise find_cell_split's force-included
        // first item would overflow the footer and the row migrates whole
        // instead).
        // Word 2013+ layout keeps two lines of a paragraph on each side of a
        // row break, Word 2010 layout one (`find_cell_split`).
        let any_cell_multi_item = layout.cells.iter().any(|c| {
            c.items.len() > 1
                || c.items.iter().any(|it| match it {
                    CellContentItem::Paragraph(p) => {
                        p.lines.len() >= 2 * p.min_lines() && !p.keep_lines
                    }
                    CellContentItem::NestedTable { rows, .. } => {
                        rows.len() >= 2 || rows.iter().any(|r| r.split_min.is_some())
                    }
                })
        });
        // A row starts with `start_lines` lines of a cell's first paragraph:
        // two in Word 2013+ layout or for a row taller than the page
        // (croatian_grant's 776pt row waits for the next page rather than put
        // one line in the 21.8pt above a footnote), else one.
        let start_lines = |p: &CellParagraphLayout| {
            if row_h > page_content_h {
                2
            } else {
                p.min_lines()
            }
        };
        // Whether every cell's first chunk fits in the room left: its first
        // paragraph (`start_lines` of a longer one) or first nested row, with
        // the opening space before that find_cell_split charges.
        let first_chunks_fit = layout
            .cells
            .iter()
            .all(|c| first_chunk_height(c, start_lines) <= available_h);
        // A nested table may split within its first row. Requiring that whole
        // row above would reject a fitting first paragraph and move the outer
        // row early. Use the same recursive cursors as the actual split, and
        // retain the overflow guard for force-included first items.
        let first_chunks_fit = first_chunks_fit
            || (layout.cells.iter().any(|c| {
                matches!(c.items.first(), Some(CellContentItem::NestedTable { rows, .. })
                if rows.first().is_some_and(|r| r.split_min.is_some()))
            }) && {
                let ends: Vec<CellCursor> = layout
                    .cells
                    .iter()
                    .map(|c| find_cell_split(c, &CELL_START, available_h, false))
                    .collect();
                ends.iter().any(|e| *e != CELL_START)
                    && partial_row_height(layout, &[], &ends, f32::INFINITY) <= available_h
            });
        // Word splits with one line of room: nabl's "Remarks" row breaks
        // between its paragraphs with 30pt left. ponytail: 14pt (a line) guard
        // so a near-boundary rounding error can't split off nothing; drop it
        // if a reference ever splits with less.
        // A long first paragraph needs only its first two lines in the room
        // left, as split rows break between lines (bulgarian_road's row ends
        // page 2 with three lines of a six-line cell paragraph).
        let can_meaningfully_split = layout.split_min.is_some_and(|m| available_h >= m)
            && any_cell_multi_item
            && !at_page_top
            && available_h > 14.0
            && first_chunks_fit;

        // A row taller than a page must split, but not where its cells can't
        // start: away from the page top each cell needs its first paragraph,
        // or two lines of a long one (widow control), in the room left —
        // croatian_grant's 776pt row starts on the next page rather than in
        // the 28pt above a footnote.
        // A large first-page header can leave less body room than the next
        // page. Do not override trHeight's split minimum just because the
        // row is taller than this page when it fits intact on the next one.
        let next_page_room = || {
            let page = pb.hf_page(ctx.sections).after(1);
            effective_slot_top(sp, false, page, ctx)
                - super::header_footer::compute_effective_margin_bottom(sp, false, page, ctx)
                - row_fn_extra
        };
        let taller_than_page = row_h > page_content_h && (at_page_top || row_h > next_page_room());
        // Modern Word retries cantSplit rows at a fresh page, then splits
        // content taller than that page. Legacy Word clips such rows instead.
        let oversized_cant_split = ctx.compat_mode >= 15 && taller_than_page && !row.height_exact;
        // Even when the content needs multiple pages, an explicit minimum
        // must fit before the row starts. Retry at the next page top, where
        // oversized rows can split without repeatedly moving forward; a
        // minimum taller than any page moves too (Word examples: an
        // 810pt minimum leaves 348pt free and starts on the next 648pt page).
        let minimum_moves = !at_page_top && layout.split_min.is_some_and(|m| m > available_h);
        let must_split = (taller_than_page || keep_with_anchor)
            && !minimum_moves
            && (!row.cant_split || (oversized_cant_split && at_page_top))
            && (at_page_top || first_chunks_fit);
        if row_h > available_h && (must_split || can_meaningfully_split) && !chain_moves {
            split_row_across_pages(
                row,
                layout,
                pb,
                ri,
                &mut did_flush_while_floating,
                effective_margin_bottom,
            );
        } else if !at_page_top && (row_h > available_h || chain_moves) {
            if is_floating {
                did_flush_while_floating = true;
            }
            // Word closes a merged cell that runs on past the page break with
            // its bottom border (nabl page 10's "26." column).
            if ri > 0 {
                for (grid_col, span, cell) in table.rows[ri - 1].grid_cells() {
                    if merge_spans
                        .get(&(ri - 1, grid_col))
                        .is_some_and(|&below| below > 0.0)
                    {
                        let bx = cell_x_offset(&col_widths, table_x.get(), grid_col);
                        let right = bx + cell_span_width(&col_widths, grid_col, span);
                        let y = pb.slot_top;
                        draw_border(
                            &mut pb.content,
                            &cell.borders.bottom,
                            rule_grid(ctx),
                            bx,
                            y,
                            right,
                            y,
                        );
                    }
                }
            }
            flush_and_render_headers(pb, ri, effective_margin_bottom);
            // A table moved whole starts below its top band here too:
            // romanian_candidate_declaration_form_f2's 2.25pt band fills
            // 36.00-38.25 under a 36pt margin on pages 2 and 3 as on page 1
            // (0.5 to 1pt ones in arizona, lithuanian, karelia, go_math). A
            // floating one keeps its tblpY below the anchor that moves with it:
            // section-first-page-floating-table's one twip puts its rule on the
            // next quarter point.
            if ri == 0 {
                pb.slot_top -= top_half_band + text_anchor_offset.max(0.0);
            }
            // After flushing + rendering header rows, re-check if the row
            // fits on the fresh page.  If repeating headers consumed enough
            // space that the row no longer fits, split it across pages
            // instead of rendering blindly (which would overflow the footer).
            let new_eff_top = effective_slot_top(
                sp,
                pb.is_first_page_of_section,
                pb.hf_page(ctx.sections),
                ctx,
            );
            let new_eff_bot = *effective_margin_bottom;
            let new_available = pb.slot_top - new_eff_bot;
            let new_page_h = new_eff_top - new_eff_bot;
            if row_h > new_available
                && (row_h > new_page_h || keep_with_anchor)
                && (!row.cant_split || oversized_cant_split)
            {
                split_row_across_pages(
                    row,
                    layout,
                    pb,
                    ri,
                    &mut did_flush_while_floating,
                    effective_margin_bottom,
                );
            } else {
                render_table_row(
                    row,
                    layout,
                    &col_widths,
                    table_x.get(),
                    pb,
                    ctx,
                    ri,
                    &merge_spans,
                );
            }
        } else {
            render_table_row(
                row,
                layout,
                &col_widths,
                table_x.get(),
                pb,
                ctx,
                ri,
                &merge_spans,
            );
        }

        pb.count_lines(1);

        // Register footnotes from this row and reserve space for them. Notes
        // the row leaves no room for go to the next page (Word examples: a
        // page-top row with an 800pt minimum fills the 648pt body and its note
        // starts the next page).
        let notes_fit = pb.slot_top - *effective_margin_bottom >= row_notes_extra(pb, ri) - 0.5;
        for &fn_id in &row_footnote_ids[ri] {
            let fn_h = footnotes
                .contains_key(&fn_id)
                .then(|| super::footnotes::footnote_height(fn_id, footnotes, ctx, area.1));
            if notes_fit {
                pb.book_footnote(
                    fn_id,
                    area,
                    fn_h,
                    ctx.note_separator.height,
                    effective_margin_bottom,
                );
            } else {
                pb.carry_footnote(
                    fn_id,
                    area,
                    fn_h,
                    ctx.note_separator.height,
                    super::footnotes::WHOLE_NOTE,
                );
            }
        }

        // Register endnotes from this row; they render at end of document
        // (last page), so just collect IDs in encounter order.
        for &en_id in &row_endnote_ids[ri] {
            if pb.endnote_ids_set.insert(en_id) {
                pb.endnote_ids.push(en_id);
            }
        }

        if !placed_whole && pb.slot_top < *effective_margin_bottom - 1.0 {
            log::warn!(
                "Table overflow: row={} slot_top={:.2} < eff_margin_bottom={:.2} row_h={:.2} page={}",
                ri,
                pb.slot_top,
                *effective_margin_bottom,
                row_h,
                pb.all_contents.len(),
            );
        }
    }
    settle_row_bottoms(pb, ctx);
    pb.slot_top -= outer_band(table.rows.last(), false) / 2.0;

    if let Some((saved, table_top_y)) = saved_slot_top {
        if did_flush_while_floating {
            // Table spanned multiple pages — cursor is already on the new page,
            // don't restore to the pre-table position or register a float zone.
            // The cursor stays below the table so following text flows below it
            // (not behind it). But the table's anchor paragraph — the next block,
            // which carries vertAnchor="text" shapes — must anchor its
            // paragraph-relative shapes from the top of the page body where the
            // anchor naturally flows, not from the cursor below the table. Hand
            // that top down as a one-shot override (pendulum graph + pendulum
            // illustrations were dropping by the table's height). Only the
            // whole-table-to-next-page path sets flushed_page_top; the per-row
            // split path (taller-than-page tables) leaves it None, so the
            // override is skipped there rather than anchoring shapes off-page.
            if let Some(top) = flushed_page_top {
                pb.pending_float_anchor = Some((
                    super::PendingAnchor {
                        top,
                        kind: super::AnchorKind::TableMoved,
                    },
                    pb.pending_float_anchor.and_then(|(_, b)| b),
                ));
                // The text goes on below the table and its bottomFromText, not
                // below where tblpY lifted it from (Word: pendulum's lab
                // heading 33.25pt up with its table, sungurlare's anchor 10pt
                // under its menu on the same page).
                pb.slot_top -= text_margins.1;
            }
        } else {
            let (top_margin, bottom_margin) = text_margins;
            let table_bottom = pb.slot_top;

            // Restore the anchor's body position, relocated with the table
            // when a preceding wide float blocked it. The float zone lets
            // paragraph layout decide whether to wrap beside or push below.
            pb.slot_top = saved;

            if table_bottom < saved {
                let fp = override_pos.as_ref().unwrap();
                // Use BothSides wrapping when the table has >=72pt of space on each side
                let text_area_left = sp.margin_left;
                let text_area_right = sp.page_width - sp.margin_right;
                let space_left = table_left - text_area_left;
                let space_right = text_area_right - (table_left + total_w);
                let wrap_text = if space_left >= 72.0 && space_right >= 72.0 {
                    crate::model::WrapText::BothSides
                } else {
                    crate::model::WrapText::Largest
                };
                let zone = super::FloatZone {
                    top_y: table_top_y + top_margin,
                    bottom_y: table_bottom - bottom_margin,
                    obj_left: table_left,
                    obj_right: table_left + total_w,
                    left_from_text: fp.left_from_text,
                    right_from_text: super::positioning::table_text_gap(
                        table_left + total_w,
                        table.float_wrap_gap(true),
                    ),
                    polygon_pts: None,
                    wrap_text,
                    para_relative: false,
                    from_table: true,
                };
                let keeps_previous = pb.float_zone.as_ref().is_some_and(|prev| {
                    prev.from_table && (zone.outside_column(area) || prev.covers(&zone))
                });
                if !keeps_previous {
                    pb.float_zone = Some(zone);
                }
                if let Some(old) = preceding_float_zone
                    && let Some(ref mut current) = pb.float_zone
                    && (old.obj_left - current.obj_left).abs() < 0.5
                    && (old.obj_right - current.obj_right).abs() < 0.5
                {
                    current.top_y = current.top_y.max(old.top_y);
                    current.bottom_y = current.bottom_y.min(old.bottom_y);
                    current.left_from_text = current.left_from_text.max(old.left_from_text);
                    current.right_from_text = current.right_from_text.max(old.right_from_text);
                }
                if let Some(old) = overlapped_table_zone
                    && pb
                        .float_zone
                        .as_ref()
                        .is_some_and(|z| old.bottom_y < z.bottom_y)
                {
                    pb.float_zone = Some(old);
                }
            }
        }
    }
    if let Some(col) = current_col.as_deref_mut() {
        *col = column.get();
    }
}

/// The column widths a header or footer table is drawn with in a text column
/// `content_w` wide. A header's auto-fit table sizes to its content like a
/// body table (issue #142: Word shrinks the same two-word table to 64pt in
/// both places; without the fill target the header one kept its 396pt grid).
pub(super) fn hf_col_widths(table: &Table, ctx: &RenderContext, content_w: f32) -> Vec<f32> {
    let mut col_widths = auto_fit_columns(
        table,
        ctx.fonts,
        None,
        Some(content_w),
        table.autofit_overhang(ctx.compat_mode),
    );
    apply_table_width(
        table,
        ctx.fonts,
        &mut col_widths,
        content_w,
        ctx.compat_mode,
    );
    col_widths
}

pub(super) fn compute_hf_table_height(table: &Table, ctx: &RenderContext, content_w: f32) -> f32 {
    hf_rows_height(table, &hf_col_widths(table, ctx, content_w), ctx, None)
}

/// A header or footer table's rows' height at its `col_widths`, its fields
/// showing `hf_sub`'s values (their cached results without).
pub(super) fn hf_rows_height(
    table: &Table,
    col_widths: &[f32],
    ctx: &RenderContext,
    hf_sub: Option<&HfSubstitution>,
) -> f32 {
    compute_row_layouts(table, col_widths, ctx, hf_sub)
        .iter()
        .map(|r| r.height)
        .sum()
}

pub(super) fn render_header_footer_table(
    table: &Table,
    sp: &SectionProperties,
    ctx: &RenderContext,
    content: &mut Content,
    cursor_y: &mut f32,
    hf_sub: &HfSubstitution,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    links: &mut Vec<LinkAnnotation>,
    is_header: bool,
) {
    let col_widths = hf_col_widths(table, ctx, sp.text_width());
    let row_layouts = compute_row_layouts(table, &col_widths, ctx, Some(hf_sub));
    // A floating table sits at its own position and leaves the header's flow
    // alone (french_sexual: the logo paragraph after it starts at the header top).
    let mut float_y: f32;
    let (table_left, y) = if let Some(pos) = &table.position {
        let fp = super::FloatingTablePos::resolve(
            table,
            pos,
            sp,
            sp.margin_left,
            sp.text_width(),
            *cursor_y,
            ctx,
            hf_sub.sheet,
        );
        float_y = fp.y;
        (fp.x, &mut float_y)
    } else {
        let total_w: f32 = col_widths.iter().sum();
        let area = (sp.margin_left, sp.text_width());
        (
            aligned_table_left(table, area, total_w, ctx.compat_mode),
            cursor_y,
        )
    };
    let edges = (
        area_origin(table, sp.margin_left),
        sp.margin_left + sp.text_width(),
    );
    let _origin = table_origin(ctx, table, edges, table_left, col_widths.iter().sum());

    let merge_spans = compute_merge_spans(table, &row_layouts);

    // A header table's outer border bands sit inside the flow, as in the
    // body: Word starts header-autofit-table's top band at the header
    // margin. A footer table's do not: nabl's bottom rule is centred on the
    // footer margin and its text matched Word without them.
    let (top_band, bottom_band) = if is_header {
        super::table_layout::outer_half_bands(table)
    } else {
        (0.0, 0.0)
    };
    *y -= top_band;
    render_table_rows(
        table,
        &row_layouts,
        &col_widths,
        table_left,
        &merge_spans,
        content,
        y,
        ctx,
        gradient_specs,
        change_bars,
        links,
        None,
        0..usize::MAX,
        Some(&hf_sub),
        None,
        false,
    );
    *y -= bottom_band;
    // ponytail: header/footer cells get no balloons (the pane anchors body text only).
    ctx.cell_comment_anchors.borrow_mut().clear();
}

/// A table in a text box lays out like a top-level one in a text column as
/// wide as the box's text area: Word fits auto and percentage widths to that
/// area, squeezing an auto-width table's wider grid into it down to its
/// longest words, and lets a fixed or dxa grid run past it.
pub(super) struct TextboxTable<'t> {
    table: &'t Table,
    col_widths: Vec<f32>,
    rows: Vec<RowLayout>,
}

impl<'t> TextboxTable<'t> {
    pub(super) fn layout(
        table: &'t Table,
        area_w: f32,
        ctx: &RenderContext,
        hf_sub: Option<&HfSubstitution>,
    ) -> Self {
        let mut col_widths = if table.fixed_layout {
            table.col_widths.clone()
        } else {
            let mut widths = auto_fit_columns(
                table,
                ctx.fonts,
                None,
                Some(area_w),
                table.autofit_overhang(ctx.compat_mode),
            );
            if table.auto_width {
                // Columns keep their longest word and widest picture: a table
                // that cannot shrink enough runs past the area.
                let min = autofit_min_widths(table, ctx.fonts);
                for (w, m) in widths.iter_mut().zip(&min) {
                    *w = w.max(*m);
                }
                let floor: f32 = min.iter().sum();
                // The room each column gives up is measured above its first
                // line, as in `auto_fit_columns`'s squeeze.
                if widths.iter().sum::<f32>() > area_w.max(floor) {
                    let room_floor = squeeze_floor_widths(table, ctx.fonts, &min);
                    squeeze_to_width(&mut widths, &room_floor, area_w.max(floor));
                }
            }
            widths
        };
        apply_table_width(table, ctx.fonts, &mut col_widths, area_w, ctx.compat_mode);
        let rows = compute_row_layouts(table, &col_widths, ctx, hf_sub);
        Self {
            table,
            col_widths,
            rows,
        }
    }

    pub(super) fn height(&self) -> f32 {
        let rows: f32 = self.rows.iter().map(|r| r.height).sum();
        rows + (outer_band(self.table.rows.first(), true)
            + outer_band(self.table.rows.last(), false))
            / 2.0
    }

    /// Draws the table from `cursor_y` down in the text area `area`, tagged
    /// as a Table in `tag`'s Sect.
    pub(super) fn render(
        &self,
        area: (f32, f32),
        cursor_y: &mut f32,
        content: &mut Content,
        ctx: &RenderContext,
        gradient_specs: &mut Vec<super::GradientSpec>,
        change_bars: &mut super::layout::ChangeBars,
        links: &mut Vec<LinkAnnotation>,
        tag: Option<super::textbox_render::StoryTag>,
        hf_sub: Option<&HfSubstitution>,
    ) {
        let total_w: f32 = self.col_widths.iter().sum();
        let left = aligned_table_left(self.table, area, total_w, ctx.compat_mode);
        let _origin = table_origin(ctx, self.table, (area.0, area.0 + area.1), left, total_w);
        let merge_spans = compute_merge_spans(self.table, &self.rows);
        *cursor_y -= outer_band(self.table.rows.first(), true) / 2.0;
        // ponytail: no comment balloons for text box cells; an enclosing
        // table keeps the anchors it collected.
        let anchors = ctx.cell_comment_anchors.borrow().len();
        let mut draw = |tag| {
            render_table_rows(
                self.table,
                &self.rows,
                &self.col_widths,
                left,
                &merge_spans,
                content,
                cursor_y,
                ctx,
                gradient_specs,
                change_bars,
                links,
                tag,
                0..usize::MAX,
                hf_sub,
                None,
                false,
            )
        };
        match tag {
            Some(super::textbox_render::StoryTag { tags, page, sect }) => {
                let mut table_tags = TableTags::for_table(tags, sect, self.table);
                draw(Some((&mut *tags, &mut table_tags, page)));
                table_tags.finish(tags);
            }
            None => draw(None),
        }
        ctx.cell_comment_anchors.borrow_mut().truncate(anchors);
        *cursor_y -= outer_band(self.table.rows.last(), false) / 2.0;
    }
}

/// Moves the anchors the cell renderers collected onto the page, merging a
/// comment that spans cells into one anchor at its last piece.
fn move_cell_comment_anchors(ctx: &RenderContext, page: &mut Vec<(u32, f32, f32, f32)>) {
    for a in ctx.cell_comment_anchors.borrow_mut().drain(..) {
        match page.iter_mut().find(|p| p.0 == a.0) {
            Some(p) => *p = a,
            None => page.push(a),
        }
    }
}

#[cfg(test)]
mod floating_nested_visibility_tests {
    use super::*;

    #[test]
    fn cell_shapes_hang_from_above_their_own_space_before() {
        // essential_records_questionnaire: 6pt before after 6pt after, the
        // gap is all the previous paragraph's (PDF y, up).
        assert_eq!(cell_shape_top(634.25, 6.0, 0.0), 628.25);
        // 18pt before after 6pt after: 12pt of the gap is the paragraph's.
        assert_eq!(cell_shape_top(640.25, 18.0, 12.0), 634.25);
        // A cell's first paragraph, and one that opens a page with what is
        // left of its space before, own the whole gap.
        assert_eq!(cell_shape_top(700.0, 6.0, 6.0), 700.0);
    }

    #[test]
    fn a_cell_line_offset_counts_from_the_cell_text() {
        use crate::model::{HRelativeFrom, HorizontalPosition};
        // essential_records_questionnaire: cell at 72.3pt, 5.4pt padding.
        let x = |pos, from| cell_connector_x(pos, from, (72.3, 467.5), 5.4, 468.0);
        let at = |o| HorizontalPosition::Offset(o);
        assert!((x(at(0.0), HRelativeFrom::Column) - 77.7).abs() < 1e-3);
        assert!((x(at(6.0), HRelativeFrom::Margin) - 83.7).abs() < 1e-3);
        // A page offset and an alignment keep the cell's edge.
        assert!((x(at(6.0), HRelativeFrom::Page) - 78.3).abs() < 1e-3);
        assert!((x(HorizontalPosition::AlignLeft, HRelativeFrom::Column) - 72.3).abs() < 1e-3);
    }

    #[test]
    fn a_split_rows_chunk_leaves_room_for_the_band_that_closes_its_page() {
        let extra = |borders: &str| {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr><w:tblBorders>{borders}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:body></w:document>"#
            );
            let doc = crate::docx::parse_document_xml(&xml);
            let crate::model::Block::Table(table) = &doc.sections[0].blocks[0] else {
                panic!("expected table")
            };
            page_end_extra(&table.rows[0])
        };
        let rule =
            |edge: &str, val: &str, sz: u32| format!(r#"<w:{edge} w:val="{val}" w:sz="{sz}"/>"#);
        let inside = rule("insideH", "single", 4);
        // The 0.5pt rule that closes the page: half of it is in the row.
        let single = rule("top", "single", 4) + &rule("bottom", "single", 4) + &inside;
        assert!((extra(&single) - 0.25).abs() < 1e-4);
        // A 2.25pt double outer border over the 0.5pt inside rule.
        let double = rule("top", "double", 6) + &rule("bottom", "double", 6) + &inside;
        assert!((extra(&double) - 2.0).abs() < 1e-4);
        assert_eq!(extra(""), 0.0);

        // finnish_event_rescue_plan_template p7: three one-line paragraphs of
        // 12.65pt between 0.5pt rules with 38.66pt of room. The third fits
        // by 0.21pt, but not with the 0.25pt of the closing rule under it.
        let line = || {
            CellContentItem::Paragraph(CellParagraphLayout {
                lines: vec![Default::default()],
                line_h: 12.65,
                ..Default::default()
            })
        };
        let cell = CellLayout {
            items: vec![line(), line(), line()],
            cm: CellMargins {
                top: 0.25,
                left: 0.0,
                bottom: 0.25,
                right: 0.0,
            },
            total_height: 38.45,
            trailing_space_after: 0.0,
            text_direction: Default::default(),
        };
        let split = |room: f32| find_cell_split(&cell, &CELL_START, room, false).item;
        assert_eq!(split(38.66), 3);
        assert_eq!(split(38.66 - extra(&single)), 2);
    }

    #[test]
    fn unstyled_tables_shift_after_the_first_page() {
        let shifts = |compat| [0.0, 0.5, 1.0, 1.5, 3.0, 4.5].map(|b| later_page_shift(b, compat));
        assert_eq!(shifts(15), [0.0, -0.25, 0.0, 0.25, 0.0, 0.25]);
        assert_eq!(shifts(14), [-0.5, -1.0, -1.0, -1.25, -3.0, -4.25]);
    }

    #[test]
    fn a_table_moved_to_the_next_page_starts_below_its_top_band() {
        use crate::display::Item;
        fn baselines(items: &[Item], out: &mut Vec<f32>) {
            for item in items {
                match item {
                    Item::Group(items) => baselines(items, out),
                    Item::Text(run) => out.push(run.matrix[5]),
                    _ => {}
                }
            }
        }
        // The table's baseline on the last page, after `filler`pt of page.
        let baseline = |filler: u32, position: &str| {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{}<w:tbl><w:tblPr>{position}<w:tblBorders><w:top w:val="single" w:sz="24"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000"/></w:trPr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#,
                if filler == 0 {
                    String::new()
                } else {
                    format!(
                        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{}" w:lineRule="exact"/></w:pPr></w:p>"#,
                        filler * 20
                    )
                }
            );
            let mut doc = crate::docx::parse_document_xml(&xml);
            let recording = super::super::canvas::Recording::start();
            super::super::render(&mut doc, &crate::ConvertOptions::default()).unwrap();
            let display = recording.finish().unwrap();
            let mut out = Vec::new();
            baselines(&display.pages.last().unwrap().items, &mut out);
            (display.pages.len(), out[0])
        };
        let (_, top) = baseline(0, "");
        let hoisted = r#"<w:tblpPr w:vertAnchor="text" w:tblpY="-1"/>"#;
        for position in ["", hoisted] {
            let (pages, moved) = baseline(620, position);
            assert_eq!(pages, 2);
            assert!(
                (moved - top).abs() < 0.3,
                "{position}: {moved} against {top}"
            );
        }
    }

    #[test]
    fn a_hoisted_table_stops_at_the_page_edge() {
        assert_eq!(hoisted_top(813.55, -530.55, 841.9), 841.9);
        assert_eq!(hoisted_top(500.0, -100.0, 841.9), 600.0);
        assert_eq!(hoisted_top(500.0, 20.0, 841.9), 500.0);
    }

    #[test]
    fn an_exact_row_cuts_off_what_its_cells_draw_past_it() {
        // A 20pt row holding a nested table of two 20pt rows: with an exact
        // height the row stays 20pt and its cell is clipped to that; an
        // at-least row grows and clips nothing vertically.
        let clip_heights = |rule: &str| {
            let nested_row = r#"<w:tr><w:trPr><w:trHeight w:val="400"/></w:trPr><w:tc><w:p><w:r><w:t>In</w:t></w:r></w:p></w:tc></w:tr>"#;
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:hRule="{rule}" w:val="400"/></w:trPr><w:tc><w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{nested_row}{nested_row}</w:tbl><w:p/></w:tc></w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#
            );
            let mut doc = crate::docx::parse_document_xml(&xml);
            let options = crate::ConvertOptions::default();
            let pdf = super::super::render_pass(&mut doc, None, &[], None, &options, None)
                .unwrap()
                .0;
            let mut heights = Vec::new();
            let mut rest = &pdf[..];
            while let Some(at) = rest.windows(7).position(|w| w == b"stream\n") {
                rest = &rest[at + 7..];
                let end = rest
                    .windows(9)
                    .position(|w| w == b"endstream")
                    .unwrap_or(rest.len());
                if let Ok(data) = miniz_oxide::inflate::decompress_to_vec_zlib(&rest[..end]) {
                    let text = String::from_utf8_lossy(&data).into_owned();
                    let ops: Vec<&str> = text.split_ascii_whitespace().collect();
                    for i in 5..ops.len() {
                        if ops[i] == "W" && ops[i - 1] == "re" {
                            heights.push(ops[i - 2].parse::<f32>().unwrap());
                        }
                    }
                }
            }
            heights
        };
        let exact = clip_heights("exact");
        assert!(exact.contains(&20.0), "{exact:?}");
        let at_least = clip_heights("atLeast");
        assert!(!at_least.contains(&20.0), "{at_least:?}");
    }

    #[test]
    fn bottom_to_top_frame_maps_the_virtual_cell_onto_the_physical_one() {
        let cm = CellMargins {
            top: 1.0,
            left: 3.5,
            bottom: 2.0,
            right: 4.5,
        };
        let (m, vcm) = bottom_to_top_frame(100.0, 400.0, 20.0, &cm);
        let apply = |x: f32, y: f32| (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]);
        // Virtual cell: 50pt along the line (the row height), 20pt across (the column).
        assert_eq!(apply(0.0, 20.0), (100.0, 400.0)); // line start, top edge: bottom left
        assert_eq!(apply(50.0, 20.0), (100.0, 450.0)); // line end: top left
        assert_eq!(apply(0.0, 0.0), (120.0, 400.0)); // last line's side: right
        // Lines start at the bottom margin and their tops face the left margin.
        assert_eq!(
            (vcm.left, vcm.right, vcm.top, vcm.bottom),
            (2.0, 1.0, 3.5, 4.5)
        );
    }

    #[test]
    fn top_to_bottom_frame_turns_the_virtual_cell_clockwise() {
        let cm = CellMargins {
            top: 1.0,
            left: 3.5,
            bottom: 2.0,
            right: 4.5,
        };
        let (m, vcm) = top_to_bottom_frame(100.0, 450.0, &cm);
        let apply = |x: f32, y: f32| (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]);
        // Virtual cell: 50pt along the line (the row height), 20pt across (the column).
        assert_eq!(apply(0.0, 20.0), (120.0, 450.0)); // line start, top edge: top right
        assert_eq!(apply(50.0, 20.0), (120.0, 400.0)); // line end: bottom right
        assert_eq!(apply(0.0, 0.0), (100.0, 450.0)); // last line's side: left
        // A glyph's advance points down the page and its top to the right,
        // Word's [0 -1 1 0].
        assert_eq!((m[0], m[1], m[2], m[3]), (0.0, -1.0, 1.0, 0.0));
        // Lines start at the top margin and their tops face the right margin.
        assert_eq!(
            (vcm.left, vcm.right, vcm.top, vcm.bottom),
            (1.0, 2.0, 4.5, 3.5)
        );
    }

    #[test]
    fn only_east_asian_text_stands_upright_in_a_top_to_bottom_cell() {
        let upright = |text: &str, direction: &str| {
            let doc = crate::docx::parse_document_xml(&format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:textDirection w:val="{direction}"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"#
            ));
            let Block::Table(t) = &doc.sections[0].blocks[0] else {
                panic!("expected a table");
            };
            stacks_upright(&t.rows[0].cells[0])
        };
        assert!(upright("&#x59d3;&#x540d;", "tbRl"));
        assert!(!upright("&#x633;&#x646;&#x629;", "tbRl"));
        assert!(!upright("Name", "tbRl"));
        assert!(!upright("&#x59d3;&#x540d;", "btLr"));
    }

    #[test]
    fn split_row_first_fragment_aligns_what_it_draws() {
        let para = |n: usize, space_after: f32| {
            CellContentItem::Paragraph(CellParagraphLayout {
                lines: (0..n)
                    .map(|_| super::super::layout::TextLine::default())
                    .collect(),
                line_h: 10.0,
                space_after,
                ..Default::default()
            })
        };
        let cell = |items: Vec<CellContentItem>| CellLayout {
            items,
            cm: CellMargins::default(),
            total_height: 0.0,
            trailing_space_after: 0.0,
            text_direction: crate::model::TextDirection::default(),
        };
        let done = CellCursor::at(1, 0);
        // A finished one-line cell keeps its space after, as unsplit.
        let short = cell(vec![para(1, 10.0)]);
        let offset = |v, c: &CellLayout, end| first_fragment_valign_offset(v, c, end, 50.0, 500.0);
        assert_eq!(offset(CellVAlign::Bottom, &short, &done), 30.0);
        assert_eq!(offset(CellVAlign::Center, &short, &done), 15.0);
        assert_eq!(offset(CellVAlign::Top, &short, &done), 0.0);
        // A cell cut after four of its eight lines aligns those four.
        let long = cell(vec![para(8, 0.0)]);
        assert_eq!(
            offset(CellVAlign::Bottom, &long, &CellCursor::at(0, 4)),
            10.0
        );
    }

    #[test]
    fn a_nested_tables_left_band_is_inside_its_cell() {
        let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"#;
        let doc = crate::docx::parse_document_xml(xml);
        let crate::model::Block::Table(table) = &doc.sections[0].blocks[0] else {
            panic!("table");
        };
        assert_eq!(nested_left(table, 71.75), 72.0);
    }

    #[test]
    fn a_right_to_left_table_of_word_2013_sits_half_a_band_left() {
        let left = |props: &str, area: (f32, f32), width: f32| {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr><w:bidiVisual/>{props}<w:tblBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"#
            );
            let doc = crate::docx::parse_document_xml(&xml);
            let crate::model::Block::Table(table) = &doc.sections[0].blocks[0] else {
                panic!("table");
            };
            aligned_table_left(table, area, width, 15)
        };
        // persian_isfahan_livestock_statistics: 479.3pt wide at a 540pt
        // margin, indent -0.25pt; Word's right grid line is at 539.75.
        let isfahan = left(r#"<w:tblInd w:w="-5" w:type="dxa"/>"#, (72.0, 468.0), 479.3);
        assert!((isfahan + 479.3 - 539.75).abs() < 1e-3, "{isfahan}");
        // saudi_valuers_board_candidacy_form: centred, 474.85pt wide in
        // 493.2pt from 51.05; Word's right grid line is on pixel 2139.
        let saudi = left(r#"<w:jc w:val="center"/>"#, (51.05, 493.2), 474.85);
        assert!((saudi + 474.85 - 534.825).abs() < 1e-3, "{saudi}");
    }

    #[test]
    fn a_border_wider_than_the_cell_margin_outdents_the_table() {
        let left = |margin: u32| {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders><w:left w:val="single" w:sz="2" w:space="0" w:color="auto"/></w:tblBorders><w:tblCellMar><w:left w:w="{margin}" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"#
            );
            let doc = crate::docx::parse_document_xml(&xml);
            let crate::model::Block::Table(table) = &doc.sections[0].blocks[0] else {
                panic!("table");
            };
            aligned_table_left(table, (72.0, 468.0), 100.0, 14)
        };
        // Half the 0.25pt band is 2.5 twips: 3 whole ones.
        assert!((left(0) - 71.85).abs() < 1e-3, "{}", left(0));
        assert!((left(108) - 66.6).abs() < 1e-3, "{}", left(108));
    }

    #[test]
    fn the_last_line_keeps_its_whole_box_for_valign() {
        // taiwan_image_exhibition_product_form: a 14pt line that 1.67 line
        // spacing makes 40pt high fills its centred cell and stays at the
        // top, in the face Word too substitutes for the missing 標楷體.
        let items = vec![CellContentItem::Paragraph(CellParagraphLayout {
            line_h: 40.0,
            font_size: 14.0,
            ..Default::default()
        })];
        let content_h = cell_content_h_for_valign(&items);
        assert_eq!(valign_offset(CellVAlign::Center, 40.0, content_h), 0.0);
    }

    #[test]
    fn zero_flow_height_does_not_hide_nested_fields() {
        let items = vec![CellContentItem::NestedTable {
            col_widths: vec![80.0],
            rows: vec![RowLayout {
                height: 12.0,
                cells: vec![],
                split_min: None,
                keeps_next: false,
            }],
            space_before: 0.0,
            floating_offset: Some(0.0),
            floating_x_offset: None,
            bottom_band: 0.0,
        }];
        assert_eq!(items[0].height(), 0.0);
        assert!(cell_has_visible_content(&items));
    }
}
