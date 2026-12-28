use std::collections::{HashMap, HashSet};

use crate::fonts::FontEntry;

use super::canvas::Content;
use crate::display::StructType;

use crate::model::{
    EmbeddedImage, ImageReflection, LabelSuffix, LineSpacing, Paragraph, Run, SectionProperties,
    ShapeFill, ShapeGeometry, Table, TextAnchor, Textbox,
};

use super::color::{ShapeText, fill_rgb, set_fill_alpha, stroke_rgb};
use super::header_footer::resolve_tb_y_top;
use super::helpers::{
    align_offset, drops_space_after, effective_space_after, effective_space_before,
};
use super::layout::{
    LineGrid, LineOpts, LinkAnnotation, LinkTagger, RenderOpts, TextLine, build_lines,
    line_max_image_h, lines_height, picture_line_bottom, render_paragraph_lines,
    tallest_run_metrics,
};
use super::list_label::render_list_label;
use super::positioning::resolve_h_position;
use super::shape_path::draw_shape_path;
use super::table::TextboxTable;
use super::tagging::{Lists, Tags};
use super::wordart;
use super::{GradientSpec, RenderContext, render_shape_fill, resolve_line_h};

/// Returns the block image for an image-only textbox paragraph (no text).
/// Textbox paragraphs are parsed with `resolve_drawings: false`, so the
/// `inline_image_count == 1 && !has_text` promotion in `docx::paragraph`
/// doesn't fire — `tp.image` stays `None` and the image lives on a run.
/// This helper re-derives the block image at render time so callers can
/// size the paragraph as image-height (not text-line-height) and emit the
/// image directly instead of going through line layout.
pub(super) fn textbox_para_block_image(tp: &Paragraph) -> Option<&EmbeddedImage> {
    if let Some(img) = &tp.image {
        return Some(img);
    }
    let has_text = tp.runs.iter().any(|r| !r.text.is_empty() || r.is_tab);
    if has_text || tp.runs.iter().any(Run::underlined_picture) {
        return None;
    }
    tp.runs.iter().find_map(Run::shown_image)
}

/// `textbox_para_block_image` unless the paragraph's lines are exact: an exact
/// line keeps its height and its picture stands on the baseline above it, cut
/// at the box (Word example: a 100pt picture in an exactly 12pt line of a
/// shape-fitted box leaves the box 12pt tall, the picture shown inside it).
fn box_block_image<'p>(tp: &'p Paragraph, ctx: &RenderContext) -> Option<&'p EmbeddedImage> {
    textbox_para_block_image(tp).filter(|_| !exact_lines(tp, ctx))
}

fn exact_lines(tp: &Paragraph, ctx: &RenderContext) -> bool {
    matches!(
        tp.line_spacing.unwrap_or(ctx.doc_line_spacing),
        LineSpacing::Exact(_)
    )
}

fn exact_picture_line(tp: &Paragraph, ctx: &RenderContext) -> bool {
    exact_lines(tp, ctx) && tp.runs.iter().any(|r| r.shown_image().is_some())
}

/// A picture-only paragraph's height: the picture plus the leading multiple
/// line spacing gives it, `picture_line_bottom` (Word: a 50pt picture in 10pt
/// Calibri steps 50, 51.6 and 56.1 at 1, 1.13 and 1.5 lines).
fn image_block_height(img: &EmbeddedImage, tp: &Paragraph, ctx: &RenderContext) -> f32 {
    let h = img.display_height + img.layout_extra_height;
    match tp.line_spacing.unwrap_or(ctx.doc_line_spacing) {
        ls @ LineSpacing::Auto(_) => {
            h + picture_line_bottom(&tp.runs, tp, ctx.fonts, ls, ctx.compat_mode)
        }
        LineSpacing::AtLeast(min) => h.max(min),
        LineSpacing::Exact(_) => h,
    }
}

/// Rendered height of a textbox: the stored height, or for `a:spAutoFit` shapes the
/// height of their content (Word shrinks or grows the shape to fit). Shared by body
/// and table-cell textboxes so a cell-anchored autofit box does not keep Word's
/// 110.6pt default and paint over neighbouring shapes (japanese_land_development p1).
pub(super) fn textbox_height(tb: &Textbox, ctx: &RenderContext) -> f32 {
    // Vertical text grows a fitted box's width instead (`textbox_width`).
    if matches!(tb.auto_fit, crate::model::AutoFit::Shape) && tb.text_turn_deg() == 0.0 {
        let area_w = tb.text_area(0.0).0.max(0.0);
        let tmp_w = if tb.no_text_wrap { 10000.0 } else { area_w };
        let h = StoryPart::whole(tb).height(tmp_w, area_w, ctx);
        h + tb.margin_top + tb.margin_bottom + wordart::shadow_growth(tb)
    } else {
        tb.height_pt
    }
}

/// A box's width: a fitted box of vertical text grows (or shrinks) across to
/// its text and keeps its height (textbox-vertical-text box 13: 40pt grows to
/// about 70pt from its left edge).
pub(super) fn textbox_width(tb: &Textbox, ctx: &RenderContext) -> f32 {
    if tb.text_turn_deg() == 0.0 || !matches!(tb.auto_fit, crate::model::AutoFit::Shape) {
        return tb.width_pt;
    }
    let line_w = tb.text_area(tb.height_pt).0.max(0.0);
    StoryPart::whole(tb).height(line_w, line_w, ctx) + tb.margin_left + tb.margin_right
}

/// The part of a story a box shows: its paragraphs and the tables among
/// them, each with the index of the shown paragraph it comes before (the
/// paragraph count for tables whose paragraph a later box shows).
pub(super) struct StoryPart<'t> {
    pub(super) paragraphs: &'t [Paragraph],
    tables: Vec<(usize, &'t Table)>,
}

#[derive(Clone, Copy)]
enum Block<'t> {
    Table(usize, &'t Table),
    Para(usize),
}

/// A story's tables and paragraphs in reading order, each table before the
/// paragraph whose index it carries.
fn story_blocks<'t>(
    paragraphs: &'t [Paragraph],
    tables: &'t [(usize, Table)],
) -> impl Iterator<Item = Block<'t>> {
    (0..paragraphs.len()).flat_map(move |i| {
        tables
            .iter()
            .filter(move |(at, _)| *at == i)
            .map(|(at, t)| Block::Table(*at, t))
            .chain(std::iter::once(Block::Para(i)))
    })
}

impl<'t> StoryPart<'t> {
    /// The box's own paragraphs and tables.
    pub(super) fn whole(tb: &'t Textbox) -> Self {
        Self::slice(&tb.paragraphs, &tb.tables, 0..usize::MAX)
    }

    /// The blocks in `range` of the story's `story_blocks`.
    fn slice(
        paragraphs: &'t [Paragraph],
        tables: &'t [(usize, Table)],
        range: std::ops::Range<usize>,
    ) -> Self {
        let mut first = None;
        let mut end = 0;
        let mut shown = Vec::new();
        for block in story_blocks(paragraphs, tables)
            .skip(range.start)
            .take(range.len())
        {
            let at = match block {
                Block::Table(at, t) => {
                    shown.push((at, t));
                    at
                }
                Block::Para(i) => {
                    end = i + 1;
                    i
                }
            };
            first.get_or_insert(at);
        }
        let start = first.unwrap_or(0);
        Self {
            tables: shown.into_iter().map(|(at, t)| (at - start, t)).collect(),
            paragraphs: &paragraphs[start..end.max(start)],
        }
    }

    pub(super) fn is_empty(&self) -> bool {
        self.paragraphs.is_empty() && self.tables.is_empty()
    }

    /// The story's height: its paragraphs with their spacing at text width
    /// `text_w`, and its tables in a text area `area_w` wide.
    fn height(&self, text_w: f32, area_w: f32, ctx: &RenderContext) -> f32 {
        let paras: f32 = self
            .paragraphs
            .iter()
            .enumerate()
            .map(|(i, tp)| {
                let prev = i.checked_sub(1).map(|j| &self.paragraphs[j]);
                effective_space_before(tp, prev, ctx.compat_mode)
                    + paragraph_body_height(tp, text_w, ctx)
                    + effective_space_after(tp, self.paragraphs.get(i + 1))
            })
            .sum();
        let tables: f32 = self
            .tables
            .iter()
            .map(|(_, t)| TextboxTable::layout(t, area_w, ctx, None).height())
            .sum();
        paras + tables
    }
}

/// How far a box's story starts below the top of its text area: Word centres
/// or bottom-aligns it (anchor ctr/b) in the room it leaves in `avail_h`.
pub(super) fn anchor_offset(
    tb: &Textbox,
    story: &StoryPart,
    text_w: f32,
    area_w: f32,
    avail_h: f32,
    ctx: &RenderContext,
) -> f32 {
    let gap = || (avail_h - story.height(text_w, area_w, ctx)).max(0.0);
    match tb.text_anchor {
        TextAnchor::Top => 0.0,
        TextAnchor::Middle => gap() / 2.0,
        TextAnchor::Bottom => gap(),
    }
}

/// A label followed by nothing or a space puts the text right after it, as
/// in the body (pediatric_triage's `suff nothing` Symbol bullets: Word
/// starts "History/Physical" 5.0pt past the bullet, its advance at 11pt).
fn untabbed_label_hanging(tp: &Paragraph, fonts: &HashMap<String, FontEntry>) -> Option<f32> {
    (!tp.list_label.is_empty() && tp.list_label_suff != LabelSuffix::Tab)
        .then(|| super::list_label::text_hanging(tp, 0.0, fonts))
}

/// A textbox paragraph's height without its spacing, at text width `text_w`.
fn paragraph_body_height(tp: &Paragraph, text_w: f32, ctx: &RenderContext) -> f32 {
    if let Some(img) = box_block_image(tp, ctx) {
        return image_block_height(img, tp, ctx);
    }
    let tw = (text_w - tp.indent_left - tp.indent_right).max(1.0);
    let hang = if let Some(hang) = untabbed_label_hanging(tp, ctx.fonts) {
        hang
    } else if !tp.list_label.is_empty() {
        match tp.num_level_tab_stop {
            Some(nts)
                if nts < tp.indent_left && (tp.indent_left - tp.indent_hanging).abs() < 0.5 =>
            {
                (tp.indent_left - nts).max(0.0)
            }
            _ if tp.indent_first_line > 0.0 && tp.indent_hanging == 0.0 => -tp.indent_first_line,
            _ => 0.0,
        }
    } else if tp.indent_hanging > 0.0 {
        tp.indent_hanging
    } else {
        -tp.indent_first_line
    };
    let laid = layout_box_paragraph(tp, &tp.runs, tw, hang, ctx);
    lines_height(&laid.lines, laid.line_h, laid.metrics) + laid.label_boost
}

/// How far a list label reaching above the text lowers a box paragraph's
/// first baseline; the paragraph grows by as much and the lines below keep
/// their pitch, as in the body and table cells (pediatric_triage: 11pt
/// Symbol bullets in its Calibri boxes step 14.0pt to the bullet line, 13.5
/// to its wrapped second line).
fn box_label_boost(
    tp: &Paragraph,
    fonts: &HashMap<String, FontEntry>,
    ls: LineSpacing,
    (fs, lhr, ar): (f32, Option<f32>, Option<f32>),
) -> f32 {
    let line_h = resolve_line_h(ls, fs, lhr);
    (super::label_boosted_line_h(tp, fonts, line_h, ls, fs, lhr, ar) - line_h).max(0.0)
}

/// A textbox paragraph's lines as they render, pictures included: a
/// shape-fitted box is as tall as they are (Word example: a box of only an
/// underlined 100pt picture in a 16pt Tahoma run is 103.8pt tall).
struct BoxParagraph {
    lines: Vec<TextLine>,
    line_h: f32,
    font_size: f32,
    first_ascent: f32,
    /// How far the list label lowers the first baseline (in `first_ascent`)
    /// and lengthens the paragraph beyond its lines.
    label_boost: f32,
    /// (ascent, descent) for picture lines, see `inline_line_advance`.
    metrics: (f32, f32),
    /// The page grid the lines are drawn on.
    grid: LineGrid,
}

fn layout_box_paragraph(
    tp: &Paragraph,
    runs: &[Run],
    text_w: f32,
    hanging: f32,
    ctx: &RenderContext,
) -> BoxParagraph {
    let ls = tp.line_spacing.unwrap_or(ctx.doc_line_spacing);
    let exact = matches!(ls, LineSpacing::Exact(_));
    let inline_imgs = super::layout::run_image_map(runs, ctx.textbox_image_names);
    let inline_effects = super::layout::run_image_map(runs, ctx.effect_textbox_names);
    let mut lines = build_lines(
        runs,
        ctx,
        text_w,
        ctx.cjk(true, tp),
        &LineOpts {
            inline_images: Some(&inline_imgs),
            effects: Some(&inline_effects),
            tab_stops: &tp.tab_stops,
            indent_left: tp.indent_left,
            indent_right: tp.indent_right,
            hanging,
            ..Default::default()
        },
    );
    let (fs, lhr, ar) = tallest_run_metrics(runs, ctx.fonts);
    // A paragraph of only tabs is sized by its break or mark, not by the
    // tab runs (`size_unsized_lines`).
    let (fs, (lhr, ar)) = if runs.iter().all(|r| r.is_tab || r.vanish) {
        super::unsized_line_font(tp, fs, ctx.fonts)
    } else {
        (fs, (lhr, ar))
    };
    let line_h = resolve_line_h(ls, fs, lhr);
    let text_ascent = fs * ar.unwrap_or(0.75);
    let first_ascent = super::layout::boxed_line_ascent(ls, line_h, fs, lhr, ar, runs, ctx.fonts)
        .unwrap_or(text_ascent);
    // Each line is as tall as its own runs, as in the body: air_pollution's
    // 10.5pt dot-leader line before a break steps 18.1 at 1.5 lines, not
    // the 20.7 of the paragraph's 12pt text.
    if !lines.is_empty() && !exact {
        super::layout::size_lines_by_own_runs(
            &mut lines,
            ctx.fonts,
            ls,
            line_h,
            text_ascent,
            1.0,
            tp.text_alignment,
        );
        super::size_break_lines(&mut lines, runs, ls, line_h, ctx.fonts);
        super::size_unsized_lines(
            &mut lines,
            tp,
            runs,
            ls,
            (line_h, fs, first_ascent),
            ctx.fonts,
        );
        super::size_mark_line(&mut lines, tp, runs, ls, lhr, ctx.fonts);
        super::size_tab_mark_line(&mut lines, tp, ls, lhr, ctx.fonts);
    }
    let label_boost = if lines.is_empty() {
        0.0
    } else {
        box_label_boost(tp, ctx.fonts, ls, (fs, lhr, ar))
    };
    let first_ascent = first_ascent + label_boost;
    let descent = if inline_imgs.is_empty() {
        0.0
    } else {
        picture_line_bottom(runs, tp, ctx.fonts, ls, ctx.compat_mode)
    };
    let picture_ascent = if exact {
        lines
            .iter()
            .map(line_max_image_h)
            .fold(text_ascent, f32::max)
    } else {
        // A picture lowers the baseline only past where the line already puts
        // it, as in the body: under an at-least minimum that is the box's foot
        // less the descent (Word example: 10pt Arial beside a 26.2pt picture
        // under 40pt stands 38.3pt below the box top, not 55).
        first_ascent
    };
    BoxParagraph {
        lines,
        line_h,
        font_size: fs,
        first_ascent,
        label_boost,
        metrics: (picture_ascent, descent),
        grid: LineGrid {
            label_boost,
            ..LineGrid::new(
                ctx.page_height.get(),
                first_ascent,
                ls,
                line_h,
                fs * lhr.unwrap_or(1.2),
                text_ascent,
                tp.space_after,
            )
        },
    }
}

/// The part of its story a linked box shows: after what the boxes before it
/// hold, and only what fits when a later box takes the rest (torture_test's
/// second paragraph opens the right-hand box). A box always keeps its first
/// table or paragraph, also one taller than the box, and what follows moves
/// on (text-box-table-linked-tall). ponytail: whole paragraphs and tables;
/// Word splits a story between lines and table rows.
pub(super) fn story_window<'t>(tb: &'t Textbox, height: f32, ctx: &RenderContext) -> StoryPart<'t> {
    let Some(link) = &tb.link else {
        return StoryPart::whole(tb);
    };
    // A chain outside the body was never linked: its first box keeps the text.
    let (paras, tables) = if link.story.is_empty() {
        (&tb.paragraphs[..], &tb.tables[..])
    } else {
        (&link.story[..], &link.tables[..])
    };
    let mut start = 0;
    for &area in &link.before {
        start += blocks_fitting(paras, tables, start, area, ctx);
    }
    let end = if link.continues {
        start + blocks_fitting(paras, tables, start, tb.text_area(height), ctx)
    } else {
        usize::MAX
    };
    StoryPart::slice(paras, tables, start..end)
}

/// How many of the story's blocks from `start` on a text area holds, at
/// least one when there are any.
fn blocks_fitting(
    paras: &[Paragraph],
    tables: &[(usize, Table)],
    start: usize,
    (w, h): (f32, f32),
    ctx: &RenderContext,
) -> usize {
    let mut used = 0.0;
    let mut n = 0;
    for block in story_blocks(paras, tables).skip(start) {
        let (height, after) = match block {
            Block::Table(_, t) => (TextboxTable::layout(t, w, ctx, None).height(), 0.0),
            Block::Para(i) => (
                paras[i].space_before + paragraph_body_height(&paras[i], w, ctx),
                paras[i].space_after,
            ),
        };
        if n > 0 && used + height > h + 0.01 {
            break;
        }
        used += height + after;
        n += 1;
    }
    n
}

/// An effect raster over `frame` (x, bottom, w, h) grown by `pad` on every side.
/// A shape's `a:outerShdw` under the box `frame` (x, bottom, w, h): Word
/// exports it as a masked picture of the shape (mechanical_engineering_
/// programme_spec's boxes: black at 40%, 6pt down-left, no blur). Draw it
/// before anything else the shape draws.
/// ponytail: filled shapes only; an unfilled one shadows its outline and text
/// in Word.
pub(super) fn draw_shape_shadow(
    content: &mut Content,
    tb: &Textbox,
    frame: (f32, f32, f32, f32),
    ctx: &RenderContext,
) {
    let Some(shadow) = tb
        .shadow
        .as_ref()
        .filter(|_| tb.fill.is_some() || tb.picture_fill.is_some())
    else {
        return;
    };
    let (x, y, w, h) = frame;
    let (name, pad) = ctx.shape_rasters.borrow_mut().shadow(tb, (w, h), shadow);
    let at = (x + shadow.offset_x, y - shadow.offset_y, w, h);
    draw_padded_raster(content, &name, at, pad);
}

fn draw_padded_raster(
    content: &mut Content,
    name: &str,
    (x, y, w, h): (f32, f32, f32, f32),
    pad: f32,
) {
    super::shape_path::render_image_with_clip(
        content,
        name,
        x - pad,
        y - pad,
        w + 2.0 * pad,
        h + 2.0 * pad,
        None,
    );
}

/// `a:reflection` on a shape: its fill mirrored under it, fading from
/// `start_alpha` to `end_alpha` over `end_pos` of its height. Layers all start
/// at the top and reach one band further each, so their opacities stack
/// to the fade without seams between bands.
/// ponytail: the fill only (no outline or text), for shapes whose fill or
/// outline the reflection raster cannot draw.
fn draw_shape_reflection(
    content: &mut Content,
    refl: &ImageReflection,
    color: [u8; 3],
    (x, y, w, h): (f32, f32, f32, f32),
    shape: &ShapeGeometry,
    alpha_states: &mut HashSet<u8>,
) {
    const BANDS: usize = 8;
    let top = y - refl.distance;
    let band_h = h * refl.end_pos / BANDS as f32;
    let target = |k: usize| {
        let t = (k as f32 + 0.5) / BANDS as f32;
        refl.start_alpha + (refl.end_alpha - refl.start_alpha) * t
    };
    content.save_state();
    // The mirror image of a symmetric shape is the shape itself.
    draw_shape_path(content, x, top - h, w, h, shape);
    content.clip_nonzero();
    content.end_path();
    fill_rgb(content, color);
    for k in (0..BANDS).rev() {
        // Band k lies under layers k.., so layer k adds what band k + 1 lacks.
        let below = if k + 1 < BANDS { target(k + 1) } else { 0.0 };
        let alpha = 1.0 - (1.0 - target(k)) / (1.0 - below);
        set_fill_alpha(content, alpha, alpha_states);
        content.rect(x, top - (k + 1) as f32 * band_h, w, (k + 1) as f32 * band_h);
        content.fill_nonzero();
    }
    content.restore_state();
}

/// A text box's outline, dashed by its `a:prstDash`. Word strokes a
/// rectangle as `re`, from its bottom-left corner, which sets where a dash
/// pattern starts (shape-outline-dash).
pub(super) fn stroke_textbox_outline(
    content: &mut Content,
    tb: &Textbox,
    x: f32,
    y: f32,
    width: f32,
    height: f32,
) {
    let Some(stroke) = tb.stroke_color.filter(|_| tb.stroke_width > 0.0) else {
        return;
    };
    content.save_state();
    if !tb.stroke_dash.is_empty() {
        content.set_dash_pattern(tb.stroke_dash.iter().map(|d| d * tb.stroke_width), 0.0);
    }
    stroke_rgb(content, stroke);
    let is_rect = tb.shape_type.preset.as_deref() == Some("rect") && tb.shape_type.custom.is_none();
    // Each line of a compound outline strokes the geometry grown by its
    // offset: exact for a rectangle (Word's own rings), and for curves close
    // to the offset outline Word flattens.
    // An open path (an elbow connector) has no inside to grow from: each
    // line runs parallel to it instead, mitred at the corners.
    let open = (tb.stroke_compound != crate::model::CompoundLine::Single)
        .then(|| super::shape_path::open_stroke_polylines(&tb.shape_type, width, height))
        .flatten();
    for &(offset, thickness) in tb.stroke_compound.lines() {
        let o = offset * tb.stroke_width;
        content.set_line_width(thickness * tb.stroke_width);
        if let Some(lines) = &open {
            // Where a curve is tighter than the offset, the parallel line
            // folds back on itself; a low limit keeps those folds from
            // stroking into spikes while right-angle elbows stay mitred.
            content.set_miter_limit(2.0);
            for line in lines {
                let shifted = super::shape_path::offset_polyline(line, o);
                for (i, &(px, py)) in shifted.iter().enumerate() {
                    if i == 0 {
                        content.move_to(x + px, y + py);
                    } else {
                        content.line_to(x + px, y + py);
                    }
                }
            }
            content.stroke();
            continue;
        }
        let (x, y, width, height) = (x - o, y - o, width + 2.0 * o, height + 2.0 * o);
        if is_rect {
            content.rect(x, y, width, height);
        } else {
            super::shape_path::draw_shape_stroke_path(content, x, y, width, height, &tb.shape_type);
        }
        content.stroke();
    }
    content.restore_state();
}

/// A text box's picture fill, stretched over `frame` (x, bottom, w, h) and
/// clipped to the shape.
pub(super) fn render_picture_fill(
    content: &mut Content,
    tb: &Textbox,
    (x, y, w, h): (f32, f32, f32, f32),
    ctx: &RenderContext,
) {
    if let Some(name) = tb
        .picture_fill
        .as_ref()
        .and_then(|img| ctx.textbox_image_names.get(&img.id))
    {
        super::shape_path::render_image_with_clip(content, name, x, y, w, h, Some(&tb.shape_type));
    }
}

pub(super) fn render_single_textbox(
    tb: &Textbox,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    slot_top: f32,
    content: &mut Content,
    gradient_specs: &mut Vec<GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
    ctx: &RenderContext,
    page_links: &mut Vec<LinkAnnotation>,
    // Tags its text, otherwise an artifact, in a Sect hoisted after the anchor
    // paragraph; `content` must be inside the default artifact.
    tags: &mut Tags,
    page: usize,
    alpha_states: &mut HashSet<u8>,
) {
    // A group's wrap placeholder: nothing to draw or tag.
    if tb.paragraphs.is_empty()
        && tb.link.is_none()
        && tb.fill.is_none()
        && tb.picture_fill.is_none()
        && tb.stroke_color.is_none()
    {
        return;
    }
    let sect = tags.hoist(StructType::Sect, tb.anchor_seq);
    let tb_w = textbox_width(tb, ctx);
    let tb_x = resolve_h_position(
        tb.h_relative_from,
        &tb.h_position,
        tb.effect_extent.horizontal(tb_w),
        sp,
        col_x,
        col_w,
        text_width,
        ctx.sheet(page),
    );
    let tb_height = textbox_height(tb, ctx);
    let story = story_window(tb, tb_height, ctx);
    let tb_y_top = resolve_tb_y_top(
        tb.v_relative_from,
        &tb.v_position,
        tb.v_span(tb_height),
        sp,
        slot_top,
    );
    log::debug!(
        "TEXTBOX x={tb_x:.1} top={tb_y_top:.1} w={:.1} h={tb_height:.1} rot={} paras={}",
        tb_w,
        tb.rotation_deg,
        story.paragraphs.len()
    );
    let rotated = rotate_about_center(content, tb.rotation_deg, tb_x, tb_y_top, tb_w, tb_height);
    let warped = tb
        .text_warp
        .as_ref()
        .is_some_and(|w| w.preset != "textNoShape");
    // Vertical text lays out in the turned frame and is drawn turned back
    // onto the box.
    let turn = tb.text_turn_deg();
    let grid_shift =
        (!rotated && turn == 0.0).then(|| ctx.valign_offsets.get(page).copied().unwrap_or(0.0));
    let _frame = grid_shift.is_none().then(|| ctx.turned_frame());

    let frame = (tb_x, tb_y_top - tb_height, tb_w, tb_height);
    let (tx, ty_top, tw, th) = tb.text_frame(tb_x, tb_y_top, tb_w, tb_height);
    let [ml, mr, mt, mb] = tb.insets();
    // Lay text out within the shape's text rectangle (e.g. an arrow's body,
    // not its head). For plain rectangles this is the full box, so non-shape
    // textboxes are unaffected. Body-margin insets apply within the text rect.
    let (txt_l, txt_b, txt_w, txt_h) =
        super::shape_path::shape_text_rect(&tb.shape_type, tw, th).unwrap_or((0.0, 0.0, tw, th));
    let text_top = ty_top - th + txt_b + txt_h;

    let content_x = tx + txt_l + ml;
    let natural_w = (txt_w - ml - mr).max(0.0);
    // no_text_wrap uses a huge width for line-breaking to prevent wrapping,
    // but alignment still uses the natural textbox width
    let content_w = if tb.no_text_wrap { 10000.0 } else { natural_w };
    let align_w = natural_w;

    // WordArt uses the full frame height, including the vertical insets.
    // VML WordArt fitted to its shape is not clipped to it, as a header's is
    // not: podenzana's banner has its shadow 2pt past the box's right and
    // bottom edges.
    let needs_clip = !(warped && tb.fit_shape)
        && (!matches!(tb.auto_fit, crate::model::AutoFit::Shape)
            || story
                .paragraphs
                .iter()
                .any(|tp| exact_picture_line(tp, ctx)));
    let inner_bottom = ty_top - th + txt_b + mb;
    let inner_h = (text_top - mt - inner_bottom).max(0.0);
    let picture_clip =
        (needs_clip && !tb.in_group).then_some((content_x, inner_bottom, natural_w, inner_h));

    let available = txt_h - mt - mb;
    let anchor_offset = anchor_offset(tb, &story, content_w, natural_w, available, ctx);
    let text_start = text_top - mt - anchor_offset;

    let box_text = BoxText {
        story: &story,
        content_x,
        content_w,
        align_w,
        start_y: text_start,
        stop_below: needs_clip.then_some(0.0),
        hf_sub: None,
        picture_clip,
        grid_shift,
    };
    // Only the tagged pass needs the overflow; the glow, shadow and
    // reflection passes would draw it clipped away.
    let ghost_text = BoxText {
        stop_below: needs_clip.then_some(tb_y_top - tb_height),
        ..box_text
    };

    draw_shape_shadow(content, tb, frame, ctx);

    // Word paints the reflection first: its mirrored glow lies under the
    // shape's own glow.
    let reflection = match (&tb.reflection, &tb.fill) {
        (Some(refl), Some(ShapeFill::Solid(color))) => Some((refl, *color)),
        _ => None,
    };
    let reflection_raster = reflection.and_then(|(refl, _)| {
        // The text as drawn, read back: only layout knows where its glyphs
        // go. ponytail: warped text, tables and list labels are left out.
        let mut text = ShapeText::default();
        // ponytail: vertical text's mirror is left out, as warped text's is.
        if !warped && turn == 0.0 {
            let mut drawn = Content::recorded();
            render_textbox_paragraphs(
                &ghost_text,
                TextPass::ghost((0.0, 0.0), None, &mut Vec::new()),
                &mut drawn,
                ctx,
                &mut Vec::new(),
                change_bars,
            );
            text.layers = super::display_list::filled_outlines(
                ctx.fonts,
                drawn.take_recording(),
                (frame.0, frame.1),
                &mut ctx.outline_fonts.borrow_mut(),
            );
            text.clip = needs_clip.then_some([0.0, inner_bottom - frame.1, frame.2, inner_h]);
        }
        ctx.shape_rasters
            .borrow_mut()
            .reflection(tb, (frame.2, frame.3), refl, &text)
    });
    if let (Some((refl, _)), Some((name, pad))) = (reflection, &reflection_raster) {
        // The mirror is the bottom of the shape's bounds, outline included
        // (torture_test p2: 0.5pt below a 1pt-outlined shape), moved down by
        // `dist`; the raster covers the mirrored glow extent plus its blur.
        let line = if tb.stroke_color.is_some() {
            tb.stroke_width
        } else {
            0.0
        };
        let glow_r = tb.glow.as_ref().map_or(0.0, |g| g.radius);
        let top = frame.1 - line + glow_r - refl.distance + pad;
        let (w, h) = (
            frame.2 + 2.0 * (glow_r + pad),
            frame.3 + 2.0 * (glow_r + pad),
        );
        super::shape_path::render_image_with_clip(
            content,
            name,
            frame.0 - glow_r - pad,
            top - h,
            w,
            h,
            None,
        );
    }
    if let Some(glow) = &tb.glow {
        let (name, pad) = ctx
            .shape_rasters
            .borrow_mut()
            .glow(tb, (frame.2, frame.3), glow);
        draw_padded_raster(content, &name, frame, pad);
    }
    if let (Some((refl, color)), None) = (reflection, reflection_raster) {
        draw_shape_reflection(content, refl, color, frame, &tb.shape_type, alpha_states);
    }

    let soft_shape = tb.soft_edge.as_ref().and_then(|_| {
        ctx.shape_rasters
            .borrow_mut()
            .soft_shape(tb, (frame.2, frame.3))
    });
    if let Some((name, pad)) = soft_shape {
        // `a:softEdge` fades fill and outline together, as one raster; the
        // text below stays sharp, as in Word's export.
        draw_padded_raster(content, &name, frame, pad);
    } else {
        if let Some(ref fill) = tb.fill {
            if let Some(alpha) = tb.fill_alpha {
                content.save_state();
                set_fill_alpha(content, alpha, alpha_states);
            }
            render_shape_fill(
                content,
                fill,
                tb_x,
                tb_y_top - tb_height,
                tb_w,
                tb_height,
                &tb.shape_type,
                gradient_specs,
            );
            if tb.fill_alpha.is_some() {
                content.restore_state();
            }
        }
        render_picture_fill(content, tb, frame, ctx);

        stroke_textbox_outline(content, tb, tb_x, tb_y_top - tb_height, tb_w, tb_height);
    }

    let turned = rotate_about_center(content, turn, tx, ty_top, tw, th);
    if needs_clip {
        content.save_state();
        content.rect(tx, ty_top - th, tw, th);
        content.clip_nonzero();
        content.end_path();
    }

    // Text warp: render glyphs as warped paths instead of normal text
    let inner = wordart::WarpRect {
        x: content_x,
        top: text_top - tb.margin_top,
        w: natural_w,
        h: inner_h,
    };
    if warped
        && wordart::render_wordart(
            tb,
            content,
            ctx.fonts,
            wordart::WarpRect::of(tb, inner, tb_x, tb_y_top),
            wordart::WarpPaint {
                gradient_specs: &mut *gradient_specs,
                alpha_states: Some(&mut *alpha_states),
            },
            Some((tb_x, tb_y_top, align_w)),
        )
    {
        // The outlines stay artifacts; the text reads as one P (Word:
        // Sect > P with the text).
        let p = tags.add(sect, StructType::P);
        tags.begin(content, page, p);
        let (x, top) = (tb_x + tb.margin_left, tb_y_top - tb.margin_top);
        wordart::invisible_text(tb, content, ctx.fonts, x, top);
        Tags::end(content);
        if needs_clip {
            content.restore_state();
        }
        if rotated {
            content.restore_state();
        }
        return;
    }

    // Word clips a box's text to its height inside the top and bottom insets,
    // and a standalone box's pictures to the text area, insets on all sides
    // (a group draws them out to the box's left and right edges).
    if needs_clip {
        content.rect(tx, inner_bottom, tw, inner_h);
        content.clip_nonzero();
        content.end_path();
    }

    let mut discard_links: Vec<LinkAnnotation> = Vec::new();

    // Glow pass: render text as thick stroke in glow color behind everything
    if let Some(glow) = wordart::find_text_glow(tb) {
        content.save_state();
        stroke_rgb(content, glow.color);
        content.set_line_width(glow.radius_pt * 2.0);
        content.set_line_join(pdf_writer::types::LineJoinStyle::RoundJoin);
        content.set_text_rendering_mode(pdf_writer::types::TextRenderingMode::Stroke);
        let pass = TextPass::ghost((0.0, 0.0), None, &mut discard_links);
        render_textbox_paragraphs(&ghost_text, pass, content, ctx, gradient_specs, change_bars);
        content.restore_state();
    }

    // Shadow pass: render all text offset by shadow distance in shadow color
    if let Some(shadow) = wordart::find_text_shadow(tb) {
        content.save_state();
        if shadow.alpha < 1.0 {
            set_fill_alpha(content, shadow.alpha, alpha_states);
        }
        let offset = (shadow.offset_x, shadow.offset_y);
        let pass = TextPass::ghost(offset, Some(shadow.color), &mut discard_links);
        render_textbox_paragraphs(&ghost_text, pass, content, ctx, gradient_specs, change_bars);
        content.restore_state();
    }

    let pass = TextPass {
        offset: (0.0, 0.0),
        color: None,
        labels: true,
        links: page_links,
        tag: Some(StoryTag {
            tags: &mut *tags,
            page,
            sect,
        }),
    };
    render_textbox_paragraphs(&box_text, pass, content, ctx, gradient_specs, change_bars);
    // A linked box that shows none of its chain's story keeps its Sect too
    // (text-box-table-linked-tall).
    if tb.paragraphs.is_empty() && tb.link.is_none() {
        tags.unhoist_empty(sect);
    }

    if needs_clip {
        content.restore_state();
    }
    if turned {
        content.restore_state();
    }
    if rotated {
        content.restore_state();
    }
}

/// Turn the graphics state by a shape's rotation (OOXML: degrees clockwise)
/// about its box centre. Returns whether a state was pushed to restore.
pub(super) fn rotate_about_center(
    content: &mut Content,
    rotation_deg: f32,
    x: f32,
    y_top: f32,
    w: f32,
    h: f32,
) -> bool {
    if rotation_deg.rem_euclid(360.0).abs() < 0.01 {
        return false;
    }
    let (s, c) = (-rotation_deg).to_radians().sin_cos();
    let (cx, cy) = (x + w / 2.0, y_top - h / 2.0);
    content.save_state();
    content.transform([c, s, -s, c, cx - c * cx + s * cy, cy - s * cx - c * cy]);
    true
}

pub(super) struct StoryTag<'a> {
    pub(super) tags: &'a mut Tags,
    pub(super) page: usize,
    pub(super) sect: usize,
}

impl StoryTag<'_> {
    fn reborrow(&mut self) -> StoryTag<'_> {
        StoryTag {
            tags: &mut *self.tags,
            page: self.page,
            sect: self.sect,
        }
    }
}

/// A box's text as every pass over it draws it.
#[derive(Clone, Copy)]
pub(super) struct BoxText<'a> {
    pub(super) story: &'a StoryPart<'a>,
    pub(super) content_x: f32,
    pub(super) content_w: f32,
    pub(super) align_w: f32,
    pub(super) start_y: f32,
    /// Text past a fixed-size box's bottom is still laid out, clipped out of
    /// sight, until it runs off the page: Word extracts and tags it
    /// (wine_viticulture's address line) and drops only what falls below the
    /// page (air_pollution's last lines).
    pub(super) stop_below: Option<f32>,
    pub(super) hf_sub: Option<&'a super::table_layout::HfSubstitution<'a>>,
    /// (x, y, w, h) a paragraph holding a picture is clipped to.
    pub(super) picture_clip: Option<(f32, f32, f32, f32)>,
    /// How far the page's vertical alignment moves the body down, for drawing
    /// the lines on the page's grid; None where y is not page space (a
    /// rotated box).
    pub(super) grid_shift: Option<f32>,
}

/// What one pass over a box's text changes: the glow, shadow and reflection
/// passes draw it offset or recoloured, without labels, tables or tags.
pub(super) struct TextPass<'a, 't> {
    pub(super) offset: (f32, f32),
    pub(super) color: Option<[u8; 3]>,
    pub(super) labels: bool,
    pub(super) links: &'a mut Vec<LinkAnnotation>,
    /// As in `render_single_textbox`; each paragraph becomes a P or H1–H6
    /// (a list paragraph an LI) in the Sect.
    pub(super) tag: Option<StoryTag<'t>>,
}

impl<'a> TextPass<'a, '_> {
    fn ghost(
        offset: (f32, f32),
        color: Option<[u8; 3]>,
        links: &'a mut Vec<LinkAnnotation>,
    ) -> Self {
        TextPass {
            offset,
            color,
            labels: false,
            links,
            tag: None,
        }
    }
}

/// Shared paragraph iteration loop used by the glow, shadow, reflection and
/// normal text passes within a textbox.
pub(super) fn render_textbox_paragraphs(
    text: &BoxText,
    pass: TextPass,
    content: &mut Content,
    ctx: &RenderContext,
    gradient_specs: &mut Vec<GradientSpec>,
    change_bars: &mut super::layout::ChangeBars,
) {
    let BoxText {
        story,
        content_x,
        content_w,
        align_w,
        start_y,
        stop_below,
        hf_sub,
        picture_clip,
        grid_shift,
    } = *text;
    let TextPass {
        offset: (x_offset, y_offset),
        color: force_color,
        labels: render_labels,
        links,
        mut tag,
    } = pass;
    let mut cursor_y = start_y;
    let mut prev_space_after = 0.0f32;
    let mut lists = Lists::default();
    for tp_idx in 0..=story.paragraphs.len() {
        for (_, table) in story.tables.iter().filter(|(at, _)| *at == tp_idx) {
            cursor_y -= prev_space_after;
            prev_space_after = 0.0;
            if stop_below.is_some_and(|bottom| cursor_y < bottom) {
                return;
            }
            let layout = TextboxTable::layout(table, align_w, ctx, hf_sub);
            if render_labels {
                let mut y = cursor_y - y_offset;
                let tag = tag.as_mut().map(|t| t.reborrow());
                layout.render(
                    (content_x + x_offset, align_w),
                    &mut y,
                    content,
                    ctx,
                    gradient_specs,
                    change_bars,
                    links,
                    tag,
                    hf_sub,
                );
                lists = Lists::default();
            }
            cursor_y -= layout.height();
        }
        let Some(tp) = story.paragraphs.get(tp_idx) else {
            break;
        };
        // Collapse adjacent spacing: use max(prev_after, current_before) like body text
        let inter_gap = if tp_idx == 0 {
            tp.space_before
        } else {
            let prev = story
                .tables
                .iter()
                .all(|(at, _)| *at != tp_idx)
                .then(|| &story.paragraphs[tp_idx - 1]);
            let after = if prev.is_some_and(|p| drops_space_after(p, Some(tp))) {
                0.0
            } else {
                prev_space_after
            };
            after.max(effective_space_before(tp, prev, ctx.compat_mode))
        };
        if let Some(bottom) = stop_below
            && cursor_y - inter_gap < bottom
        {
            break;
        }
        // Word keeps empty and picture-only paragraphs as empty P elements.
        // (Lbl, text element) as in the body: see `para_tags`.
        let tag_nodes = tag.as_mut().map(|StoryTag { tags, sect, .. }| {
            let item = tp.list_item.filter(|_| tp.outline_level.is_none());
            // Word tags headings in textboxes too (never in table cells).
            let style_name = tp
                .style_id
                .as_ref()
                .and_then(|id| ctx.style_id_to_name.get(id));
            let kind = super::para_tag_kind(tp, style_name);
            tags.para_nodes(&mut lists, *sect, item, tp.has_tagged_label(), kind)
        });
        let para_tag = tag_nodes.map(|(_, text)| text);
        let tp_text_w = (content_w - tp.indent_left - tp.indent_right).max(1.0);
        let tp_align_w = (align_w - tp.indent_left - tp.indent_right).max(1.0);
        let text_hanging = if let Some(hang) = untabbed_label_hanging(tp, ctx.fonts) {
            hang
        } else if !tp.list_label.is_empty() {
            if let Some(nts) = tp.num_level_tab_stop {
                (tp.indent_left - nts).max(0.0)
            } else if tp.indent_first_line > 0.0 && tp.indent_hanging == 0.0 {
                -tp.indent_first_line
            } else {
                0.0
            }
        } else if tp.indent_hanging > 0.0 {
            tp.indent_hanging
        } else {
            -tp.indent_first_line
        };

        if let Some(img) = box_block_image(tp, ctx) {
            let block_h = image_block_height(img, tp, ctx);
            let foot_drop = match tp.line_spacing.unwrap_or(ctx.doc_line_spacing) {
                LineSpacing::AtLeast(_) => block_h - img.display_height - img.layout_extra_height,
                _ => 0.0,
            };
            if let Some(pdf_name) = ctx.textbox_image_names.get(&img.id) {
                let img_x = content_x
                    + tp.indent_left
                    + x_offset
                    + align_offset(tp.alignment, (tp_align_w - img.box_width()).max(0.0))
                    + img.effect_left;
                let img_y = cursor_y
                    - inter_gap
                    - foot_drop
                    - img.layout_extra_top
                    - img.display_height
                    - y_offset;
                // The paragraph's P stays empty and the picture follows it as
                // a Figure in the Sect, as in the body.
                let figure = tag.as_mut().filter(|_| !img.decorative);
                if let Some(StoryTag { tags, page, sect }) = figure {
                    let figure = tags.add_figure(*sect, img.alt.as_deref());
                    tags.begin(content, *page, figure);
                }
                let clipped = super::layout::push_clip(content, picture_clip);
                let rect = (img_x, img_y, img.display_width, img.display_height);
                let img_fx = ctx.effect_textbox_names.get(&img.id);
                super::color::draw_image_halo(
                    content,
                    img.shadow.as_ref(),
                    img.glow.as_ref(),
                    rect,
                    img_fx,
                );
                super::shape_path::render_image_with_clip(
                    content,
                    pdf_name,
                    img_x,
                    img_y,
                    img.display_width,
                    img.display_height,
                    img.clip_geometry.as_ref(),
                );
                if let Some(outline) = img.outline {
                    super::shape_path::stroke_image_border(
                        content,
                        img_x,
                        img_y,
                        img.display_width,
                        img.display_height,
                        outline,
                        img.clip_geometry.as_ref(),
                    );
                }
                super::color::draw_image_afterglow(
                    content,
                    img.inner_shadow.as_ref(),
                    img.reflection.as_ref(),
                    rect,
                    img_fx,
                );
                if clipped {
                    content.restore_state();
                }
                if tag.is_some() && !img.decorative {
                    Tags::end(content);
                }
            }
            cursor_y -= inter_gap + block_h;
            prev_space_after = tp.space_after;
            continue;
        }

        // Header/footer page numbers may sit in a text box: evaluate the
        // field runs for this page before laying them out. The substituted
        // vector lives for the rest of the iteration.
        let hf_runs: Vec<Run>;
        let runs: &[Run] = match hf_sub {
            Some(sub) => {
                hf_runs = super::hf_fields::substitute_hf_runs(&tp.runs, sub);
                &hf_runs
            }
            None => &tp.runs,
        };
        let BoxParagraph {
            lines: tb_lines,
            line_h: tb_line_h,
            font_size: tb_fs,
            first_ascent,
            label_boost,
            metrics: tb_metrics,
            grid,
        } = layout_box_paragraph(tp, runs, tp_text_w, text_hanging, ctx);
        if tb_lines.is_empty() {
            cursor_y -= inter_gap + tb_line_h;
            prev_space_after = tp.space_after;
            continue;
        }
        let tb_baseline = cursor_y - inter_gap - first_ascent - y_offset;
        // Word draws a box's lines on the page's baseline grid, as it does the
        // body's: rounded to 0.25pt from the page top, then stretched with the
        // page. A shadow pass rounds its text's baseline, then adds its offset.
        let grid = grid_shift.map(|shift| LineGrid {
            shift: shift - y_offset,
            ..grid
        });
        let page_width = ctx.page_width.get();
        let label_baseline = super::layout::first_drawn_baseline(
            tb_baseline,
            &tb_lines,
            tb_metrics.0,
            grid,
            tb_lines.len() <= 1,
        );
        let tp_text_x = content_x + tp.indent_left + x_offset;
        if let Some(c) = force_color {
            fill_rgb(content, c);
        }
        let draw_label = |content: &mut Content| {
            if render_labels {
                let label_x = content_x + tp.indent_left - tp.indent_hanging;
                render_list_label(
                    content,
                    tp,
                    ctx.fonts,
                    label_x,
                    label_baseline,
                    tb_fs,
                    (page_width, ctx.page_height.get()),
                );
            }
        };
        match tag.as_mut().zip(tag_nodes) {
            Some((StoryTag { tags, page, .. }, nodes)) => {
                let picture = tp.list_label_picture.is_some();
                tags.begin_para(content, *page, nodes, picture, draw_label)
            }
            None => draw_label(content),
        }
        render_paragraph_lines(
            content,
            &tb_lines,
            &tp.alignment,
            tp_text_x,
            tp.indent_left,
            tp_align_w,
            tb_baseline,
            tb_line_h,
            tb_metrics,
            tb_lines.len(),
            links,
            // The first line's indent also moves centred and right-aligned text
            // (air_pollution's caption: firstLine 709 shifts it 17.6pt).
            text_hanging,
            ctx.fonts,
            gradient_specs,
            change_bars,
            RenderOpts {
                link_tags: tag
                    .as_mut()
                    .zip(para_tag)
                    .map(|(StoryTag { tags, page, .. }, p)| LinkTagger::new(tags, *page, p)),
                picture_clip,
                line_grid: grid,
                page_width,
                ..Default::default()
            },
        );
        if para_tag.is_some() {
            Tags::end(content);
        }
        cursor_y -= inter_gap + lines_height(&tb_lines, tb_line_h, tb_metrics) + label_boost;
        prev_space_after = tp.space_after;
    }
}

#[cfg(test)]
mod label_suffix_tests {
    use super::*;

    #[test]
    fn untabbed_label_puts_the_text_right_after_it() {
        let fonts = HashMap::from([("Symbol".to_string(), FontEntry::stub())]);
        let para = |suff| Paragraph {
            list_label: "\u{2022}".into(),
            list_label_font: Some("Symbol".into()),
            list_label_font_size: Some(10.0),
            list_label_suff: suff,
            ..Default::default()
        };
        // The stub's 500/1000 em bullet at 10pt is 5pt wide.
        assert_eq!(
            untabbed_label_hanging(&para(LabelSuffix::Nothing), &fonts),
            Some(-5.0)
        );
        assert_eq!(
            untabbed_label_hanging(&para(LabelSuffix::Tab), &fonts),
            None
        );
    }

    #[test]
    fn symbol_bullet_lowers_the_first_box_baseline_by_its_extra_ascent() {
        let symbol = FontEntry {
            ascender_ratio: Some(1.005),
            ..FontEntry::stub()
        };
        let fonts = HashMap::from([("Symbol".to_string(), symbol)]);
        let para = |label: &str| Paragraph {
            list_label: label.into(),
            list_label_font: Some("Symbol".into()),
            ..Default::default()
        };
        // Calibri 11 (ascent 0.9521, line 1.2207): the bullet reaches 0.58pt
        // higher, Word's 14.0 bullet step against 13.5.
        let calibri = (11.0, Some(1.2207), Some(0.9521));
        let bullet = para("\u{2022}");
        let boost = box_label_boost(&bullet, &fonts, LineSpacing::Auto(1.0), calibri);
        assert!((boost - 0.582).abs() < 0.01, "{boost}");
        let exact = box_label_boost(&bullet, &fonts, LineSpacing::Exact(14.0), calibri);
        assert_eq!(exact, 0.0);
        let plain = box_label_boost(&para(""), &fonts, LineSpacing::Auto(1.0), calibri);
        assert_eq!(plain, 0.0);
    }
}
