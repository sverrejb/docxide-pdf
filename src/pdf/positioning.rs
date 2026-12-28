use std::collections::HashMap;

use super::canvas::Content;

use crate::model::{
    ArrowEnd, ConnectorShape, ConnectorType, FloatingImage, HRelativeFrom, HorizontalPosition,
    LineEnd, LineEndSize, SectionProperties, Span, VRelativeFrom, VerticalPosition, WrapType,
};

use super::color::{fill_rgb, stroke_rgb};
use super::tagging::Tags;
use super::*;

#[allow(clippy::too_many_arguments)]
pub(crate) fn resolve_h_position(
    h_relative_from: HRelativeFrom,
    h_position: &HorizontalPosition,
    obj: Span,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> f32 {
    let aligned = match *h_position {
        HorizontalPosition::InGroup { group_w, .. } => group_w.into(),
        _ => obj,
    };
    let (origin, area_width) = h_relative_from.area(sp, col_x, col_w, text_width, sheet, aligned);
    h_position.on_page(sheet).place(origin, area_width, obj)
}

pub(super) fn resolve_fi_x(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> f32 {
    let x = resolve_h_position(
        fi.h_relative_from,
        &fi.h_position,
        fi.h_span(),
        sp,
        col_x,
        col_w,
        text_width,
        sheet,
    );
    // A wrapping picture wider than the page starts at its left edge (probe
    // p20d, 621pt at column -71.5pt on a 612pt page: x 0; an external corpus
    // cover's 615pt picture on A4: x 0). One that fits keeps a negative x
    // (cyprus_ucits's 592pt banner at -2.7 on A4).
    if fi.wrap_type != WrapType::None && fi.image.display_width > sp.page_width {
        0.0
    } else {
        x
    }
}

/// True when a float wraps text and its box (with its text distances) reaches
/// into the column: a QR code sitting entirely in the margin never narrows text.
pub(super) fn wraps_in_column(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> bool {
    fi.wrap_type.wraps_beside()
        && side_gaps(fi, sp, col_x, col_w, text_width, sheet).is_some()
        && !image_blocks_band(fi, sp, col_x, col_w, text_width, sheet)
}

/// The free room left and right of a float in the column, None when the
/// float (with its text distances) stays out of the column.
pub(super) fn side_gaps(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> Option<(f32, f32)> {
    let (left, right) = raw_side_gaps(fi, sp, col_x, col_w, text_width, sheet);
    (left < col_w && right < col_w).then_some((left, right))
}

fn raw_side_gaps(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> (f32, f32) {
    let fi_x = resolve_fi_x(fi, sp, col_x, col_w, text_width, sheet);
    let left = fi_x - fi.dist_left - col_x;
    let right = col_x + col_w - (fi_x + fi.image.display_width + fi.dist_right);
    (left, right)
}

/// A picture leaves no usable strip beside it at any height:
/// beside its wrap polygon for tight and through, as Word runs lines right
/// of a column-wide picture whose wrap points enclose only its left half
/// (example: x 314 beside a 468pt picture, 330 beside a 500pt one).
pub(super) fn no_strip_beside(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> bool {
    let (left, right) = raw_side_gaps(fi, sp, col_x, col_w, text_width, sheet);
    let (l, r) = polygon_edges(fi);
    (left + l).max(right + fi.image.display_width - r) < super::MIN_EMPTY_STRIP
}

/// The innermost left and right edges of a picture's wrap polygon over its
/// height, from the picture's left edge; it may reach past the picture (Word
/// examples: a 388pt picture whose polygon spans 485pt keeps a 468pt column's
/// lines out of its band, one in column one whose polygon covers column two
/// steps column two's lines too). Without a polygon, the picture's edges.
pub(super) fn polygon_edges(fi: &FloatingImage) -> (f32, f32) {
    let w = fi.image.display_width;
    let Some(verts) = fi.wrap_polygon.as_ref().filter(|v| v.len() >= 3) else {
        return (0.0, w);
    };
    let pts: Vec<(f32, f32)> = verts
        .iter()
        .map(|&(x, y)| (x as f32 / 21600.0 * w, y as f32))
        .collect();
    let mut ys: Vec<f32> = pts.iter().map(|p| p.1).collect();
    ys.sort_by(f32::total_cmp);
    ys.dedup();
    let (l, r) = ys
        .windows(2)
        .flat_map(|y| [y[0] + 0.5, (y[0] + y[1]) / 2.0, y[1] - 0.5])
        .filter_map(|y| super::poly_scanline(&pts, y))
        .fold((f32::NEG_INFINITY, f32::INFINITY), |(l, r), s| {
            (l.max(s.0), r.min(s.1))
        });
    if l.is_finite() { (l, r) } else { (0.0, w) }
}

/// A page- or margin-anchored picture that keeps body lines out of its whole
/// band (`frame_bands`) like the matching textboxes: topAndBottom, or
/// square/tight/through with no usable strip beside it (beside the wrap
/// polygon for tight and through).
pub(super) fn image_blocks_band(
    fi: &FloatingImage,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    sheet: usize,
) -> bool {
    if fi.v_relative_from == VRelativeFrom::Paragraph
        || side_gaps(fi, sp, col_x, col_w, text_width, sheet).is_none()
    {
        return false;
    }
    match fi.wrap_type {
        WrapType::TopAndBottom => true,
        WrapType::Square | WrapType::Tight | WrapType::Through => {
            no_strip_beside(fi, sp, col_x, col_w, text_width, sheet)
        }
        _ => false,
    }
}

/// The band of a picture that `image_blocks_band`, down from the page top.
pub(super) fn image_band(fi: &FloatingImage, sp: &SectionProperties) -> (f32, f32) {
    // The slot top only places paragraph-relative floats.
    let top = sp.page_height - resolve_fi_y_top(fi, sp, 0.0);
    (
        top - fi.dist_top,
        top + fi.image.display_height + fi.dist_bottom,
    )
}

pub(crate) fn resolve_fi_y_top(fi: &FloatingImage, sp: &SectionProperties, slot_top: f32) -> f32 {
    let span = fi.v_span();
    // sample500kB's picture tops its anchor paragraph, 89pt below the margin;
    // a paragraph-relative picture centred or bottom-aligned keeps the margin
    // area, unlike a text box, which aligns on its paragraph.
    let from = match (fi.v_relative_from, fi.v_position) {
        (
            VRelativeFrom::Paragraph,
            VerticalPosition::AlignCenter | VerticalPosition::AlignBottom,
        ) => VRelativeFrom::Margin,
        (from, _) => from,
    };
    super::header_footer::resolve_tb_y_top(from, &fi.v_position, span, sp, slot_top)
}

/// Render floating images into per-image content buffers pushed onto their
/// layer's page z-stack (`behind` or `front`), tagged with their
/// relativeHeight. Matches how textboxes/connectors are deferred so that a
/// floating image with a higher relativeHeight paints above a shape with a
/// lower one (annotation #191 — a cursor icon was hidden behind a bar shape
/// because images painted into the page content stream, always below deferred
/// shapes). Only the floats `keep` selects are drawn; XObject names stay keyed
/// by each float's index in the whole paragraph.
pub(super) fn render_floating_images(
    floating_images: &[FloatingImage],
    keep: impl Fn(&FloatingImage) -> bool,
    global_block_idx: usize,
    pdf_names: &HashMap<(usize, usize), String>,
    effect_pdf_names: &HashMap<(usize, usize), super::images::EffectXObjs>,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    anchor: super::ParaAnchor,
    behind: &mut Vec<(u32, Content)>,
    front: &mut Vec<(u32, Content)>,
    tags: &mut Tags,
    page: usize,
    sheet: usize,
) {
    for (fi_idx, fi) in floating_images.iter().enumerate() {
        if !keep(fi) {
            continue;
        }
        let mut buf = super::tagging::artifact_content();
        if render_one_floating_image(
            fi,
            fi_idx,
            global_block_idx,
            pdf_names,
            effect_pdf_names,
            sp,
            col_x,
            col_w,
            text_width,
            anchor,
            &mut buf,
            tags,
            page,
            sheet,
        ) {
            let layer = if fi.behind_doc {
                &mut *behind
            } else {
                &mut *front
            };
            layer.push((fi.z_index, buf));
        }
    }
}

/// A paragraph's floating pictures split around its boxes in document order
/// (`anchor_seq`): entry `i` holds the pictures to draw before box `i`, the
/// last entry those after every box. Drawings whose relativeHeight ties then
/// stack as the document lists them, the later one on top: a group's shapes
/// and pictures share their group's height. Word example
/// (stubbington_medical_practice_newsletter's bank holiday group): two
/// pictures listed after the green band they stand on are painted over it.
/// A picture and a box with the same `anchor_seq` (set by neither) keep the
/// picture below.
pub(super) fn pictures_between_boxes(picture_seqs: &[u32], box_seqs: &[u32]) -> Vec<Vec<usize>> {
    let mut drawn = vec![false; picture_seqs.len()];
    let mut take = |upto: Option<u32>| -> Vec<usize> {
        (0..picture_seqs.len())
            .filter(|&i| {
                let wanted = !drawn[i] && upto.is_none_or(|u| picture_seqs[i] <= u);
                drawn[i] |= wanted;
                wanted
            })
            .collect()
    };
    let mut out: Vec<Vec<usize>> = box_seqs.iter().map(|&seq| take(Some(seq))).collect();
    out.push(take(None));
    out
}

/// Render a single floating image (with shadow/glow/clip/border effects) into
/// `content`. Returns true if an image was actually emitted (i.e. it had a
/// registered XObject name).
fn render_one_floating_image(
    fi: &FloatingImage,
    fi_idx: usize,
    global_block_idx: usize,
    pdf_names: &HashMap<(usize, usize), String>,
    effect_pdf_names: &HashMap<(usize, usize), super::images::EffectXObjs>,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    anchor: super::ParaAnchor,
    content: &mut Content,
    // The picture is tagged as a Figure hoisted after its anchor, like Word;
    // `content` must be inside the default artifact.
    tags: &mut Tags,
    page: usize,
    sheet: usize,
) -> bool {
    let Some(pdf_name) = pdf_names.get(&(global_block_idx, fi_idx)) else {
        return false;
    };
    let img = &fi.image;
    let fi_x = resolve_fi_x(fi, sp, col_x, col_w, text_width, sheet);
    let fi_y_top = anchor.fi_y_top(fi, sp);
    let fi_y_bottom = fi_y_top - img.display_height;

    // OOXML rotates a floating image about the center of its (unrotated) box, with
    // the anchor offset and effectExtent already accounting for the turn. Rotate
    // about that center so the image's center stays put — matching Word. The sign
    // is negated because OOXML rotation is clockwise while PDF's is counterclockwise.
    let rotated = img.rotation_deg.abs() > 0.01;
    if rotated {
        content.save_state();
        push_center_rotation(
            content,
            fi_x,
            fi_y_bottom,
            img.display_width,
            img.display_height,
            img.rotation_deg,
        );
    }

    let fi_fx = effect_pdf_names.get(&(global_block_idx, fi_idx));
    let rect = (fi_x, fi_y_bottom, img.display_width, img.display_height);
    super::color::draw_image_halo(content, img.shadow.as_ref(), img.glow.as_ref(), rect, fi_fx);

    // Only the picture itself: its shadow, glow, reflection and border are decoration.
    if !img.decorative {
        let figure = tags.hoist_figure(img.alt.as_deref(), fi.anchor_seq);
        tags.begin(content, page, figure);
    }
    super::shape_path::render_image_with_clip(
        content,
        pdf_name,
        fi_x,
        fi_y_bottom,
        img.display_width,
        img.display_height,
        img.clip_geometry.as_ref(),
    );
    if !img.decorative {
        Tags::end(content);
    }

    super::color::draw_image_afterglow(
        content,
        img.inner_shadow.as_ref(),
        img.reflection.as_ref(),
        rect,
        fi_fx,
    );

    if let Some(outline) = img.outline {
        super::shape_path::stroke_image_border(
            content,
            fi_x,
            fi_y_bottom,
            img.display_width,
            img.display_height,
            outline,
            img.clip_geometry.as_ref(),
        );
    }
    if rotated {
        content.restore_state();
    }
    true
}

/// Turn subsequent drawing by `deg` (OOXML clockwise degrees) about the centre of
/// the box at (`x`, `y_bottom`) with size `w`×`h`. PDF rotates counterclockwise,
/// hence the negation. Push before the box's own transform; the caller brackets
/// it with save/restore. No-op for an unrotated box.
pub(super) fn push_center_rotation(
    content: &mut Content,
    x: f32,
    y_bottom: f32,
    w: f32,
    h: f32,
    deg: f32,
) {
    if deg.abs() <= 0.01 {
        return;
    }
    let cx = x + w / 2.0;
    let cy = y_bottom + h / 2.0;
    let (sin, cos) = (-deg.to_radians()).sin_cos();
    content.transform([
        cos,
        sin,
        -sin,
        cos,
        cx - cos * cx + sin * cy,
        cy - sin * cx - cos * cy,
    ]);
}

/// Top-left corner (PDF coordinates) of a body or header/footer connector,
/// resolved like a textbox against its anchor's frames.
pub(super) fn connector_top_left(
    conn: &ConnectorShape,
    sp: &SectionProperties,
    col_x: f32,
    col_w: f32,
    text_width: f32,
    slot_top: f32,
    sheet: usize,
) -> (f32, f32) {
    let x = resolve_h_position(
        conn.h_relative_from,
        &conn.h_position,
        conn.width.into(),
        sp,
        col_x,
        col_w,
        text_width,
        sheet,
    );
    let y = super::header_footer::resolve_tb_y_top(
        conn.v_relative_from,
        &conn.v_position,
        conn.height.into(),
        sp,
        slot_top,
    );
    (x, y)
}

/// The unit direction in which a straight connector's compound lines are
/// offset (PDF y up). Word takes the left of the unflipped line, drawn from
/// the top-left to the bottom-right corner, and mirrors that with the flips:
/// a thickThin line keeps its thick line on top whichever way it runs
/// (picture-connector-outline-compound).
fn compound_normal(width: f32, height: f32, flip_h: bool, flip_v: bool) -> (f32, f32) {
    let len = width.hypot(height);
    if len < 1e-6 {
        return (0.0, 1.0);
    }
    let (nx, ny) = (height / len, width / len);
    (if flip_h { -nx } else { nx }, if flip_v { -ny } else { ny })
}

pub(super) fn render_connector(conn: &ConnectorShape, content: &mut Content, cx: f32, cy: f32) {
    content.save_state();
    stroke_rgb(content, conn.stroke_color);
    content.set_line_width(conn.stroke_width);

    match &conn.connector_type {
        ConnectorType::Line { flip_h, flip_v } => {
            let (x0, y0, x1, y1) = match (*flip_h, *flip_v) {
                (false, false) => (cx, cy, cx + conn.width, cy - conn.height),
                (true, false) => (cx + conn.width, cy, cx, cy - conn.height),
                (false, true) => (cx, cy - conn.height, cx + conn.width, cy),
                (true, true) => (cx + conn.width, cy - conn.height, cx, cy),
            };
            let w = conn.stroke_width;
            let len = ((x1 - x0).powi(2) + (y1 - y0).powi(2)).sqrt();
            // The shaft stops where each end's decoration takes over.
            let (head_cut, tail_cut) = (
                line_end_dims(conn.head_end, w).shaft_cut,
                line_end_dims(conn.tail_end, w).shaft_cut,
            );
            if len > 0.001 && head_cut + tail_cut < len {
                let (ux, uy) = ((x1 - x0) / len, (y1 - y0) / len);
                let (nx, ny) = compound_normal(conn.width, conn.height, *flip_h, *flip_v);
                // Every parallel line ends where a single line would: flat
                // ends, the arrowheads drawn once at the full width.
                for &(offset, thickness) in conn.stroke_compound.lines() {
                    let (ox, oy) = (nx * offset * w, ny * offset * w);
                    if thickness != 1.0 {
                        content.set_line_width(thickness * w);
                    }
                    content.move_to(x0 + ux * head_cut + ox, y0 + uy * head_cut + oy);
                    content.line_to(x1 - ux * tail_cut + ox, y1 - uy * tail_cut + oy);
                    content.stroke();
                }
                content.set_line_width(w);
            }
            draw_line_end(
                content,
                (x0, y0),
                (x1, y1),
                conn.head_end,
                conn.stroke_color,
                w,
            );
            draw_line_end(
                content,
                (x1, y1),
                (x0, y0),
                conn.tail_end,
                conn.stroke_color,
                w,
            );
        }
        ConnectorType::Arc {
            start_angle,
            end_angle,
            rotation,
        } => {
            // The arc runs clockwise, so outward is to the left of travel, as
            // for a closed preset.
            for &(offset, thickness) in conn.stroke_compound.lines() {
                let o = offset * conn.stroke_width;
                if thickness != 1.0 {
                    content.set_line_width(thickness * conn.stroke_width);
                }
                render_arc(
                    content,
                    cx - o,
                    cy + o,
                    conn.width + 2.0 * o,
                    conn.height + 2.0 * o,
                    *start_angle,
                    *end_angle,
                    *rotation,
                );
            }
        }
    }

    content.restore_state();
}

/// A line end's size and how far the line stops short of its end point.
struct LineEndDims {
    /// Along the line: the tip to the back (centred on the end point for a
    /// diamond or oval).
    length: f32,
    /// Across the line, each side of it.
    half_width: f32,
    shaft_cut: f32,
}

/// Word's line-end geometry, measured from its export (arrow probe
/// 2026-12-11: 0.25-6pt lines, every w/len at 0.75 and 3pt). Sizes scale
/// with the line width but never with less than 2pt. A closed end is
/// sm/med/lg = 2/3/5 of that across and along (6 x 6 at 0.75pt med, 15 x 6
/// at 3pt len lg w sm). The open arrow is a V stroked at the line width,
/// round-capped, its outer point on the end point; its centre line runs
/// 2/3/4.5 back and 2.5/3.5/5 across (cap centres 6.74 back, 3.5 out at
/// 0.75pt med/med). The line stops at the V's apex, half a unit inside a
/// triangle, at a stealth's notch (1/2/3 units back by its length), and runs
/// on under a diamond or oval.
fn line_end_dims(end: LineEnd, w: f32) -> LineEndDims {
    use LineEndSize::{Large, Medium, Small};
    let unit = w.max(2.0);
    let open = end.kind == ArrowEnd::Arrow;
    let length = unit
        * match end.length {
            Small => 2.0,
            Medium => 3.0,
            Large if open => 4.5,
            Large => 5.0,
        };
    let across = match end.width {
        Small if open => 2.5,
        Small => 2.0,
        Medium if open => 3.5,
        Medium => 3.0,
        Large => 5.0,
    };
    let half_width = unit * across / 2.0;
    let shaft_cut = match end.kind {
        ArrowEnd::None | ArrowEnd::Diamond | ArrowEnd::Oval => 0.0,
        ArrowEnd::Arrow => open_arrow_apex_inset(length, half_width, w),
        ArrowEnd::Triangle => length - unit / 2.0,
        ArrowEnd::Stealth => {
            unit * match end.length {
                Small => 1.0,
                Medium => 2.0,
                Large => 3.0,
            }
        }
    };
    LineEndDims {
        length,
        half_width,
        shaft_cut,
    }
}

/// How far behind the end point an open arrow's centre-line apex sits: the
/// stroke's outer miter reaches the end point.
fn open_arrow_apex_inset(length: f32, half_width: f32, w: f32) -> f32 {
    let sin = half_width / length.hypot(half_width);
    w / 2.0 / sin
}

fn draw_line_end(
    content: &mut Content,
    (tip_x, tip_y): (f32, f32),
    (other_x, other_y): (f32, f32),
    end: LineEnd,
    color: [u8; 3],
    w: f32,
) {
    let dx = tip_x - other_x;
    let dy = tip_y - other_y;
    let len = (dx * dx + dy * dy).sqrt();
    if end.kind == ArrowEnd::None || len < 0.001 {
        return;
    }
    let (ux, uy) = (dx / len, dy / len);
    let (px, py) = (-uy, ux);
    let dims = line_end_dims(end, w);
    let (l, hw) = (dims.length, dims.half_width);
    // A point `back` behind the tip and `side` across the line.
    let at = |back: f32, side: f32| (tip_x - ux * back + px * side, tip_y - uy * back + py * side);

    content.save_state();
    fill_rgb(content, color);
    match end.kind {
        ArrowEnd::Arrow => {
            let apex = dims.shaft_cut;
            let (ax, ay) = at(apex, 0.0);
            let (b1x, b1y) = at(apex + l, hw);
            let (b2x, b2y) = at(apex + l, -hw);
            content.set_line_cap(pdf_writer::types::LineCapStyle::RoundCap);
            content.set_line_join(pdf_writer::types::LineJoinStyle::MiterJoin);
            content.set_miter_limit(10.0);
            content.move_to(b1x, b1y);
            content.line_to(ax, ay);
            content.line_to(b2x, b2y);
            content.stroke();
        }
        ArrowEnd::Triangle | ArrowEnd::Stealth => {
            let (p1x, p1y) = at(l, hw);
            let (p2x, p2y) = at(l, -hw);
            content.move_to(tip_x, tip_y);
            content.line_to(p1x, p1y);
            if end.kind == ArrowEnd::Stealth {
                let (nx, ny) = at(dims.shaft_cut, 0.0);
                content.line_to(nx, ny);
            }
            content.line_to(p2x, p2y);
            content.close_path();
            content.fill_nonzero();
        }
        ArrowEnd::Diamond => {
            let points = [
                at(-l / 2.0, 0.0),
                at(0.0, hw),
                at(l / 2.0, 0.0),
                at(0.0, -hw),
            ];
            content.move_to(points[0].0, points[0].1);
            for (x, y) in &points[1..] {
                content.line_to(*x, *y);
            }
            content.close_path();
            content.fill_nonzero();
        }
        ArrowEnd::Oval => {
            // An ellipse on the end point, its axes along and across the line.
            const K: f32 = 0.552_284_8;
            let (a, b) = (l / 2.0, hw);
            let p = |u: f32, v: f32| at(-u, v);
            let start = p(a, 0.0);
            content.move_to(start.0, start.1);
            for (c1, c2, end) in [
                (p(a, b * K), p(a * K, b), p(0.0, b)),
                (p(-a * K, b), p(-a, b * K), p(-a, 0.0)),
                (p(-a, -b * K), p(-a * K, -b), p(0.0, -b)),
                (p(a * K, -b), p(a, -b * K), p(a, 0.0)),
            ] {
                content.cubic_to(c1.0, c1.1, c2.0, c2.1, end.0, end.1);
            }
            content.close_path();
            content.fill_nonzero();
        }
        ArrowEnd::None => {}
    }
    content.restore_state();
}

fn render_arc(
    content: &mut Content,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    start_deg: f32,
    end_deg: f32,
    rotation_deg: f32,
) {
    let rx = w / 2.0;
    let ry = h / 2.0;
    let cx = x + rx;
    let cy = y - ry;

    // OOXML sweep: from start_deg (adj1) to end_deg (adj2), always positive
    let mut sweep_deg = end_deg - start_deg;
    if sweep_deg <= 0.0 {
        sweep_deg += 360.0;
    }

    // OOXML uses standard trig angles (0°=right, CCW positive) displayed
    // in y-down coords (so visually clockwise). For PDF y-up, negate angles.
    let math_start = (-(start_deg + rotation_deg)).to_radians();
    let total = -(sweep_deg).to_radians();

    if total.abs() < 0.001 {
        return;
    }

    // Approximate arc with cubic bezier segments (max 90° each)
    let n_segs = ((total.abs() / std::f32::consts::FRAC_PI_2).ceil() as usize).max(1);
    let step = total / n_segs as f32;

    let pt = |a: f32| -> (f32, f32) { (cx + rx * a.cos(), cy + ry * a.sin()) };

    let mut angle = math_start;
    let (sx, sy) = pt(angle);
    content.move_to(sx, sy);

    for _ in 0..n_segs {
        let a0 = angle;
        let a1 = angle + step;
        let alpha = 4.0 * (1.0 - (step / 2.0).cos()) / (step / 2.0).sin() / 3.0;
        let (x0, y0) = pt(a0);
        let (x3, y3) = pt(a1);
        let cp1x = x0 - alpha * rx * a0.sin();
        let cp1y = y0 + alpha * ry * a0.cos();
        let cp2x = x3 + alpha * rx * a1.sin();
        let cp2y = y3 - alpha * ry * a1.cos();
        content.cubic_to(cp1x, cp1y, cp2x, cp2y, x3, y3);
        angle = a1;
    }
    content.stroke();
}

/// The room beside a float on the side(s) its wrapText lets text use.
pub(super) fn side_room(wrap_text: WrapText, left: f32, right: f32) -> f32 {
    match wrap_text {
        WrapText::Left => left,
        WrapText::Right => right,
        WrapText::BothSides | WrapText::Largest => left.max(right),
    }
}

/// Whether a page- or margin-anchored textbox keeps body lines out of its
/// whole band, like a lifted frame: a topAndBottom box (issue #148: text
/// flows above a page-placed one and resumes below it), or one leaving no
/// room on its wrap side (massachusetts' secretary box at the right edge wraps
/// text on its right only, so its anchor's line and the date start below it).
pub(super) fn textbox_blocks_band(
    tb: &crate::model::Textbox,
    para: &Paragraph,
    sp: &SectionProperties,
    (col_x, col_w): (f32, f32),
    text_width: f32,
    sheet: usize,
) -> bool {
    if tb.v_relative_from == VRelativeFrom::Paragraph {
        return false;
    }
    match tb.wrap_type {
        WrapType::TopAndBottom => true,
        WrapType::Square | WrapType::Tight => {
            textbox_room_beside(tb, para, sp, (col_x, col_w), text_width, sheet)
                .is_some_and(|room| room < MIN_EMPTY_STRIP)
        }
        _ => false,
    }
}

fn textbox_x(
    tb: &crate::model::Textbox,
    sp: &SectionProperties,
    (col_x, col_w): (f32, f32),
    text_width: f32,
    sheet: usize,
) -> f32 {
    let (rel, pos) = (tb.h_relative_from, &tb.h_position);
    resolve_h_position(rel, pos, tb.h_span(), sp, col_x, col_w, text_width, sheet)
}

/// The rectangle (left, top, width, height; y from the page bottom) a text
/// box or shape at `x`, `y_top` keeps text off: its extent turned to the
/// nearest quarter turn (Word examples: a 128×60pt box rotated 90° wraps as
/// 60×128 about its centre, one rotated 30° as its unrotated extent).
fn textbox_wrap_rect(
    tb: &crate::model::Textbox,
    x: f32,
    y_top: f32,
    h: f32,
) -> (f32, f32, f32, f32) {
    if !crate::model::quarter_turn(tb.rotation_deg) {
        return (x, y_top, tb.width_pt, h);
    }
    let (cx, cy) = (x + tb.width_pt / 2.0, y_top - h / 2.0);
    (cx - h / 2.0, cy + tb.width_pt / 2.0, h, tb.width_pt)
}

/// A wrapping float's horizontal span with its wrap distances and its
/// vertical extent (top, bottom; y from the page bottom, its anchor at the
/// top margin).
type WrapSpan = ((f32, f32), (f32, f32));

fn textbox_span(
    tb: &crate::model::Textbox,
    sp: &SectionProperties,
    col: (f32, f32),
    text_width: f32,
    sheet: usize,
) -> WrapSpan {
    let anchor = sp.page_height - sp.margin_top;
    let x = textbox_x(tb, sp, col, text_width, sheet);
    let (rel, pos) = (tb.v_relative_from, &tb.v_position);
    let y = header_footer::resolve_tb_y_top(rel, pos, tb.v_span(tb.height_pt), sp, anchor);
    let (left, top, w, h) = textbox_wrap_rect(tb, x, y, tb.height_pt);
    (
        (left - tb.dist_left, left + w + tb.dist_right),
        (top + tb.dist_top, top - h - tb.dist_bottom),
    )
}

fn picture_span(
    fi: &crate::model::FloatingImage,
    sp: &SectionProperties,
    (col_x, col_w): (f32, f32),
    text_width: f32,
    sheet: usize,
) -> WrapSpan {
    let x = resolve_fi_x(fi, sp, col_x, col_w, text_width, sheet);
    let y = resolve_fi_y_top(fi, sp, sp.page_height - sp.margin_top);
    (
        (x - fi.dist_left, x + fi.image.display_width + fi.dist_right),
        (
            y + fi.dist_top,
            y - fi.image.display_height - fi.dist_bottom,
        ),
    )
}

/// Whether text wraps beside a floating text box or shape (square, tight or
/// through) like beside a picture: Word needs a strip of `MIN_EMPTY_STRIP`
/// on a side its wrapText allows (examples: 20pt beside a box keeps its
/// anchor's empty line there, 17pt moves it below the box).
pub(super) fn textbox_wraps_beside(
    tb: &crate::model::Textbox,
    para: &Paragraph,
    sp: &SectionProperties,
    col: (f32, f32),
    text_width: f32,
    sheet: usize,
) -> bool {
    !tb.on_line
        && tb.wrap_type.wraps_beside()
        && textbox_room_beside(tb, para, sp, col, text_width, sheet)
            .is_some_and(|room| room >= MIN_EMPTY_STRIP)
}

/// The room beside a text box on the side(s) its wrapText lets text use,
/// None for a box that stays out of the column.
pub(super) fn textbox_room_beside(
    tb: &crate::model::Textbox,
    para: &Paragraph,
    sp: &SectionProperties,
    (col_x, col_w): (f32, f32),
    text_width: f32,
    sheet: usize,
) -> Option<f32> {
    let col = (col_x, col_w);
    let ((own_left, own_right), (top, bottom)) = textbox_span(tb, sp, col, text_width, sheet);
    if own_left >= col_x + col_w || own_right <= col_x {
        return None;
    }
    // The widest strips (left, right) the column leaves beside the box, the
    // paragraph's other wrapping floats beside it taken out too: two boxes
    // side by side across the column leave no room, though each alone would.
    let others = para
        .textboxes
        .iter()
        .filter(|o| !std::ptr::eq(*o, tb) && !o.on_line && o.wrap_type.wraps_beside())
        .map(|o| textbox_span(o, sp, col, text_width, sheet))
        .chain(
            para.floating_images
                .iter()
                .filter(|fi| fi.wrap_type.wraps_beside())
                .map(|fi| picture_span(fi, sp, col, text_width, sheet)),
        )
        .filter(|&(_, (t, b))| t > bottom && b < top);
    let mut free = vec![(col_x, col_x + col_w)];
    for (l, r) in std::iter::once((own_left, own_right)).chain(others.map(|(x, _)| x)) {
        free = free
            .into_iter()
            .flat_map(|(a, z)| [(a, z.min(l)), (a.max(r), z)])
            .filter(|(a, z)| z > a)
            .collect();
    }
    let widest = |keep: &dyn Fn(f32, f32) -> bool| {
        free.iter()
            .filter(|&&(a, z)| keep(a, z))
            .map(|(a, z)| z - a)
            .fold(0.0, f32::max)
    };
    Some(side_room(
        tb.wrap_text,
        widest(&|_, z| z <= own_left + 0.01),
        widest(&|a, _| a >= own_right - 0.01),
    ))
}

/// How far below its own top a text box `h` tall keeps lines out (top,
/// bottom), its wrap distances included: tight and through wrapping go by the
/// wrap polygon, which may leave the box (podenzana's WordArt banner: a line
/// 0.25pt below the box's bottom still steps on, the polygon ending 1.5pt
/// below it).
pub(super) fn textbox_wrap_extent(tb: &crate::model::Textbox, h: f32) -> (f32, f32) {
    let polygon = tb
        .wrap_polygon
        .as_deref()
        .filter(|v| v.len() >= 3 && matches!(tb.wrap_type, WrapType::Tight | WrapType::Through));
    let (top, bottom) = polygon.map_or((0.0, h), |verts| {
        let ys = verts.iter().map(|v| v.1 as f32 / 21600.0 * h);
        (
            ys.clone().fold(f32::INFINITY, f32::min),
            ys.fold(f32::NEG_INFINITY, f32::max),
        )
    });
    (top - tb.dist_top, bottom + tb.dist_bottom)
}

/// How far a line `line_h` tall that starts `line_top` below its paragraph's
/// top moves down to clear a tight or through wrap area (`top`, `bottom`
/// below the same origin) with no room beside it: by whole lines, as below
/// such a picture's band (`Band::by_lines`). podenzana's banner: 11.5pt
/// lines from 140.25 clear a polygon ending at 199.0 at 209.25, six lines on.
pub(super) fn lines_past_wrap_area(line_top: f32, line_h: f32, (top, bottom): (f32, f32)) -> f32 {
    // Boxes that meet do not wrap (`FloatZone::reached_by`).
    const MEET: f32 = 0.01;
    if line_h <= 0.0 || line_top + line_h <= top + MEET || line_top >= bottom - MEET {
        return 0.0;
    }
    ((bottom - MEET - line_top) / line_h).ceil() * line_h
}

/// The wrap zones of a paragraph's text boxes that `textbox_wraps_beside`,
/// its drawings anchored at `anchor`.
pub(super) fn textbox_zones(
    para: &Paragraph,
    sp: &SectionProperties,
    col: (f32, f32),
    text_width: f32,
    anchor: ParaAnchor,
    ctx: &RenderContext,
    sheet: usize,
) -> Vec<FloatZone> {
    para.textboxes
        .iter()
        .filter(|tb| textbox_wraps_beside(tb, para, sp, col, text_width, sheet))
        .map(|tb| {
            let top = anchor.drawing_top(false, tb.v_from_line);
            textbox_zone(tb, sp, col, text_width, top, ctx, sheet)
        })
        .collect()
}

/// The wrap zone of a text box that `textbox_wraps_beside`, its anchor's top
/// at `anchor_top`.
fn textbox_zone(
    tb: &crate::model::Textbox,
    sp: &SectionProperties,
    col: (f32, f32),
    text_width: f32,
    anchor_top: f32,
    ctx: &RenderContext,
    sheet: usize,
) -> FloatZone {
    let h = textbox_render::textbox_height(tb, ctx);
    let (rel, pos) = (tb.v_relative_from, &tb.v_position);
    let y_top = header_footer::resolve_tb_y_top(rel, pos, tb.v_span(h), sp, anchor_top);
    FloatZone::for_textbox(tb, textbox_x(tb, sp, col, text_width, sheet), y_top, h)
}

/// The band (down from the page top) of a textbox that `textbox_blocks_band`.
pub(super) fn blocking_textbox_band(
    tb: &crate::model::Textbox,
    para: &Paragraph,
    sp: &SectionProperties,
    col: (f32, f32),
    text_width: f32,
    ctx: &RenderContext,
    sheet: usize,
) -> Option<Band> {
    if !textbox_blocks_band(tb, para, sp, col, text_width, sheet) {
        return None;
    }
    let h = textbox_render::textbox_height(tb, ctx);
    let top = sp.page_height
        - header_footer::resolve_tb_y_top(
            tb.v_relative_from,
            &tb.v_position,
            tb.v_span(h),
            sp,
            0.0,
        );
    Some(Band::new(top, top + h + tb.dist_bottom))
}

/// A paragraph-relative topAndBottom box hanging below its anchor's text
/// keeps the following paragraphs out of its band; they fill the gap above
/// it first (issue #148: a group 27mm below its anchor's top leaves the next
/// three paragraphs above it). One reaching into the anchor's own text keeps
/// the anchor's reserve.
pub(super) fn hangs_below_anchor(
    tb: &crate::model::Textbox,
    p: &Paragraph,
    col_w: f32,
    ctx: &RenderContext,
) -> bool {
    tb.v_relative_from == VRelativeFrom::Paragraph
        && !tb.on_line
        && tb.wrap_type == WrapType::TopAndBottom
        && matches!(tb.v_position, VerticalPosition::Offset(o) if o > 0.0 && {
            let lines = paragraph_line_count(p, col_w, ctx).max(1) as f32;
            o >= p.space_before + lines * para_line_h(p, ctx)
        })
}

/// A paragraph's line height from its runs, or from its mark when no run
/// sizes the line.
pub(super) fn plain_line_h(p: &Paragraph, ctx: &RenderContext) -> f32 {
    let (fs, lhr, _) = tallest_run_metrics(&p.runs, ctx.fonts);
    let (fs, lhr) = if lhr.is_none() {
        unsized_line_metrics(p, fs, ctx.fonts)
    } else {
        (fs, lhr)
    };
    resolve_line_h(p.line_spacing.unwrap_or(ctx.doc_line_spacing), fs, lhr)
}

pub(super) fn para_line_h(p: &Paragraph, ctx: &RenderContext) -> f32 {
    let (fs, lhr, _) = tallest_run_metrics(&p.runs, ctx.fonts);
    resolve_line_h(p.line_spacing.unwrap_or(ctx.doc_line_spacing), fs, lhr)
}

/// Minimum side-strip width for a line box to sit beside a wrapping float.
/// Empirical: brazilian_logistics_study absorbs empty paragraphs beside a
/// float with ~42pt strips; sample500kB (image width == column width, 0pt
/// strips) stacks them below.
pub(super) const MIN_EMPTY_STRIP: f32 = 18.0;

pub(super) const MIN_TABLE_SIDE_ROOM: f32 = 72.0;

/// How far right of a body-level floating table's box (its right border's
/// centre line) text beside it starts: the table's `float_wrap_gap`, with
/// the line put on the nearest point of Word's 0.25pt device grid, which the
/// drawing then stretches over the page (281.25 is drawn at 281.38). All the
/// probes (see `float_wrap_gap`) land there.
pub(super) fn table_text_gap(obj_right: f32, gap: f32) -> f32 {
    super::line_render::quarter_pt(obj_right + gap) - obj_right
}

pub(crate) struct FloatTableExtent {
    pub(super) left: f32,
    pub(super) right: f32,
    pub(super) left_from_text: f32,
    pub(super) right_from_text: f32,
}

/// The wider of the two strips a column leaves beside a float.
pub(super) fn side_strip(
    (obj_left, obj_right): (f32, f32),
    (left_from_text, right_from_text): (f32, f32),
    (col_x, col_w): (f32, f32),
) -> f32 {
    (obj_left - left_from_text - col_x).max(col_x + col_w - obj_right - right_from_text)
}

#[derive(Clone)]
pub(crate) struct FloatZone {
    pub top_y: f32,
    pub bottom_y: f32,
    pub obj_left: f32,
    pub obj_right: f32,
    pub left_from_text: f32,
    pub right_from_text: f32,
    /// Polygon vertices in absolute page coords (PDF: x from left, y from bottom)
    pub polygon_pts: Option<Vec<(f32, f32)>>,
    pub wrap_text: WrapText,
    /// True when the zone was created by a paragraph-relative floating image
    /// (positionV relativeFrom="paragraph").  Paragraphs whose cursor is
    /// slightly above the zone should still be pushed below wide images.
    pub para_relative: bool,
    /// Set for a floating table: like a paragraph-relative float it sits
    /// tblpY below its anchor paragraph, which comes next in the flow.
    pub from_table: bool,
}

/// The text region right of a float's wrap edge `float_right`: Word starts
/// the line at the wrap edge or at the paragraph's left indent, whichever is
/// further right, for tables, pictures and text boxes alike (examples: a box
/// whose wrap edge is 139pt in starts lines with a 0pt and a 129pt indent at
/// its edge, a 200pt one at the indent).
pub(super) fn right_text_region(
    col_x: f32,
    col_right: f32,
    float_right: f32,
    para: &Paragraph,
) -> (f32, f32) {
    let left = (col_x + para.indent_left).max(float_right);
    (left, (col_right - para.indent_right - left).max(0.0))
}

/// The text region left of a float's wrap edge `float_left`: the paragraph's
/// box cut off at the edge (example: a right indent inside the float's area
/// takes nothing more off the line).
pub(super) fn left_text_region(
    col_x: f32,
    col_right: f32,
    float_left: f32,
    para: &Paragraph,
) -> (f32, f32) {
    let left = col_x + para.indent_left;
    (
        left,
        (float_left.min(col_right - para.indent_right) - left).max(0.0),
    )
}

/// The part of a line's height, from its top, that meets a float below it:
/// from compatibility mode 15 the leading multiple line spacing adds under the
/// text does not count, before it the whole line does (Word probes, Arial 10 at
/// 1.5 lines: a float's top 12pt down leaves the 17.25pt line alone in mode 15,
/// 11.25pt wraps it; mode 14 wraps it from 16.75pt). Annotation #120's caption
/// stays above its float this way.
pub(super) fn float_overlap_h(line_h: f32, leading: f32, compat_mode: u32) -> f32 {
    if compat_mode < 15 {
        line_h
    } else {
        line_h - leading
    }
}

/// How far a `keepLines` paragraph starts below its place when the top of a
/// wrapping float, `above` points under the paragraph's first line top, would
/// cut it. Before compatibility mode 15 Word does not let a float's top edge
/// divide such a paragraph (probes 2026-12-27, Arial 10 single, a square
/// float stepped through one- and three-line paragraphs):
/// - a first line the float narrows moves to the float's top (float 11, 6 and
///   0.5pt under the line top: the line starts exactly there);
/// - with whole lines clear above it, the paragraph restarts where its first
///   narrowed line stood (three lines, float 17pt down: 11.5 lower; 29pt
///   down: 23 lower), and is not moved again though its first line now
///   straddles the float's top;
/// - one whose lines all clear the float but whose space after reaches it
///   moves to the float's top too (8pt after, float 13 or 17pt down; 21pt
///   down leaves it).
///
/// keepNext alone and mode 15 leave all of these in place.
/// `lines` counts the paragraph's lines at its full measure.
pub(super) fn kept_lines_drop(
    above: f32,
    line_h: f32,
    space_after: f32,
    lines: impl FnOnce() -> usize,
) -> f32 {
    // The 0.1pt of `FloatZone::reached_by`: boxes that meet do not wrap.
    const MEET: f32 = 0.1;
    if above <= MEET || line_h <= 0.0 {
        return 0.0;
    }
    let clear = ((above + MEET) / line_h).floor();
    if clear < 1.0 {
        return above;
    }
    let n = lines() as f32;
    if n > clear {
        clear * line_h
    } else if n * line_h + space_after > above + MEET {
        above
    } else {
        0.0
    }
}

/// Where an inline table `height` tall, spanning `x` in the column `area`,
/// starts when its flow has reached `top`: below every wrapping float whose
/// wrap area (box plus text distances) it would run into. A table keeps its
/// width and place across the column, so it never sits beside such a float.
/// A float whose wrap area stays in the margin pushes nothing
/// (dutch_government_budget_letter; Word probes 2026-10-28: 1pt outside the
/// column stays beside, 1pt inside clears).
pub(super) fn inline_table_top<'a>(
    top: f32,
    height: f32,
    x: (f32, f32),
    area: (f32, f32),
    zones: impl Iterator<Item = &'a FloatZone> + Clone,
) -> f32 {
    let mut top = top;
    while let Some(bottom) = zones
        .clone()
        .filter(|z| {
            x.0 < z.wrap_right()
                && x.1 > z.wrap_left()
                && !z.outside_column(area)
                && top > z.bottom_y
                && top - height < z.top_y
        })
        .map(|z| z.bottom_y)
        .reduce(f32::min)
    {
        top = bottom;
    }
    top
}

impl FloatZone {
    pub(super) fn wrap_left(&self) -> f32 {
        self.obj_left - self.left_from_text
    }

    pub(super) fn wrap_right(&self) -> f32 {
        self.obj_right + self.right_from_text
    }

    pub(super) fn side_strip(&self, col: (f32, f32)) -> f32 {
        side_strip(
            (self.obj_left, self.obj_right),
            (self.left_from_text, self.right_from_text),
            col,
        )
    }

    /// The wrap area lies wholly in the margin beside the column (`col_x`, `col_w`).
    pub(super) fn outside_column(&self, (col_x, col_w): (f32, f32)) -> bool {
        self.wrap_left() >= col_x + col_w || self.wrap_right() <= col_x
    }

    /// `other`'s wrap area lies inside this one's, so it excludes no more text.
    pub(super) fn covers(&self, other: &FloatZone) -> bool {
        self.top_y >= other.top_y
            && self.bottom_y <= other.bottom_y
            && self.wrap_left() <= other.wrap_left()
            && self.wrap_right() >= other.wrap_right()
    }

    /// The exclusion zone of a wrapping float whose frame's left edge is `fi_x`
    /// and top edge `fi_y_top` (page coordinates, y from the bottom).
    pub(super) fn for_float(fi: &crate::model::FloatingImage, fi_x: f32, fi_y_top: f32) -> Self {
        let (w, h) = (fi.image.display_width, fi.image.display_height);
        FloatZone {
            top_y: fi_y_top + fi.dist_top,
            bottom_y: fi_y_top - h - fi.dist_bottom,
            obj_left: fi_x,
            obj_right: fi_x + w,
            left_from_text: fi.dist_left,
            right_from_text: fi.dist_right,
            polygon_pts: fi
                .wrap_polygon
                .as_ref()
                .map(|verts| convert_polygon_to_page_coords(verts, fi_x, fi_y_top, w, h)),
            wrap_text: fi.wrap_text,
            para_relative: fi.v_relative_from == VRelativeFrom::Paragraph,
            from_table: false,
        }
    }

    /// The exclusion zone of a text box or shape `h` tall whose frame's left
    /// edge is `x` and top edge `y_top`: the same model as a picture's.
    fn for_textbox(tb: &crate::model::Textbox, x: f32, y_top: f32, h: f32) -> Self {
        let (left, top, w, h) = textbox_wrap_rect(tb, x, y_top, h);
        let unturned = left == x && top == y_top;
        FloatZone {
            top_y: top + tb.dist_top,
            bottom_y: top - h - tb.dist_bottom,
            obj_left: left,
            obj_right: left + w,
            left_from_text: tb.dist_left,
            right_from_text: tb.dist_right,
            polygon_pts: tb
                .wrap_polygon
                .as_ref()
                .filter(|_| unturned)
                .map(|verts| convert_polygon_to_page_coords(verts, left, top, w, h)),
            wrap_text: tb.wrap_text,
            para_relative: tb.v_relative_from == VRelativeFrom::Paragraph,
            from_table: false,
        }
    }

    /// Whether a line `line_h` tall from `line_top` reaches down into the zone;
    /// `box_h` of it (`float_overlap_h`) counts against a float.
    ///
    /// Word wraps a line beside a float however little that box enters it, for
    /// page-, margin- and paragraph-anchored floats and polygons alike (Word
    /// probes, a picture's top stepped 0.5pt through a line: 0.5pt in wraps,
    /// boxes that meet do not).
    /// ponytail: floating tables keep an unprobed 20% threshold (case40,
    /// case45-47).
    pub(super) fn reached_by(&self, line_top: f32, line_h: f32, box_h: f32) -> bool {
        if self.from_table {
            line_top - line_h < self.top_y - line_h * 0.2
        } else {
            line_top - box_h < self.top_y - 0.1
        }
    }

    /// Returns (left_edge, right_edge) of the exclusion zone at the given Y.
    /// Falls back to rectangular bounds if no polygon or scanline misses.
    pub(super) fn exclusion_at_y(&self, y: f32) -> (f32, f32) {
        if let Some(ref pts) = self.polygon_pts
            && let Some((left, right)) = poly_scanline(pts, y)
        {
            return (left, right);
        }
        (self.obj_left, self.obj_right)
    }

    /// Exclusion over a whole line box, `top` to `bottom`: Word keeps a line
    /// clear of the polygon anywhere in its height (case42's wrap edges match
    /// it to 0.3pt), where one scanline at the line top lags a line behind
    /// a shape that widens downwards.
    pub(super) fn exclusion_in_band(&self, top: f32, bottom: f32) -> (f32, f32) {
        self.polygon_pts
            .as_ref()
            .and_then(|pts| polygon_band_extent(pts, top, bottom))
            .unwrap_or((self.obj_left, self.obj_right))
    }

    /// Narrow a paragraph's text box (`text_x`, `text_w`, `label_x`) to fit
    /// beside this floating object when `y`, the paragraph's first line top,
    /// is inside the zone. Leaves the box as it is otherwise, or when no side
    /// is wide enough.
    #[allow(clippy::too_many_arguments)]
    pub(super) fn narrow_paragraph(
        &self,
        y: f32,
        col_x: f32,
        col_w: f32,
        para: &Paragraph,
        text_x: &mut f32,
        text_w: &mut f32,
        label_x: &mut f32,
        legacy_indents: bool,
    ) {
        if !(y <= self.top_y && y > self.bottom_y) {
            return;
        }
        let col_right = col_x + col_w;
        let (ex_left, ex_right) = self.exclusion_at_y(y);
        let space_right = col_right - (ex_right + self.right_from_text);
        let space_left = (ex_left - self.left_from_text) - col_x;

        let float_left = ex_left - self.left_from_text;
        let float_right = ex_right + self.right_from_text;
        let (_, lw) = left_text_region(col_x, col_right, float_left, para);
        let (rx, rw) = right_text_region(col_x, col_right, float_right, para);
        let mut use_right_region = || {
            *text_w = rw.max(1.0);
            *text_x = rx;
            let first =
                first_line_region_x(rx, float_right, para, para.indent_hanging, legacy_indents);
            *label_x = first - para.indent_hanging + para.indent_first_line;
        };
        if self.wrap_text == WrapText::BothSides {
            // For bothSides, use the wider region as primary text width (dual
            // geometry handles both regions per-line).
            if rw > lw {
                use_right_region();
            } else if lw > 0.0 {
                *text_w = lw.max(1.0);
            }
        } else {
            match wrap_side(self.wrap_text, space_left, space_right) {
                Some(true) => use_right_region(),
                Some(false) => *text_w = lw.max(1.0),
                None => {}
            }
        }
    }
}

/// The side of a float a line beside it takes (true: the right), None when
/// the side its wrapText allows (for largest, the wider) leaves less than
/// `MIN_EMPTY_STRIP` (Word examples: a 30pt strip beside a wrapText=largest
/// picture holds lines, a 17pt one sends them below it).
pub(super) fn wrap_side(wrap_text: WrapText, left: f32, right: f32) -> Option<bool> {
    let right_side = match wrap_text {
        WrapText::Left => false,
        WrapText::Right => true,
        WrapText::BothSides | WrapText::Largest => right >= left,
    };
    let room = if right_side { right } else { left };
    (room >= MIN_EMPTY_STRIP).then_some(right_side)
}

/// Where a paragraph's first line region beside a float starts, `x` being
/// the region's start for the other lines and `edge` the float's wrap edge:
/// the first-line indent moves the line right of it, a hanging indent never
/// left of the edge (Word examples: left 36pt + first line 18pt starts 18pt
/// past the edge; left 129pt or 150pt with a 40pt hanging indent at the
/// edge). Before compat 15 a hanging indent's first line counts its indent
/// from the edge instead (examples: left 150pt, hanging 40pt starts 110pt past
/// it; french_sexual_health_youth_strategy's arrows beside its logo). The
/// renderer shifts the first line by the hanging indent, so the region
/// starts that much further right.
pub(super) fn first_line_region_x(
    x: f32,
    edge: f32,
    para: &Paragraph,
    hanging: f32,
    legacy: bool,
) -> f32 {
    if legacy && para.indent_hanging > 0.0 {
        edge + (para.indent_left - para.indent_hanging).max(0.0) + para.indent_hanging
    } else {
        x.max(edge + hanging.max(0.0))
    }
}

/// The per-line entries of the lines `blocked` does not mark.
pub(super) fn keep_open<T: Copy>(per_line: &[T], blocked: &[bool]) -> Vec<T> {
    let blocked = blocked.iter().copied().chain(std::iter::repeat(false));
    per_line
        .iter()
        .zip(blocked)
        .filter(|(_, b)| !b)
        .map(|(&v, _)| v)
        .collect()
}

/// `built`, laid out over the lines `blocked` does not mark, with an empty
/// line (`float_skip`) at each marked one: a line beside a float with no room
/// on a side text may take stays empty and the text goes on below it.
pub(super) fn skip_blocked_lines(blocked: &[bool], built: Vec<TextLine>) -> Vec<TextLine> {
    let mut built = built.into_iter().peekable();
    let mut lines = Vec::new();
    for &b in blocked {
        if built.peek().is_none() {
            break;
        }
        lines.push(match b {
            false => built.next().unwrap(),
            true => TextLine {
                float_skip: true,
                ..TextLine::default()
            },
        });
    }
    lines.extend(built);
    lines
}

pub(super) fn wrap_room(wrap_text: WrapText, left: f32, right: f32) -> f32 {
    if wrap_text == WrapText::BothSides {
        // A float overhanging a margin has no strip on that side, not a
        // negative one (an external tracked corpus cover 71.5pt into the left
        // margin left 147pt on the right, and the title went below the
        // page-tall picture).
        left.max(0.0) + right.max(0.0)
    } else {
        side_room(wrap_text, left, right)
    }
}

/// A floating table that leaves no room for a line beside it in the column.
fn table_blocks_lines(zone: &FloatZone, (col_x, col_w): (f32, f32)) -> bool {
    if !zone.from_table {
        return false;
    }
    let space_left = zone.wrap_left() - col_x;
    let space_right = col_x + col_w - zone.wrap_right();
    wrap_room(zone.wrap_text, space_left, space_right) < MIN_TABLE_SIDE_ROOM
}

/// Word moves the first line of a paragraph that reaches into a floating
/// table leaving no room beside it below the table, with no gap; the lines
/// above stay (examples: a line 2pt or 8pt into the table's wrap area goes
/// below it, exact and auto spacing alike). The block start is cleared
/// before layout, so only a later line can cross the top here. Judged where
/// the lines are placed: a paragraph moved to the next page by keepLines or
/// widow control keeps its lines together there. The table is one more band
/// after the page's (`step_lines_below_bands`): a line moved below it can
/// land in a band. Returns the sum of the lines' gaps.
pub(super) fn step_lines_below_floats(
    lines: &mut [TextLine],
    pb: &PageBuilder,
    col: (f32, f32),
    page_height: f32,
    first_top: f32,
    line_h: f32,
    metrics: (f32, f32),
) -> f32 {
    let table = pb
        .float_zone
        .as_ref()
        .filter(|z| table_blocks_lines(z, col))
        .map(|z| Band::new(page_height - z.top_y - 0.1, page_height - z.bottom_y));
    let Some(table) = table else {
        return step_lines_below_bands(
            lines,
            &pb.frame_bands,
            col,
            page_height,
            first_top,
            line_h,
            metrics,
        );
    };
    let bands: Vec<Band> = pb.frame_bands.iter().copied().chain([table]).collect();
    step_lines_below_bands(lines, &bands, col, page_height, first_top, line_h, metrics)
}

/// The leftmost and rightmost x of a polygon between `top` and `bottom`.
pub(super) fn polygon_band_extent(pts: &[(f32, f32)], top: f32, bottom: f32) -> Option<(f32, f32)> {
    // A polygon's extremes over a band lie on the band's edges or its vertices.
    let inner = pts.iter().map(|p| p.1).filter(|&y| y < top && y > bottom);
    [top, bottom]
        .into_iter()
        .chain(inner)
        .filter_map(|y| poly_scanline(pts, y))
        .reduce(|(l0, r0), (l1, r1)| (l0.min(l1), r0.max(r1)))
}

/// Scanline intersection: find the leftmost and rightmost x where polygon edges cross y.
pub(super) fn poly_scanline(pts: &[(f32, f32)], y: f32) -> Option<(f32, f32)> {
    let n = pts.len();
    if n < 3 {
        return None;
    }
    let mut min_x = f32::MAX;
    let mut max_x = f32::MIN;
    for i in 0..n {
        let (x0, y0) = pts[i];
        let (x1, y1) = pts[(i + 1) % n];
        if (y0 <= y && y1 >= y) || (y1 <= y && y0 >= y) {
            if (y1 - y0).abs() < 0.001 {
                min_x = min_x.min(x0).min(x1);
                max_x = max_x.max(x0).max(x1);
            } else {
                let t = (y - y0) / (y1 - y0);
                let x = x0 + t * (x1 - x0);
                min_x = min_x.min(x);
                max_x = max_x.max(x);
            }
        }
    }
    if min_x <= max_x {
        Some((min_x, max_x))
    } else {
        None
    }
}

/// Convert polygon vertices from 1/21600-of-extent coords to absolute page coords.
pub(super) fn convert_polygon_to_page_coords(
    vertices: &[(i32, i32)],
    img_x: f32,
    img_y_top: f32,
    display_w: f32,
    display_h: f32,
) -> Vec<(f32, f32)> {
    vertices
        .iter()
        .map(|&(px, py)| {
            let x_pt = img_x + (px as f32 / 21600.0) * display_w;
            let y_pt = img_y_top - (py as f32 / 21600.0) * display_h;
            (x_pt, y_pt)
        })
        .collect()
}

/// Draw debug overlays for the wrap polygon and effective exclusion zone.
/// Green = raw polygon, blue = wrap zone (polygon ± dist margins), red = top/bottom bounds.
pub(super) fn draw_debug_wrap_overlay(content: &mut Content, fz: &FloatZone) {
    let polyline = |content: &mut Content, pts: &[(f32, f32)], close: bool| {
        content.move_to(pts[0].0, pts[0].1);
        for &(x, y) in &pts[1..] {
            content.line_to(x, y);
        }
        if close {
            content.close_path();
        }
        content.stroke();
    };
    content.save_state();

    // Green: raw polygon outline
    if let Some(ref pts) = fz.polygon_pts
        && pts.len() >= 3
    {
        content.set_stroke_rgb(0.0, 0.7, 0.0);
        content.set_line_width(0.5);
        polyline(content, pts, true);
    }

    // Blue: effective wrap zone boundaries (polygon shifted by dist margins)
    if let Some(ref pts) = fz.polygon_pts {
        content.set_stroke_rgb(0.0, 0.0, 0.8);
        content.set_line_width(0.3);
        let steps = ((fz.top_y - fz.bottom_y) / 1.0).ceil() as usize;
        if steps > 0 {
            let mut left_pts = Vec::with_capacity(steps + 1);
            let mut right_pts = Vec::with_capacity(steps + 1);
            for i in 0..=steps {
                let y = fz.top_y - i as f32 * (fz.top_y - fz.bottom_y) / steps as f32;
                if let Some((l, r)) = poly_scanline(pts, y) {
                    left_pts.push((l - fz.left_from_text, y));
                    right_pts.push((r + fz.right_from_text, y));
                }
            }
            if left_pts.len() >= 2 {
                polyline(content, &left_pts, false);
            }
            if right_pts.len() >= 2 {
                polyline(content, &right_pts, false);
            }
        }
    }

    // Red: top and bottom zone boundaries
    content.set_stroke_rgb(0.8, 0.0, 0.0);
    content.set_line_width(0.3);
    let page_left = fz.obj_left - 20.0;
    let page_right = fz.obj_right + 20.0;
    polyline(
        content,
        &[(page_left, fz.top_y), (page_right, fz.top_y)],
        false,
    );
    polyline(
        content,
        &[(page_left, fz.bottom_y), (page_right, fz.bottom_y)],
        false,
    );

    content.restore_state();
}

pub(super) struct FloatingTablePos {
    pub x: f32,
    pub y: f32,
    pub top_from_text: f32,
    pub bottom_from_text: f32,
    pub left_from_text: f32,
    pub right_from_text: f32,
    /// Raw `tblpY` offset in points (positive = down from the anchor). Needed by
    /// the flushed-to-next-page path, which re-anchors a `vertAnchor="text"`
    /// table to the new page body top and must re-apply this offset so the table
    /// sits where Word puts it (often above the top margin for negative tblpY).
    pub v_offset_pt: f32,
    /// True when `vertAnchor="text"` — the offset is relative to the anchor
    /// paragraph (re-applicable on a fresh page), not the page/margin.
    pub v_anchor_text: bool,
}

impl FloatingTablePos {
    /// Preserve the text distance when a non-overlapping table moves below a float.
    pub(super) fn constrain_nonoverlap_left(
        &mut self,
        pos: &crate::model::TablePosition,
        sp: &SectionProperties,
        col_x: f32,
        compat_mode: u32,
    ) {
        if compat_mode >= 15
            && !pos.allow_overlap
            && matches!(pos.h_position, crate::model::HorizontalPosition::Offset(v) if v >= 0.0)
            && matches!(pos.h_anchor, "margin" | "column")
        {
            let text_left = if pos.h_anchor == "margin" {
                sp.margin_left
            } else {
                col_x
            };
            self.x = self.x.max(text_left + pos.left_from_text);
        }
    }

    /// Where a floating table goes: `tblpX`/`tblpXSpec` against its anchor
    /// column (`col_x`, `col_w`), `tblpY` below the page, the margin or the
    /// text (`text_y`: where its anchor paragraph's flow is).
    #[allow(clippy::too_many_arguments)]
    pub(super) fn resolve(
        table: &crate::model::Table,
        pos: &crate::model::TablePosition,
        sp: &SectionProperties,
        col_x: f32,
        col_w: f32,
        text_y: f32,
        ctx: &RenderContext,
        sheet: usize,
    ) -> Self {
        let h_position = pos.h_position.on_page(sheet);
        let h_relative_from = match pos.h_anchor {
            "page" => HRelativeFrom::Page,
            "margin" => HRelativeFrom::Margin,
            _ => HRelativeFrom::Column,
        };
        let width = table.col_widths.iter().sum();
        let span = table::word2013_span(table, width, ctx.compat_mode);
        let x = resolve_h_position(
            h_relative_from,
            &h_position,
            span,
            sp,
            col_x,
            col_w,
            sp.text_width(),
            sheet,
        );
        // Before compat 15 an offset places the first cell's text, not
        // its border, as tblInd does inline: Word draws case46's R1 at
        // the margin and the border a cell margin left of it.
        // From compat 15 the offset places the left border's outer edge, as
        // tblInd does inline (Word probe: 0.5/1.5/6pt borders put floating and
        // inline tables' first-column text at the same x).
        // A right-aligned one mirrors it: its last cell's text ends at the
        // margin and its border a cell margin past (case40, case45).
        use crate::model::HorizontalPosition::{AlignRight, Offset};
        let x = match h_position {
            Offset(_) if ctx.compat_mode < 15 => x - table.first_cell_left_margin(),
            Offset(_) => x + span.before,
            AlignRight => x + table.float_box_right_margin(ctx.compat_mode),
            _ => x,
        };
        // Word puts a page or margin anchored table one twip above a
        // positive tblpY, and never above the page (Word for Mac probes:
        // tblpY 1, 3, 946 and 957 put the first line 0, 0.1, 47.25 and 47.8pt
        // down, tblpY −100 at the page top; text anchors are exact).
        let anchored = if pos.v_offset_pt > 0.0 {
            pos.v_offset_pt - 0.05
        } else {
            pos.v_offset_pt
        };
        let y = match pos.v_anchor {
            "page" => sp.page_height - anchored.max(0.0),
            "margin" => sp.page_height - sp.margin_top - anchored,
            _ => text_y - pos.v_offset_pt + pos.text_relative_lift.unwrap_or(0.0),
        };
        FloatingTablePos {
            x,
            y,
            top_from_text: pos.top_from_text,
            bottom_from_text: pos.bottom_from_text,
            left_from_text: pos.left_from_text,
            right_from_text: pos.right_from_text,
            v_offset_pt: pos.v_offset_pt,
            v_anchor_text: pos.v_anchor == "text",
        }
    }
}

// Full-width rectangular contour wrapping advances through candidate lines,
// rather than applying the square-wrap jump to image/effect bounds.
pub(super) struct RectangularClearance {
    pub(super) top: f32,
    pub(super) bottom: f32,
    pub(super) pitch: f32,
    pub(super) line_h: f32,
}

impl RectangularClearance {
    pub(super) fn cleared_y(&self, start: f32) -> f32 {
        let steps = ((start - self.bottom) / self.pitch).ceil().max(0.0);
        start - steps * self.pitch
    }
}

fn rectangular_polygon_bounds(pts: &[(f32, f32)]) -> Option<(f32, f32, f32, f32)> {
    if !(4..=5).contains(&pts.len()) {
        return None;
    }
    let left = pts.iter().map(|p| p.0).fold(f32::INFINITY, f32::min);
    let right = pts.iter().map(|p| p.0).fold(f32::NEG_INFINITY, f32::max);
    let bottom = pts.iter().map(|p| p.1).fold(f32::INFINITY, f32::min);
    let top = pts.iter().map(|p| p.1).fold(f32::NEG_INFINITY, f32::max);
    if left >= right || bottom >= top {
        return None;
    }
    for (i, &(x, y)) in pts.iter().enumerate() {
        if !(x == left || x == right) || !(y == bottom || y == top) {
            return None;
        }
        let next = pts[(i + 1) % pts.len()];
        if x != next.0 && y != next.1 {
            return None;
        }
    }
    [(left, bottom), (right, bottom), (left, top), (right, top)]
        .iter()
        .all(|c| pts.contains(c))
        .then_some((left, right, top, bottom))
}

pub(super) fn rectangular_polygon_clearance(
    block: &Block,
    zone: &FloatZone,
    prev_after: f32,
    ctx: &RenderContext,
    (col_x, col_w): (f32, f32),
) -> Option<RectangularClearance> {
    if zone.from_table || !zone.para_relative || prev_after != 0.0 {
        return None;
    }
    let (left, right, top, bottom) = rectangular_polygon_bounds(zone.polygon_pts.as_ref()?)?;
    if side_strip(
        (left, right),
        (zone.left_from_text, zone.right_from_text),
        (col_x, col_w),
    ) >= MIN_EMPTY_STRIP
    {
        return None;
    }
    let Block::Paragraph(p) = block else {
        return None;
    };
    if p.space_before != 0.0
        || p.space_before_auto
        || p.clears_floats
        || p.image.is_some()
        || p.inline_chart.is_some()
        || !p.smartart.is_empty()
        || !p.floating_images.is_empty()
        || !p.textboxes.is_empty()
        || p.frame_props.is_some()
        || p.runs
            .iter()
            .any(|r| r.inline_image.is_some() || r.field_code.is_some() || r.math.is_some())
    {
        return None;
    }
    let ls = p.line_spacing.unwrap_or(ctx.doc_line_spacing);
    if !matches!(ls, LineSpacing::Auto(_)) {
        return None;
    }
    let (fs, lhr, _) = tallest_run_metrics(&p.runs, ctx.fonts);
    let (fs, lhr) = if is_text_empty(&p.runs) {
        unsized_line_metrics(p, fs, ctx.fonts)
    } else {
        (fs, lhr)
    };
    let pitch = resolve_line_h(LineSpacing::Auto(1.0), fs, lhr);
    let line_h = resolve_line_h(ls, fs, lhr);
    (pitch > 0.0 && pitch.is_finite()).then_some(RectangularClearance {
        top,
        bottom,
        pitch,
        line_h,
    })
}

#[cfg(test)]
mod tests {
    #[test]
    fn a_floats_top_does_not_divide_kept_lines() {
        let drop = |above, after, n| super::kept_lines_drop(above, 11.5, after, || n);
        // One line: the float's top inside it moves it there; a float that
        // only meets the line's foot leaves it.
        assert_eq!(drop(11.0, 0.0, 1), 11.0);
        assert_eq!(drop(0.5, 0.0, 1), 0.5);
        assert_eq!(drop(12.0, 0.0, 1), 0.0);
        // Three lines: restart where the first narrowed line stood.
        assert_eq!(drop(6.0, 0.0, 3), 6.0);
        assert_eq!(drop(17.0, 0.0, 3), 11.5);
        assert_eq!(drop(29.0, 0.0, 3), 23.0);
        // The space after reaching the float moves a clear line too.
        assert_eq!(drop(13.0, 8.0, 1), 13.0);
        assert_eq!(drop(17.0, 8.0, 1), 17.0);
        assert_eq!(drop(21.0, 8.0, 1), 0.0);
        // A paragraph that starts at or under the float's top is beside it.
        assert_eq!(drop(0.0, 0.0, 3), 0.0);
        assert_eq!(drop(-20.0, 8.0, 3), 0.0);
    }

    #[test]
    fn a_tight_box_with_no_room_beside_moves_the_line_by_whole_lines() {
        use crate::model::{Textbox, WrapType};
        // podenzana's WordArt banner: 49.8pt tall, 7.45pt below its anchor's
        // top, the wrap polygon from -327 to 22255.
        let banner = |wrap_type| Textbox {
            wrap_type,
            wrap_polygon: Some(vec![(439, -327), (-34, 14400), (135, 22255), (21701, 0)]),
            ..Textbox::default()
        };
        let (top, bottom) = super::textbox_wrap_extent(&banner(WrapType::Tight), 49.8);
        assert!((top + 0.754).abs() < 0.01, "{top}");
        assert!((bottom - 51.31).abs() < 0.01, "{bottom}");
        let area = (7.45 + top, 7.45 + bottom);
        // Word: the 11.5pt line from 140.25 stands at 209.25, six lines on;
        // the box's own bottom (57.25) would let the fifth step (57.5) do.
        assert_eq!(super::lines_past_wrap_area(0.0, 11.5, area), 69.0);
        assert_eq!(super::lines_past_wrap_area(0.0, 11.5, (7.45, 57.25)), 57.5);
        // A line that only meets the area, or lies clear of it, stays.
        assert_eq!(super::lines_past_wrap_area(0.0, 6.0, (6.0, 50.0)), 0.0);
        assert_eq!(super::lines_past_wrap_area(50.0, 11.5, (6.0, 50.0)), 0.0);
        assert_eq!(super::lines_past_wrap_area(46.0, 11.5, (6.0, 57.5)), 11.5);
        // Square wrapping keeps the box, with its text distances.
        let square = Textbox {
            dist_top: 1.0,
            dist_bottom: 2.0,
            ..banner(WrapType::Square)
        };
        assert_eq!(super::textbox_wrap_extent(&square, 49.8), (-1.0, 51.8));
    }

    #[test]
    fn a_line_reaches_a_float_however_little_its_box_enters() {
        let zone = |top_y| super::FloatZone {
            top_y,
            bottom_y: top_y - 60.0,
            obj_left: 420.0,
            obj_right: 540.0,
            left_from_text: 9.0,
            right_from_text: 9.0,
            polygon_pts: None,
            wrap_text: crate::model::WrapText::BothSides,
            para_relative: false,
            from_table: false,
        };
        let reached = |down: f32, line_h: f32, leading: f32, mode| {
            let box_h = super::float_overlap_h(line_h, leading, mode);
            zone(-down).reached_by(0.0, line_h, box_h)
        };
        // Word probes, Arial 10: single, then 1.5 lines.
        for mode in [14, 15] {
            assert!(!reached(11.5, 11.5, 0.0, mode));
            assert!(reached(11.0, 11.5, 0.0, mode));
        }
        assert!(!reached(12.0, 17.25, 5.75, 15));
        assert!(reached(11.25, 17.25, 5.75, 15));
        assert!(!reached(17.25, 17.25, 5.75, 14));
        assert!(reached(16.75, 17.25, 5.75, 14));
        // own-float-anchor-line-*: Aptos 12 at 1.16 lines.
        assert!(!reached(15.0, 16.75, 2.29, 15));
        assert!(reached(14.0, 16.75, 2.29, 15));
        // Annotation #120's caption, 1.5 lines, its float 17.97pt down.
        assert!(!reached(17.97, 20.7, 6.9, 15));
        let table = super::FloatZone {
            from_table: true,
            ..zone(-10.0)
        };
        assert!(!table.reached_by(0.0, 11.5, 11.5));
        assert!(table.reached_by(0.0, 13.0, 13.0));
    }

    /// dienten_sewer_connection_application: a column-wide table follows
    /// two empty paragraphs that sit beside a square-wrapped text box (box
    /// bottom 127.95 from the page top, 3.6pt below it) and a smaller box at
    /// the right. Word's table starts at 131.55, the lower wrap bottom.
    #[test]
    fn an_inline_table_starts_below_the_wrapping_floats_it_reaches() {
        let zone = |left: f32, right: f32, top: f32, bottom: f32, from_table| super::FloatZone {
            top_y: 842.0 - top,
            bottom_y: 842.0 - bottom,
            obj_left: left,
            obj_right: right,
            left_from_text: 9.0,
            right_from_text: 9.0,
            polygon_pts: None,
            wrap_text: crate::model::WrapText::BothSides,
            para_relative: false,
            from_table,
        };
        let area = (70.85, 453.6);
        let heading = zone(14.5, 339.0, 77.4, 131.55, false);
        let fee = zone(458.5, 550.5, 105.4, 129.1, false);
        let top = |zones: &[super::FloatZone], x: (f32, f32), at: f32, h: f32| {
            842.0 - super::inline_table_top(842.0 - at, h, x, area, zones.iter())
        };
        let zones = [fee.clone(), heading.clone()];
        assert!((top(&zones, (71.1, 524.2), 115.85, 313.8) - 131.55).abs() < 1e-3);
        // Below both, above both, or between the two boxes it stays.
        assert_eq!(top(&zones, (71.1, 524.2), 140.0, 50.0), 140.0);
        assert!((top(&zones, (71.1, 524.2), 40.0, 30.0) - 40.0).abs() < 1e-3);
        assert!((top(&zones, (360.0, 440.0), 115.85, 50.0) - 115.85).abs() < 1e-3);
        // One float's bottom can lie inside the next one.
        assert!((top(&[fee], (71.1, 524.2), 115.85, 50.0) - 129.1).abs() < 1e-3);
        // A float in the margin pushes nothing; a floating table does.
        let margin = zone(10.0, 60.0, 100.0, 200.0, false);
        assert!((top(&[margin], (50.0, 524.2), 115.85, 50.0) - 115.85).abs() < 1e-3);
        let table = zone(300.0, 500.0, 100.0, 200.0, true);
        assert!((top(&[table], (71.1, 524.2), 115.85, 50.0) - 200.0).abs() < 1e-3);
    }

    #[test]
    fn compound_lines_keep_their_side_through_flips() {
        // Word's thickThin connectors: thick on top of a horizontal line and
        // right of a vertical one, either way round; on the upper side of a
        // diagonal, mirrored with it.
        let n = super::compound_normal;
        assert_eq!(n(200.0, 0.0, false, false), (0.0, 1.0));
        assert_eq!(n(200.0, 0.0, true, false), (-0.0, 1.0));
        assert_eq!(n(0.0, 80.0, false, false), (1.0, 0.0));
        assert_eq!(n(0.0, 80.0, false, true), (1.0, -0.0));
        let (x, y) = n(110.0, 80.0, false, false);
        assert!(x > 0.0 && y > 0.0);
        let (x, y) = n(110.0, 80.0, true, false);
        assert!(x < 0.0 && y > 0.0);
    }

    #[test]
    fn table_text_gap_matches_word_probes() {
        // (table right, rightFromText, right border band, grid point Word's line starts at)
        for (right, rft, band, start) in [
            (271.5f32, 9.0f32, 0.0f32, 281.25f32),
            (271.5, 0.0, 0.0, 272.75),
            (272.0, 0.5, 0.0, 273.25),
            (272.10, 9.0, 0.0, 281.75),
            (272.15, 9.0, 0.0, 282.0),
            (266.6, 9.0, 0.0, 276.25),
            (271.5, 9.0, 0.5, 280.75),
            (266.6, 9.0, 0.5, 275.75),
            (266.6, 9.0, 1.5, 276.25),
            (270.5, 9.0, 3.0, 281.0),
        ] {
            let past_edge = if band > 0.0 { band / 2.0 } else { 0.75 };
            let got = right + super::table_text_gap(right, rft.max(0.5) + past_edge);
            assert!(
                (got - start).abs() < 1e-3,
                "{right} {rft}: {got} != {start}"
            );
        }
    }

    use super::*;
    use crate::model::Block;

    /// education_consultant_posting's header rule is page-anchored 60.6pt
    /// down; Word draws it there, not 60.6pt below its paragraph.
    #[test]
    fn page_anchored_connector_ignores_its_paragraph() {
        let bytes =
            include_bytes!("../../tests/fixtures/scraped/education_consultant_posting/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[0].properties;
        let conn = sp
            .header_default
            .as_ref()
            .unwrap()
            .blocks
            .iter()
            .filter_map(|b| match b {
                Block::Paragraph(p) => p.connectors.first(),
                _ => None,
            })
            .next()
            .unwrap();
        assert_eq!(conn.v_relative_from, VRelativeFrom::Page);
        let tw = sp.text_width();
        let (_, y) = connector_top_left(conn, sp, sp.margin_left, tw, tw, 500.0, 1);
        assert!((sp.page_height - y - 60.6).abs() < 0.1);
    }

    #[test]
    fn pictures_and_boxes_stack_in_document_order() {
        // stubbington_medical_practice_newsletter's group: two paths and four
        // text boxes (after the extent box), then the two pictures Word
        // paints over the green band.
        assert_eq!(
            pictures_between_boxes(&[7, 8], &[0, 1, 2, 3, 4, 5, 6]),
            [
                vec![],
                vec![],
                vec![],
                vec![],
                vec![],
                vec![],
                vec![],
                vec![0, 1]
            ]
        );
        // A picture listed first stays below the boxes after it.
        assert_eq!(
            pictures_between_boxes(&[0, 2], &[1, 3]),
            [vec![0], vec![1], vec![]]
        );
        // Drawings without an order keep pictures below boxes.
        assert_eq!(pictures_between_boxes(&[0, 0], &[0]), [vec![0, 1], vec![]]);
        assert_eq!(pictures_between_boxes(&[0, 1], &[]), [vec![0, 1]]);
        assert_eq!(pictures_between_boxes(&[], &[0]), [vec![], vec![]]);
    }

    #[test]
    fn alignment_places_the_box_with_its_effect_extent() {
        let span = Span {
            size: 100.0,
            before: 0.55,
            after: 0.8,
        };
        let right = HorizontalPosition::AlignRight.place(56.7, 481.9, span);
        assert!((right + 100.0 - (538.6 - 0.8)).abs() < 1e-3);
        let center = HorizontalPosition::AlignCenter.place(56.7, 481.9, span);
        assert!((center - (247.65 - 0.125)).abs() < 1e-3);
        assert_eq!(HorizontalPosition::AlignLeft.place(10.0, 50.0, span), 10.55);
        assert_eq!(
            HorizontalPosition::Offset(5.0).place(10.0, 50.0, span),
            15.0
        );
    }

    /// inside-outside-alignment-plain's outside picture and outside frame,
    /// both margin-relative: right on odd sheets, left on even ones.
    #[test]
    fn inside_and_outside_alternate_with_the_sheet() {
        let bytes =
            include_bytes!("../../tests/fixtures/cases/inside-outside-alignment-plain/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[0].properties;
        let paras = || {
            doc.sections[0].blocks.iter().filter_map(|b| match b {
                Block::Paragraph(p) => Some(p),
                Block::Table(_) => None,
            })
        };
        let picture = &paras().next().unwrap().floating_images[0];
        let frame = paras().find_map(|p| p.frame_props.as_ref()).unwrap();
        let tw = sp.text_width();
        let pic_x = |sheet| resolve_fi_x(picture, sp, sp.margin_left, tw, tw, sheet);
        assert_eq!((pic_x(1), pic_x(2), pic_x(5)), (468.0, 72.0, 468.0));
        let frame_x = |sheet| {
            resolve_h_position(
                frame.h_relative_from,
                &frame.h_position,
                frame.width.into(),
                sp,
                sp.margin_left,
                tw,
                tw,
                sheet,
            )
        };
        assert_eq!((frame_x(1), frame_x(2)), (420.0, 72.0));
        let start =
            include_bytes!("../../tests/fixtures/cases/inside-outside-alignment-start/input.docx");
        let start = crate::docx::parse_bytes(start, crate::RevisionView::Final).unwrap();
        assert_eq!(
            super::super::page_builder::first_page_number(&start.sections),
            2
        );
    }

    /// dienten_sewer_connection_application's header crest: `leftMargin`,
    /// align right, 46.9pt wide beside a 70.85pt margin, drawn by Word at
    /// x 23.95. The other three areas follow §20.4.3.4.
    #[test]
    fn side_margin_anchors_count_from_the_margin_areas() {
        let doc = crate::docx::parse_document_xml(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="2000" w:bottom="1417" w:left="1417"/></w:sectPr></w:body></w:document>"#,
        );
        let sp = &doc.sections[0].properties;
        let tw = sp.text_width();
        let x = |from, pos: HorizontalPosition, sheet| {
            resolve_h_position(from, &pos, 46.9.into(), sp, sp.margin_left, tw, tw, sheet)
        };
        use HRelativeFrom::{InsideMargin, LeftMargin, OutsideMargin, RightMargin};
        use HorizontalPosition::{AlignLeft, AlignRight, Offset};
        assert!((x(LeftMargin, AlignRight, 1) - 23.95).abs() < 0.01);
        assert_eq!(x(LeftMargin, Offset(5.0), 1), 5.0);
        assert_eq!(x(RightMargin, AlignLeft, 1), 495.3);
        assert_eq!(x(RightMargin, AlignRight, 1), 595.3 - 46.9);
        assert_eq!(x(InsideMargin, AlignLeft, 1), 0.0);
        assert_eq!(x(InsideMargin, AlignLeft, 2), 495.3);
        assert_eq!(x(OutsideMargin, AlignLeft, 1), 495.3);
        assert_eq!(x(OutsideMargin, AlignLeft, 2), 0.0);
    }

    /// Word probes (modes 12, 14 and none; 612pt page, margins 72 and 108pt):
    /// the x of objects aligned left and right on the page.
    #[test]
    fn legacy_page_alignment_puts_the_object_beside_the_text() {
        let doc = crate::docx::parse_document_xml(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="2160" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#,
        );
        let sp = &doc.sections[0].properties;
        let tw = sp.text_width();
        let at = |pos: HorizontalPosition, obj: Span| {
            let from = HRelativeFrom::LegacyPage;
            resolve_h_position(from, &pos, obj, sp, sp.margin_left, tw, tw, 1)
        };
        use HorizontalPosition::{AlignLeft, AlignRight, InGroup};
        let left = [40.0, 60.0, 80.0, 200.0, 604.0].map(|w: f32| at(AlignLeft, w.into()));
        assert_eq!(left, [32.0, 12.0, 0.0, 0.0, 0.0]);
        let right = [40.0, 80.0, 120.0, 200.0, 604.0].map(|w: f32| at(AlignRight, w.into()));
        assert_eq!(right, [504.0, 504.0, 492.0, 412.0, 8.0]);
        let effects = crate::model::EffectExtent {
            left: 6.0,
            right: 6.0,
            ..Default::default()
        }
        .horizontal(80.0);
        assert_eq!(
            (at(AlignLeft, effects), at(AlignRight, effects)),
            (6.0, 504.0)
        );
        // A group is placed as a whole: 130pt wide, its shape 5pt in.
        let in_group = |align| InGroup {
            align,
            group_w: 130.0,
            x: 5.0,
        };
        use crate::model::GroupAlign::{Left, Right};
        let shape = Span::from(20.0);
        assert_eq!(
            (at(in_group(Left), shape), at(in_group(Right), shape)),
            (5.0, 487.0)
        );
    }

    /// group-align-vertical (compatibilityMode 14, a 612pt page, 90pt
    /// margins): Word draws the 80pt text boxes and groups aligned left on
    /// the page from x 10 and those aligned right from x 522.
    #[test]
    fn compat_14_page_aligned_boxes_sit_in_the_side_margins() {
        let bytes = include_bytes!("../../tests/fixtures/cases/group-align-vertical/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[0].properties;
        let tw = sp.text_width();
        let xs: Vec<f32> = doc.sections[0]
            .blocks
            .iter()
            .filter_map(|b| match b {
                Block::Paragraph(p) => Some(&p.textboxes),
                Block::Table(_) => None,
            })
            .flatten()
            .filter(|tb| tb.h_relative_from == HRelativeFrom::LegacyPage)
            .filter(|tb| (tb.width_pt - 80.0).abs() < 0.01)
            .map(|tb| textbox_x(tb, sp, (sp.margin_left, tw), tw, 1).round())
            .collect();
        let at = |x: f32| xs.iter().filter(|&&v| v == x).count();
        // Seven on each side: a group's box on page 2, three groups' boxes
        // and three single boxes on page 4.
        assert_eq!((xs.len(), at(10.0), at(522.0)), (14, 7, 7));
    }

    /// inside-outside-alignment-hf's floating tables: tblpXSpec inside and
    /// outside alternate with the sheet like wp:align, against the margin or
    /// the page edge (T3, 108pt wide, ends at 612 on sheet 1 and starts at 0
    /// on sheet 2 in Word's export).
    #[test]
    fn table_x_spec_inside_and_outside_alternate_with_the_sheet() {
        let bytes =
            include_bytes!("../../tests/fixtures/cases/inside-outside-alignment-hf/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[0].properties;
        let tables: Vec<_> = doc.sections[0]
            .blocks
            .iter()
            .filter_map(|b| match b {
                Block::Table(t) => t.position.as_ref().map(|p| (t, p)),
                Block::Paragraph(_) => None,
            })
            .take(3)
            .collect();
        let specs: Vec<_> = tables.iter().map(|(_, p)| p.h_position).collect();
        use HorizontalPosition::{AlignInside, AlignOutside};
        assert_eq!(specs, [AlignOutside, AlignInside, AlignOutside]);
        let (t3, p3) = tables[2];
        let tw = sp.text_width();
        let x = |sheet: usize| {
            resolve_h_position(
                HRelativeFrom::Page,
                &p3.h_position.on_page(sheet),
                t3.col_widths.iter().sum::<f32>().into(),
                sp,
                sp.margin_left,
                tw,
                tw,
                sheet,
            )
        };
        assert_eq!((x(1), x(2)), (504.0, 0.0));
    }

    /// Word 2013+ aligns a table with half its border bands (in device pixels
    /// here), or 0.75pt past a float's borderless right edge.
    #[test]
    fn aligned_tables_keep_their_outer_edge_at_the_margin() {
        let edges = |bytes: &[u8], compat: u32| {
            let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
            let outer = first_table(&doc.sections[0].blocks).unwrap();
            let table = first_table(&outer.rows[0].cells[0].content).unwrap_or(outer);
            let span = table::word2013_span(table, 100.0, compat);
            (span.before * 4.0, span.after * 4.0)
        };
        let bordered =
            include_bytes!("../../tests/fixtures/cases/inside-outside-alignment-hf/input.docx");
        assert_eq!(edges(bordered, 15), (1.0, 1.0));
        assert_eq!(edges(bordered, 14), (0.0, 0.0));
        let bare = include_bytes!(
            "../../tests/fixtures/cases/nested-float-align-m15-right-o0-i0/input.docx"
        );
        assert_eq!(edges(bare, 15), (0.0, 3.0));
    }

    fn first_table(blocks: &[Block]) -> Option<&crate::model::Table> {
        blocks.iter().find_map(|b| match b {
            Block::Table(t) => Some(t),
            Block::Paragraph(_) => None,
        })
    }

    #[test]
    fn a_table_offset_is_stored_one_twip_high() {
        let bytes = include_bytes!("../../tests/fixtures/cases/float-table-page-offset/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let table = first_table(&doc.sections[0].blocks).unwrap();
        let offset = table.position.as_ref().map(|p| p.h_position);
        assert_eq!(offset, Some(HorizontalPosition::Offset(420.0 - 0.05)));
    }

    /// victorian_universal_design_policy's page-bottom footer box (effectExtent
    /// b=0.95pt) ends 0.95pt above the page edge in Word's export.
    #[test]
    fn bottom_aligned_box_ends_its_effect_extent_above_the_page_edge() {
        let bytes = include_bytes!(
            "../../tests/fixtures/scraped/victorian_universal_design_policy/input.docx"
        );
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[1].properties;
        let tb = sp
            .footer_default
            .as_ref()
            .unwrap()
            .blocks
            .iter()
            .filter_map(|b| match b {
                Block::Paragraph(p) => Some(&p.textboxes),
                _ => None,
            })
            .flatten()
            .find(|tb| tb.v_position == VerticalPosition::AlignBottom)
            .unwrap();
        let top = super::super::header_footer::resolve_tb_y_top(
            tb.v_relative_from,
            &tb.v_position,
            tb.v_span(tb.height_pt),
            sp,
            0.0,
        );
        assert!((top - tb.height_pt - 0.95).abs() < 0.01);
    }

    /// group-align-vertical: each aligned group's top edge where Word's
    /// export draws it (PDF y), by relativeFrom, alignment and group height.
    #[test]
    fn aligned_group_shapes_count_down_from_the_aligned_group_top() {
        use crate::model::GroupVAlign::{Bottom, Center, Top};
        let bytes = include_bytes!("../../tests/fixtures/cases/group-align-vertical/input.docx");
        let doc = crate::docx::parse_bytes(bytes, crate::RevisionView::Final).unwrap();
        let sp = &doc.sections[0].properties;
        let word_top = |rel: VRelativeFrom, align, h: f32| match (rel, align, h as i32) {
            (VRelativeFrom::Page, Top, 64) => 792.0,
            (VRelativeFrom::Page, Center, 64) => 428.0,
            (VRelativeFrom::Page, Bottom, 64) => 64.0,
            (VRelativeFrom::Margin, Top, 64) => 720.0,
            (VRelativeFrom::Margin, Center, 64) => 428.0,
            (VRelativeFrom::Margin, Bottom, 64) => 136.0,
            (VRelativeFrom::Margin, Center, 90) => 441.0,
            (VRelativeFrom::TopMargin, Center, 64) => 788.0,
            (VRelativeFrom::BottomMargin, Center, 64) => 68.0,
            other => panic!("no Word measurement for {other:?}"),
        };
        let mut checked = 0;
        for p in doc.sections[0].blocks.iter().filter_map(|b| match b {
            Block::Paragraph(p) => Some(p),
            _ => None,
        }) {
            for tb in &p.textboxes {
                let VerticalPosition::InGroup { align, group_h, y } = tb.v_position else {
                    continue;
                };
                let top = super::super::header_footer::resolve_tb_y_top(
                    tb.v_relative_from,
                    &tb.v_position,
                    tb.v_span(tb.height_pt),
                    sp,
                    0.0,
                );
                let expected = word_top(tb.v_relative_from, align, group_h) - y;
                assert!((top - expected).abs() < 0.01, "{top} != {expected}");
                checked += 1;
            }
        }
        // 12 aligned groups, each with a text box and two shapes.
        assert_eq!(checked, 36);
    }

    #[test]
    fn contour_clearance_keeps_the_natural_line_phase() {
        let rect = RectangularClearance {
            top: 80.0,
            bottom: 15.0,
            pitch: 10.0,
            line_h: 15.0,
        };
        assert_eq!(rect.cleared_y(100.0), 10.0);
        assert_eq!(rect.cleared_y(98.0), 8.0);
        assert_eq!(rect.cleared_y(15.0), 15.0);
        assert_eq!(rect.cleared_y(10.0), 10.0);
    }

    #[test]
    fn rectangle_bounds_reject_diagonal_and_nonrectangular_contours() {
        let rect = [
            (0.0, 0.0),
            (0.0, 20.0),
            (30.0, 20.0),
            (30.0, 0.0),
            (0.0, 0.0),
        ];
        assert_eq!(
            rectangular_polygon_bounds(&rect),
            Some((0.0, 30.0, 20.0, 0.0))
        );
        assert_eq!(
            rectangular_polygon_bounds(&rect[..4]),
            Some((0.0, 30.0, 20.0, 0.0))
        );
        assert!(
            rectangular_polygon_bounds(&[(0.0, 0.0), (30.0, 20.0), (0.0, 20.0), (30.0, 0.0)])
                .is_none()
        );
        assert!(
            rectangular_polygon_bounds(&[(0.0, 0.0), (0.0, 20.0), (15.0, 10.0), (30.0, 0.0)])
                .is_none()
        );
    }
}

#[cfg(test)]
mod table_wrap_indent_tests {
    use super::*;

    #[test]
    fn right_table_strip_intersects_margin_relative_paragraph_box() {
        let mut para = Paragraph {
            indent_left: 255.0,
            indent_right: 12.0,
            ..Default::default()
        };
        assert_eq!(right_text_region(78.0, 552.0, 299.0, &para), (333.0, 207.0));
        para.indent_left = 100.0;
        assert_eq!(right_text_region(78.0, 552.0, 299.0, &para), (299.0, 241.0));
        para.indent_left = -10.0;
        assert_eq!(right_text_region(78.0, 552.0, 299.0, &para), (299.0, 241.0));
        para.indent_left = 500.0;
        assert_eq!(right_text_region(78.0, 552.0, 299.0, &para), (578.0, 0.0));
    }
}

#[cfg(test)]
mod line_end_tests {
    use super::*;

    fn end(kind: ArrowEnd, width: LineEndSize, length: LineEndSize) -> LineEnd {
        LineEnd {
            kind,
            width,
            length,
        }
    }

    #[test]
    fn line_ends_match_words_arrow_probe() {
        use LineEndSize::{Large, Medium, Small};
        let close = |a: f32, b: f32| (a - b).abs() < 0.02;
        // Open arrows: (w, len, line width) -> Word's round-cap centre back
        // from the end point, out from the line, and where the line stops.
        for (w, len, lw, back, out, cut) in [
            (Medium, Medium, 0.75, 6.74, 3.5, 0.74),
            (Medium, Medium, 2.0, 7.98, 3.5, 1.98),
            (Medium, Medium, 6.0, 23.95, 10.5, 5.94),
            (Small, Large, 0.75, 10.40, 2.5, 1.40),
            (Large, Small, 0.75, 4.48, 5.0, 0.48),
            (Large, Large, 3.0, 16.59, 7.5, 3.09),
        ] {
            let d = line_end_dims(end(ArrowEnd::Arrow, w, len), lw);
            assert!(close(d.shaft_cut + d.length, back), "{w:?} {len:?} {lw}");
            assert!(close(d.half_width, out) && close(d.shaft_cut, cut));
        }
        // A med/med triangle is 6 x 6 on a 0.75pt line, 9 x 9 on 3pt; the
        // line stops 5 and 7.5 short of its point.
        let t = line_end_dims(end(ArrowEnd::Triangle, Medium, Medium), 0.75);
        assert_eq!((t.length, t.half_width, t.shaft_cut), (6.0, 3.0, 5.0));
        let t = line_end_dims(end(ArrowEnd::Triangle, Medium, Medium), 3.0);
        assert_eq!((t.length, t.half_width, t.shaft_cut), (9.0, 4.5, 7.5));
        // Closed sm/lg: 2 and 5 units (closed-ends probe).
        let t = line_end_dims(end(ArrowEnd::Triangle, Small, Large), 3.0);
        assert_eq!((t.length, t.half_width, t.shaft_cut), (15.0, 3.0, 13.5));
        // A stealth's notch sits 1/2/3 units back by its length; a diamond
        // runs to the end.
        let s = line_end_dims(end(ArrowEnd::Stealth, Medium, Medium), 3.0);
        assert_eq!(s.shaft_cut, 6.0);
        let s = line_end_dims(end(ArrowEnd::Stealth, Small, Large), 0.75);
        assert_eq!((s.length, s.shaft_cut), (10.0, 6.0));
        let d = line_end_dims(end(ArrowEnd::Diamond, Medium, Medium), 3.0);
        assert_eq!(d.shaft_cut, 0.0);
        assert_eq!(line_end_dims(LineEnd::default(), 3.0).shaft_cut, 0.0);
    }
}
