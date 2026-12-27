use super::canvas::Content;

use crate::model::{BorderStyle, ParagraphBorder};

/// Set fill color from an RGB byte array.
pub(super) fn fill_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_fill_rgb(r as f32 / 255.0, g as f32 / 255.0, b as f32 / 255.0);
}

/// Fill at `alpha` through the page's `GSa{pct}` ExtGState (see assembly).
pub(super) fn set_fill_alpha(
    content: &mut Content,
    alpha: f32,
    alpha_states: &mut std::collections::HashSet<u8>,
) {
    let pct = (alpha * 100.0).round().clamp(0.0, 100.0) as u8;
    alpha_states.insert(pct);
    content.set_fill_alpha(pct);
}

/// Fill and stroke at `alpha` through the page's `GSb{pct}` ExtGState.
pub(super) fn set_fill_and_stroke_alpha(
    content: &mut Content,
    alpha: f32,
    alpha_states: &mut std::collections::HashSet<u8>,
) {
    let key = (alpha * 100.0).round().clamp(0.0, 100.0) as u8 | super::assembly::STROKE_TOO;
    alpha_states.insert(key);
    content.set_ext_g_state(&super::assembly::alpha_state_name(key));
}

/// Set stroke color from an RGB byte array.
pub(super) fn stroke_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_stroke_rgb(r as f32 / 255.0, g as f32 / 255.0, b as f32 / 255.0);
}

/// Set the dash array of a dotted or dashed border style, in units of its
/// line width `w` (Word's arrays, see `BorderStyle::dashes`); solid styles
/// emit nothing.
pub(super) fn set_border_dashes(content: &mut Content, style: BorderStyle, w: f32) {
    let dashes = style.dashes();
    if !dashes.is_empty() {
        content.set_dash_pattern(dashes.iter().map(|d| d * w), 0.0);
    }
}

/// Stroke a paragraph, run or page border whose band is centred on the line
/// `p0`→`p1`, in the style's `stripes` and `dashes`. `inward` is +1 when what
/// the border encloses lies to the left of the line's direction (above a
/// left-to-right line, right of a downward one), -1 when to the right.
pub(super) fn stroke_border(
    content: &mut Content,
    b: &ParagraphBorder,
    p0: (f32, f32),
    p1: (f32, f32),
    inward: f32,
) {
    stroke_border_joined(content, b, p0, p1, inward, |_| (0.0, 0.0));
}

/// `stroke_border` with each line lengthened past `p0` and `p1` by what
/// `ends` gives for its place in the band, counted from the innermost line,
/// so that the lines of two sides can meet line by line at a corner.
pub(super) fn stroke_border_joined(
    content: &mut Content,
    b: &ParagraphBorder,
    (x0, y0): (f32, f32),
    (x1, y1): (f32, f32),
    inward: f32,
    ends: impl Fn(usize) -> (f32, f32),
) {
    let w = b.width_pt;
    let (dx, dy) = (x1 - x0, y1 - y0);
    let len = dx.hypot(dy);
    if len <= 0.0 {
        return;
    }
    let (ux, uy) = (dx / len, dy / len);
    let (ix, iy) = (-uy * inward, ux * inward);
    if b.style == BorderStyle::Wave {
        return stroke_wave(content, b, (x0, y0), (x1, y1), (ix, iy));
    }
    content.save_state();
    stroke_rgb(content, b.color);
    set_border_dashes(content, b.style, w);
    // The stripes run from the band's top or left edge whichever side of
    // its box the border is on (`BorderStyle::stripes`), and the lines are
    // drawn innermost first: that edge is the outer one when the box lies
    // below or to the right.
    let mut stripes = b.style.stripes(w);
    if ix - iy > 0.0 {
        stripes.reverse();
    }
    let mut at = stripes.iter().sum::<f32>() / 2.0;
    let mut nth = 0;
    for (i, thickness) in stripes.into_iter().enumerate() {
        if i % 2 == 0 && thickness > 0.0 {
            let offset = at - thickness / 2.0;
            let (before, after) = ends(nth);
            nth += 1;
            content.set_line_width(thickness);
            content.move_to(
                x0 + ix * offset - ux * before,
                y0 + iy * offset - uy * before,
            );
            content.line_to(x1 + ix * offset + ux * after, y1 + iy * offset + uy * after);
            content.stroke();
        }
        at -= thickness;
    }
    content.restore_state();
}

/// A wave border: half-period cubic arcs alternating across the line. Word
/// draws it from 1-bit tiles holding a one-pixel line (192 ppi): 7.5 x 3.75pt
/// tiles at sz 12, 6 x 3pt at sz 4 and sz 24 (Word online probe 2026-12-05),
/// so the wave is a hairline of a fixed size, not a stroke of the border's
/// width.
// ponytail: sizes other than sz 4, 12 and 24 are unprobed; they take the 6pt tiles
fn stroke_wave(
    content: &mut Content,
    b: &ParagraphBorder,
    (x0, y0): (f32, f32),
    (x1, y1): (f32, f32),
    (ix, iy): (f32, f32),
) {
    let w = b.width_pt;
    let (dx, dy) = (x1 - x0, y1 - y0);
    let len = dx.hypot(dy);
    if len <= 0.0 {
        return;
    }
    let (ux, uy) = (dx / len, dy / len);
    let at =
        |along: f32, across: f32| (x0 + ux * along + ix * across, y0 + uy * along + iy * across);
    const HAIRLINE: f32 = 72.0 / 192.0;
    let (period, height) = if (w - 1.5).abs() < 0.01 {
        (7.5, 3.75)
    } else {
        (6.0, 3.0)
    };
    // A cubic whose inner control points sit 4/3 of the amplitude out peaks
    // at the amplitude.
    let bulge = (height - HAIRLINE) / 2.0 * 4.0 / 3.0;
    let half = period / 2.0;
    content.save_state();
    content.set_line_width(HAIRLINE);
    stroke_rgb(content, b.color);
    content.move_to(x0, y0);
    let mut along = 0.0;
    let mut side = 1.0;
    while along + half <= len + 0.01 {
        let (c1x, c1y) = at(along + half / 3.0, side * bulge);
        let (c2x, c2y) = at(along + 2.0 * half / 3.0, side * bulge);
        let (ex, ey) = at(along + half, 0.0);
        content.cubic_to(c1x, c1y, c2x, c2y, ex, ey);
        along += half;
        side = -side;
    }
    if along < len {
        let (ex, ey) = at(len, 0.0);
        content.line_to(ex, ey);
    }
    content.stroke();
    content.restore_state();
}

/// Stroke one straight black line in its own graphics state; black is set,
/// not inherited, since an outlined or synthetic-bold run leaves its colour.
pub(super) fn stroke_segment(
    content: &mut Content,
    (x0, y0): (f32, f32),
    (x1, y1): (f32, f32),
    width: f32,
) {
    content.save_state();
    content.set_line_width(width);
    content.set_stroke_gray(0.0);
    content.move_to(x0, y0);
    content.line_to(x1, y1);
    content.stroke();
    content.restore_state();
}

/// Set fill color from an optional RGB byte array, defaulting to black.
pub(super) fn fill_color_or_black(content: &mut Content, color: Option<[u8; 3]>) {
    if let Some(c) = color {
        fill_rgb(content, c);
    } else {
        content.set_fill_gray(0.0);
    }
}

/// Set stroke color from an optional RGB byte array, defaulting to black.
pub(super) fn stroke_color_or_black(content: &mut Content, color: Option<[u8; 3]>) {
    if let Some(c) = color {
        stroke_rgb(content, c);
    } else {
        content.set_stroke_gray(0.0);
    }
}

/// Pixels per point for shadow mask rasterization. Blur is low-frequency,
/// so half-resolution is sufficient; PDF `interpolate(true)` smooths the rest.
pub(super) const SHADOW_SCALE: f32 = 0.5;

/// Generate a grayscale blur mask for a drop shadow.
/// Returns `(pixel_data, pixel_width, pixel_height)`.
/// The interior rectangle is opaque at `alpha`; the exterior fades via
/// 3-pass box blur (approximates Gaussian).
pub(super) fn generate_shadow_mask(
    width_pt: f32,
    height_pt: f32,
    blur_radius: f32,
    alpha: f32,
) -> (Vec<u8>, u32, u32) {
    let total_w = width_pt + 2.0 * blur_radius;
    let total_h = height_pt + 2.0 * blur_radius;
    let px_w = (total_w * SHADOW_SCALE).ceil().max(1.0) as u32;
    let px_h = (total_h * SHADOW_SCALE).ceil().max(1.0) as u32;

    let mut buf = vec![0u8; (px_w * px_h) as usize];

    // Fill interior rectangle (the shadow body before blur)
    let pad_x = (blur_radius * SHADOW_SCALE).round() as u32;
    let pad_y = (blur_radius * SHADOW_SCALE).round() as u32;
    let inner_val = (alpha * 255.0).round().min(255.0) as u8;
    let inner_w = px_w.saturating_sub(2 * pad_x) as usize;
    let inner_h = px_h.saturating_sub(2 * pad_y);
    for y in pad_y..pad_y + inner_h {
        let row = (y * px_w + pad_x) as usize;
        buf[row..row + inner_w].fill(inner_val);
    }

    // 3-pass box blur approximates Gaussian blur
    let box_r = ((blur_radius * SHADOW_SCALE) / 3.0).ceil().max(0.0) as usize;
    box_blur_3pass(&mut buf, px_w, px_h, box_r);

    (buf, px_w, px_h)
}

/// In-place 3-pass box blur of a grayscale `buf` (approximates a Gaussian).
/// No-op when `box_r` is 0.
fn box_blur_3pass(buf: &mut [u8], px_w: u32, px_h: u32, box_r: usize) {
    if box_r == 0 {
        return;
    }
    let w = px_w as usize;
    let h = px_h as usize;
    let mut tmp = vec![0u8; w * h];
    for _pass in 0..3 {
        // Horizontal pass: buf -> tmp
        for y in 0..h {
            let mut acc: u32 = 0;
            for x in 0..=box_r.min(w - 1) {
                acc += buf[y * w + x] as u32;
            }
            for x in 0..w {
                let right = x + box_r;
                if right < w && x > 0 {
                    acc += buf[y * w + right] as u32;
                }
                let left_edge = x.saturating_sub(box_r);
                let right_edge = right.min(w - 1);
                let count = (right_edge - left_edge + 1) as u32;
                tmp[y * w + x] = (acc / count).min(255) as u8;
                if x >= box_r {
                    acc -= buf[y * w + (x - box_r)] as u32;
                }
            }
        }
        // Vertical pass: tmp -> buf
        for x in 0..w {
            let mut acc: u32 = 0;
            for y in 0..=box_r.min(h - 1) {
                acc += tmp[y * w + x] as u32;
            }
            for y in 0..h {
                let bottom = y + box_r;
                if bottom < h && y > 0 {
                    acc += tmp[bottom * w + x] as u32;
                }
                let top_edge = y.saturating_sub(box_r);
                let bottom_edge = bottom.min(h - 1);
                let count = (bottom_edge - top_edge + 1) as u32;
                buf[y * w + x] = (acc / count).min(255) as u8;
                if y >= box_r {
                    acc -= tmp[(y - box_r) * w + x] as u32;
                }
            }
        }
    }
}

/// Paint the XObject `name` through the matrix `m` in its own graphics state.
pub(super) fn draw_xobject(content: &mut Content, name: &str, m: [f32; 6]) {
    content.save_state();
    content.transform(m);
    content.x_object(pdf_writer::Name(name.as_bytes()));
    content.restore_state();
}

/// Draw an image drop shadow by referencing a pre-embedded shadow XObject.
///
/// When `shadow_xobj_name` is provided, draws the rasterized blur-mask shadow
/// image at the correct offset position. When `None`, falls back to a single
/// pre-blended rectangle (for zero-blur or when embedding was skipped).
fn draw_image_shadow(
    content: &mut Content,
    shadow: &crate::model::ImageShadow,
    x: f32,
    y_bottom: f32,
    width: f32,
    height: f32,
    shadow_xobj_name: Option<&str>,
) {
    if let Some(name) = shadow_xobj_name {
        let blur = shadow.blur_radius;
        // Shadow image covers (width + 2*blur) x (height + 2*blur), centered
        // on the shadow offset position
        let sx = x + shadow.offset_x - blur;
        // PDF y-up: offset_y is in screen coords (positive = down)
        let sy = y_bottom - shadow.offset_y - blur;
        let sw = width + 2.0 * blur;
        let sh = height + 2.0 * blur;

        draw_xobject(content, name, [sw, 0.0, 0.0, sh, sx, sy]);
        return;
    }

    // Fallback: single pre-blended rectangle (no blur mask available)
    let sx = x + shadow.offset_x;
    let sy = y_bottom - shadow.offset_y;
    let a = shadow.alpha;
    let blended = [
        (a * shadow.color[0] as f32 + (1.0 - a) * 255.0) as u8,
        (a * shadow.color[1] as f32 + (1.0 - a) * 255.0) as u8,
        (a * shadow.color[2] as f32 + (1.0 - a) * 255.0) as u8,
    ];
    content.save_state();
    fill_rgb(content, blended);
    content.rect(sx, sy, width, height);
    content.fill_nonzero();
    content.restore_state();
}

/// Generate a picture's soft-edge mask of `radius_px` pixels: the picture
/// eroded by `SOFT_EDGE_CENTRE` × radius and Gaussian-blurred with σ =
/// radius / 3, which for a rectangle is a product of a column and a row
/// factor.
pub(super) fn generate_soft_edge_mask(w: u32, h: u32, radius_px: f32) -> Vec<u8> {
    if radius_px <= 0.0 {
        return vec![255; (w * h) as usize];
    }
    let centre = SOFT_EDGE_CENTRE * radius_px;
    let sigma = radius_px / 3.0;
    // The blurred interval [centre, len - centre] at each pixel centre.
    let factors = |len: u32| -> Vec<f32> {
        (0..len)
            .map(|i| {
                let near = i as f32 + 0.5;
                let far = len as f32 - near;
                (normal_cdf((near - centre) / sigma) + normal_cdf((far - centre) / sigma) - 1.0)
                    .max(0.0)
            })
            .collect()
    };
    let (cols, rows) = (factors(w), factors(h));
    rows.iter()
        .flat_map(|r| cols.iter().map(move |c| (r * c * 255.0).round() as u8))
        .collect()
}

/// The standard normal CDF, by Abramowitz and Stegun 7.1.26 (error below
/// 1.5e-7).
fn normal_cdf(z: f32) -> f32 {
    let x = (z / std::f32::consts::SQRT_2).abs();
    let t = 1.0 / (1.0 + 0.3275911 * x);
    let poly = t
        * (0.254_829_6
            + t * (-0.284_496_74 + t * (1.421_413_8 + t * (-1.453_152_1 + t * 1.061_405_4))));
    let erf = 1.0 - poly * (-x * x).exp();
    0.5 * (1.0 + if z < 0.0 { -erf } else { erf })
}

/// Generate an inner shadow mask: opaque border that fades inward via blur.
/// The mask covers the image area (no padding). The border region is opaque
/// at `alpha`, the interior is transparent, and blur bleeds inward.
pub(super) fn generate_inner_shadow_mask(
    width_pt: f32,
    height_pt: f32,
    blur_radius: f32,
    alpha: f32,
) -> (Vec<u8>, u32, u32) {
    let px_w = (width_pt * SHADOW_SCALE).ceil().max(1.0) as u32;
    let px_h = (height_pt * SHADOW_SCALE).ceil().max(1.0) as u32;

    let mut buf = vec![0u8; (px_w * px_h) as usize];
    let inner_val = (alpha * 255.0).round().min(255.0) as u8;
    let border_px = (blur_radius * SHADOW_SCALE).round().max(1.0) as u32;

    // Fill entire buffer with alpha (opaque border)
    buf.fill(inner_val);

    // Clear interior (everything inside the border becomes transparent)
    for y in border_px..px_h.saturating_sub(border_px) {
        for x in border_px..px_w.saturating_sub(border_px) {
            buf[(y * px_w + x) as usize] = 0;
        }
    }

    // 3-pass box blur to soften the edge inward
    let box_r = ((blur_radius * SHADOW_SCALE) / 3.0).ceil().max(0.0) as usize;
    box_blur_3pass(&mut buf, px_w, px_h, box_r);

    (buf, px_w, px_h)
}

/// A raster over a box in points: `px_w` × `px_h` pixels, rows top-down,
/// whose top-left corner is at (`left`, `top`) in the outline's coordinates
/// (y up).
struct Grid {
    left: f32,
    top: f32,
    sx: f32,
    sy: f32,
    px_w: usize,
    px_h: usize,
}

impl Grid {
    /// The box from (`left`, `bottom`) of `w` × `h` points at about `scale`
    /// pixels per point, the pixels stretched to fit it exactly.
    fn new(left: f32, bottom: f32, w: f32, h: f32, scale: f32) -> Self {
        let px_w = (w * scale).ceil().max(1.0) as usize;
        let px_h = (h * scale).ceil().max(1.0) as usize;
        Grid {
            left,
            top: bottom + h,
            sx: px_w as f32 / w,
            sy: px_h as f32 / h,
            px_w,
            px_h,
        }
    }

    /// Coverage of `outline` grown by `grow` points (shrunk when negative),
    /// antialiased over one pixel: only segments within reach of a pixel can
    /// bring it near the edge; the rest of the row is inside or outside by
    /// its winding number.
    fn coverage(&self, outline: &[Vec<(f32, f32)>], grow: f32) -> Vec<f32> {
        let segments: Vec<[f32; 4]> = outline
            .iter()
            .filter(|poly| poly.len() > 1)
            .flat_map(|poly| {
                poly.iter()
                    .zip(poly.iter().cycle().skip(1))
                    .map(|(&(x0, y0), &(x1, y1))| [x0, y0, x1, y1])
            })
            .collect();
        let px_per_pt = self.sx.min(self.sy);
        let reach = grow.abs() + 1.0 / px_per_pt;
        // A pixel wider than reach, so rounding in `segment_distance` cannot
        // bring a segment skipped by its x-range within reach.
        let x_reach = reach + 1.0 / px_per_pt;
        let mut cov = vec![0f32; self.px_w * self.px_h];
        // Segments near the row, with the x-range they can reach, by its left.
        let mut near: Vec<([f32; 4], f32, f32)> = Vec::new();
        let mut active: Vec<([f32; 4], f32)> = Vec::new();
        let mut crossings: Vec<(f32, i32)> = Vec::new();
        for j in 0..self.px_h {
            let y = self.top - (j as f32 + 0.5) / self.sy;
            near.clear();
            active.clear();
            crossings.clear();
            for &[x0, y0, x1, y1] in &segments {
                if y0.min(y1) - reach <= y && y <= y0.max(y1) + reach {
                    let (lo, hi) = (x0.min(x1) - x_reach, x0.max(x1) + x_reach);
                    near.push(([x0, y0, x1, y1], lo, hi));
                }
                if (y0 <= y) != (y1 <= y) {
                    let x = x0 + (y - y0) / (y1 - y0) * (x1 - x0);
                    crossings.push((x, if y1 > y0 { 1 } else { -1 }));
                }
            }
            crossings.sort_by(|a, b| a.0.total_cmp(&b.0));
            near.sort_by(|a, b| a.1.total_cmp(&b.1));
            let (mut winding, mut next, mut entered) = (0, 0, 0);
            for i in 0..self.px_w {
                let x = self.left + (i as f32 + 0.5) / self.sx;
                while next < crossings.len() && crossings[next].0 < x {
                    winding += crossings[next].1;
                    next += 1;
                }
                while entered < near.len() && near[entered].1 <= x {
                    active.push((near[entered].0, near[entered].2));
                    entered += 1;
                }
                active.retain(|&(_, hi)| x <= hi);
                let inside = winding != 0;
                let dist = active
                    .iter()
                    .map(|&(s, _)| segment_distance(x, y, s))
                    .fold(f32::INFINITY, f32::min);
                cov[j * self.px_w + i] = if dist > reach {
                    if inside { 1.0 } else { 0.0 }
                } else {
                    let signed = if inside { -dist } else { dist };
                    (0.5 + (grow - signed) * px_per_pt).clamp(0.0, 1.0)
                };
            }
        }
        cov
    }

    /// The strength (0–1) of an `a:glow` of `radius` around `outline`: the
    /// outline grown by `glow_grow(radius)`, Gaussian-blurred with
    /// σ = radius / 6. The grid must reach `radius` past the outline.
    fn glow(&self, outline: &[Vec<(f32, f32)>], radius: f32) -> Vec<f32> {
        self.blurred(outline, glow_grow(radius), radius / 6.0)
    }

    /// `coverage(outline, grow)` Gaussian-blurred with σ = `sigma` points.
    fn blurred(&self, outline: &[Vec<(f32, f32)>], grow: f32, sigma: f32) -> Vec<f32> {
        let mut cov = self.coverage(outline, grow);
        gaussian_blur(
            &mut cov,
            self.px_w,
            self.px_h,
            sigma * self.sx,
            sigma * self.sy,
        );
        cov
    }
}

/// How far a glow's outline grows before the blur: half the radius less
/// 0.375pt. Fitted per glow, Word's masks grow 0.28, 0.50 and 0.34pt short of
/// radius / 2 (torture_test 11pt, case57 10pt and 18pt, the last at 96 dpi),
/// so the shortfall is a constant in points, not a share of the radius or a
/// device pixel; it cuts the mask error about threefold on all three.
fn glow_grow(radius: f32) -> f32 {
    (radius / 2.0 - 0.375).max(0.0)
}

/// Pixels per point of an effect raster: Word rasterises effects at 192 dpi
/// and halves that for wide blurs (the 18pt glow is 96 dpi); a smooth mask
/// loses nothing by it and a blur of `sigma` points stays a few dozen taps.
fn effect_scale(sigma: f32) -> f32 {
    let mut scale = 192.0 / 72.0;
    while sigma * scale > 6.0 {
        scale /= 2.0;
    }
    scale
}

/// The soft mask of an `a:glow` of `radius` around an outline: the outline
/// grown by `glow_grow(radius)` at the glow's `alpha`, Gaussian-blurred with
/// σ = radius / 6, so outside the edge it is half strong just short of
/// radius / 2 and gone at the radius. Word's glow rasters measure this way
/// (torture_test 11pt, case57 10pt and 18pt: σ = radius / 6 to within 2%,
/// peak alpha = `a:alpha`). The
/// mask spans the `width` × `height` box grown by `radius` on every side,
/// rows top-down; `outline` is closed polygons in points from the box's
/// bottom-left.
pub(super) fn generate_glow_mask(
    outline: &[Vec<(f32, f32)>],
    width: f32,
    height: f32,
    radius: f32,
    alpha: f32,
) -> (Vec<u8>, u32, u32) {
    let grid = Grid::new(
        -radius,
        -radius,
        width + 2.0 * radius,
        height + 2.0 * radius,
        effect_scale(radius / 6.0),
    );
    let peak = alpha.clamp(0.0, 1.0) * 255.0;
    let mask = grid
        .glow(outline, radius)
        .iter()
        .map(|v| (v * peak).round().clamp(0.0, 255.0) as u8)
        .collect();
    (mask, grid.px_w as u32, grid.px_h as u32)
}

/// The soft mask of a shape's `a:outerShdw`: its `outline` grown by `grow`
/// (half its line: the shadow takes the drawn shape), at the shadow's
/// `alpha`, Gaussian-blurred with σ = blurRad / 3 as picture shadows are.
/// The mask spans the `width` × `height` box grown by the returned margin
/// on every side, rows top-down.
pub(super) fn generate_shape_shadow_mask(
    outline: &[Vec<(f32, f32)>],
    (width, height): (f32, f32),
    grow: f32,
    blur_radius: f32,
    alpha: f32,
) -> (Vec<u8>, u32, u32, f32) {
    let pad = grow + blur_radius;
    let sigma = blur_radius / 3.0;
    let grid = Grid::new(
        -pad,
        -pad,
        width + 2.0 * pad,
        height + 2.0 * pad,
        effect_scale(sigma),
    );
    let peak = alpha.clamp(0.0, 1.0) * 255.0;
    let mask = grid
        .blurred(outline, grow, sigma)
        .iter()
        .map(|v| (v * peak).round().clamp(0.0, 255.0) as u8)
        .collect();
    (mask, grid.px_w as u32, grid.px_h as u32, pad)
}

/// Where Word's `a:softEdge` mask is half strong, as a fraction of its radius
/// inside the drawn edge; the mask is the drawn shape eroded by that much and
/// Gaussian-blurred with σ = radius / 3. Fitted on case57's picture soft
/// edges: 0.93, 0.90 and 0.91 at 6, 8 and 25pt, σ / radius 0.328–0.333.
/// torture_test's 3pt shape fits 0.82 from its geometry and 0.99 from its
/// outline's outer edge, a quarter point either way of this, under a pixel.
const SOFT_EDGE_CENTRE: f32 = 0.91;

/// A shape as its effects see it: the closed `outline` polygons in points
/// from the bottom-left of its `width` × `height` box, its solid fill and
/// solid outline (colour, width), and its soft edge radius.
pub(super) struct ShapeLook {
    pub(super) outline: Vec<Vec<(f32, f32)>>,
    pub(super) width: f32,
    pub(super) height: f32,
    pub(super) fill: Option<[u8; 3]>,
    pub(super) line: Option<([u8; 3], f32)>,
    pub(super) soft_edge: Option<f32>,
}

/// An effect raster: RGB and alpha rows top-down, `w` × `h` pixels, over its
/// box grown by `pad` points on every side.
pub(super) struct Raster {
    pub(super) rgb: Vec<u8>,
    pub(super) alpha: Vec<u8>,
    pub(super) w: u32,
    pub(super) h: u32,
    pub(super) pad: f32,
}

impl ShapeLook {
    fn half_line(&self) -> f32 {
        self.line.map_or(0.0, |(_, w)| w / 2.0)
    }
}

impl Grid {
    /// The shape drawn on the grid as premultiplied RGB (0–255) and alpha
    /// planes: the outline over the fill, both faded by the soft edge.
    fn shape_layer(&self, look: &ShapeLook) -> [Vec<f32>; 4] {
        let n = self.px_w * self.px_h;
        let mut planes = [vec![0f32; n], vec![0f32; n], vec![0f32; n], vec![0f32; n]];
        if let Some(fill) = look.fill {
            paint_over(&mut planes, &self.coverage(&look.outline, 0.0), fill);
        }
        if let Some((color, w)) = look.line {
            let outer = self.coverage(&look.outline, w / 2.0);
            let inner = self.coverage(&look.outline, -w / 2.0);
            let band: Vec<f32> = outer.iter().zip(&inner).map(|(o, i)| o - i).collect();
            paint_over(&mut planes, &band, color);
        }
        if let Some(rad) = look.soft_edge.filter(|&r| r > 0.0) {
            let grow = look.half_line() - SOFT_EDGE_CENTRE * rad;
            let mask = self.blurred(&look.outline, grow, rad / 3.0);
            for plane in &mut planes {
                for (v, m) in plane.iter_mut().zip(&mask) {
                    *v *= m;
                }
            }
        }
        planes
    }

    /// Premultiplied `planes` on the grid as a raster padded by `pad`.
    fn raster(&self, planes: &[Vec<f32>; 4], pad: f32) -> Raster {
        let (rgb, alpha) = unpremultiply(planes);
        Raster {
            rgb,
            alpha,
            w: self.px_w as u32,
            h: self.px_h as u32,
            pad,
        }
    }

    /// `text` painted over premultiplied `planes`, each layer within the
    /// text's clip.
    fn paint_text(&self, planes: &mut [Vec<f32>; 4], text: &ShapeText) {
        for layer in &text.layers {
            let mut cov = self.coverage(&layer.polygons, layer.grow);
            for (k, c) in cov.iter_mut().enumerate() {
                let x = self.left + ((k % self.px_w) as f32 + 0.5) / self.sx;
                let y = self.top - ((k / self.px_w) as f32 + 0.5) / self.sy;
                let clipped = text
                    .clip
                    .is_some_and(|[cx, cy, cw, ch]| x < cx || x > cx + cw || y < cy || y > cy + ch);
                *c = if clipped { 0.0 } else { *c * layer.alpha };
            }
            paint_over(planes, &cov, layer.color);
        }
    }
}

/// `color` at coverage `cov` over premultiplied RGB (0–255) and alpha planes.
fn paint_over(planes: &mut [Vec<f32>; 4], cov: &[f32], color: [u8; 3]) {
    for (k, &a) in cov.iter().enumerate() {
        let below = 1.0 - a;
        for (c, plane) in planes[..3].iter_mut().enumerate() {
            plane[k] = a * color[c] as f32 + below * plane[k];
        }
        planes[3][k] = a + below * planes[3][k];
    }
}

/// A shape's text as an effect raster paints it: glyph and underline
/// polygons in the shape box's coordinates, layered by paint, and the box
/// the text is clipped to.
#[derive(Debug, Default, Clone, PartialEq)]
pub(super) struct ShapeText {
    pub(super) layers: Vec<TextLayer>,
    /// x, y, width, height, from the box's bottom-left.
    pub(super) clip: Option<[f32; 4]>,
}

/// Closed polygons filled in one colour and opacity, grown by `grow` points
/// (half the stroke of synthetic bold).
#[derive(Debug, Clone, PartialEq)]
pub(super) struct TextLayer {
    pub(super) polygons: Vec<Vec<(f32, f32)>>,
    pub(super) color: [u8; 3],
    pub(super) alpha: f32,
    pub(super) grow: f32,
}

/// Premultiplied planes to RGB and alpha bytes.
fn unpremultiply(planes: &[Vec<f32>; 4]) -> (Vec<u8>, Vec<u8>) {
    let n = planes[3].len();
    let mut rgb = Vec::with_capacity(3 * n);
    let mut alpha = Vec::with_capacity(n);
    for k in 0..n {
        let a = planes[3][k];
        for plane in &planes[..3] {
            let c = if a > 0.0 { plane[k] / a } else { 0.0 };
            rgb.push(c.round().clamp(0.0, 255.0) as u8);
        }
        alpha.push((a * 255.0).round().clamp(0.0, 255.0) as u8);
    }
    (rgb, alpha)
}

/// A soft-edged shape as Word rasterises it (torture_test p2): fill and
/// outline in one RGB image whose soft mask fades them toward the drawn
/// edge; its text stays vector, unfaded, on top. Padded around the box.
pub(super) fn generate_soft_shape(look: &ShapeLook) -> Raster {
    let sigma = look.soft_edge.unwrap_or(0.0) / 3.0;
    let scale = effect_scale(sigma);
    let pad = look.half_line() + 1.0 / scale;
    let grid = Grid::new(
        -pad,
        -pad,
        look.width + 2.0 * pad,
        look.height + 2.0 * pad,
        scale,
    );
    grid.raster(&grid.shape_layer(look), pad)
}

/// A shape's reflection as Word rasterises it: the shape as drawn, its text
/// included, over its glow, mirrored, faded from `stA` at the top of the mirrored extent (the
/// box grown by the glow's radius) to `endA` at `endPos` of its height and
/// nothing below, then blurred by `blurRad` (torture_test p2: Word's
/// reflection image covers the mirrored glow extent, its alpha falls
/// linearly from 0.5 at that top to 0 at 55.5% of 109.8pt). Padded around
/// the mirrored glow extent.
pub(super) fn generate_shape_reflection(
    look: &ShapeLook,
    text: &ShapeText,
    glow: Option<&crate::model::ImageGlow>,
    refl: &crate::model::ImageReflection,
) -> Raster {
    let glow_r = glow.map_or(0.0, |g| g.radius);
    // ponytail: blurRad is sub-pixel in the one measured reflection, so its
    // σ is taken as a third of it, the convention of the shadow blurs.
    let sigma = refl.blur_radius / 3.0;
    let pad = (look.half_line() - glow_r).max(0.0) + 3.0 * sigma;
    // The widest of the blurs the raster holds sets its resolution.
    let widest = (glow_r / 6.0)
        .max(look.soft_edge.unwrap_or(0.0) / 3.0)
        .max(sigma);
    let grid = Grid::new(
        -glow_r - pad,
        -glow_r - pad,
        look.width + 2.0 * (glow_r + pad),
        look.height + 2.0 * (glow_r + pad),
        effect_scale(widest),
    );
    let mut shape = grid.shape_layer(look);
    // Word mirrors the text with the shape (torture_test p2: white glyphs in
    // the reflection image, mirrored about the same line). Painted after the
    // soft edge, as on the page, where the text stays sharp; torture_test's
    // glyphs lie too far inside its edge to tell.
    grid.paint_text(&mut shape, text);
    if let Some(g) = glow {
        let cov = grid.glow(&look.outline, g.radius);
        for (k, a_g) in cov.iter().enumerate() {
            let under = a_g * g.alpha * (1.0 - shape[3][k]);
            for (c, plane) in shape[..3].iter_mut().enumerate() {
                plane[k] += under * g.color[c] as f32;
            }
            shape[3][k] += under;
        }
    }
    let extent_h = look.height + 2.0 * glow_r;
    let fade = |t: f32| {
        if t <= 0.0 {
            refl.start_alpha
        } else if t <= refl.end_pos {
            refl.start_alpha + (refl.end_alpha - refl.start_alpha) * t / refl.end_pos.max(1e-6)
        } else {
            0.0
        }
    };

    // Row j of the reflection shows the content row px_h - 1 - j, faded.
    let n = grid.px_w * grid.px_h;
    let mut planes = [vec![0f32; n], vec![0f32; n], vec![0f32; n], vec![0f32; n]];
    for j in 0..grid.px_h {
        let src = (grid.px_h - 1 - j) * grid.px_w;
        let f = fade(((j as f32 + 0.5) / grid.sy - pad) / extent_h);
        for (plane, from) in planes.iter_mut().zip(&shape) {
            for i in 0..grid.px_w {
                plane[j * grid.px_w + i] = from[src + i] * f;
            }
        }
    }
    for plane in &mut planes {
        gaussian_blur(
            plane,
            grid.px_w,
            grid.px_h,
            sigma * grid.sx,
            sigma * grid.sy,
        );
    }
    grid.raster(&planes, pad)
}

/// Distance from (px, py) to the segment [x0, y0, x1, y1].
fn segment_distance(px: f32, py: f32, [x0, y0, x1, y1]: [f32; 4]) -> f32 {
    let (dx, dy) = (x1 - x0, y1 - y0);
    let len2 = dx * dx + dy * dy;
    let t = if len2 > 0.0 {
        (((px - x0) * dx + (py - y0) * dy) / len2).clamp(0.0, 1.0)
    } else {
        0.0
    };
    (px - x0 - t * dx).hypot(py - y0 - t * dy)
}

/// Separable Gaussian blur of `buf` with per-axis σ in pixels, zero outside.
fn gaussian_blur(buf: &mut [f32], w: usize, h: usize, sigma_x: f32, sigma_y: f32) {
    fn kernel(sigma: f32) -> Vec<f32> {
        if sigma <= 0.0 {
            return vec![1.0];
        }
        let r = (3.0 * sigma).ceil() as i32;
        let k: Vec<f32> = (-r..=r)
            .map(|i| (-0.5 * (i as f32 / sigma).powi(2)).exp())
            .collect();
        let sum: f32 = k.iter().sum();
        k.into_iter().map(|v| v / sum).collect()
    }
    fn pass(
        src: &[f32],
        dst: &mut [f32],
        n: usize,
        len: usize,
        at: impl Fn(usize, usize) -> usize,
        k: &[f32],
    ) {
        let r = (k.len() / 2) as isize;
        for line in 0..n {
            for p in 0..len {
                let mut acc = 0.0;
                for (ki, kv) in k.iter().enumerate() {
                    let q = p as isize + ki as isize - r;
                    if (0..len as isize).contains(&q) {
                        acc += kv * src[at(line, q as usize)];
                    }
                }
                dst[at(line, p)] = acc;
            }
        }
    }
    if sigma_x <= 0.0 && sigma_y <= 0.0 {
        return;
    }
    let mut tmp = vec![0f32; buf.len()];
    pass(buf, &mut tmp, h, w, |row, x| row * w + x, &kernel(sigma_x));
    pass(&tmp, buf, w, h, |col, y| y * w + col, &kernel(sigma_y));
}

/// Draw an inner shadow effect on top of an image. Drawn AFTER the image.
/// Clipped to the image rectangle so the shadow doesn't bleed outside.
fn draw_inner_shadow(
    content: &mut Content,
    inner: &crate::model::InnerShadow,
    x: f32,
    y_bottom: f32,
    width: f32,
    height: f32,
    xobj_name: Option<&str>,
) {
    use pdf_writer::Name;

    if let Some(name) = xobj_name {
        content.save_state();
        // Clip to image rectangle
        content.rect(x, y_bottom, width, height);
        content.clip_nonzero();
        content.end_path();
        // Draw the inner shadow mask offset by shadow direction
        let sx = x + inner.offset_x;
        let sy = y_bottom - inner.offset_y;
        content.transform([width, 0.0, 0.0, height, sx, sy]);
        content.x_object(Name(name.as_bytes()));
        content.restore_state();
    }
}

/// Draw a reflection below an image. Drawn AFTER the image.
/// The reflection XObject is the same image with a gradient SMask (fading alpha).
fn draw_reflection(
    content: &mut Content,
    reflection: &crate::model::ImageReflection,
    x: f32,
    y_bottom: f32,
    width: f32,
    height: f32,
    reflection_xobj_name: Option<&str>,
) {
    if let Some(name) = reflection_xobj_name {
        let refl_y = y_bottom - reflection.distance;
        // Render full flipped image — the SMask gradient handles the fade-out
        draw_xobject(content, name, [width, 0.0, 0.0, -height, x, refl_y]);
    }
}

/// Draw a glow effect around an image. Drawn BEFORE the image.
/// Glow is like a shadow but centered (no offset) with a custom color.
fn draw_image_glow(
    content: &mut Content,
    glow: &crate::model::ImageGlow,
    x: f32,
    y_bottom: f32,
    width: f32,
    height: f32,
    glow_xobj_name: Option<&str>,
) {
    if let Some(name) = glow_xobj_name {
        let r = glow.radius;
        let gx = x - r;
        let gy = y_bottom - r;
        let gw = width + 2.0 * r;
        let gh = height + 2.0 * r;

        draw_xobject(content, name, [gw, 0.0, 0.0, gh, gx, gy]);
    }
}

/// The effects behind a picture at (x, y_bottom, width, height): shadow, then glow.
pub(super) fn draw_image_halo(
    content: &mut Content,
    shadow: Option<&crate::model::ImageShadow>,
    glow: Option<&crate::model::ImageGlow>,
    (x, y_bottom, width, height): (f32, f32, f32, f32),
    fx: Option<&super::images::EffectXObjs>,
) {
    if let Some(shadow) = shadow {
        let name = fx.and_then(|fx| fx.shadow.as_deref());
        draw_image_shadow(content, shadow, x, y_bottom, width, height, name);
    }
    if let Some(glow) = glow {
        let name = fx.and_then(|fx| fx.glow.as_deref());
        draw_image_glow(content, glow, x, y_bottom, width, height, name);
    }
}

/// The effects over and below a picture: inner shadow, then reflection.
pub(super) fn draw_image_afterglow(
    content: &mut Content,
    inner: Option<&crate::model::InnerShadow>,
    reflection: Option<&crate::model::ImageReflection>,
    (x, y_bottom, width, height): (f32, f32, f32, f32),
    fx: Option<&super::images::EffectXObjs>,
) {
    if let Some(inner) = inner {
        let name = fx.and_then(|fx| fx.inner_shadow.as_deref());
        draw_inner_shadow(content, inner, x, y_bottom, width, height, name);
    }
    if let Some(refl) = reflection {
        let name = fx.and_then(|fx| fx.reflection.as_deref());
        draw_reflection(content, refl, x, y_bottom, width, height, name);
    }
}

#[cfg(test)]
mod tests {
    use super::{
        Raster, SOFT_EDGE_CENTRE, ShapeLook, ShapeText, TextLayer, generate_glow_mask,
        generate_shape_reflection, generate_soft_edge_mask, generate_soft_shape,
    };

    #[test]
    fn glow_mask_profile_across_a_straight_edge() {
        let (w, h, rad, alpha) = (120.0, 60.0, 12.0, 0.5);
        let square = vec![vec![(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)]];
        let (mask, px_w, px_h) = generate_glow_mask(&square, w, h, rad, alpha);
        let scale = px_w as f32 / (w + 2.0 * rad);
        let row = (px_h / 2) as usize * px_w as usize;
        // Alpha at `out` points outside the box's left edge, as a fraction of the peak.
        let at = |out: f32| {
            let x = ((rad - out) * scale).round() as usize;
            mask[row + x] as f32 / (alpha * 255.0)
        };
        assert!(at(-20.0) > 0.99, "inside: {}", at(-20.0));
        assert!(at(0.0) > 0.97, "edge: {}", at(0.0));
        assert!(
            (at(super::glow_grow(rad)) - 0.5).abs() < 0.08,
            "half strength: {}",
            at(super::glow_grow(rad))
        );
        assert!(at(rad) < 0.01, "radius: {}", at(rad));
    }

    #[test]
    fn shape_reflection_fades_down_from_start_alpha() {
        let (w, h) = (100.0, 40.0);
        let square = vec![vec![(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)]];
        let reflection = crate::model::ImageReflection {
            start_alpha: 0.5,
            end_alpha: 0.0,
            distance: 0.0,
            end_pos: 0.5,
            blur_radius: 0.0,
        };
        let look = ShapeLook {
            outline: square,
            width: w,
            height: h,
            fill: Some([10, 200, 30]),
            line: None,
            soft_edge: None,
        };
        let Raster {
            rgb,
            alpha,
            w: px_w,
            h: px_h,
            pad,
        } = generate_shape_reflection(&look, &ShapeText::default(), None, &reflection);
        assert_eq!(pad, 0.0);
        let col = (px_w / 2) as usize;
        // Alpha at `t` of the height down the mirror image, as a fraction.
        let at = |t: f32| {
            let row = ((t * px_h as f32) as usize).min(px_h as usize - 1);
            alpha[row * px_w as usize + col] as f32 / 255.0
        };
        assert!((at(0.0) - 0.5).abs() < 0.02, "top: {}", at(0.0));
        assert!((at(0.25) - 0.25).abs() < 0.02, "quarter: {}", at(0.25));
        assert_eq!(at(0.75), 0.0);
        assert_eq!(&rgb[3 * col..3 * col + 3], &[10, 200, 30]);
    }

    #[test]
    fn shape_reflection_mirrors_the_text_inside_its_clip() {
        let (w, h) = (100.0, 40.0);
        let square =
            |x0: f32, y0: f32, x1: f32, y1: f32| vec![(x0, y0), (x1, y0), (x1, y1), (x0, y1)];
        let reflection = crate::model::ImageReflection {
            start_alpha: 1.0,
            end_alpha: 1.0,
            distance: 0.0,
            end_pos: 1.0,
            blur_radius: 0.0,
        };
        let look = ShapeLook {
            outline: vec![square(0.0, 0.0, w, h)],
            width: w,
            height: h,
            fill: Some([10, 200, 30]),
            line: None,
            soft_edge: None,
        };
        // A glyph 4–12pt above the box bottom, and one the clip cuts away.
        let text = ShapeText {
            layers: vec![TextLayer {
                polygons: vec![square(40.0, 4.0, 60.0, 12.0), square(80.0, 4.0, 95.0, 12.0)],
                color: [255, 255, 255],
                alpha: 1.0,
                grow: 0.0,
            }],
            clip: Some([0.0, 0.0, 70.0, h]),
        };
        let Raster {
            rgb,
            w: px_w,
            h: px_h,
            ..
        } = generate_shape_reflection(&look, &text, None, &reflection);
        let scale = px_h as f32 / h;
        // The colour `down` points below the mirror line at `x`.
        let at = |x: f32, down: f32| {
            let k = (down * scale) as usize * px_w as usize + (x * scale) as usize;
            [rgb[3 * k], rgb[3 * k + 1], rgb[3 * k + 2]]
        };
        assert_eq!(at(50.0, 8.0), [255, 255, 255]);
        assert_eq!(at(50.0, 2.0), [10, 200, 30]);
        assert_eq!(at(50.0, 14.0), [10, 200, 30]);
        assert_eq!(at(90.0, 8.0), [10, 200, 30]);
    }

    #[test]
    fn soft_edge_profile_inside_a_straight_edge() {
        let (w, h, rad) = (120.0, 60.0, 6.0);
        let square = vec![vec![(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)]];
        let look = ShapeLook {
            outline: square,
            width: w,
            height: h,
            fill: Some([200, 100, 50]),
            line: None,
            soft_edge: Some(rad),
        };
        let Raster {
            rgb,
            alpha,
            w: px_w,
            h: px_h,
            pad,
        } = generate_soft_shape(&look);
        let scale = px_w as f32 / (w + 2.0 * pad);
        let row = (px_h / 2) as usize * px_w as usize;
        // Alpha at `inside` points in from the box's left edge.
        let at = |inside: f32| {
            let x = ((pad + inside) * scale) as usize;
            alpha[row + x] as f32 / 255.0
        };
        assert!(at(0.2) < 0.03, "edge: {}", at(0.2));
        let half = SOFT_EDGE_CENTRE * rad;
        assert!((at(half) - 0.5).abs() < 0.1, "half: {}", at(half));
        assert!(at(2.0 * rad) > 0.98, "inside: {}", at(2.0 * rad));
        let mid = row + px_w as usize / 2;
        assert_eq!(&rgb[3 * mid..3 * mid + 3], &[200, 100, 50]);
    }

    #[test]
    fn picture_soft_edge_mask_profile() {
        let (w, h, rad) = (300u32, 200u32, 30.0);
        let mask = generate_soft_edge_mask(w, h, rad);
        let row = (h / 2 * w) as usize;
        let at = |x: usize| mask[row + x] as f32 / 255.0;
        assert!(at(0) < 0.01);
        let half = (SOFT_EDGE_CENTRE * rad) as usize;
        assert!((at(half) - 0.5).abs() < 0.03, "half: {}", at(half));
        assert!(at(2 * rad as usize) > 0.99);
        assert_eq!(at(w as usize / 2), 1.0);
    }
}
