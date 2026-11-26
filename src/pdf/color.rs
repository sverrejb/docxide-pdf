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
/// `p0`→`p1`, in the style's `layers` and `dashes`. `inward` is +1 when what
/// the border encloses lies to the left of the line's direction (above a
/// left-to-right line, right of a downward one), -1 when to the right.
pub(super) fn stroke_border(
    content: &mut Content,
    b: &ParagraphBorder,
    (x0, y0): (f32, f32),
    (x1, y1): (f32, f32),
    inward: f32,
) {
    let w = b.width_pt;
    let (dx, dy) = (x1 - x0, y1 - y0);
    let len = dx.hypot(dy);
    if len <= 0.0 {
        return;
    }
    let (ix, iy) = (-dy / len * inward, dx / len * inward);
    if b.style == BorderStyle::Wave {
        return stroke_wave(content, b, (x0, y0), (x1, y1), (ix, iy));
    }
    content.save_state();
    stroke_rgb(content, b.color);
    set_border_dashes(content, b.style, w);
    for &(offset, width) in b.style.layers() {
        content.set_line_width(width * w);
        content.move_to(x0 + ix * offset * w, y0 + iy * offset * w);
        content.line_to(x1 + ix * offset * w, y1 + iy * offset * w);
        content.stroke();
    }
    content.restore_state();
}

/// A wave border: half-period cubic arcs alternating across the line, the
/// band `extent` tall and the waves five line widths long (7.5pt tiles at
/// sz 12 in Word's export of `paragraph-border-styles`).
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
    // A cubic whose inner control points sit 4/3 of the amplitude out peaks
    // at the amplitude.
    let bulge = (b.extent() - w) / 2.0 * 4.0 / 3.0;
    let half = 5.0 * w / 2.0;
    content.save_state();
    content.set_line_width(w);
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

/// Stroke one straight line in its own graphics state; `None` keeps the
/// current stroke color.
pub(super) fn stroke_segment(
    content: &mut Content,
    (x0, y0): (f32, f32),
    (x1, y1): (f32, f32),
    width: f32,
    color: Option<[u8; 3]>,
) {
    content.save_state();
    content.set_line_width(width);
    if let Some(c) = color {
        stroke_rgb(content, c);
    }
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
fn draw_xobject(content: &mut Content, name: &str, m: [f32; 6]) {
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

/// Generate a soft-edge mask: fully opaque interior, fading to transparent
/// at the edges over `radius_px` pixels. Analytical distance-to-edge formula.
pub(super) fn generate_soft_edge_mask(w: u32, h: u32, radius_px: f32) -> Vec<u8> {
    let mut mask = vec![0u8; (w * h) as usize];
    if radius_px <= 0.0 {
        mask.fill(255);
        return mask;
    }
    for y in 0..h {
        for x in 0..w {
            let dx = (x as f32).min((w - 1 - x) as f32);
            let dy = (y as f32).min((h - 1 - y) as f32);
            let d = dx.min(dy);
            let v = (d / radius_px).min(1.0);
            mask[(y * w + x) as usize] = (v * 255.0).round() as u8;
        }
    }
    mask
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

/// The soft mask of an `a:glow` of `radius` around an outline: the outline
/// grown by half the radius at the glow's `alpha`, Gaussian-blurred with
/// σ = radius / 6, so outside the edge it is 98% strong at radius / 6, 84%
/// at radius / 3, half at radius / 2 and gone at the radius. Word's glow
/// rasters measure this way (torture_test 11pt, case57 10pt and 18pt: half
/// strength at radius / 2,
/// 16–84% width 2σ, peak alpha = `a:alpha`). The mask spans the
/// `width` × `height` box grown by `radius` on every side, rows top-down;
/// `outline` is closed polygons in points from the box's bottom-left.
pub(super) fn generate_glow_mask(
    outline: &[Vec<(f32, f32)>],
    width: f32,
    height: f32,
    radius: f32,
    alpha: f32,
) -> (Vec<u8>, u32, u32) {
    let sigma = radius / 6.0;
    let grow = radius / 2.0;
    // Word rasterises effects at 192 dpi and halves that for wide blurs
    // (the 18pt glow is 96 dpi); a smooth mask loses nothing by it and the
    // blur kernel stays a few dozen taps.
    let mut scale = 192.0 / 72.0;
    while sigma * scale > 6.0 {
        scale /= 2.0;
    }
    let (total_w, total_h) = (width + 2.0 * radius, height + 2.0 * radius);
    let px_w = (total_w * scale).ceil().max(1.0) as usize;
    let px_h = (total_h * scale).ceil().max(1.0) as usize;
    let (sx, sy) = (px_w as f32 / total_w, px_h as f32 / total_h);

    let segments: Vec<[f32; 4]> = outline
        .iter()
        .filter(|poly| poly.len() > 1)
        .flat_map(|poly| {
            poly.iter()
                .zip(poly.iter().cycle().skip(1))
                .map(|(&(x0, y0), &(x1, y1))| [x0, y0, x1, y1])
        })
        .collect();

    // Coverage of the outline grown by `grow`, antialiased over one pixel:
    // only segments within reach of a row can bring a pixel near the edge;
    // the rest of the row is inside or outside by its winding number.
    let reach = grow + 1.0 / sx.min(sy);
    let mut cov = vec![0f32; px_w * px_h];
    let mut near: Vec<[f32; 4]> = Vec::new();
    let mut crossings: Vec<(f32, i32)> = Vec::new();
    for j in 0..px_h {
        let y = height + radius - (j as f32 + 0.5) / sy;
        near.clear();
        crossings.clear();
        for &[x0, y0, x1, y1] in &segments {
            if y0.min(y1) - reach <= y && y <= y0.max(y1) + reach {
                near.push([x0, y0, x1, y1]);
            }
            if (y0 <= y) != (y1 <= y) {
                let x = x0 + (y - y0) / (y1 - y0) * (x1 - x0);
                crossings.push((x, if y1 > y0 { 1 } else { -1 }));
            }
        }
        crossings.sort_by(|a, b| a.0.total_cmp(&b.0));
        let (mut winding, mut next) = (0, 0);
        for i in 0..px_w {
            let x = (i as f32 + 0.5) / sx - radius;
            while next < crossings.len() && crossings[next].0 < x {
                winding += crossings[next].1;
                next += 1;
            }
            let inside = winding != 0;
            let dist = near
                .iter()
                .map(|&s| segment_distance(x, y, s))
                .fold(f32::INFINITY, f32::min);
            let value = if dist > reach {
                if inside { 1.0 } else { 0.0 }
            } else {
                let signed = if inside { -dist } else { dist };
                (0.5 + (grow - signed) * sx.min(sy)).clamp(0.0, 1.0)
            };
            cov[j * px_w + i] = value;
        }
    }

    gaussian_blur(&mut cov, px_w, px_h, sigma * sx, sigma * sy);
    let peak = alpha.clamp(0.0, 1.0) * 255.0;
    let mask = cov
        .iter()
        .map(|v| (v * peak).round().clamp(0.0, 255.0) as u8)
        .collect();
    (mask, px_w as u32, px_h as u32)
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
    use super::generate_glow_mask;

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
            (at(rad / 2.0) - 0.5).abs() < 0.08,
            "half radius: {}",
            at(rad / 2.0)
        );
        assert!(at(rad) < 0.01, "radius: {}", at(rad));
    }
}
