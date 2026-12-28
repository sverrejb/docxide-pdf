use std::collections::{HashMap, HashSet};

use super::canvas::Content;
use pdf_writer::types::TextRenderingMode;
use pdf_writer::{Name, Str};

use crate::fonts::FontEntry;
use crate::geometry::{self, ResolvedCommand};
use crate::model::{
    AutoFit, HorizontalPosition, TextFill, TextGlow, TextOutline, TextShadow, Textbox,
};

use super::color::{fill_color_or_black, fill_rgb, set_fill_and_stroke_alpha, stroke_rgb};
use super::{GradientSpec, set_fill_pattern};

/// Apply text outline rendering state to the PDF content stream; the caller
/// calls `reset_text_outline` afterward.
pub(super) fn apply_text_outline(
    content: &mut Content,
    outline: &TextOutline,
    text_fill: Option<&TextFill>,
) {
    set_outline_pen(content, outline);

    let mode = match text_fill {
        Some(TextFill::NoFill) => TextRenderingMode::Stroke,
        _ => TextRenderingMode::FillStroke,
    };
    content.set_text_rendering_mode(mode);
}

/// The outline's width, colour and, for `w14:round`, round joins;
/// `reset_text_outline` puts the miter join back.
fn set_outline_pen(content: &mut Content, outline: &TextOutline) {
    content.set_line_width(outline.width_pt);
    if outline.round_join {
        content.set_line_join(pdf_writer::types::LineJoinStyle::RoundJoin);
    }
    stroke_rgb(content, outline.color);
}

pub(super) fn reset_text_outline(content: &mut Content) {
    content.set_text_rendering_mode(TextRenderingMode::Fill);
    content.set_line_join(pdf_writer::types::LineJoinStyle::MiterJoin);
}

pub(super) fn find_text_shadow(tb: &Textbox) -> Option<&TextShadow> {
    tb.paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .find_map(|r| r.text_shadow.as_ref())
}

/// How much a sharp `w14:shadow` grows a fitted warp box: each line by its
/// vertical offset × (font size / 72)^0.7 (Word online probes 2026-12-15/16,
/// tests/output/probes/2026-12-16/wordart: Times New Roman 12–144pt, offsets
/// 10–40pt up or down, box widths 126–450pt all fit within 0.25pt; a
/// horizontal offset adds nothing). ponytail: one line per paragraph, as the
/// warp draws them; blurred shadows and sx/sy (≈ (s−1) × (7/6 size + 1) for
/// TNR) are left out: case43's blurred one adds nothing.
pub(super) fn shadow_growth(tb: &Textbox) -> f32 {
    let warped = tb
        .text_warp
        .as_ref()
        .is_some_and(|w| w.preset != "textNoShape");
    if !warped || tb.fit_shape {
        return 0.0;
    }
    tb.paragraphs
        .iter()
        .filter_map(|p| {
            let run = p.runs.iter().find(|r| !r.text.is_empty())?;
            let sh = run
                .text_shadow
                .as_ref()
                .filter(|s| !s.relief && s.blur_pt <= 0.0)?;
            Some(sh.offset_y.abs() * (run.font_size / 72.0).powf(0.7))
        })
        .sum()
}

pub(super) fn find_text_glow(tb: &Textbox) -> Option<&TextGlow> {
    tb.paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .find_map(|r| r.text_glow.as_ref())
}

// ---------------------------------------------------------------------------
// Glyph outline extraction
// ---------------------------------------------------------------------------

/// A glyph outline in font units. PDF has no quadratic operator, so quadratic
/// segments are raised to cubics as they arrive.
#[derive(Default)]
pub(super) struct GlyphPath {
    pub commands: Vec<GlyphCommand>,
    /// The current point, which raising a quadratic needs.
    prev: (f64, f64),
}

pub(super) enum GlyphCommand {
    MoveTo(f64, f64),
    LineTo(f64, f64),
    CubicTo(f64, f64, f64, f64, f64, f64),
    Close,
}

impl ttf_parser::OutlineBuilder for GlyphPath {
    fn move_to(&mut self, x: f32, y: f32) {
        self.prev = (x as f64, y as f64);
        self.commands.push(GlyphCommand::MoveTo(x as f64, y as f64));
    }
    fn line_to(&mut self, x: f32, y: f32) {
        self.prev = (x as f64, y as f64);
        self.commands.push(GlyphCommand::LineTo(x as f64, y as f64));
    }
    fn quad_to(&mut self, x1: f32, y1: f32, x: f32, y: f32) {
        let (prev_x, prev_y) = self.prev;
        let (qcx, qcy) = (x1 as f64, y1 as f64);
        let (p1x, p1y) = (x as f64, y as f64);

        let cp1x = prev_x + (2.0 / 3.0) * (qcx - prev_x);
        let cp1y = prev_y + (2.0 / 3.0) * (qcy - prev_y);
        let cp2x = p1x + (2.0 / 3.0) * (qcx - p1x);
        let cp2y = p1y + (2.0 / 3.0) * (qcy - p1y);

        self.prev = (p1x, p1y);
        self.commands
            .push(GlyphCommand::CubicTo(cp1x, cp1y, cp2x, cp2y, p1x, p1y));
    }
    fn curve_to(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, x: f32, y: f32) {
        self.prev = (x as f64, y as f64);
        self.commands.push(GlyphCommand::CubicTo(
            x1 as f64, y1 as f64, x2 as f64, y2 as f64, x as f64, y as f64,
        ));
    }
    fn close(&mut self) {
        self.commands.push(GlyphCommand::Close);
    }
}

pub(super) fn extract_glyph_path(face: &ttf_parser::Face, ch: char) -> Option<GlyphPath> {
    let gid = face.glyph_index(ch)?;
    // A glyph without an hmtx entry is not drawn (advances come from
    // `compute_char_advances`).
    face.glyph_hor_advance(gid)?;
    let mut path = GlyphPath::default();
    face.outline_glyph(gid, &mut path)?;
    Some(path)
}

/// Read the font file behind `font_key` (the face with its bold/italic
/// suffix), else the family's first entry that has one.
pub(super) fn load_font_data(
    font_key: &str,
    font_name: &str,
    seen_fonts: &HashMap<String, FontEntry>,
) -> Option<(Vec<u8>, u32)> {
    let entry = seen_fonts
        .get(font_key)
        .filter(|e| e.font_source.is_some())
        .or_else(|| {
            seen_fonts
                .iter()
                .filter(|(k, e)| k.starts_with(font_name) && e.font_source.is_some())
                .min_by_key(|(k, _)| k.as_str())
                .map(|(_, e)| e)
        })?;
    let data = entry.font_source.as_ref()?.read()?.into_owned();
    Some((data, entry.face_index))
}

// ---------------------------------------------------------------------------
// Shared helpers for glyph rendering
// ---------------------------------------------------------------------------

/// Text and formatting collected from a textbox's paragraphs.
struct WordArtTextInfo {
    total_text: String,
    font_name: String,
    font_size: f32,
    text_color: Option<[u8; 3]>,
    outline: Option<TextOutline>,
    fill: Option<TextFill>,
    /// The first run's key in the document's fonts.
    font_key: String,
    italic: bool,
    /// Pair kerning is on at the run's size.
    kern: bool,
}

/// Collect all text and the first run's formatting from a textbox.
fn collect_text_info(tb: &Textbox) -> Option<WordArtTextInfo> {
    let mut info = WordArtTextInfo {
        total_text: String::new(),
        font_name: String::new(),
        font_size: 12.0,
        text_color: None,
        outline: None,
        fill: None,
        font_key: String::new(),
        italic: false,
        kern: false,
    };

    for para in &tb.paragraphs {
        for run in &para.runs {
            if !run.text.is_empty() {
                info.total_text.push_str(&run.text);
                if info.font_name.is_empty() {
                    info.font_name = run.font_name.clone();
                    info.font_size = run.font_size;
                    info.text_color = run.color;
                    info.outline = run.text_outline.clone();
                    info.fill = run.text_fill.clone();
                    info.font_key = crate::fonts::font_key(run);
                    info.italic = run.italic;
                    info.kern = run.kerns_at(run.font_size);
                }
            }
        }
    }

    if info.total_text.is_empty() || info.font_name.is_empty() {
        return None;
    }
    Some(info)
}

/// WordArt drawn as glyph outlines carries no text: draw its text again in
/// rendering mode 3 (neither filled nor stroked) from `(x, top)`, for screen
/// readers, search and copy.
pub(super) fn invisible_text(
    tb: &Textbox,
    content: &mut Content,
    seen_fonts: &HashMap<String, FontEntry>,
    x: f32,
    top: f32,
) {
    let Some(info) = collect_text_info(tb) else {
        return;
    };
    let Some(entry) = seen_fonts.get(&info.font_key) else {
        return;
    };
    content.save_state();
    content
        .begin_text()
        .set_font(Name(entry.pdf_name.as_bytes()), info.font_size)
        .set_text_rendering_mode(TextRenderingMode::Invisible)
        .next_line(x, top - info.font_size)
        .show(Str(&entry.encode(&info.total_text)))
        .end_text();
    content.restore_state();
}

/// Resolve the effective fill color from text_fill + run color.
fn resolve_fill_color(
    text_fill: &Option<TextFill>,
    text_color: Option<[u8; 3]>,
) -> Option<[u8; 3]> {
    match text_fill {
        Some(TextFill::Solid(c)) => Some(*c),
        Some(TextFill::NoFill) => None,
        _ => text_color,
    }
}

/// Emit glyph path commands into a PDF content stream, applying a coordinate
/// transform to each point.
fn emit_glyph_commands(
    glyph: &GlyphPath,
    content: &mut Content,
    transform: impl Fn(f64, f64) -> (f32, f32),
) {
    for cmd in &glyph.commands {
        match *cmd {
            GlyphCommand::MoveTo(gx, gy) => {
                let (px, py) = transform(gx, gy);
                content.move_to(px, py);
            }
            GlyphCommand::LineTo(gx, gy) => {
                let (px, py) = transform(gx, gy);
                content.line_to(px, py);
            }
            GlyphCommand::CubicTo(x1, y1, x2, y2, x3, y3) => {
                let (wx1, wy1) = transform(x1, y1);
                let (wx2, wy2) = transform(x2, y2);
                let (wx3, wy3) = transform(x3, y3);
                content.cubic_to(wx1, wy1, wx2, wy2, wx3, wy3);
            }
            GlyphCommand::Close => {
                content.close_path();
            }
        }
    }
}

/// Fill the current path, then optionally re-emit glyphs and stroke.
fn fill_and_stroke_glyphs(
    content: &mut Content,
    outline: &Option<TextOutline>,
    fill: &Option<TextFill>,
    emit_stroke_paths: impl FnOnce(&mut Content),
) {
    let no_fill = matches!(fill, Some(TextFill::NoFill));

    if !no_fill {
        content.fill_nonzero();
    } else {
        content.end_path();
    }

    if let Some(outline) = outline {
        set_outline_pen(content, outline);
        emit_stroke_paths(content);
        content.stroke();
    }
}

/// Evaluate a cubic bezier at parameter `t` from its start point and the
/// two control points and end point.
fn eval_cubic(
    (cx, cy): (f64, f64),
    (x1, y1): (f64, f64),
    (x2, y2): (f64, f64),
    (x, y): (f64, f64),
    t: f64,
) -> (f64, f64) {
    let mt = 1.0 - t;
    let mt2 = mt * mt;
    let mt3 = mt2 * mt;
    let t2 = t * t;
    let t3 = t2 * t;
    let px = mt3 * cx + 3.0 * mt2 * t * x1 + 3.0 * mt * t2 * x2 + t3 * x;
    let py = mt3 * cy + 3.0 * mt2 * t * y1 + 3.0 * mt * t2 * y2 + t3 * y;
    (px, py)
}

// ---------------------------------------------------------------------------
// Text warp algorithm
// ---------------------------------------------------------------------------

/// A boundary curve sampled into (x, y) points for fast interpolation.
/// Points are sorted by x-coordinate.
pub(super) struct SampledBoundary {
    points: Vec<(f64, f64)>,
}

impl SampledBoundary {
    fn from_commands(commands: &[ResolvedCommand]) -> Self {
        let mut points = Vec::with_capacity(256);
        let mut cx = 0.0;
        let mut cy = 0.0;

        for cmd in commands {
            match cmd {
                ResolvedCommand::MoveTo(x, y) => {
                    cx = *x;
                    cy = *y;
                    points.push((cx, cy));
                }
                ResolvedCommand::LineTo(x, y) => {
                    cx = *x;
                    cy = *y;
                    points.push((cx, cy));
                }
                ResolvedCommand::CubicTo {
                    x1,
                    y1,
                    x2,
                    y2,
                    x,
                    y,
                } => {
                    let steps = 20;
                    for i in 1..=steps {
                        let t = i as f64 / steps as f64;
                        let (px, py) = eval_cubic((cx, cy), (*x1, *y1), (*x2, *y2), (*x, *y), t);
                        points.push((px, py));
                    }
                    cx = *x;
                    cy = *y;
                }
                ResolvedCommand::Close => {}
            }
        }

        points.sort_by(|a, b| a.0.partial_cmp(&b.0).unwrap_or(std::cmp::Ordering::Equal));
        points.dedup_by(|a, b| (a.0 - b.0).abs() < 0.001);

        SampledBoundary { points }
    }

    fn y_at(&self, x: f64) -> f64 {
        if self.points.is_empty() {
            return 0.0;
        }
        if self.points.len() == 1 {
            return self.points[0].1;
        }

        let first = self.points.first().unwrap();
        let last = self.points.last().unwrap();
        if x <= first.0 {
            return first.1;
        }
        if x >= last.0 {
            return last.1;
        }

        let idx = self
            .points
            .partition_point(|p| p.0 < x)
            .min(self.points.len() - 1)
            .max(1);
        let (x0, y0) = self.points[idx - 1];
        let (x1, y1) = self.points[idx];
        let dx = x1 - x0;
        if dx.abs() < 1e-10 {
            return y0;
        }
        let t = (x - x0) / dx;
        y0 + t * (y1 - y0)
    }

    fn max_y(&self) -> f64 {
        self.points
            .iter()
            .map(|p| p.1)
            .fold(f64::NEG_INFINITY, f64::max)
    }
}

pub(super) fn evaluate_warp_boundaries(
    preset: &str,
    adjustments: &[(String, i64)],
    w: f64,
    h: f64,
) -> Option<(SampledBoundary, SampledBoundary)> {
    let def = geometry::text_warp_definitions::lookup_text_warp(preset)?;
    let shape = geometry::evaluate_def(def, w, h, adjustments);

    if shape.paths.len() < 2 {
        return None;
    }

    let top = SampledBoundary::from_commands(&shape.paths[0].commands);
    let bottom = SampledBoundary::from_commands(&shape.paths[1].commands);
    Some((top, bottom))
}

/// Warp a point given as fractions of the text's width (`u`) and height
/// (`v`, from the bottom) through the envelope boundaries.
fn warp_point(
    u: f64,
    v: f64,
    boundary_w: f64,
    top: &SampledBoundary,
    bottom: &SampledBoundary,
) -> (f64, f64) {
    let boundary_x = u * boundary_w;
    let top_y = top.y_at(boundary_x);
    let bot_y = bottom.y_at(boundary_x);
    (boundary_x, bot_y + v * (top_y - bot_y))
}

/// The text, its formatting and the font file both WordArt renderers start
/// from; None when the box has no text or its font is not on disk.
fn prepare(
    tb: &Textbox,
    seen_fonts: &HashMap<String, FontEntry>,
) -> Option<(WordArtTextInfo, Vec<u8>, u32)> {
    let info = collect_text_info(tb)?;
    let (font_data, face_index) = load_font_data(&info.font_key, &info.font_name, seen_fonts)?;
    Some((info, font_data, face_index))
}

/// The rectangle a warp's text fills, in PDF coordinates (`top` its upper
/// edge).
#[derive(Clone, Copy)]
pub(super) struct WarpRect {
    pub x: f32,
    pub top: f32,
    pub w: f32,
    pub h: f32,
}

impl WarpRect {
    /// A DrawingML warp fills `inner`, the box inside its insets (Word online
    /// probes 2026-12-15, tests/output/probes/2026-12-15/wordart: zero insets
    /// fill the box, the default ones keep 7.2 and 3.6pt clear); VML
    /// `fitshape` keeps its whole frame, from `(tb_x, tb_y_top)` down.
    pub(super) fn of(tb: &Textbox, inner: Self, tb_x: f32, tb_y_top: f32) -> Self {
        if tb.fit_shape {
            Self {
                x: tb_x,
                top: tb_y_top,
                w: inner.w,
                h: tb.height_pt,
            }
        } else {
            inner
        }
    }
}

/// What a warp paints with besides the content stream: the page's shading
/// patterns and, where the page's ExtGStates are in reach, its fill alphas
/// (without them a translucent shadow is left out).
pub(super) struct WarpPaint<'a> {
    pub gradient_specs: &'a mut Vec<GradientSpec>,
    pub alpha_states: Option<&'a mut HashSet<u8>>,
}

/// Draw a text-warp preset's text as glyph outlines: through the envelope for
/// two-boundary presets and, given `on_path` (the box's left, top and inner
/// width), along the path for arch and circle presets. Returns false (having
/// drawn nothing) when the text is to be laid out flat instead.
pub(super) fn render_wordart(
    tb: &Textbox,
    content: &mut Content,
    seen_fonts: &HashMap<String, FontEntry>,
    rect: WarpRect,
    paint: WarpPaint,
    on_path: Option<(f32, f32, f32)>,
) -> bool {
    let Some((info, font_data, face_index)) = prepare(tb, seen_fonts) else {
        return false;
    };
    let Some(face) = ttf_parser::Face::parse(&font_data, face_index).ok() else {
        return false;
    };
    render_warped(tb, &info, &face, content, rect, paint)
        || on_path.is_some_and(|(x, top, w)| render_on_path(tb, &info, &face, content, x, top, w))
}

/// The ink box of `char_advances` set on one baseline from x = 0 and leaning
/// `shear` to the right per unit of height, in points (y up): `[left, bottom,
/// right, top]`.
fn ink_box(
    face: &ttf_parser::Face,
    char_advances: &[(char, f64)],
    scale: f64,
    shear: f64,
) -> Option<[f64; 4]> {
    if shear != 0.0 {
        return sheared_ink_box(face, char_advances, scale, shear);
    }
    let mut ink: Option<[f64; 4]> = None;
    let mut cursor_x = 0.0;
    for &(ch, advance) in char_advances {
        if let Some(b) = face
            .glyph_index(ch)
            .and_then(|gid| face.glyph_bounding_box(gid))
        {
            let g = [
                cursor_x + b.x_min as f64 * scale,
                b.y_min as f64 * scale,
                cursor_x + b.x_max as f64 * scale,
                b.y_max as f64 * scale,
            ];
            ink = Some(ink.map_or(g, |i| {
                [
                    i[0].min(g[0]),
                    i[1].min(g[1]),
                    i[2].max(g[2]),
                    i[3].max(g[3]),
                ]
            }));
        }
        cursor_x += advance;
    }
    ink.filter(|i| i[2] > i[0] && i[3] > i[1])
}

/// `ink_box` of leaning glyphs, from their outlines: a glyph's leaning box
/// is not its upright box leant (a round letter's side turns in before the
/// corner the lean would push out).
fn sheared_ink_box(
    face: &ttf_parser::Face,
    char_advances: &[(char, f64)],
    scale: f64,
    shear: f64,
) -> Option<[f64; 4]> {
    const STEPS: usize = 16;
    let mut ink = [
        f64::INFINITY,
        f64::INFINITY,
        f64::NEG_INFINITY,
        f64::NEG_INFINITY,
    ];
    let mut cursor_x = 0.0;
    for &(ch, advance) in char_advances {
        let mut grow = |(gx, gy): (f64, f64)| {
            let (x, y) = (cursor_x + (gx + shear * gy) * scale, gy * scale);
            ink = [ink[0].min(x), ink[1].min(y), ink[2].max(x), ink[3].max(y)];
        };
        let mut from = (0.0, 0.0);
        let glyph = extract_glyph_path(face, ch);
        for cmd in glyph.iter().flat_map(|g| &g.commands) {
            match *cmd {
                GlyphCommand::MoveTo(x, y) | GlyphCommand::LineTo(x, y) => {
                    from = (x, y);
                    grow(from);
                }
                GlyphCommand::CubicTo(x1, y1, x2, y2, x, y) => {
                    for i in 1..=STEPS {
                        let t = i as f64 / STEPS as f64;
                        grow(eval_cubic(from, (x1, y1), (x2, y2), (x, y), t));
                    }
                    from = (x, y);
                }
                GlyphCommand::Close => {}
            }
        }
        cursor_x += advance;
    }
    Some(ink).filter(|i| i[2] > i[0] && i[3] > i[1])
}

/// What VML `fitshape` stretches over the shape's box, as (x, y, width,
/// height) of the text set on one baseline: its `line` box, or with `fitpath`
/// and `trim` its `ink` box (`[left, bottom, right, top]`) across and up.
/// podenzana's 480 × 49.8pt banner has both and its ink is 479.98 × 49.77pt,
/// 49.20 to 529.18 for a box from 49.2.
fn fitshape_source(line: [f64; 4], ink: Option<[f64; 4]>, fit_ink: (bool, bool)) -> [f64; 4] {
    let mut source = line;
    if let Some(ink) = ink {
        if fit_ink.0 {
            (source[0], source[2]) = (ink[0], ink[2] - ink[0]);
        }
        if fit_ink.1 {
            (source[1], source[3]) = (ink[1], ink[3] - ink[1]);
        }
    }
    source
}

fn render_warped(
    tb: &Textbox,
    info: &WordArtTextInfo,
    face: &ttf_parser::Face,
    content: &mut Content,
    rect: WarpRect,
    paint: WarpPaint,
) -> bool {
    let Some(warp) = &tb.text_warp else {
        return false;
    };

    let units_per_em = face.units_per_em() as f64;
    let scale = info.font_size as f64 / units_per_em;

    // VML WordArt kerns with `v-text-kern` (podenzana's banner: "LA" and
    // "AZ" 51 units apart, "PA" 51 and "TA" 82 closer, as Impact's kern
    // table has them). ponytail: DrawingML warps are left unkerned, none of
    // the probes had a kerned pair.
    let kern = tb.fit_shape && info.kern;
    let char_advances = compute_char_advances(face, &info.total_text, scale, kern);
    let total_advance: f64 = char_advances.iter().map(|(_, a)| a).sum();
    // Italic in a face that has none leans as it does in running text (the
    // banner's Impact "I": 8.59pt over its 47.77pt at 0.5294 the width).
    let shear = if info.italic && !face.is_italic() {
        super::line_render::SYNTHETIC_ITALIC_SHEAR as f64
    } else {
        0.0
    };

    // VML `fitshape` maps the advance width and a box from the descender up
    // to font_size × ascender / extent (matching Word's rasterized output).
    // A DrawingML warp stretches the text's ink box over the whole rect, or,
    // unwrapped, over the text's advance width (probes 2026-12-15).
    let (env_w, [u0, v0, u_span, v_span]) = if tb.fit_shape {
        let descender = face.descender() as f64 * scale;
        let ascender = face.ascender() as f64 * scale;
        let text_h = info.font_size as f64 * ascender / (ascender - descender);
        let line = [0.0, descender, total_advance.max(1.0), text_h];
        let ink = (tb.fit_ink.0 || tb.fit_ink.1)
            .then(|| ink_box(face, &char_advances, scale, shear))
            .flatten();
        (rect.w as f64, fitshape_source(line, ink, tb.fit_ink))
    } else {
        let Some(ink) = ink_box(face, &char_advances, scale, shear) else {
            return false;
        };
        let w = if tb.no_text_wrap {
            total_advance
        } else {
            rect.w as f64
        };
        (w, [ink[0], ink[1], ink[2] - ink[0], ink[3] - ink[1]])
    };
    let env_h = rect.h as f64;
    let Some((top_boundary, bottom_boundary)) =
        evaluate_warp_boundaries(&warp.preset, &warp.adjustments, env_w, env_h)
    else {
        return false;
    };

    // An unwrapped box that fits its text shrinks to it from where its
    // alignment holds it (probe: an offset box keeps its left edge).
    let shrink_at = match (&tb.auto_fit, tb.h_position) {
        (AutoFit::Shape, HorizontalPosition::AlignRight) => 1.0,
        (AutoFit::Shape, HorizontalPosition::AlignCenter)
        | (AutoFit::None | AutoFit::Normal, _) => 0.5,
        _ => 0.0,
    };
    let env_x = rect.x as f64 + (rect.w as f64 - env_w) * shrink_at;
    // Geometry engine already converts boundaries to PDF y-up coords (shape_h - scaled),
    // so boundary y=0 is bottom of envelope, y=boundary_h is top.
    let env_bottom = rect.top as f64 - top_boundary.max_y();

    let emit = |content: &mut Content| {
        emit_all_glyphs(
            face,
            &char_advances,
            content,
            |cursor_x, gx_font, gy_font| {
                let u = (cursor_x + (gx_font + shear * gy_font) * scale - u0) / u_span;
                let v = (gy_font * scale - v0) / v_span;
                let (wx, wy) = warp_point(u, v, env_w, &top_boundary, &bottom_boundary);
                ((env_x + wx) as f32, (env_bottom + wy) as f32)
            },
        );
    };

    content.save_state();

    // Word draws the shadow under the text: a copy of the drawn glyphs scaled
    // about its `algn` point of the rect, then moved by `dist`.
    // ponytail: a blurred shadow needs a raster, as the shape glow has.
    let shadow = find_text_shadow(tb).filter(|s| {
        !s.relief && s.blur_pt <= 0.0 && (s.alpha >= 1.0 || paint.alpha_states.is_some())
    });
    if let Some(sh) = shadow {
        content.save_state();
        if let Some(states) = paint.alpha_states.filter(|_| sh.alpha < 1.0) {
            set_fill_and_stroke_alpha(content, sh.alpha, states);
        }
        let ax = (env_x + sh.anchor.0 as f64 * env_w) as f32;
        let ay = rect.top - sh.anchor.1 * rect.h;
        let (sx, sy) = sh.scale;
        content.transform([
            sx,
            0.0,
            0.0,
            sy,
            ax * (1.0 - sx) + sh.offset_x,
            ay * (1.0 - sy) + sh.offset_y,
        ]);
        fill_rgb(content, sh.color);
        emit(content);
        content.fill_nonzero();
        // The shadow copies the drawn text, outline included and scaled with
        // it (probe 2026-12-16 shadow_outline: a 3pt outline widens it by 3pt
        // at 100%, 6pt at 200%). Stroked only outside the glyphs (even-odd
        // with a rect round them), so a translucent shadow's edge is not
        // painted twice.
        if let Some(outline) = info.outline.as_ref().filter(|_| !sh.glyphs_only) {
            let pad = outline.width_pt;
            let (x0, y0) = (env_x as f32 - pad, rect.top - rect.h - pad);
            content.rect(x0, y0, env_w as f32 + 2.0 * pad, rect.h + 2.0 * pad);
            emit(content);
            content.clip_even_odd();
            content.end_path();
            set_outline_pen(content, outline);
            stroke_rgb(content, sh.color);
            emit(content);
            content.stroke();
        }
        content.restore_state();
    }

    // The fill alone takes a gradient's soft mask: Word strokes the outline
    // at full opacity.
    content.save_state();
    match &info.fill {
        Some(TextFill::Gradient {
            stops,
            angle_deg,
            opacity,
        }) => {
            // Word writes the ramp mirrored over twice the rect, from one rect
            // length before it, so what shows is the gradient once over the
            // rect (probes 2026-12-15: 90° and 0°; dreher's function runs
            // dark → 548DD4 → dark, its mask 1 → 0.5 → 1).
            let name = GradientSpec::register_text(
                paint.gradient_specs,
                stops,
                opacity.as_deref(),
                *angle_deg,
                [env_x as f32, rect.top - rect.h, env_w as f32, rect.h],
            );
            if opacity.is_some() {
                content.set_ext_g_state(&format!("{name}m"));
            }
            set_fill_pattern(content, &name);
        }
        fill => fill_color_or_black(content, resolve_fill_color(fill, info.text_color)),
    }
    emit(content);
    if matches!(info.fill, Some(TextFill::NoFill)) {
        content.end_path();
    } else {
        content.fill_nonzero();
    }
    content.restore_state();
    if let Some(outline) = &info.outline {
        set_outline_pen(content, outline);
        emit(content);
        content.stroke();
    }

    content.restore_state();
    true
}

// ---------------------------------------------------------------------------
// Text-on-a-path rendering (for single-path presets: arch, circle)
// ---------------------------------------------------------------------------

/// A path sampled at uniform parameter steps with cumulative arc lengths.
struct ArcLengthPath {
    samples: Vec<(f64, f64, f64)>,
}

impl ArcLengthPath {
    fn from_commands(commands: &[ResolvedCommand]) -> Self {
        let mut samples = Vec::with_capacity(256);
        let mut cx = 0.0;
        let mut cy = 0.0;
        let mut cum_len = 0.0;

        for cmd in commands {
            match cmd {
                ResolvedCommand::MoveTo(x, y) => {
                    cx = *x;
                    cy = *y;
                    if samples.is_empty() {
                        samples.push((cx, cy, 0.0));
                    }
                }
                ResolvedCommand::LineTo(x, y) => {
                    let dx = *x - cx;
                    let dy = *y - cy;
                    cum_len += (dx * dx + dy * dy).sqrt();
                    cx = *x;
                    cy = *y;
                    samples.push((cx, cy, cum_len));
                }
                ResolvedCommand::CubicTo {
                    x1,
                    y1,
                    x2,
                    y2,
                    x,
                    y,
                } => {
                    let steps = 32;
                    for i in 1..=steps {
                        let t = i as f64 / steps as f64;
                        let (px, py) = eval_cubic((cx, cy), (*x1, *y1), (*x2, *y2), (*x, *y), t);
                        let default = (cx, cy, 0.0);
                        let prev = samples.last().unwrap_or(&default);
                        let dx = px - prev.0;
                        let dy = py - prev.1;
                        cum_len += (dx * dx + dy * dy).sqrt();
                        samples.push((px, py, cum_len));
                    }
                    cx = *x;
                    cy = *y;
                }
                ResolvedCommand::Close => {}
            }
        }

        ArcLengthPath { samples }
    }

    fn total_length(&self) -> f64 {
        self.samples.last().map(|s| s.2).unwrap_or(0.0)
    }

    /// The index of the sample at or past arc length `s` (clamped to the
    /// path), with that clamped `s`; None when the path has no segment.
    fn segment(&self, s: f64) -> Option<(usize, f64)> {
        if self.samples.len() < 2 {
            return None;
        }
        let s = s.clamp(0.0, self.total_length());
        let idx = self
            .samples
            .partition_point(|p| p.2 < s)
            .min(self.samples.len() - 1)
            .max(1);
        Some((idx, s))
    }

    fn position_at(&self, s: f64) -> (f64, f64) {
        let Some((idx, s)) = self.segment(s) else {
            return self
                .samples
                .first()
                .map(|p| (p.0, p.1))
                .unwrap_or((0.0, 0.0));
        };
        let (x0, y0, s0) = self.samples[idx - 1];
        let (x1, y1, s1) = self.samples[idx];
        let ds = s1 - s0;
        if ds.abs() < 1e-10 {
            return (x0, y0);
        }
        let t = (s - s0) / ds;
        (x0 + t * (x1 - x0), y0 + t * (y1 - y0))
    }

    fn tangent_at(&self, s: f64) -> f64 {
        let Some((idx, _)) = self.segment(s) else {
            return 0.0;
        };
        let (x0, y0, _) = self.samples[idx - 1];
        let (x1, y1, _) = self.samples[idx];
        (y1 - y0).atan2(x1 - x0)
    }
}

/// Render text along a single path (for arch/circle presets).
/// Returns true if rendering succeeded.
fn render_on_path(
    tb: &Textbox,
    info: &WordArtTextInfo,
    face: &ttf_parser::Face,
    content: &mut Content,
    tb_x: f32,
    tb_y_top: f32,
    content_w: f32,
) -> bool {
    let Some(warp) = &tb.text_warp else {
        return false;
    };

    let units_per_em = face.units_per_em() as f64;
    let scale = info.font_size as f64 / units_per_em;

    let char_advances = compute_char_advances(face, &info.total_text, scale, false);
    let total_advance: f64 = char_advances.iter().map(|(_, a)| a).sum();

    let Some(def) = geometry::text_warp_definitions::lookup_text_warp(&warp.preset) else {
        return false;
    };
    let boundary_w = total_advance;
    let boundary_h = tb.height_pt as f64;
    let shape = geometry::evaluate_def(def, boundary_w, boundary_h, &warp.adjustments);
    if shape.paths.is_empty() {
        return false;
    }
    let arc_path = ArcLengthPath::from_commands(&shape.paths[0].commands);
    let total_arc = arc_path.total_length();
    if total_arc < 1.0 {
        return false;
    }

    let fill_color = resolve_fill_color(&info.fill, info.text_color);

    content.save_state();
    fill_color_or_black(content, fill_color);

    let start_s = (total_arc - total_advance) / 2.0;
    let x_offset = (content_w as f64 - boundary_w) / 2.0;
    let path_anchor = info.font_size as f64 / 2.0;

    let emit_on_path = |content: &mut Content| {
        let mut cursor_s = start_s;
        for &(ch, advance) in &char_advances {
            let Some(glyph) = extract_glyph_path(face, ch) else {
                cursor_s += advance;
                continue;
            };

            let char_center_s = cursor_s + advance / 2.0;
            let (cx, cy) = arc_path.position_at(char_center_s);
            let angle = arc_path.tangent_at(char_center_s);
            let cos_a = angle.cos();
            let sin_a = angle.sin();

            let transform_pt = |gx_font: f64, gy_font: f64| -> (f32, f32) {
                let lx = gx_font * scale - advance / 2.0;
                let ly = gy_font * scale - path_anchor;
                let rx = lx * cos_a - ly * sin_a;
                let ry = lx * sin_a + ly * cos_a;
                let pdf_x = (tb_x as f64 + x_offset + cx + rx) as f32;
                let pdf_y = (tb_y_top as f64 - boundary_h + cy + ry) as f32;
                (pdf_x, pdf_y)
            };

            emit_glyph_commands(&glyph, content, transform_pt);
            cursor_s += advance;
        }
    };

    emit_on_path(content);

    fill_and_stroke_glyphs(content, &info.outline, &info.fill, emit_on_path);

    content.restore_state();
    true
}

// ---------------------------------------------------------------------------
// Private helpers
// ---------------------------------------------------------------------------

/// Each character with its advance in points, the kerning with the next
/// character added when `kern` is on.
fn compute_char_advances(
    face: &ttf_parser::Face,
    text: &str,
    scale: f64,
    kern: bool,
) -> Vec<(char, f64)> {
    let mut advances: Vec<(char, f64)> = Vec::with_capacity(text.len());
    let mut prev = None;
    for ch in text.chars() {
        let gid = face.glyph_index(ch);
        if let (true, Some(left), Some(right), Some(last)) = (kern, prev, gid, advances.last_mut())
        {
            last.1 += kern_table_units(face, left, right) as f64 * scale;
        }
        let adv = gid.and_then(|gid| face.glyph_hor_advance(gid)).unwrap_or(0);
        advances.push((ch, adv as f64 * scale));
        prev = gid;
    }
    advances
}

/// A pair's kerning in font units from the `kern` table alone, which is all
/// GDI reads (see `fonts::embed`'s `kern_pairs`).
fn kern_table_units(
    face: &ttf_parser::Face,
    left: ttf_parser::GlyphId,
    right: ttf_parser::GlyphId,
) -> i32 {
    face.tables().kern.map_or(0, |kern| {
        kern.subtables
            .into_iter()
            .filter(|st| st.horizontal && !st.variable)
            .filter_map(|st| st.glyphs_kerning(left, right))
            .map(i32::from)
            .sum()
    })
}

/// Emit all glyph outlines for each character, using a transform that
/// receives `(cursor_x, glyph_x, glyph_y)` and returns PDF coordinates.
fn emit_all_glyphs(
    face: &ttf_parser::Face,
    char_advances: &[(char, f64)],
    content: &mut Content,
    transform: impl Fn(f64, f64, f64) -> (f32, f32),
) {
    let mut cursor_x = 0.0_f64;
    for &(ch, advance) in char_advances {
        if let Some(glyph) = extract_glyph_path(face, ch) {
            emit_glyph_commands(&glyph, content, |gx, gy| transform(cursor_x, gx, gy));
        }
        cursor_x += advance;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fitpath_and_trim_stretch_the_ink_over_the_shape() {
        // Impact 24pt, "SEGNALAZIONI DA PARTE DEI CITTADINI": the line box is
        // the advance width from the descender up, the ink the caps' own.
        let line = [0.0, -5.06, 356.5, 19.85];
        let ink = Some([0.57, -0.4, 355.5, 19.37]);
        assert_eq!(fitshape_source(line, ink, (false, false)), line);
        let both = fitshape_source(line, ink, (true, true));
        assert!((both[0] - 0.57).abs() < 1e-9 && (both[2] - 354.93).abs() < 1e-9);
        assert!((both[1] + 0.4).abs() < 1e-9 && (both[3] - 19.77).abs() < 1e-9);
        // Each attribute alone tightens its own direction.
        let trim = fitshape_source(line, ink, (false, true));
        assert_eq!((trim[0], trim[2]), (line[0], line[2]));
        assert!((trim[3] - 19.77).abs() < 1e-9);
        // Text with no ink (spaces) keeps the line box.
        assert_eq!(fitshape_source(line, None, (true, true)), line);
    }

    #[test]
    fn wordart_text_kerns_by_the_kern_table_and_leans_from_its_outlines() {
        // 1000 units an em: f 300 wide, i 250, the pair -30 in the kern
        // table (k + t is in GPOS only); every glyph a box 50..250 or so
        // wide and 700 tall.
        let data = include_bytes!("../fonts/testdata/kern-and-gpos.ttf");
        let face = ttf_parser::Face::parse(data, 0).unwrap();
        let widths = |text, kern| -> Vec<f64> {
            compute_char_advances(&face, text, 0.01, kern)
                .iter()
                .map(|a| a.1)
                .collect()
        };
        assert_eq!(widths("fikt", false), [3.0, 2.5, 5.0, 3.5]);
        assert_eq!(widths("fikt", true), [2.7, 2.5, 5.0, 3.5]);

        let advances = compute_char_advances(&face, "fi", 0.01, true);
        let upright = ink_box(&face, &advances, 0.01, 0.0).unwrap();
        assert_eq!(upright, [0.5, 0.0, 4.7, 7.0]);
        // Leaning 87/256: the foot stays, the top right corner moves 700
        // units × 0.34 to the right.
        let shear = super::super::line_render::SYNTHETIC_ITALIC_SHEAR as f64;
        let leant = ink_box(&face, &advances, 0.01, shear).unwrap();
        assert!((leant[0] - 0.5).abs() < 1e-9 && (leant[1], leant[3]) == (0.0, 7.0));
        let right = 4.7 + 7.0 * 87.0 / 256.0;
        assert!((leant[2] - right).abs() < 1e-6, "{leant:?}");
    }
}
