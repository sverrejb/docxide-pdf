//! Minimal EMF → PDF Form XObject translator.
//!
//! Walks the EMF record stream from `crate::docx::emf` and emits PDF drawing
//! operators into a Form XObject whose bbox is `[0 0 1 1]`. The Form XObject
//! is then placed by the existing image-rendering pipeline, which scales it
//! by the inline image's `display_width × display_height`.

use std::collections::{BTreeMap, HashMap};

use super::canvas::{Content, TjItem};
use pdf_writer::{Name, Pdf, Rect, Ref};

use super::color::{fill_rgb, stroke_rgb};
use crate::docx::emf::{
    EmfRecord, FillRule, IDENTITY_XFORM, PenCap, PenJoin, WorldTransformMode, for_each_record,
    parse_header,
};
use crate::fonts::{FontEntry, font_key_for};
use pdf_writer::types::{LineCapStyle, LineJoinStyle};

#[derive(Clone)]
enum EmfObject {
    Brush(Option<[u8; 3]>),
    Pen(Option<Pen>),
    Font {
        key: String,
        height: i32,
        escapement: i32,
    },
}

#[derive(Clone, Copy)]
struct Pen {
    color: [u8; 3],
    width: i32,
    /// A geometric pen's end cap and join.
    shape: Option<(PenCap, PenJoin)>,
}

/// GDI's stock and cosmetic pens: a pixel wide.
fn thin_pen(color: [u8; 3]) -> Pen {
    Pen {
        color,
        width: 0,
        shape: None,
    }
}

/// What a pen without a shape leaves in the content stream: PDF's defaults.
const PLAIN_LINE: (LineCapStyle, LineJoinStyle) = (LineCapStyle::ButtCap, LineJoinStyle::MiterJoin);

#[derive(Clone)]
struct EmfState {
    window_org: (i32, i32),
    window_ext: (i32, i32),
    viewport_org: (i32, i32),
    viewport_ext: (i32, i32),
    /// World → page space XFORM; Visio's previews draw every shape in
    /// sixteenths of a pixel under one.
    world: [f64; 6],
    current_pt: (i32, i32),
    fill_rule: FillRule,
    /// `None` is the null brush / pen.
    selected_brush: Option<[u8; 3]>,
    selected_pen: Option<Pen>,
    /// The cap and join the content stream is in; saved and restored with
    /// the graphics state.
    line_style: (LineCapStyle, LineJoinStyle),
    font: Option<(String, i32, i32)>,
    text_color: [u8; 3],
    text_align: u32,
    /// Between BEGINPATH and the record that paints or discards the path.
    in_path: bool,
}

impl EmfState {
    fn new(default_ext: (i32, i32)) -> Self {
        Self {
            window_org: (0, 0),
            window_ext: default_ext,
            viewport_org: (0, 0),
            viewport_ext: default_ext,
            world: IDENTITY_XFORM,
            current_pt: (0, 0),
            fill_rule: FillRule::Alternate,
            // GDI's defaults: WHITE_BRUSH, BLACK_PEN, black text.
            selected_brush: Some([255, 255, 255]),
            selected_pen: Some(thin_pen([0, 0, 0])),
            line_style: PLAIN_LINE,
            font: None,
            text_color: [0, 0, 0],
            text_align: 0,
            in_path: false,
        }
    }
}

/// Maps a logical point to the form's drawing space: device pixels from the
/// frame's bottom left, which `Mapper::to_unit_box` scales onto the form's
/// 1×1 box. Drawing in the unit box itself would stroke a wide picture's
/// horizontal lines thinner than its vertical ones.
struct Mapper {
    /// The header's frame in device pixels.
    frame: (f64, f64, f64, f64),
}

impl Mapper {
    fn map(&self, state: &EmfState, x: i32, y: i32) -> (f32, f32) {
        self.map_f(state, x as f64, y as f64)
    }

    fn map_f(&self, state: &EmfState, x: f64, y: f64) -> (f32, f32) {
        let m = &state.world;
        let (x, y) = (x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]);
        // logical → device
        let dx = (x - state.window_org.0 as f64) * state.viewport_ext.0 as f64
            / state.window_ext.0 as f64
            + state.viewport_org.0 as f64;
        let dy = (y - state.window_org.1 as f64) * state.viewport_ext.1 as f64
            / state.window_ext.1 as f64
            + state.viewport_org.1 as f64;
        // device → frame pixels with Y flip (PDF is Y-up, EMF is Y-down).
        let (fl, ft, ..) = self.frame;
        let (_, h) = self.size();
        ((dx - fl) as f32, (h - (dy - ft)) as f32)
    }

    /// The frame's width and height in device pixels.
    fn size(&self) -> (f64, f64) {
        let (fl, ft, fr, fb) = self.frame;
        ((fr - fl).max(1.0), (fb - ft).max(1.0))
    }

    fn to_unit_box(&self) -> [f32; 6] {
        let (w, h) = self.size();
        [(1.0 / w) as f32, 0.0, 0.0, (1.0 / h) as f32, 0.0, 0.0]
    }
}

/// One device pixel: GDI's width for a zero-width pen.
const PIXEL: f32 = 1.0;

/// The path Word strokes for a line drawn with a thin cosmetic pen, in frame
/// pixels (Y up). GDI fills the row or column of pixels such a line runs
/// along, and Word draws that: the line moved half a pixel across its
/// direction (down for a level line, right for an upright one) onto the pixel
/// centres, each end pulled in half a pixel and closed with a square cap.
/// potamites_genetic_distance_table: an upright MoveTo/LineTo one pixel long
/// is a zero-length stroke half a pixel right of it at its middle
/// (ProjectingSquareCap, one pixel wide); a level rule's centre is half a
/// pixel under its coordinates and its path half a pixel short at both ends.
/// ponytail: one direction per record, from its first to its last point.
fn thin_line_points(pts: &[(f32, f32)]) -> Vec<(f32, f32)> {
    let half = PIXEL / 2.0;
    let level = match (pts.first(), pts.last()) {
        (Some(a), Some(b)) => (b.0 - a.0).abs() >= (b.1 - a.1).abs(),
        _ => true,
    };
    let across = if level { (0.0, -half) } else { (half, 0.0) };
    let mut out: Vec<(f32, f32)> = pts
        .iter()
        .map(|&(x, y)| (x + across.0, y + across.1))
        .collect();
    let pull = |from: (f32, f32), to: (f32, f32)| {
        let (dx, dy) = (to.0 - from.0, to.1 - from.1);
        let len = dx.hypot(dy);
        if len <= 0.0 {
            return from;
        }
        let t = half.min(len / 2.0) / len;
        (from.0 + dx * t, from.1 + dy * t)
    };
    if let [first, second, ..] = out[..] {
        let n = out.len();
        let (last, before) = (out[n - 1], out[n - 2]);
        out[0] = pull(first, second);
        out[n - 1] = pull(last, before);
    }
    out
}

/// The XFORM that applies `first`, then `then` (XFORMs act on row vectors).
fn xform_concat(first: &[f64; 6], then: &[f64; 6]) -> [f64; 6] {
    let (a, b) = (first, then);
    [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]
}

/// Stock objects (`SelectObject` with the high bit set), [MS-EMF] §2.1.31.
fn stock_object(index: u32) -> Option<EmfObject> {
    let gray = |v: u8| Some([v, v, v]);
    Some(match index {
        0 => EmfObject::Brush(gray(255)),
        1 => EmfObject::Brush(gray(192)),
        2 => EmfObject::Brush(gray(128)),
        3 => EmfObject::Brush(gray(64)),
        4 => EmfObject::Brush(gray(0)),
        5 => EmfObject::Brush(None),
        6 => EmfObject::Pen(Some(thin_pen([255, 255, 255]))),
        7 => EmfObject::Pen(Some(thin_pen([0, 0, 0]))),
        8 => EmfObject::Pen(None),
        // ponytail: stock fonts keep the selected font; no fixture draws with one.
        _ => return None,
    })
}

struct Translator<'a> {
    mapper: Mapper,
    state: EmfState,
    stack: Vec<EmfState>,
    objects: HashMap<u32, EmfObject>,
    content: Content,
    fonts: &'a HashMap<String, FontEntry>,
    /// PDF font name → font object, for the form's resources.
    used_fonts: BTreeMap<String, Ref>,
    /// `a:lum` brightness/contrast, applied to every colour the metafile
    /// sets (Word recolours the rasterised picture; swiss_materials' stamp
    /// is drawn light grey).
    lum: Option<(f32, f32)>,
}

/// Translate an EMF byte stream into a PDF Form XObject. Returns the
/// allocated Ref, or `None` if the input isn't a parseable EMF. Text draws
/// with the fonts `collect_and_register_fonts` registered for it.
pub(super) fn emf_to_form_xobject(
    emf: &[u8],
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    fonts: &HashMap<String, FontEntry>,
    lum: Option<(f32, f32)>,
) -> Option<Ref> {
    let header = parse_header(emf)?;
    let bounds_size = header.bounds_size();
    if bounds_size.0 == 0 || bounds_size.1 == 0 {
        return None;
    }
    let mut t = Translator {
        mapper: Mapper {
            frame: header.frame,
        },
        state: EmfState::new(bounds_size),
        stack: Vec::new(),
        objects: HashMap::new(),
        content: Content::new(),
        fonts,
        used_fonts: BTreeMap::new(),
        lum,
    };
    t.content.transform(t.mapper.to_unit_box());
    for_each_record(emf, |rec| {
        t.record(rec);
        true
    });

    let form_ref = alloc();
    super::canvas::capture_form(
        form_ref,
        [0.0, 0.0, 1.0, 1.0],
        t.content.take_recording(),
        &[],
    );
    let bytes = t.content.finish();
    let mut form = pdf.form_xobject(form_ref, &bytes);
    form.bbox(Rect::new(0.0, 0.0, 1.0, 1.0));
    if !t.used_fonts.is_empty() {
        let mut res = form.resources();
        let mut dict = res.fonts();
        for (name, font_ref) in &t.used_fonts {
            dict.pair(Name(name.as_bytes()), *font_ref);
        }
    }
    drop(form);
    Some(form_ref)
}

impl Translator<'_> {
    fn record(&mut self, rec: &EmfRecord) {
        use EmfRecord::*;
        let lum = self.lum;
        let lum_color = |c: [u8; 3]| -> [u8; 3] {
            let Some((bright, contrast)) = lum else {
                return c;
            };
            let mut c = c;
            super::images::apply_lum(&mut c, bright, contrast);
            c
        };
        let state = &mut self.state;
        match rec {
            Header | Eof | Skip => {}
            SetMapMode | SetBkMode => {} // We honour window/viewport explicitly.
            SetPolyFillMode(rule) => state.fill_rule = *rule,
            SetWindowOrgEx(x, y) => state.window_org = (*x, *y),
            SetWindowExtEx(x, y) => state.window_ext = ((*x).max(1), (*y).max(1)),
            SetViewportOrgEx(x, y) => state.viewport_org = (*x, *y),
            SetViewportExtEx(x, y) => state.viewport_ext = ((*x).max(1), (*y).max(1)),
            SetWorldTransform(m) => state.world = *m,
            ModifyWorldTransform(m, mode) => {
                state.world = match mode {
                    WorldTransformMode::LeftMultiply => xform_concat(m, &state.world),
                    WorldTransformMode::RightMultiply => xform_concat(&state.world, m),
                }
            }
            SetTextColor(c) => state.text_color = lum_color(*c),
            SetTextAlign(a) => state.text_align = *a,
            SaveDc => {
                self.stack.push(state.clone());
                self.content.save_state();
            }
            RestoreDc => {
                if let Some(prev) = self.stack.pop() {
                    *state = prev;
                }
                self.content.restore_state();
            }
            CreateBrushIndirect { handle, color } => {
                let color = color.map(lum_color);
                self.objects.insert(*handle, EmfObject::Brush(color));
            }
            CreatePen {
                handle,
                color,
                width,
                shape,
            } => {
                let pen = color.map(|c| Pen {
                    color: lum_color(c),
                    width: *width,
                    shape: *shape,
                });
                self.objects.insert(*handle, EmfObject::Pen(pen));
            }
            CreateFont {
                handle,
                height,
                escapement,
                bold,
                italic,
                face,
            } => {
                let key = font_key_for(face, *bold, *italic);
                self.objects.insert(
                    *handle,
                    EmfObject::Font {
                        key,
                        height: *height,
                        escapement: *escapement,
                    },
                );
            }
            DeleteObject(handle) => {
                self.objects.remove(handle);
            }
            SelectObject(handle) => {
                let obj = if handle & 0x8000_0000 != 0 {
                    stock_object(handle & 0x7FFF_FFFF)
                } else {
                    self.objects.get(handle).cloned()
                };
                match obj {
                    Some(EmfObject::Brush(c)) => state.selected_brush = c,
                    Some(EmfObject::Pen(p)) => state.selected_pen = p,
                    Some(EmfObject::Font {
                        key,
                        height,
                        escapement,
                    }) => state.font = Some((key, height, escapement)),
                    None => {}
                }
            }
            // PDF path construction has no explicit bracket; segments accumulate until
            // a painting or clipping operator consumes them.
            BeginPath => state.in_path = true,
            EndPath => {}
            MoveToEx(x, y) => {
                if state.in_path {
                    let (u, v) = self.mapper.map(state, *x, *y);
                    self.content.move_to(u, v);
                }
                state.current_pt = (*x, *y);
            }
            LineTo(x, y) => self.line_to(&[(*x, *y)]),
            PolyLineTo16(pts) => {
                let pts: Vec<_> = pts.iter().map(|p| (p.0 as i32, p.1 as i32)).collect();
                self.line_to(&pts);
            }
            PolyBezierTo16(pts) => {
                let pts: Vec<_> = pts.iter().map(|p| (p.0 as i32, p.1 as i32)).collect();
                let open = !state.in_path;
                if open {
                    self.start_at_current();
                }
                self.curves(&pts);
                if let Some(&end) = pts[..pts.len() - pts.len() % 3].last() {
                    self.state.current_pt = end;
                }
                if open {
                    self.stroke();
                }
            }
            Poly { polys, close } => {
                for pts in polys {
                    for (k, &(x, y)) in pts.iter().enumerate() {
                        let (u, v) = self.mapper.map(state, x, y);
                        if k == 0 {
                            self.content.move_to(u, v);
                        } else {
                            self.content.line_to(u, v);
                        }
                    }
                    if *close {
                        self.content.close_path();
                    }
                }
                if !state.in_path {
                    if *close && state.selected_brush.is_some() {
                        let rule = state.fill_rule;
                        self.paint(rule);
                    } else {
                        self.stroke();
                    }
                }
            }
            PolyBezier(pts) => {
                let Some((&(x0, y0), rest)) = pts.split_first() else {
                    return;
                };
                let (u, v) = self.mapper.map(state, x0, y0);
                self.content.move_to(u, v);
                self.curves(rest);
                if !self.state.in_path {
                    self.stroke();
                }
            }
            CloseFigure => {
                self.content.close_path();
            }
            FillPath => {
                state.in_path = false;
                let rule = state.fill_rule;
                self.fill(rule);
            }
            StrokePath => {
                state.in_path = false;
                self.stroke();
            }
            // A PDF path stays open until a painting operator consumes it, so an ignored
            // clip path would merge into the next fill (a logo's clip rectangle came out
            // as a solid black block). Clip with the current fill rule and end the path.
            SelectClipPath => {
                state.in_path = false;
                match state.fill_rule {
                    FillRule::Alternate => self.content.clip_even_odd(),
                    FillRule::Winding => self.content.clip_nonzero(),
                };
                self.content.end_path();
            }
            AbortPath => {
                state.in_path = false;
                self.content.end_path();
            }
            StrokeAndFillPath => {
                state.in_path = false;
                let rule = state.fill_rule;
                self.paint(rule);
            }
            // GDI fills a RECTANGLE nonzero whatever the polygon fill mode says.
            Rectangle(l, t, r, b) => {
                self.rect(*l, *t, *r - *l, *b - *t);
                self.paint(FillRule::Winding);
            }
            PatBlt { x, y, w, h, rop } => {
                let color = match rop {
                    0x00F0_0021 => state.selected_brush,  // PATCOPY
                    0x0000_0042 => Some([0, 0, 0]),       // BLACKNESS
                    0x00FF_0062 => Some([255, 255, 255]), // WHITENESS
                    _ => None,
                };
                if let Some(c) = color {
                    self.rect(*x, *y, *w, *h);
                    fill_rgb(&mut self.content, c);
                    self.content.fill_nonzero();
                }
            }
            ExtTextOut { x, y, text, dx } => self.text(*x, *y, text, dx),
        }
    }

    /// GDI draws LINETO and POLYLINETO outside a path bracket at once with the
    /// current pen (spreadsheet gridlines); inside one they only extend the path.
    fn line_to(&mut self, pts: &[(i32, i32)]) {
        let open = !self.state.in_path;
        if open
            && let Some(pen) = self.state.selected_pen
            && pen.shape.is_none()
            && pen.width <= 1
        {
            self.thin_line(pen, pts);
            return;
        }
        if open {
            self.start_at_current();
        }
        for &(x, y) in pts {
            let (u, v) = self.mapper.map(&self.state, x, y);
            self.content.line_to(u, v);
            self.state.current_pt = (x, y);
        }
        if open {
            self.stroke();
        }
    }

    /// Cubic segments from the path's last point, three points each.
    fn curves(&mut self, pts: &[(i32, i32)]) {
        for triple in pts.chunks_exact(3) {
            let m = |p: (i32, i32)| self.mapper.map(&self.state, p.0, p.1);
            let (c1x, c1y) = m(triple[0]);
            let (c2x, c2y) = m(triple[1]);
            let (ex, ey) = m(triple[2]);
            self.content.cubic_to(c1x, c1y, c2x, c2y, ex, ey);
        }
    }

    /// A line outside a path with a cosmetic pen a pixel wide (`thin_line_points`).
    /// ponytail: lines only; outlines and paths stroked with such a pen keep
    /// their coordinates and PDF's default cap and join, unmeasured.
    fn thin_line(&mut self, pen: Pen, pts: &[(i32, i32)]) {
        let mapped: Vec<(f32, f32)> = std::iter::once(self.state.current_pt)
            .chain(pts.iter().copied())
            .map(|(x, y)| self.mapper.map(&self.state, x, y))
            .collect();
        let path = thin_line_points(&mapped);
        self.content.move_to(path[0].0, path[0].1);
        for &(u, v) in &path[1..] {
            self.content.line_to(u, v);
        }
        if let Some(&last) = pts.last() {
            self.state.current_pt = last;
        }
        self.set_pen(pen);
        let style = (LineCapStyle::ProjectingSquareCap, LineJoinStyle::RoundJoin);
        if style != self.state.line_style {
            self.content.set_line_cap(style.0).set_line_join(style.1);
            self.state.line_style = style;
        }
        self.content.stroke();
    }

    fn start_at_current(&mut self) {
        let (cx, cy) = self.state.current_pt;
        let (u, v) = self.mapper.map(&self.state, cx, cy);
        self.content.move_to(u, v);
    }

    fn rect(&mut self, x: i32, y: i32, w: i32, h: i32) {
        let (u0, v0) = self.mapper.map(&self.state, x, y);
        let (u1, v1) = self.mapper.map(&self.state, x + w, y + h);
        self.content
            .rect(u0.min(u1), v0.min(v1), (u1 - u0).abs(), (v1 - v0).abs());
    }

    /// Fill the current path with the selected brush; the null brush only ends it.
    fn fill(&mut self, rule: FillRule) {
        match self.state.selected_brush {
            Some(c) => {
                fill_rgb(&mut self.content, c);
                match rule {
                    FillRule::Alternate => self.content.fill_even_odd(),
                    FillRule::Winding => self.content.fill_nonzero(),
                };
            }
            None => {
                self.content.end_path();
            }
        }
    }

    /// Paint the current path with the selected brush and pen; with a null
    /// brush only the pen draws.
    fn paint(&mut self, rule: FillRule) {
        match (self.state.selected_brush, self.state.selected_pen) {
            (Some(c), Some(pen)) => {
                fill_rgb(&mut self.content, c);
                self.set_pen(pen);
                match rule {
                    FillRule::Alternate => self.content.fill_even_odd_and_stroke(),
                    FillRule::Winding => self.content.fill_nonzero_and_stroke(),
                };
            }
            (Some(_), None) => self.fill(rule),
            (None, _) => self.stroke(),
        }
    }

    fn set_pen(&mut self, pen: Pen) {
        stroke_rgb(&mut self.content, pen.color);
        let w = if pen.width > 0 {
            stroke_width_in_form(&self.state, &self.mapper, pen.width)
        } else {
            PIXEL
        };
        self.content.set_line_width(w);
        let style = pen.shape.map_or(PLAIN_LINE, |(cap, join)| {
            let cap = match cap {
                PenCap::Round => LineCapStyle::RoundCap,
                PenCap::Square => LineCapStyle::ProjectingSquareCap,
                PenCap::Flat => LineCapStyle::ButtCap,
            };
            let join = match join {
                PenJoin::Round => LineJoinStyle::RoundJoin,
                PenJoin::Bevel => LineJoinStyle::BevelJoin,
                PenJoin::Miter => LineJoinStyle::MiterJoin,
            };
            (cap, join)
        });
        if style != self.state.line_style {
            self.content.set_line_cap(style.0).set_line_join(style.1);
            self.state.line_style = style;
        }
    }

    fn stroke(&mut self) {
        match self.state.selected_pen {
            Some(pen) => {
                self.set_pen(pen);
                self.content.stroke();
            }
            None => {
                self.content.end_path();
            }
        }
    }

    /// EMR_EXTTEXTOUTW: the reference point sits per SETTEXTALIGN (top, baseline or
    /// bottom; left, centre or right) and each glyph advances by its Dx entry.
    // ponytail: no clipping (INTERSECTCLIPRECT/EXTSELECTCLIPRGN), opaque
    // backgrounds, escapement or TA_UPDATECP; add when a fixture needs them.
    fn text(&mut self, x: i32, y: i32, text: &str, dx: &[i32]) {
        let Some((key, height, escapement)) = &self.state.font else {
            return;
        };
        let Some(entry) = self.fonts.get(key) else {
            return;
        };
        let line_ratio = entry
            .plain_line_h_ratio
            .or(entry.line_h_ratio)
            .unwrap_or(1.15);
        let ascent_ratio = entry
            .plain_ascender_ratio
            .or(entry.ascender_ratio)
            .unwrap_or(0.9);
        let em = match *height {
            h if h < 0 => -h as f64,
            h if h > 0 => h as f64 / line_ratio as f64,
            _ => return,
        };
        let chars: Vec<char> = text.chars().collect();
        let advances: Vec<f64> = if dx.len() >= chars.len() {
            dx.iter().map(|&d| d as f64).collect()
        } else {
            chars
                .iter()
                .map(|&c| entry.char_width_1000(c) as f64 * em / 1000.0)
                .collect()
        };
        let width: f64 = advances.iter().take(chars.len()).sum();
        let align = self.state.text_align;
        let along = match align & 6 {
            2 => -width,       // TA_RIGHT
            6 => -width / 2.0, // TA_CENTER
            _ => 0.0,
        };
        let down = match align & 24 {
            24 => 0.0,                                     // TA_BASELINE
            8 => -(line_ratio - ascent_ratio) as f64 * em, // TA_BOTTOM
            _ => ascent_ratio as f64 * em,                 // TA_TOP
        };
        // The escapement turns the text counter-clockwise; logical y runs down.
        let (sin, cos) = (*escapement as f64 / 10.0).to_radians().sin_cos();
        let x0 = x as f64 + along * cos + down * sin;
        let baseline = y as f64 - along * sin + down * cos;
        let (u, v) = self.mapper.map_f(&self.state, x0, baseline);
        let (u1, _) = self.mapper.map_f(&self.state, x0 + 1.0, baseline);
        let (_, v1) = self.mapper.map_f(&self.state, x0, baseline + 1.0);
        let (sx, sy) = (u1 - u, v - v1);
        let (sin, cos) = (sin as f32, cos as f32);

        self.used_fonts
            .insert(entry.pdf_name.clone(), entry.font_ref);
        let c = &mut self.content;
        c.begin_text();
        c.set_font(Name(entry.pdf_name.as_bytes()), 1.0);
        fill_rgb(c, self.state.text_color);
        let (ex, ey) = (sx * em as f32, sy * em as f32);
        c.set_text_matrix([ex * cos, ex * sin, -ey * sin, ey * cos, u, v]);
        let mut items = Vec::with_capacity(chars.len() * 2);
        let mut buf = [0u8; 4];
        for (i, &ch) in chars.iter().enumerate() {
            items.push(TjItem::Text(entry.encode(ch.encode_utf8(&mut buf))));
            if i + 1 < chars.len() {
                // TJ subtracts thousandths of the em from the glyph's own advance.
                let adjust = entry.char_width_1000(ch) as f64 - advances[i] * 1000.0 / em;
                if adjust.abs() > 0.01 {
                    items.push(TjItem::Adjust(adjust as f32));
                }
            }
        }
        c.show_positioned(&items);
        c.end_text();
    }
}

/// EMF pen widths are in logical units; the emitted line-width operator runs
/// in the form's pixel space. Convert via the logical→device mapping at the
/// origin and at (w, 0), then take the horizontal delta as a rough scalar.
fn stroke_width_in_form(state: &EmfState, mapper: &Mapper, w: i32) -> f32 {
    let (u0, _) = mapper.map(state, 0, 0);
    let (u1, _) = mapper.map(state, w, 0);
    (u1 - u0).abs().max(0.0005 * mapper.size().0 as f32)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn thin_pen_lines_sit_on_the_pixels_they_fill() {
        // Upright and one pixel long: a dot at the pixel's centre.
        assert_eq!(
            thin_line_points(&[(0.0, 10.0), (0.0, 9.0)]),
            [(0.5, 9.5), (0.5, 9.5)]
        );
        // A level rule: half a pixel down, half a pixel in at both ends.
        assert_eq!(
            thin_line_points(&[(2.0, 10.0), (12.0, 10.0)]),
            [(2.5, 9.5), (11.5, 9.5)]
        );
        // Inner corners only move with the rest.
        assert_eq!(
            thin_line_points(&[(0.0, 10.0), (10.0, 10.0), (10.0, 0.0)]),
            [(0.5, 9.5), (10.0, 9.5), (10.0, 0.0)]
        );
    }

    #[test]
    fn a_world_transform_maps_points_before_the_window() {
        let mapper = Mapper {
            frame: (0.0, 0.0, 100.0, 50.0),
        };
        let mut state = EmfState::new((100, 50));
        assert_eq!(mapper.map(&state, 50, 20), (50.0, 30.0));
        assert_eq!(mapper.to_unit_box(), [0.01, 0.0, 0.0, 0.02, 0.0, 0.0]);
        // Sixteenths of a pixel, as Visio writes its shapes.
        let sixteenth = [0.0625, 0.0, 0.0, 0.0625, 0.0, 0.0];
        state.world = xform_concat(&sixteenth, &state.world);
        assert_eq!(mapper.map(&state, 800, 320), (50.0, 30.0));
        assert_eq!(stroke_width_in_form(&state, &mapper, 16), 1.0);
        // The inverse scale joined on the left restores the identity.
        let back = [16.0, 0.0, 0.0, 16.0, 0.0, 0.0];
        assert_eq!(xform_concat(&back, &state.world), IDENTITY_XFORM);
    }

    #[test]
    fn xforms_join_in_the_order_given() {
        let shift = [1.0, 0.0, 0.0, 1.0, 10.0, 0.0];
        let double = [2.0, 0.0, 0.0, 2.0, 0.0, 0.0];
        assert_eq!(xform_concat(&shift, &double)[4], 20.0);
        assert_eq!(xform_concat(&double, &shift)[4], 10.0);
    }
}
