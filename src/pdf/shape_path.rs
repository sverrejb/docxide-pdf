//! Preset and custom shape outlines as PDF paths, and pictures clipped to them.

use super::canvas::Content;

use crate::geometry::{self, ResolvedCommand};
use crate::model::ShapeGeometry;

use super::color;

pub(super) fn draw_shape_path(
    content: &mut Content,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    shape: &ShapeGeometry,
) {
    match evaluate_shape_geometry(shape, w as f64, h as f64) {
        Some(eval) => {
            for path in &eval.paths {
                emit_path_commands(content, x, y, path);
            }
        }
        None => {
            content.rect(x, y, w, h);
        }
    }
}

/// The shape's filled outline as closed polygons in points from its
/// bottom-left corner, curves flattened.
pub(super) fn shape_polygons(shape: &ShapeGeometry, w: f32, h: f32) -> Vec<Vec<(f32, f32)>> {
    let Some(eval) = evaluate_shape_geometry(shape, w as f64, h as f64) else {
        return vec![vec![(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)]];
    };
    let any_filled = eval
        .paths
        .iter()
        .any(|p| p.fill != geometry::PathFill::None);
    let mut flat = Flatten::new(16, |x, y| (x, y));
    for path in eval
        .paths
        .iter()
        .filter(|p| !any_filled || p.fill != geometry::PathFill::None)
    {
        for cmd in &path.commands {
            match *cmd {
                ResolvedCommand::MoveTo(x, y) => flat.move_to(x, y),
                ResolvedCommand::LineTo(x, y) => flat.line_to(x, y),
                ResolvedCommand::CubicTo {
                    x1,
                    y1,
                    x2,
                    y2,
                    x,
                    y,
                } => flat.curve_to(x1, y1, x2, y2, x, y),
                ResolvedCommand::Close => flat.close(),
            }
        }
    }
    let mut polygons = flat.polygons;
    polygons.retain(|p| p.len() > 2);
    polygons
}

/// Outlines flattened to closed polygons through `at`, each curve in
/// `chords` straight pieces: an effect raster's curves span a few pixels.
/// Curves are evaluated in f64 from the pen as stored (f32).
pub(super) struct Flatten<F> {
    at: F,
    chords: usize,
    pub(super) polygons: Vec<Vec<(f32, f32)>>,
    /// The current point and the subpath's start, before `at`.
    pen: (f32, f32),
    start: (f32, f32),
}

impl<F: Fn(f32, f32) -> (f32, f32)> Flatten<F> {
    pub(super) fn new(chords: usize, at: F) -> Self {
        Flatten {
            at,
            chords,
            polygons: Vec::new(),
            pen: (0.0, 0.0),
            start: (0.0, 0.0),
        }
    }

    pub(super) fn move_to(&mut self, x: f64, y: f64) {
        self.polygons.push(Vec::new());
        self.start = (x as f32, y as f32);
        self.point(x, y);
    }

    pub(super) fn line_to(&mut self, x: f64, y: f64) {
        self.point(x, y);
    }

    pub(super) fn quad_to(&mut self, x1: f64, y1: f64, x: f64, y: f64) {
        let (x0, y0) = (self.pen.0 as f64, self.pen.1 as f64);
        for i in 1..=self.chords {
            let t = i as f64 / self.chords as f64;
            let u = 1.0 - t;
            self.point(
                u * u * x0 + 2.0 * u * t * x1 + t * t * x,
                u * u * y0 + 2.0 * u * t * y1 + t * t * y,
            );
        }
    }

    pub(super) fn curve_to(&mut self, x1: f64, y1: f64, x2: f64, y2: f64, x: f64, y: f64) {
        let (x0, y0) = (self.pen.0 as f64, self.pen.1 as f64);
        for i in 1..=self.chords {
            let t = i as f64 / self.chords as f64;
            let u = 1.0 - t;
            let (a, b, c, d) = (u * u * u, 3.0 * u * u * t, 3.0 * u * t * t, t * t * t);
            self.point(
                a * x0 + b * x1 + c * x2 + d * x,
                a * y0 + b * y1 + c * y2 + d * y,
            );
        }
    }

    /// Polygons close themselves; the pen returns to the start.
    pub(super) fn close(&mut self) {
        self.pen = self.start;
    }

    fn point(&mut self, x: f64, y: f64) {
        self.pen = (x as f32, y as f32);
        let p = (self.at)(self.pen.0, self.pen.1);
        if let Some(poly) = self.polygons.last_mut() {
            poly.push(p);
        }
    }
}

/// Evaluate a preset shape's text rectangle — the region Word lays text out
/// within, which for shapes like arrows, triangles, and pentagons is smaller
/// than the bounding box (e.g. an arrow's text sits in its rectangular body,
/// not over the arrowhead). Returns `(x_from_left, y_from_bottom, w, h)` in
/// points, or None for custom geometry / shapes without a defined text rect.
pub(super) fn shape_text_rect(
    shape: &ShapeGeometry,
    w: f32,
    h: f32,
) -> Option<(f32, f32, f32, f32)> {
    let eval = evaluate_shape_geometry(shape, w as f64, h as f64)?;
    let (l, b, rw, rh) = eval.text_rect?;
    Some((l as f32, b as f32, rw as f32, rh as f32))
}

fn evaluate_shape_geometry(
    shape: &ShapeGeometry,
    w: f64,
    h: f64,
) -> Option<geometry::EvaluatedShape> {
    if let Some(ref custom) = shape.custom {
        Some(geometry::evaluate_custom(custom, w, h, &shape.adjustments))
    } else if let Some(ref preset) = shape.preset {
        geometry::evaluate_preset(preset, w, h, &shape.adjustments)
    } else {
        None
    }
}

fn emit_path_commands(content: &mut Content, x: f32, y: f32, path: &geometry::EvaluatedPath) {
    for cmd in &path.commands {
        match *cmd {
            ResolvedCommand::MoveTo(px, py) => {
                content.move_to(x + px as f32, y + py as f32);
            }
            ResolvedCommand::LineTo(px, py) => {
                content.line_to(x + px as f32, y + py as f32);
            }
            ResolvedCommand::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x: px,
                y: py,
            } => {
                content.cubic_to(
                    x + x1 as f32,
                    y + y1 as f32,
                    x + x2 as f32,
                    y + y2 as f32,
                    x + px as f32,
                    y + py as f32,
                );
            }
            ResolvedCommand::Close => {
                content.close_path();
            }
        }
    }
}

/// Emit a shape's path for STROKING, honoring each subpath's OOXML `stroke`
/// flag. Shapes such as braces, brackets, arcs and callouts define a closed
/// fill-only subpath plus an open stroke-only subpath; stroking the fill
/// subpath too would draw a spurious closing segment (e.g. a vertical line
/// across the open side of a "{" brace). When no subpath is explicitly
/// strokable, all subpaths are emitted, preserving behavior for single-path
/// shapes whose definitions don't set the flag.
pub(super) fn draw_shape_stroke_path(
    content: &mut Content,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    shape: &ShapeGeometry,
) {
    match evaluate_shape_geometry(shape, w as f64, h as f64) {
        Some(eval) => {
            let any_strokable = eval.paths.iter().any(|p| p.stroke);
            for path in &eval.paths {
                if any_strokable && !path.stroke {
                    continue;
                }
                emit_path_commands(content, x, y, path);
            }
        }
        None => {
            content.rect(x, y, w, h);
        }
    }
}

pub(super) fn render_image_with_clip(
    content: &mut Content,
    pdf_name: &str,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    clip: Option<&ShapeGeometry>,
) {
    content.save_state();
    if let Some(geom) = clip {
        draw_shape_path(content, x, y, w, h, geom);
        content.clip_nonzero();
        content.end_path();
    }
    content.transform([w, 0.0, 0.0, h, x, y]);
    content.x_object(pdf_writer::Name(pdf_name.as_bytes()));
    content.restore_state();
}

pub(super) fn stroke_image_border(
    content: &mut Content,
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    stroke_color: [u8; 3],
    stroke_width: f32,
    clip: Option<&ShapeGeometry>,
) {
    content.save_state();
    color::stroke_rgb(content, stroke_color);
    content.set_line_width(stroke_width);
    if let Some(geom) = clip {
        draw_shape_path(content, x, y, w, h, geom);
    } else {
        content.rect(x, y, w, h);
    }
    content.stroke();
    content.restore_state();
}
