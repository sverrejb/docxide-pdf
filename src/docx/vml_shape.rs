//! VML shapes: text boxes, preset outlines, lines and their style strings.

use std::io::Read;

use crate::model::{
    ConnectorShape, ConnectorType, HRelativeFrom, HorizontalPosition, ShapeFill, ShapeGeometry,
    TextDirection, Textbox, VRelativeFrom, VerticalPosition, WrapType,
};

use super::images::{extent_dimensions, place_anchored};
use super::textbox::{TxbxContent, parse_textbox_from_wsp, parse_txbx_content};
use super::vml_object::{vml_frame_fill_image, vml_off, vml_z_order};
use super::{MC_NS_TOP, OFFICE_NS, ParseContext, VML_NS, WML_NS, WPD_NS, parse_pt};

pub(super) struct VmlBoxStyle {
    pub(super) width: f32,
    pub(super) height: f32,
    pub(super) margin_left: f32,
    pub(super) margin_top: f32,
    pub(super) h_relative: HRelativeFrom,
    pub(super) v_relative: VRelativeFrom,
    /// Raw VML z-index; `vml_z_order` turns it into the layer and stacking order.
    pub(super) z_index: i64,
    /// `mso-position-horizontal:center` / `mso-position-vertical:center`.
    pub(super) h_center: bool,
    pub(super) v_center: bool,
    /// `rotation:` in degrees, clockwise.
    pub(super) rotation_deg: f32,
}

/// Parse a VML shape `style` attribute (semicolon-separated `key:val`) into box
/// geometry: dimensions/margins in points and the position-relative anchors.
pub(super) fn parse_vml_box_style(style_str: &str) -> VmlBoxStyle {
    let mut s = VmlBoxStyle {
        width: 0.0,
        height: 0.0,
        margin_left: 0.0,
        margin_top: 0.0,
        h_relative: HRelativeFrom::Column,
        v_relative: VRelativeFrom::Paragraph,
        z_index: 0,
        h_center: false,
        v_center: false,
        rotation_deg: 0.0,
    };
    for part in style_str.split(';') {
        if let Some((key, val)) = part.trim().split_once(':') {
            let val = val.trim();
            match key.trim() {
                "width" => s.width = parse_pt(val).unwrap_or(0.0),
                "height" => s.height = parse_pt(val).unwrap_or(0.0),
                "margin-left" => s.margin_left = parse_pt(val).unwrap_or(0.0),
                "margin-top" => s.margin_top = parse_pt(val).unwrap_or(0.0),
                "z-index" => s.z_index = val.parse().unwrap_or(0),
                "rotation" => {
                    s.rotation_deg = val.trim_end_matches("deg").parse().unwrap_or(0.0);
                }
                "mso-position-horizontal" => s.h_center = val == "center",
                "mso-position-vertical" => s.v_center = val == "center",
                "mso-position-horizontal-relative" => {
                    s.h_relative = match val {
                        "page" => HRelativeFrom::Page,
                        "margin" => HRelativeFrom::Margin,
                        "left-margin-area" => HRelativeFrom::LeftMargin,
                        "right-margin-area" => HRelativeFrom::RightMargin,
                        "inner-margin-area" => HRelativeFrom::InsideMargin,
                        "outer-margin-area" => HRelativeFrom::OutsideMargin,
                        _ => HRelativeFrom::Column,
                    };
                }
                "mso-position-vertical-relative" => {
                    s.v_relative = match val {
                        "page" => VRelativeFrom::Page,
                        "margin" => VRelativeFrom::Margin,
                        "top-margin-area" => VRelativeFrom::TopMargin,
                        "bottom-margin-area" => VRelativeFrom::BottomMargin,
                        _ => VRelativeFrom::Paragraph,
                    };
                }
                _ => {}
            }
        }
    }
    s
}

/// Parse a VML color value: `#RRGGBB`, a named color, or a theme token like
/// `white [3212]` (the `[idx]` suffix is the resolved theme color we ignore in
/// favor of the spelled-out name). Returns None for unrecognized values so the
/// caller can fall back to a default.
pub(super) fn parse_vml_color(val: &str) -> Option<[u8; 3]> {
    let val = val.trim().split('[').next().unwrap_or("").trim();
    if let Some(hex) = val.strip_prefix('#') {
        if hex.len() == 6 {
            return super::parse_hex_color(hex);
        }
        if hex.len() == 3 {
            let expand = |c: &str| u8::from_str_radix(&c.repeat(2), 16).ok();
            return Some([
                expand(&hex[0..1])?,
                expand(&hex[1..2])?,
                expand(&hex[2..3])?,
            ]);
        }
        return None;
    }
    match val.to_ascii_lowercase().as_str() {
        "black" => Some([0, 0, 0]),
        "white" => Some([255, 255, 255]),
        "red" => Some([255, 0, 0]),
        "green" => Some([0, 128, 0]),
        "blue" => Some([0, 0, 255]),
        "yellow" => Some([255, 255, 0]),
        "gray" | "grey" => Some([128, 128, 128]),
        "silver" => Some([192, 192, 192]),
        _ => None,
    }
}

/// Map a VML shape type code (`o:spt`, also encoded as the `t<N>` suffix of a
/// shapetype id like `#_x0000_t87`) to a DrawingML preset geometry name for the
/// stroke-only shapes we can render. Only the brace/bracket family is mapped —
/// these are the common stroke-only VML presets that carry no textbox.
fn vml_spt_to_preset(spt: u32) -> Option<&'static str> {
    match spt {
        85 => Some("leftBracket"),
        86 => Some("rightBracket"),
        87 => Some("leftBrace"),
        88 => Some("rightBrace"),
        _ => None,
    }
}

/// Resolve a VML shape's preset geometry from its `o:spt` attribute or its
/// `type="#_x0000_t<N>"` reference.
fn vml_shape_preset(shape: roxmltree::Node) -> Option<&'static str> {
    vml_spt_to_preset(vml_spt(shape)?)
}

fn vml_spt(shape: roxmltree::Node) -> Option<u32> {
    shape
        .attribute((OFFICE_NS, "spt"))
        .and_then(|v| v.trim().parse::<f64>().ok().map(|f| f as u32))
        .or_else(|| {
            shape
                .attribute("type")
                .and_then(|t| t.rsplit_once('t'))
                .and_then(|(_, n)| n.parse::<u32>().ok())
        })
}

/// The DrawingML preset a `v:rect`, `v:oval` or `v:roundrect` element draws.
pub(super) fn vml_element_preset(name: &str) -> Option<&'static str> {
    match name {
        "rect" => Some("rect"),
        "roundrect" => Some("roundRect"),
        "oval" => Some("ellipse"),
        _ => None,
    }
}

/// A VML element that is a shape of its own: `v:shape` or one of the
/// elements `vml_element_preset` names.
pub(super) fn is_vml_shape_element(node: roxmltree::Node) -> bool {
    node.tag_name().namespace() == Some(VML_NS)
        && matches!(
            node.tag_name().name(),
            "shape" | "rect" | "oval" | "roundrect"
        )
}

/// Build a paragraph-less stroked textbox for a VML preset shape that has no
/// textbox/textpath (e.g. a curly brace). Returns None for unrecognized presets
/// without a path of their own, so such shapes remain dropped rather than
/// rendered as a stray rectangle.
fn parse_vml_geometry_shape(shape: roxmltree::Node) -> Option<Textbox> {
    // A plain v:rect / v:oval / v:roundrect names its geometry by element.
    let element_preset = vml_element_preset(shape.tag_name().name());
    let spt_preset = vml_shape_preset(shape);
    let Some(preset) = spt_preset.or(element_preset) else {
        // A freeform shape draws its own path outside a group as inside one.
        // italian_school_exit_authorization's signature rules are one
        // `o:spt="100"` shape, path "m5632,-1113r1653,m7288,-1113r2290,e"
        // over coordsize 3947,0 in a 197.35pt box 281.6pt from the page's
        // left: Word's PDF strokes 281.6–364.25 and 364.4–478.9pt.
        if shape
            .children()
            .any(|n| n.has_tag_name((VML_NS, "imagedata")))
        {
            return None;
        }
        return vml_placed_shape(shape, super::group::vml_path_shape(shape)?);
    };

    // VML fills white by default; only a written fillcolor is drawn
    // (ponytail: the implicit white fill would cover text we place behind).
    // A page-wide v:rect filled #2c3e50 behind a book cover's white title.
    let fill = (!vml_off(shape.attribute("filled")))
        .then(|| shape.attribute("fillcolor").and_then(parse_vml_color))
        .flatten()
        .map(ShapeFill::Solid);
    // A shape named only by its element draws the default black outline
    // only when the stroke is written out, like the fill.
    let stroked = !vml_off(shape.attribute("stroked"))
        && (spt_preset.is_some()
            || shape.attribute("stroked").is_some()
            || shape.attribute("strokecolor").is_some());
    if !stroked && fill.is_none() {
        return None;
    }
    let (stroke_color, stroke_width) = vml_stroke(shape);
    let drawn = Textbox {
        shape_type: ShapeGeometry {
            preset: Some(preset.to_string()),
            adjustments: Vec::new(),
            custom: None,
        },
        stroke_color: stroked.then_some(stroke_color),
        stroke_width,
        stroke_compound: vml_compound(shape),
        fill,
        ..Textbox::default()
    };
    vml_placed_shape(shape, drawn)
}

/// The text-less shape `drawn` in the box `shape`'s own style places.
fn vml_placed_shape(shape: roxmltree::Node, drawn: Textbox) -> Option<Textbox> {
    let VmlBoxStyle {
        width,
        height,
        margin_left,
        margin_top,
        h_relative,
        v_relative,
        z_index,
        ..
    } = parse_vml_box_style(shape.attribute("style").unwrap_or(""));
    let (behind_doc, z_index) = vml_z_order(z_index);
    if width <= 0.0 || height <= 0.0 {
        return None;
    }

    Some(Textbox {
        width_pt: width,
        height_pt: height,
        h_position: HorizontalPosition::Offset(margin_left),
        h_relative_from: h_relative,
        v_offset_pt: margin_top,
        v_position: VerticalPosition::Offset(margin_top),
        v_relative_from: v_relative,
        behind_doc,
        z_index,
        no_text_wrap: true,
        ..drawn
    })
}

/// VML textboxes have an opaque white solid fill unless explicitly disabled.
pub(super) fn parse_vml_textbox_fill(shape: roxmltree::Node) -> Option<ShapeFill> {
    let fill = shape.children().find(|n| n.has_tag_name((VML_NS, "fill")));
    if vml_off(shape.attribute("filled")) || fill.is_some_and(|n| vml_off(n.attribute("on"))) {
        return None;
    }
    // Other VML fill types need their own renderer, not an opaque approximation.
    if fill.is_some_and(|n| n.attribute("type").is_some_and(|t| t != "solid")) {
        return None;
    }
    let color = shape
        .attribute("fillcolor")
        .or_else(|| fill.and_then(|n| n.attribute("color")))
        .and_then(parse_vml_color)
        .unwrap_or([255, 255, 255]);
    Some(ShapeFill::Solid(color))
}

/// Stroke-only legacy line shapes are connectors, including zero-height
/// horizontal rules. Do not turn unrelated VML presets into rectangles.
pub(super) fn parse_connector_from_vml(pict: roxmltree::Node) -> Option<ConnectorShape> {
    let shape = pict
        .children()
        .find(|n| n.has_tag_name((VML_NS, "shape")))?;
    let mut line = parse_vml_line(shape)?;
    let style = shape.attribute("style").unwrap_or("");
    if vml_style_prop(style, "visibility") == Some("hidden") {
        return None;
    }
    let b = parse_vml_box_style(style);
    if !b.width.is_finite()
        || !b.height.is_finite()
        || b.width < 0.0
        || b.height < 0.0
        || (b.width == 0.0 && b.height == 0.0)
    {
        return None;
    }
    (line.behind_doc, line.z_index) = vml_z_order(b.z_index);
    line.h_position = HorizontalPosition::Offset(b.margin_left);
    line.h_relative_from = b.h_relative;
    line.v_position = VerticalPosition::Offset(b.margin_top);
    line.v_relative_from = b.v_relative;
    line.width = b.width;
    line.height = b.height;
    Some(line)
}

/// A VML shape's `v:stroke@linestyle`.
pub(super) fn vml_compound(shape: roxmltree::Node) -> crate::model::CompoundLine {
    shape
        .children()
        .find(|n| n.has_tag_name((VML_NS, "stroke")))
        .and_then(|s| s.attribute("linestyle"))
        .map_or_else(Default::default, crate::model::CompoundLine::from_vml)
}

/// A VML shape's outline colour and width, black 0.75pt unless written out.
pub(super) fn vml_stroke(shape: roxmltree::Node) -> ([u8; 3], f32) {
    let color = shape.attribute("strokecolor").and_then(parse_vml_color);
    let width = shape
        .attribute("strokeweight")
        .and_then(parse_pt)
        .filter(|w| *w > 0.0);
    (color.unwrap_or([0, 0, 0]), width.unwrap_or(0.75))
}

/// A stroked VML line (`o:spt` 32) with zeroed position and size; the caller
/// supplies the placement.
pub(super) fn parse_vml_line(shape: roxmltree::Node) -> Option<ConnectorShape> {
    if vml_spt(shape) != Some(32) || vml_off(shape.attribute("stroked")) {
        return None;
    }
    let flip = vml_style_prop(shape.attribute("style").unwrap_or(""), "flip").unwrap_or("");
    let (stroke_color, stroke_width) = vml_stroke(shape);
    Some(ConnectorShape {
        behind_doc: false,
        h_position: HorizontalPosition::Offset(0.0),
        h_relative_from: HRelativeFrom::default(),
        v_position: VerticalPosition::Offset(0.0),
        v_relative_from: VRelativeFrom::default(),
        width: 0.0,
        height: 0.0,
        stroke_color,
        stroke_width: if stroke_width.is_finite() {
            stroke_width
        } else {
            0.75
        },
        stroke_compound: vml_compound(shape),
        connector_type: ConnectorType::Line {
            flip_h: flip.contains('x'),
            flip_v: flip.contains('y'),
        },
        head_end: Default::default(),
        tail_end: Default::default(),
        z_index: 0,
        v_from_line: false,
        on_line: false,
    })
}

pub(super) fn vml_style_prop<'a>(style: &'a str, key: &str) -> Option<&'a str> {
    style
        .split(';')
        .filter_map(|p| p.trim().split_once(':'))
        .find_map(|(k, v)| (k.trim() == key).then_some(v.trim()))
}

/// Whether a VML shape or group stands in the text flow. Without
/// `position:absolute` it is static: it sits where its run stands and its
/// offsets do not count (ISO 29500-1 L.5.2.2.2). Word writes such a shape with
/// `mso-position-horizontal-relative:char` and `-vertical-relative:line`.
pub(super) fn vml_in_line(style: &str) -> bool {
    !matches!(
        vml_style_prop(style, "position"),
        Some("absolute" | "relative")
    )
}

/// A shape in the text flow takes its extent on the line, like an inline
/// DrawingML text box.
pub(super) fn in_line(tb: Textbox) -> Textbox {
    Textbox {
        h_position: HorizontalPosition::Offset(0.0),
        h_relative_from: HRelativeFrom::Column,
        v_offset_pt: 0.0,
        v_position: VerticalPosition::Offset(0.0),
        v_relative_from: VRelativeFrom::Paragraph,
        wrap_type: WrapType::TopAndBottom,
        behind_doc: false,
        on_line: true,
        ..tb
    }
}

pub(super) fn parse_textbox_from_vml<R: Read + std::io::Seek>(
    pict_node: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Option<Textbox> {
    let shape = pict_node.children().find(|n| {
        n.tag_name().namespace() == Some(VML_NS) && matches!(n.tag_name().name(), "shape" | "rect")
    })?;
    let tb = vml_shape_textbox(shape, ctx)?;
    Some(if vml_in_line(shape.attribute("style").unwrap_or("")) {
        in_line(tb)
    } else {
        tb
    })
}

/// A VML shape's text box, WordArt or preset geometry, placed by its own style.
pub(super) fn vml_shape_textbox<R: Read + std::io::Seek>(
    shape: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Option<Textbox> {
    // VML WordArt uses v:textpath instead of v:textbox
    let Some(textbox_node) = shape
        .children()
        .find(|n| n.has_tag_name((VML_NS, "textbox")))
    else {
        if let Some(tp) = shape
            .children()
            .find(|n| n.has_tag_name((VML_NS, "textpath")))
        {
            let default_font = &ctx.styles.defaults.font_name;
            return super::wordart::parse_vml_wordart(shape, tp, default_font);
        }
        // Stroke-only VML preset shapes (e.g. a curly brace, o:spt 87) have
        // neither a textbox nor a textpath. They were previously dropped
        // entirely (annotation #174 — the blue "{" wrapping the paragraphs).
        // Build a paragraph-less stroked shape from the preset geometry.
        return parse_vml_geometry_shape(shape);
    };
    let txbx_content = textbox_node
        .children()
        .find(|n| n.has_tag_name((WML_NS, "txbxContent")))?;

    let style_str = shape.attribute("style").unwrap_or("");
    let VmlBoxStyle {
        width,
        height,
        margin_left,
        margin_top,
        h_relative,
        v_relative,
        z_index,
        ..
    } = parse_vml_box_style(style_str);
    let (behind_doc, z_index) = vml_z_order(z_index);

    // VML shapes are stroked by default (black, 0.75pt) unless stroked="f".
    // Word renders this border, so honor it — previously every VML textbox was
    // forced borderless, dropping e.g. the "Nota Bene" box outline.
    let stroked = !vml_off(shape.attribute("stroked"));
    let (stroke_color, stroke_width) = if stroked {
        let (color, width) = vml_stroke(shape);
        (Some(color), width)
    } else {
        (None, 0.0)
    };

    let TxbxContent { paragraphs, tables } = parse_txbx_content(txbx_content, ctx);
    if paragraphs.is_empty() {
        return None;
    }
    // As a DrawingML box's, the text sits half the outline width further in
    // (shape-outline-compound: 1.5pt for a 3pt and 4pt for an 8pt outline).
    // VML's default 0.75pt outline counts too: pendulum_mechanics' pictures in
    // boxes without a strokeweight sit 0.4pt right of the bare inset.
    let outline_inset = ((stroke_width as f64 * 12700.0).round() as i64 / 2) as f32 / 12700.0;
    let inset = vml_inset(textbox_node).map(|i| i + outline_inset);
    let style = textbox_node.attribute("style").unwrap_or("");
    let text_direction = match (
        vml_style_prop(style, "layout-flow"),
        vml_style_prop(style, "mso-layout-flow-alt"),
    ) {
        (Some("vertical"), Some("bottom-to-top")) => TextDirection::BtLr,
        (Some("vertical"), _) => TextDirection::TbRl,
        _ => TextDirection::LrTb,
    };
    Some(Textbox {
        paragraphs,
        tables,
        text_direction,
        width_pt: width,
        height_pt: height,
        h_position: HorizontalPosition::Offset(margin_left),
        h_relative_from: h_relative,
        v_offset_pt: margin_top,
        v_position: VerticalPosition::Offset(margin_top),
        v_relative_from: v_relative,
        stroke_color,
        stroke_width,
        stroke_compound: vml_compound(shape),
        behind_doc,
        z_index,
        shape_type: vml_shapetype_geometry(shape).map_or_else(ShapeGeometry::default, |custom| {
            ShapeGeometry {
                preset: None,
                adjustments: Vec::new(),
                custom: Some(custom),
            }
        }),
        fill: parse_vml_textbox_fill(shape),
        picture_fill: vml_frame_fill_image(shape, ctx, width, height),
        margin_left: inset[0],
        margin_top: inset[1],
        margin_right: inset[2],
        margin_bottom: inset[3],
        ..Textbox::default()
    })
}

/// `v:textbox@inset` (left, top, right, bottom); an omitted or empty side
/// keeps VML's default 0.1in / 0.05in.
fn vml_inset(textbox: roxmltree::Node) -> [f32; 4] {
    let mut inset = [7.2, 3.6, 7.2, 3.6];
    if let Some(v) = textbox.attribute("inset") {
        for (side, s) in inset.iter_mut().zip(v.split(',')) {
            if let Some(pt) = parse_pt(s).filter(|_| !s.trim().is_empty()) {
                *side = pt;
            }
        }
    }
    inset
}

/// A VML `path` in the shape's coordinate space (`coordorigin`, `coordsize`)
/// as one custom-geometry path. VML path commands: m/l/c absolute, t/r/v
/// relative, x close, e end, nf/ns no fill/stroke; a missing value is 0 and
/// extra values repeat the command. None for the arc and quadrant commands.
/// A value may name a formula (`@n`) or an adjustment (`#n`) of the shape's
/// type: it becomes the guide `vml_shapetype_geometry` defines, in absolute
/// commands of a path without an origin only.
pub(super) fn parse_vml_path(
    path: &str,
    origin: (f32, f32),
    size: (f32, f32),
) -> Option<crate::model::CustomGeometry> {
    use crate::model::{CustomPathCommand as C, CustomPathDef};
    let bytes = path.as_bytes();
    let mut i = 0;
    // None after a point a guide places: a relative command cannot follow it.
    let mut current = Some((0.0f32, 0.0f32));
    let (mut fill, mut stroke) = (true, true);
    let mut commands = Vec::new();
    while i < bytes.len() {
        let c = bytes[i];
        if !c.is_ascii_alphabetic() {
            i += 1;
            continue;
        }
        let start = i;
        // The arc, quadrant and h-commands start with letters no one-letter
        // command uses, so they fail below without being read whole.
        let two = path.get(i..i + 2).filter(|s| matches!(*s, "nf" | "ns"));
        i += two.map_or(1, str::len);
        let cmd = &path[start..i];
        let params_end = path[i..]
            .find(|ch: char| ch.is_ascii_alphabetic())
            .map_or(path.len(), |n| i + n);
        let raw = &path[i..params_end];
        i = params_end;
        let arity = match cmd {
            "x" => {
                commands.push(C::Close);
                continue;
            }
            "e" => continue,
            "nf" => {
                fill = false;
                continue;
            }
            "ns" => {
                stroke = false;
                continue;
            }
            "m" | "l" | "t" | "r" => 2,
            "c" | "v" => 6,
            _ => return None,
        };
        // A reference starts a value of its own without a comma ("m@28@0").
        let mut values = String::with_capacity(raw.len() + 8);
        for ch in raw.chars() {
            if matches!(ch, '@' | '#') && !values.is_empty() && !values.ends_with(',') {
                values.push(',');
            }
            values.push(ch);
        }
        let params: Vec<&str> = if values.trim().is_empty() {
            Vec::new()
        } else {
            values.split(',').map(str::trim).collect()
        };
        let rel = matches!(cmd, "t" | "r" | "v");
        for p in params.chunks(arity) {
            let (bx, by) = if rel { current? } else { (0.0, 0.0) };
            // The value as the path names it, and its number when it has one.
            let coord = |k: usize, base: f32, origin: f32| {
                let token = p.get(k).copied().unwrap_or("");
                match vml_guide_name(token) {
                    Some(guide) => (!rel && origin == 0.0).then_some((guide, None)),
                    None => {
                        let v = base + token.parse::<f32>().unwrap_or(0.0);
                        Some(((v - origin).round().to_string(), Some(v)))
                    }
                }
            };
            let (x, x_at) = coord(arity - 2, bx, origin.0)?;
            let (y, y_at) = coord(arity - 1, by, origin.1)?;
            match cmd {
                "m" | "t" => commands.push(C::MoveTo { x, y }),
                "l" | "r" => commands.push(C::LineTo { x, y }),
                _ => {
                    let (x1, _) = coord(0, bx, origin.0)?;
                    let (y1, _) = coord(1, by, origin.1)?;
                    let (x2, _) = coord(2, bx, origin.0)?;
                    let (y2, _) = coord(3, by, origin.1)?;
                    commands.push(C::CubicBezTo {
                        x1,
                        y1,
                        x2,
                        y2,
                        x3: x,
                        y3: y,
                    });
                }
            }
            current = x_at.zip(y_at);
        }
    }
    (!commands.is_empty()).then(|| crate::model::CustomGeometry {
        adjust_defaults: Vec::new(),
        guides: Vec::new(),
        text_rect: None,
        paths: vec![CustomPathDef {
            commands,
            w: Some(size.0.round() as i64),
            h: Some(size.1.round() as i64),
            fill: if fill {
                crate::geometry::PathFill::Norm
            } else {
                crate::geometry::PathFill::None
            },
            stroke,
        }],
    })
}

/// The guide a path or formula value refers to: `@n` is the type's formula
/// `n`, `#n` the shape's adjustment `n`.
fn vml_guide_name(token: &str) -> Option<String> {
    let (prefix, n) = match token.as_bytes().first()? {
        b'@' => ("vf", &token[1..]),
        b'#' => ("vadj", &token[1..]),
        _ => return None,
    };
    n.parse::<u32>().ok().map(|n| format!("{prefix}{n}"))
}

/// One `v:f eqn` as the guide `vf<index>`. VML's sum, prod, mid and if are
/// DrawingML's `+-`, `*/`, `+/ … 2` and `?:`; None for the trigonometric
/// formulas, whose angles are in other units.
fn vml_formula(index: usize, eqn: &str, size: (f32, f32)) -> Option<crate::model::CustomGuideDef> {
    use crate::geometry::FormulaOp as Op;
    let mut parts = eqn.split_whitespace();
    let op = parts.next()?;
    let mut operand = || match parts.next() {
        None => Some(String::new()),
        Some("width") => Some((size.0.round() as i64).to_string()),
        Some("height") => Some((size.1.round() as i64).to_string()),
        Some(t) => vml_guide_name(t).or_else(|| t.parse::<i64>().ok().map(|n| n.to_string())),
    };
    let (x, y, z) = (operand()?, operand()?, operand()?);
    let (op, z) = match op {
        "val" => (Op::Val, z),
        "sum" => (Op::AddSub, z),
        "prod" => (Op::MulDiv, if z.is_empty() { "1".into() } else { z }),
        "mid" => (Op::AddDiv, "2".into()),
        "abs" => (Op::Abs, z),
        "min" => (Op::Min, z),
        "max" => (Op::Max, z),
        "if" => (Op::IfElse, z),
        "sqrt" => (Op::Sqrt, z),
        "mod" => (Op::Mod, z),
        _ => return None,
    };
    Some(crate::model::CustomGuideDef {
        name: format!("vf{index}"),
        op,
        x,
        y,
        z,
    })
}

/// The path of Word's text box type (`o:spt` 202) and of every other type
/// that is just its box.
const VML_BOX_PATH: &str = "m,l,21600r21600,l21600,xe";

/// The `v:shapetype` a VML shape names in its `type`.
pub(super) fn vml_shapetype<'a, 'i>(
    shape: roxmltree::Node<'a, 'i>,
) -> Option<roxmltree::Node<'a, 'i>> {
    let id = shape.attribute("type")?.strip_prefix('#')?;
    shape
        .document()
        .descendants()
        .find(|n| n.has_tag_name((VML_NS, "shapetype")) && n.attribute("id") == Some(id))
}

/// The geometry a VML shape takes from its `v:shapetype`: the type's `path`
/// (or the shape's own) with the type's `v:formulas` as guides, the shape's
/// `adj` values over the type's, and the type's `textboxrect` around the
/// text. toporec_death_register_2014's title is a wave (`o:spt` 64,
/// adj 2809): Word's PDF draws the type's two curves, control points at
/// 41/9 and -23/9 of the adjustment, where DrawingML's wave preset has
/// 13/3 and -7/3. None for a type that is its plain box, and for paths and
/// formulas with arcs or trigonometry.
pub(super) fn vml_shapetype_geometry(
    shape: roxmltree::Node,
) -> Option<crate::model::CustomGeometry> {
    let id = shape.attribute("type")?.strip_prefix('#')?;
    let shapetype = shape
        .document()
        .descendants()
        .find(|n| n.has_tag_name((VML_NS, "shapetype")) && n.attribute("id") == Some(id))?;
    let path = shape.attribute("path").or(shapetype.attribute("path"))?;
    if path == VML_BOX_PATH {
        return None;
    }
    let own = |name: &str| shape.attribute(name).or(shapetype.attribute(name));
    let pair = |name: &str| own(name).and_then(super::group::pair);
    let size = pair("coordsize").unwrap_or((1000.0, 1000.0));
    let mut geometry = parse_vml_path(path, pair("coordorigin").unwrap_or((0.0, 0.0)), size)?;

    let adj = |n: roxmltree::Node| -> Vec<Option<i64>> {
        n.attribute("adj")
            .map(|a| a.split(',').map(|v| v.trim().parse().ok()).collect())
            .unwrap_or_default()
    };
    let (own_adj, type_adj) = (adj(shape), adj(shapetype));
    geometry.adjust_defaults = (0..own_adj.len().max(type_adj.len()))
        .filter_map(|i| {
            let value = own_adj.get(i).copied().flatten();
            let value = value.or_else(|| type_adj.get(i).copied().flatten())?;
            Some((format!("vadj{i}"), value))
        })
        .collect();
    geometry.guides = shapetype
        .children()
        .filter(|n| n.has_tag_name((VML_NS, "formulas")))
        .flat_map(|f| f.children().filter(|n| n.has_tag_name((VML_NS, "f"))))
        .enumerate()
        .map(|(i, f)| vml_formula(i, f.attribute("eqn")?, size))
        .collect::<Option<_>>()?;
    geometry.text_rect = shapetype
        .children()
        .find(|n| n.has_tag_name((VML_NS, "path")))
        .and_then(|p| p.attribute("textboxrect"))
        .and_then(|rects| rects.split(';').next())
        .and_then(|rect| {
            let sides: Vec<String> = rect
                .split(',')
                .map(|t| vml_guide_name(t.trim()).unwrap_or_else(|| t.trim().to_string()))
                .collect();
            <[String; 4]>::try_from(sides).ok()
        });
    Some(geometry)
}

pub(super) fn collect_textboxes_from_paragraph<R: Read + std::io::Seek>(
    para_node: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Vec<Textbox> {
    let mut textboxes = Vec::new();

    for child in para_node.children() {
        let ns = child.tag_name().namespace();
        let name = child.tag_name().name();
        if ns == Some(MC_NS_TOP) && name == "AlternateContent" {
            let selected = super::xml::mc_selected_branch(child);
            if let Some((branch, true)) = selected {
                for drawing in branch
                    .children()
                    .filter(|n| n.has_tag_name((WML_NS, "drawing")))
                {
                    for container in drawing
                        .children()
                        .filter(|n| n.has_tag_name((WPD_NS, "anchor")))
                    {
                        if let Some(wsp) = parse_textbox_from_wsp(container, ctx) {
                            let size = extent_dimensions(container);
                            // This path keeps a line-relative box at its
                            // paragraph's top, as it always has.
                            textboxes.push(Textbox {
                                v_from_line: false,
                                ..place_anchored(container, size, wsp, &ctx.styles.defaults)
                            });
                        }
                    }
                }
            } else if let Some((branch, false)) = selected {
                for pict in branch
                    .children()
                    .filter(|n| n.has_tag_name((WML_NS, "pict")))
                {
                    if let Some(tb) = parse_textbox_from_vml(pict, ctx) {
                        textboxes.push(tb);
                    }
                }
                for r in branch.children().filter(|n| n.has_tag_name((WML_NS, "r"))) {
                    for pict in r.children().filter(|n| n.has_tag_name((WML_NS, "pict"))) {
                        if let Some(tb) = parse_textbox_from_vml(pict, ctx) {
                            textboxes.push(tb);
                        }
                    }
                }
            }
        }
    }
    textboxes
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_vml_shape_draws_its_shapetypes_path() {
        // Word's wave type (o:spt 64) as toporec_death_register_2014 has it.
        let pict = |shape: &str| {
            format!(
                r##"<w:pict xmlns:w="{WML_NS}" xmlns:v="{VML_NS}"><v:shapetype id="_x0000_t64" coordsize="21600,21600" adj="2809,10800" path="m@28@0c@27@1@26@3@25@0l@21@4c@22@5@23@6@24@4xe"><v:formulas><v:f eqn="val #0"/><v:f eqn="prod @0 41 9"/><v:f eqn="prod @0 23 9"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 #0"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="sum #1 0 10800"/><v:f eqn="sum 21600 0 #1"/><v:f eqn="prod @8 2 3"/><v:f eqn="prod @8 4 3"/><v:f eqn="prod @8 2 1"/><v:f eqn="sum 21600 0 @9"/><v:f eqn="sum 21600 0 @10"/><v:f eqn="sum 21600 0 @11"/><v:f eqn="prod #1 2 3"/><v:f eqn="prod #1 4 3"/><v:f eqn="prod #1 2 1"/><v:f eqn="sum 21600 0 @15"/><v:f eqn="sum 21600 0 @16"/><v:f eqn="sum 21600 0 @17"/><v:f eqn="if @7 @14 0"/><v:f eqn="if @7 @13 @15"/><v:f eqn="if @7 @12 @16"/><v:f eqn="if @7 21600 @17"/><v:f eqn="if @7 0 @20"/><v:f eqn="if @7 @9 @19"/><v:f eqn="if @7 @10 @18"/><v:f eqn="if @7 @11 21600"/><v:f eqn="sum @24 0 @21"/><v:f eqn="sum @4 0 @0"/><v:f eqn="max @21 @25"/><v:f eqn="min @24 @28"/><v:f eqn="prod @0 2 1"/><v:f eqn="sum 21600 0 @33"/><v:f eqn="mid @26 @27"/><v:f eqn="mid @24 @28"/><v:f eqn="mid @22 @23"/><v:f eqn="mid @21 @25"/></v:formulas><v:path textboxrect="@31,@33,@32,@34"/></v:shapetype><v:shapetype id="_x0000_t202" coordsize="21600,21600" path="m,l,21600r21600,l21600,xe"/>{shape}</w:pict>"##
            )
        };
        let geometry = |shape: &str| {
            let xml = pict(shape);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            vml_shapetype_geometry(doc.root_element().last_element_child().unwrap())
        };
        let wave = geometry(r##"<v:shape type="#_x0000_t64"/>"##).unwrap();
        let shape = crate::geometry::evaluate_custom(&wave, 542.3, 57.95, &[]);
        let near = |a: f64, b: f64| (a - b).abs() < 0.01;
        // Word's PDF: the top edge from the right end, 7.54pt under the box
        // top, with control points 34.33pt under and 19.26pt over it.
        use crate::geometry::ResolvedCommand as R;
        let R::MoveTo(x, y) = shape.paths[0].commands[0] else {
            panic!()
        };
        assert!(near(x, 542.3) && near(57.95 - y, 7.536), "{x} {y}");
        let R::CubicTo { y1, y2, x, .. } = shape.paths[0].commands[1] else {
            panic!()
        };
        assert!(near(57.95 - y1, 34.33) && near(57.95 - y2, -19.26) && near(x, 0.0));
        // The text sits between twice the adjustment from the top and bottom.
        let (l, b, w, h) = shape.text_rect.unwrap();
        assert!(near(l, 0.0) && near(w, 542.3) && near(b, 15.07) && near(h, 27.81));
        // The shape's own adj replaces the type's.
        let flat = geometry(r##"<v:shape type="#_x0000_t64" adj="0"/>"##).unwrap();
        assert_eq!(flat.adjust_defaults[0], ("vadj0".to_string(), 0));
        assert_eq!(flat.adjust_defaults[1], ("vadj1".to_string(), 10800));
        // A text box type is its box: no custom geometry.
        assert!(geometry(r##"<v:shape type="#_x0000_t202"/>"##).is_none());
        assert!(geometry(r##"<v:shape type="#_x0000_t999"/>"##).is_none());
    }

    #[test]
    fn a_shape_without_absolute_position_stands_on_the_line() {
        // stubbington_medical_practice_newsletter's text boxes, as its docx
        // writes them: Word draws the two side by side on one line.
        assert!(vml_in_line(
            "width:198.45pt;height:183.15pt;mso-wrap-style:square;mso-position-horizontal:absolute;mso-position-horizontal-relative:char;mso-position-vertical:absolute;mso-position-vertical-relative:line;v-text-anchor:top"
        ));
        assert!(vml_in_line(
            "position:static;left:10pt;width:60pt;height:60pt"
        ));
        assert!(!vml_in_line(
            "position:absolute;margin-left:281.6pt;margin-top:-55.65pt;width:197.35pt"
        ));
        assert!(!vml_in_line("position: relative; left: 4pt"));
        let tb = in_line(Textbox {
            width_pt: 198.45,
            height_pt: 183.15,
            h_position: HorizontalPosition::Offset(12.0),
            h_relative_from: HRelativeFrom::Page,
            v_offset_pt: 5.0,
            v_position: VerticalPosition::Offset(5.0),
            v_relative_from: VRelativeFrom::Page,
            behind_doc: true,
            ..Textbox::default()
        });
        assert!(tb.on_line && !tb.behind_doc);
        assert_eq!(tb.wrap_type, WrapType::TopAndBottom);
        assert_eq!(tb.h_position, HorizontalPosition::Offset(0.0));
        assert_eq!(tb.h_relative_from, HRelativeFrom::Column);
        assert_eq!(tb.v_position, VerticalPosition::Offset(0.0));
        assert_eq!(tb.v_relative_from, VRelativeFrom::Paragraph);
        assert_eq!(
            (tb.v_offset_pt, tb.width_pt, tb.height_pt),
            (0.0, 198.45, 183.15)
        );
    }

    #[test]
    fn a_freeform_shape_outside_a_group_draws_its_own_path() {
        // italian_school_exit_authorization's signature rules, as its docx
        // writes them.
        let pict = |child: &str| {
            format!(
                r##"<w:pict xmlns:w="{WML_NS}" xmlns:v="{VML_NS}" xmlns:o="{OFFICE_NS}"><v:shape id="_x0000_s1026" style="position:absolute;left:0;text-align:left;margin-left:281.6pt;margin-top:-55.65pt;width:197.35pt;height:.1pt;z-index:-15781888;mso-position-horizontal-relative:page" coordorigin="5632,-1113" coordsize="3947,0" o:spt="100" adj="0,,0" path="m5632,-1113r1653,m7288,-1113r2290,e" filled="f" strokeweight=".20731mm">{child}</v:shape></w:pict>"##
            )
        };
        let parse = |child: &str| {
            let xml = pict(child);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_vml_geometry_shape(doc.root_element().first_element_child().unwrap())
        };
        let tb = parse(r#"<v:stroke joinstyle="round"/>"#).unwrap();
        assert_eq!(tb.h_relative_from, HRelativeFrom::Page);
        assert_eq!(tb.h_position, HorizontalPosition::Offset(281.6));
        assert_eq!(tb.v_relative_from, VRelativeFrom::Paragraph);
        assert_eq!(tb.v_position, VerticalPosition::Offset(-55.65));
        assert!(tb.behind_doc && tb.fill.is_none() && tb.paragraphs.is_empty());
        // Word's PDF: one 0.58764pt black stroke, 281.6 to 364.25pt and 364.4
        // to 478.9pt from the page's left, both on the box's top edge.
        assert_eq!(tb.stroke_color, Some([0, 0, 0]));
        assert!((tb.stroke_width - 0.58764).abs() < 1e-4);
        let custom = tb.shape_type.custom.as_ref().unwrap();
        let shape =
            crate::geometry::evaluate_custom(custom, tb.width_pt as f64, tb.height_pt as f64, &[]);
        use crate::geometry::ResolvedCommand as R;
        let ends: Vec<_> = shape.paths[0]
            .commands
            .iter()
            .map(|c| match *c {
                R::MoveTo(x, y) | R::LineTo(x, y) => {
                    assert!((y - tb.height_pt as f64).abs() < 1e-6);
                    ((281.6 + x) * 100.0).round() / 100.0
                }
                _ => panic!(),
            })
            .collect();
        assert_eq!(ends, [281.6, 364.25, 364.4, 478.9]);
        assert!(shape.paths[0].stroke);
        // A picture shape is not drawn as its outline path.
        assert!(parse(r#"<v:imagedata/>"#).is_none());
    }

    #[test]
    fn vml_formulas_without_a_drawingml_counterpart_are_refused() {
        let f = |eqn| vml_formula(3, eqn, (21600.0, 21600.0));
        let g = f("prod @0 41 9").unwrap();
        assert_eq!(
            (g.name.as_str(), g.x.as_str(), g.y.as_str(), g.z.as_str()),
            ("vf3", "vf0", "41", "9")
        );
        assert_eq!(g.op, crate::geometry::FormulaOp::MulDiv);
        let g = f("mid #1 width").unwrap();
        assert_eq!(
            (g.x.as_str(), g.y.as_str(), g.z.as_str()),
            ("vadj1", "21600", "2")
        );
        assert!(f("sin @0 @1").is_none());
        assert!(f("sum @0 pixelLineWidth 0").is_none());
    }

    #[test]
    fn vml_path_reads_relative_runs_and_glued_commands() {
        // italian_school_exit_authorization's frame: "r,295" is a 0,295 step,
        // "xm" closes one strip and starts the next.
        let g = parse_vml_path(
            "m1090,1791r-10,l1080,2079r,295xm10,20l30,40xe",
            (1080.0, 261.0),
            (9744.0, 2696.0),
        )
        .unwrap();
        let p = &g.paths[0];
        assert_eq!((p.w, p.h), (Some(9744), Some(2696)));
        let pts: Vec<_> = p
            .commands
            .iter()
            .map(|c| match c {
                crate::model::CustomPathCommand::MoveTo { x, y } => format!("M{x},{y}"),
                crate::model::CustomPathCommand::LineTo { x, y } => format!("L{x},{y}"),
                crate::model::CustomPathCommand::Close => "Z".into(),
                _ => "?".into(),
            })
            .collect();
        assert_eq!(
            pts,
            [
                "M10,1530",
                "L0,1530",
                "L0,1818",
                "L0,2113",
                "Z",
                "M-1070,-241",
                "L-1050,-221",
                "Z"
            ]
        );
        assert!(parse_vml_path("m0,0ar0,0,10,10,0,0,10,10e", (0.0, 0.0), (10.0, 10.0)).is_none());
    }

    #[test]
    fn vml_styles_name_the_side_margin_areas() {
        let h_relative = |area: &str| {
            parse_vml_box_style(&format!("mso-position-horizontal-relative:{area}")).h_relative
        };
        assert_eq!(h_relative("left-margin-area"), HRelativeFrom::LeftMargin);
        assert_eq!(h_relative("right-margin-area"), HRelativeFrom::RightMargin);
        assert_eq!(h_relative("inner-margin-area"), HRelativeFrom::InsideMargin);
        assert_eq!(
            h_relative("outer-margin-area"),
            HRelativeFrom::OutsideMargin
        );
        assert_eq!(h_relative("text"), HRelativeFrom::Column);
    }

    #[test]
    fn legacy_zero_height_line_keeps_style_and_rejects_non_lines() {
        let xml = format!(
            r##"<w:pict xmlns:w="{WML_NS}" xmlns:v="{VML_NS}"><v:shape type="#_x0000_t32" style="width:240pt;height:0;margin-left:8pt;margin-top:4pt;z-index:42;mso-position-vertical-relative:page" strokecolor="#e36c0a [2409]" strokeweight="1.75pt"/></w:pict>"##
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let line = parse_connector_from_vml(doc.root_element()).unwrap();
        assert_eq!((line.width, line.height), (240.0, 0.0));
        assert_eq!(line.stroke_color, [227, 108, 10]);
        assert_eq!(line.stroke_width, 1.75);
        assert_eq!(line.z_index, 42);
        assert!(matches!(line.v_relative_from, VRelativeFrom::Page));
        for change in [
            xml.replace("_t32", "_t87"),
            xml.replace("height:0", "height:-1pt"),
            xml.replace("z-index:42", "visibility:hidden"),
            xml.replace("strokeweight=", "stroked=\"f\" strokeweight="),
        ] {
            let doc = roxmltree::Document::parse(&change).unwrap();
            assert!(parse_connector_from_vml(doc.root_element()).is_none());
        }
    }

    #[test]
    fn legacy_textbox_fill_is_white_unless_disabled_or_colored() {
        for (attrs, child, expected) in [
            ("", "", Some([255, 255, 255])),
            ("filled=\"f\"", "", None),
            ("", "<v:fill on=\"false\"/>", None),
            ("fillcolor=\"#fff080\"", "", Some([255, 240, 128])),
            ("", "<v:fill type=\"gradient\"/>", None),
        ] {
            let xml = format!(r#"<v:shape xmlns:v="{VML_NS}" {attrs}>{child}</v:shape>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let actual = match parse_vml_textbox_fill(doc.root_element()) {
                Some(ShapeFill::Solid(color)) => Some(color),
                None => None,
                _ => panic!("expected a solid fill"),
            };
            assert_eq!(actual, expected);
        }
    }

    #[test]
    fn stroke_linestyle_names_compound_lines() {
        use crate::model::CompoundLine;
        for (style, want) in [
            ("thinThin", CompoundLine::Double),
            ("thickThin", CompoundLine::ThickThin),
            ("thinThick", CompoundLine::ThinThick),
            ("thickBetweenThin", CompoundLine::Triple),
            ("single", CompoundLine::Single),
        ] {
            let xml = format!(
                r#"<v:rect xmlns:v="{VML_NS}" strokeweight="3pt"><v:stroke linestyle="{style}"/></v:rect>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            assert_eq!(vml_compound(doc.root_element()), want, "{style}");
        }
    }

    #[test]
    fn compound_lines_fill_the_outline_width() {
        use crate::model::CompoundLine;
        for c in [
            CompoundLine::Single,
            CompoundLine::Double,
            CompoundLine::ThickThin,
            CompoundLine::ThinThick,
            CompoundLine::Triple,
        ] {
            let lines = c.lines();
            let outer = lines[0].0 + lines[0].1 / 2.0;
            let last = lines[lines.len() - 1];
            let inner = last.0 - last.1 / 2.0;
            assert!(
                (outer - 0.5).abs() < 1e-6 && (inner + 0.5).abs() < 1e-6,
                "{c:?}"
            );
        }
    }
}
