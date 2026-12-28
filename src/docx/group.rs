//! Drawing canvas (`wpc:wpc`) and shape group (`wpg:wgp`/`wpg:grpSp`) flattening.
//!
//! Word positions canvas/group children in a local coordinate space: a group's
//! `a:xfrm` maps the child space (`chOff`/`chExt`) onto the group's own
//! `off`/`ext`. We flatten the tree at parse time into independently
//! positioned textboxes, connectors, and images so the existing single-shape
//! render paths can draw them unchanged.

use std::io::{Read, Seek};

use crate::model::{
    ConnectorShape, ConnectorType, EmbeddedImage, FloatingImage, GroupAlign, GroupVAlign,
    HRelativeFrom, HorizontalPosition, Textbox, VRelativeFrom, VerticalPosition, WrapText,
    WrapType,
};

use super::images::{
    RunDrawingResult, anchor_z_order, anchored_to_line, extent_dimensions, parse_anchor_position,
    parse_wrap_type, place_anchored,
};
use super::media::read_image_from_zip;
use super::textbox::{find_sp_pr, is_connector_wsp, parse_connector_shape_node, parse_wsp_shape};
use super::vml_object::{vml_frame_fill_image, vml_imagedata_props, vml_off, vml_z_order};
use super::vml_shape::{parse_vml_box_style, parse_vml_line, vml_style_prop};
use super::{
    PIC_NS, ParseContext, REL_NS, VML_NS, WPC_NS, WPG_NS, WPS_NS, dml, emu_attr, parse_pt,
};

/// Affine scale+translate mapping local shape coordinates to drawing
/// coordinates (points, y-down, origin at the drawing's top-left).
#[derive(Clone, Copy)]
struct GroupTransform {
    sx: f32,
    sy: f32,
    tx: f32,
    ty: f32,
    connector_sx: f32,
    connector_sy: f32,
    connector_tx: f32,
    connector_ty: f32,
}

impl GroupTransform {
    const IDENTITY: GroupTransform = GroupTransform {
        sx: 1.0,
        sy: 1.0,
        tx: 0.0,
        ty: 0.0,
        connector_sx: 1.0,
        connector_sy: 1.0,
        connector_tx: 0.0,
        connector_ty: 0.0,
    };

    fn apply(&self, x: f32, y: f32) -> (f32, f32) {
        (self.tx + self.sx * x, self.ty + self.sy * y)
    }

    fn scale(&self, w: f32, h: f32) -> (f32, f32) {
        (self.sx * w, self.sy * h)
    }
}

struct Xfrm {
    off: (f32, f32),
    ext: (f32, f32),
    ch_off: (f32, f32),
    ch_ext: (f32, f32),
    flip_h: bool,
    flip_v: bool,
}

/// The EMU attributes `a` and `b` of `parent`'s DrawingML child `name`, in points.
pub(super) fn dml_pair(
    parent: roxmltree::Node,
    name: &str,
    a: &str,
    b: &str,
) -> Option<(f32, f32)> {
    dml(parent, name).map(|n| (emu_attr(n, a), emu_attr(n, b)))
}

fn read_xfrm(sp_pr: roxmltree::Node) -> Option<Xfrm> {
    let xfrm = dml(sp_pr, "xfrm")?;
    let off = dml_pair(xfrm, "off", "x", "y")?;
    let ext = dml_pair(xfrm, "ext", "cx", "cy")?;
    let ch_off = dml_pair(xfrm, "chOff", "x", "y").unwrap_or((0.0, 0.0));
    let ch_ext = dml_pair(xfrm, "chExt", "cx", "cy").unwrap_or(ext);
    Some(Xfrm {
        off,
        ext,
        ch_off,
        ch_ext,
        flip_h: matches!(xfrm.attribute("flipH"), Some("1" | "true")),
        flip_v: matches!(xfrm.attribute("flipV"), Some("1" | "true")),
    })
}

/// Compose a group's child-space mapping onto the parent transform.
fn compose(parent: GroupTransform, xfrm: &Xfrm) -> GroupTransform {
    let sx_l = if xfrm.ch_ext.0 > 0.0 {
        xfrm.ext.0 / xfrm.ch_ext.0
    } else {
        1.0
    };
    let sy_l = if xfrm.ch_ext.1 > 0.0 {
        xfrm.ext.1 / xfrm.ch_ext.1
    } else {
        1.0
    };
    let tx_l = xfrm.off.0 - xfrm.ch_off.0 * sx_l;
    let ty_l = xfrm.off.1 - xfrm.ch_off.1 * sy_l;
    // Connectors reflect around the group's extent, including nested groups.
    // Other shape paths retain their existing transform until their content
    // mirroring (text, images and arcs) is implemented separately.
    let csx = if xfrm.flip_h { -sx_l } else { sx_l };
    let csy = if xfrm.flip_v { -sy_l } else { sy_l };
    let ctx = xfrm.off.0 + if xfrm.flip_h { xfrm.ext.0 } else { 0.0 } - xfrm.ch_off.0 * csx;
    let cty = xfrm.off.1 + if xfrm.flip_v { xfrm.ext.1 } else { 0.0 } - xfrm.ch_off.1 * csy;
    GroupTransform {
        sx: parent.sx * sx_l,
        sy: parent.sy * sy_l,
        tx: parent.tx + parent.sx * tx_l,
        ty: parent.ty + parent.sy * ty_l,
        connector_sx: parent.connector_sx * csx,
        connector_sy: parent.connector_sy * csy,
        connector_tx: parent.connector_tx + parent.connector_sx * ctx,
        connector_ty: parent.connector_ty + parent.connector_sy * cty,
    }
}

#[derive(Default)]
struct BaseAnchor {
    x: f32,
    /// An aligned group's alignment and width; its shapes then count `x`
    /// from the group's left edge wherever the alignment puts it.
    h_align: Option<(GroupAlign, f32)>,
    y: f32,
    /// An aligned group's vertical alignment and height, as `h_align`.
    v_align: Option<(GroupVAlign, f32)>,
    h_rel: HRelativeFrom,
    v_rel: VRelativeFrom,
    behind_doc: bool,
    z_index: u32,
    /// True for inline canvases — their flattened children flow at the
    /// paragraph text-start and so must pick up the paragraph's left indent.
    on_line: bool,
    /// See `Textbox::v_from_line`.
    v_from_line: bool,
}

impl BaseAnchor {
    fn h_position(&self, x: f32) -> HorizontalPosition {
        match self.h_align {
            Some((align, group_w)) => HorizontalPosition::InGroup { align, group_w, x },
            None => HorizontalPosition::Offset(self.x + x),
        }
    }

    fn v_position(&self, y: f32) -> VerticalPosition {
        match self.v_align {
            Some((align, group_h)) => VerticalPosition::InGroup { align, group_h, y },
            None => VerticalPosition::Offset(self.y + y),
        }
    }
}

/// Detect and flatten a canvas/group drawing. Returns None when the container
/// holds no canvas or group root, so the single-shape paths apply.
pub(super) fn parse_canvas_or_group<R: Read + Seek>(
    container: roxmltree::Node,
    is_anchor: bool,
    ctx: &mut ParseContext<'_, R>,
) -> Option<Vec<RunDrawingResult>> {
    let root = container
        .descendants()
        .find(|n| n.has_tag_name((WPC_NS, "wpc")) || n.has_tag_name((WPG_NS, "wgp")))?;

    let (display_w, display_h) = extent_dimensions(container);

    let base = if is_anchor {
        let (h_pos, h_rel, v_pos, v_rel) =
            parse_anchor_position(container, ctx.styles.defaults.legacy_page_align);
        let (behind_doc, z_index) =
            anchor_z_order(container, ctx.styles.defaults.wrapping_floats_in_front);
        let h_align = match h_pos {
            HorizontalPosition::AlignLeft => Some(GroupAlign::Left),
            HorizontalPosition::AlignCenter => Some(GroupAlign::Center),
            HorizontalPosition::AlignRight => Some(GroupAlign::Right),
            _ => None,
        };
        BaseAnchor {
            x: h_pos.offset_or_zero(),
            h_align: h_align.map(|a| (a, display_w)),
            y: v_pos.offset_or_zero(),
            v_align: match v_pos {
                VerticalPosition::AlignTop => Some((GroupVAlign::Top, display_h)),
                VerticalPosition::AlignCenter => Some((GroupVAlign::Center, display_h)),
                VerticalPosition::AlignBottom => Some((GroupVAlign::Bottom, display_h)),
                _ => None,
            },
            h_rel,
            v_rel,
            behind_doc,
            z_index,
            on_line: false,
            v_from_line: anchored_to_line(container),
        }
    } else {
        BaseAnchor {
            on_line: true,
            ..Default::default()
        }
    };

    // A group root carries its own child-space mapping; a canvas root's
    // children are already in drawing coordinates.
    let root_transform = if root.tag_name().namespace() == Some(WPG_NS) {
        find_group_xfrm(root)
            .map(|x| compose(GroupTransform::IDENTITY, &x))
            .unwrap_or(GroupTransform::IDENTITY)
    } else {
        GroupTransform::IDENTITY
    };

    let mut shapes = Vec::new();
    walk_group(root, root_transform, &base, ctx, &mut shapes);
    // An empty inline canvas still takes its extent's line in Word
    // (hertfordshire_schools_cross_country: an empty 243pt canvas pushes a table
    // to the next page).
    if shapes.is_empty() && is_anchor {
        return None;
    }

    let mut out = Vec::new();
    if !is_anchor {
        // Inline canvases occupy a block in the text flow: reserve the full
        // extent with an invisible TopAndBottom textbox, then place the
        // children relative to the same paragraph without wrapping.
        let effect_height = super::images::inline_extra_height(container).0;
        out.push(RunDrawingResult::TextBox(Textbox {
            width_pt: display_w,
            height_pt: display_h + effect_height.max(0.0),
            wrap_type: WrapType::TopAndBottom,
            no_text_wrap: true,
            on_line: true,
            ..Textbox::default()
        }));
    } else if parse_wrap_type(container).0 != WrapType::None {
        // An anchored group wraps text as one box (its shapes are placed
        // without wrapping): an invisible box over its extent carries it.
        let base = Textbox {
            no_text_wrap: true,
            ..Textbox::default()
        };
        let textbox = place_anchored(
            container,
            (display_w, display_h),
            base,
            &ctx.styles.defaults,
        );
        out.push(RunDrawingResult::TextBox(textbox));
    }
    out.extend(shapes);
    Some(out)
}

/// Where a shape sits in the frame of the enclosing group whose `grpSpPr`
/// is `group_sp_pr`, as (left, top, right, bottom) fractions of that frame.
// ponytail: flips and rotations of the groups in between are ignored.
pub(super) fn group_fill_window(
    wsp: roxmltree::Node,
    group_sp_pr: roxmltree::Node,
) -> Option<[f32; 4]> {
    let own = read_xfrm(find_sp_pr(wsp)?)?;
    let (mut x0, mut y0) = own.off;
    let (mut x1, mut y1) = (own.off.0 + own.ext.0, own.off.1 + own.ext.1);
    for pr in wsp
        .ancestors()
        .filter_map(|g| g.children().find(|n| n.has_tag_name((WPG_NS, "grpSpPr"))))
    {
        let g = read_xfrm(pr)?;
        if g.ch_ext.0 <= 0.0 || g.ch_ext.1 <= 0.0 {
            return None;
        }
        let fx = |x: f32| (x - g.ch_off.0) / g.ch_ext.0;
        let fy = |y: f32| (y - g.ch_off.1) / g.ch_ext.1;
        if pr == group_sp_pr {
            return Some([fx(x0), fy(y0), 1.0 - fx(x1), 1.0 - fy(y1)]);
        }
        (x0, x1) = (g.off.0 + fx(x0) * g.ext.0, g.off.0 + fx(x1) * g.ext.0);
        (y0, y1) = (g.off.1 + fy(y0) * g.ext.1, g.off.1 + fy(y1) * g.ext.1);
    }
    None
}

fn find_group_xfrm(group: roxmltree::Node) -> Option<Xfrm> {
    let grp_sp_pr = group
        .children()
        .find(|n| n.has_tag_name((WPG_NS, "grpSpPr")))?;
    read_xfrm(grp_sp_pr)
}

fn walk_group<R: Read + Seek>(
    node: roxmltree::Node,
    t: GroupTransform,
    base: &BaseAnchor,
    ctx: &mut ParseContext<'_, R>,
    out: &mut Vec<RunDrawingResult>,
) {
    for child in node.children() {
        let tn = child.tag_name();
        match (tn.namespace(), tn.name()) {
            // Both grpSp (nested group) and wgp (a wordprocessingGroup root
            // nested inside a canvas) carry a grpSpPr transform and child
            // shapes. Recursing only into grpSp dropped entire wgp subtrees
            // (e.g. the roundRect border + divider lines in a 4-quadrant
            // canvas — annotation #165).
            (Some(WPG_NS), "grpSp" | "wgp") => {
                let t2 = find_group_xfrm(child).map(|x| compose(t, &x)).unwrap_or(t);
                walk_group(child, t2, base, ctx, out);
            }
            (Some(WPS_NS), "wsp") => emit_wsp(child, t, base, ctx, out),
            (Some(PIC_NS), "pic") => emit_pic(child, t, base, ctx, out),
            _ => {}
        }
    }
}

fn emit_wsp<R: Read + Seek>(
    wsp: roxmltree::Node,
    t: GroupTransform,
    base: &BaseAnchor,
    ctx: &mut ParseContext<'_, R>,
    out: &mut Vec<RunDrawingResult>,
) {
    let Some(sp_pr) = find_sp_pr(wsp) else { return };
    let Some(xfrm) = read_xfrm(sp_pr) else { return };
    let (x, y) = t.apply(xfrm.off.0, xfrm.off.1);
    let (w, h) = t.scale(xfrm.ext.0, xfrm.ext.1);

    if is_connector_wsp(wsp, sp_pr) {
        if let Some(mut conn) = parse_connector_shape_node(wsp, ctx.theme) {
            let (mut cx, mut cy) = (x, y);
            conn.width = w;
            conn.height = h;
            if let ConnectorType::Line { flip_h, flip_v } = &mut conn.connector_type {
                let x0 = t.connector_tx + t.connector_sx * xfrm.off.0;
                let y0 = t.connector_ty + t.connector_sy * xfrm.off.1;
                let x1 = x0 + t.connector_sx * xfrm.ext.0;
                let y1 = y0 + t.connector_sy * xfrm.ext.1;
                (cx, cy) = (x0.min(x1), y0.min(y1));
                conn.width = (x1 - x0).abs();
                conn.height = (y1 - y0).abs();
                *flip_h ^= t.connector_sx < 0.0;
                *flip_v ^= t.connector_sy < 0.0;
            }
            place_connector(&mut conn, cx, cy, base);
            out.push(RunDrawingResult::Connector(conn));
        }
        return;
    }

    if let Some(img) = super::images::picture_filled_shape(wsp, ctx, w, h) {
        out.push(RunDrawingResult::Floating(group_image(img, x, y, base)));
        return;
    }
    if let Some(shape) = parse_wsp_shape(wsp, ctx, (w, h)) {
        out.push(RunDrawingResult::TextBox(group_textbox(
            shape,
            (x, y, w, h),
            base,
        )));
    }
}

fn emit_pic<R: Read + Seek>(
    pic: roxmltree::Node,
    t: GroupTransform,
    base: &BaseAnchor,
    ctx: &mut ParseContext<'_, R>,
    out: &mut Vec<RunDrawingResult>,
) {
    let Some(sp_pr) = pic.children().find(|n| n.has_tag_name((PIC_NS, "spPr"))) else {
        return;
    };
    let Some(xfrm) = read_xfrm(sp_pr) else { return };
    let (x, y) = t.apply(xfrm.off.0, xfrm.off.1);
    let (w, h) = t.scale(xfrm.ext.0, xfrm.ext.1);

    if let Some(mut img) = super::images::blip_image(pic, ctx, w, h) {
        // A group's picture takes its blip's crop, recolouring, transparency
        // and colour change as a lone picture does: the flyer's keyed QR code
        // sits in a wpg group.
        super::images::apply_blip_props(&mut img, pic);
        // ponytail: pics flattened from an *inline* canvas don't pick up the
        // paragraph's left indent (FloatingImage::on_line only moves the
        // vertical anchor).
        // Add it the way Textbox does if a fixture ever needs an indented
        // inline canvas with picture children.
        out.push(RunDrawingResult::Floating(group_image(img, x, y, base)));
    }
}

fn group_textbox(shape: Textbox, (x, y, w, h): (f32, f32, f32, f32), base: &BaseAnchor) -> Textbox {
    Textbox {
        width_pt: w,
        height_pt: h,
        h_position: base.h_position(x),
        h_relative_from: base.h_rel,
        v_offset_pt: base.y + y,
        v_position: base.v_position(y),
        v_relative_from: base.v_rel,
        behind_doc: base.behind_doc,
        z_index: base.z_index,
        on_line: base.on_line,
        in_group: true,
        v_from_line: base.v_from_line,
        ..shape
    }
}

fn group_image(image: EmbeddedImage, x: f32, y: f32, base: &BaseAnchor) -> FloatingImage {
    FloatingImage {
        image,
        h_position: base.h_position(x),
        h_relative_from: base.h_rel,
        v_position: base.v_position(y),
        v_relative_from: base.v_rel,
        wrap_type: WrapType::None,
        wrap_text: WrapText::BothSides,
        wrap_polygon: None,
        behind_doc: base.behind_doc,
        behind_doc_attr: base.behind_doc,
        dist_top: 0.0,
        dist_bottom: 0.0,
        dist_left: 0.0,
        dist_right: 0.0,
        z_index: base.z_index,
        anchor_seq: 0,
        anchor_at_start: false,
        anchor_run: 0,
        on_line: base.on_line,
        v_from_line: base.v_from_line,
        effect_extent: Default::default(),
    }
}

fn place_connector(conn: &mut ConnectorShape, x: f32, y: f32, base: &BaseAnchor) {
    conn.h_position = base.h_position(x);
    conn.h_relative_from = base.h_rel;
    conn.v_position = base.v_position(y);
    conn.v_relative_from = base.v_rel;
    conn.behind_doc = base.behind_doc;
    conn.z_index = base.z_index;
    conn.v_from_line = base.v_from_line;
    conn.on_line = base.on_line;
}

/// Flatten legacy VML groups, whose children use coordorigin/coordsize units.
/// The leaf renderers still receive ordinary point-based anchors.
pub(super) fn parse_vml_group<R: Read + Seek>(
    pict: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Option<RunDrawingResult> {
    let group = pict
        .children()
        .find(|n| n.has_tag_name((VML_NS, "group")))?;
    let style = group.attribute("style").unwrap_or("");
    let box_style = parse_vml_box_style(style);
    let (behind_doc, z_index) = vml_z_order(box_style.z_index);
    let in_line = super::vml_shape::vml_in_line(style);
    let base = if in_line {
        BaseAnchor {
            z_index,
            on_line: true,
            ..Default::default()
        }
    } else {
        BaseAnchor {
            h_rel: box_style.h_relative,
            v_rel: box_style.v_relative,
            behind_doc,
            z_index,
            ..Default::default()
        }
    };
    let mut out = Vec::new();
    walk_vml_group(group, GroupTransform::IDENTITY, &base, 0, ctx, &mut out);
    if out.is_empty() {
        return None;
    }
    // A group in the text flow takes its extent on the line, as an inline
    // canvas does; its shapes are placed from that line.
    if in_line {
        out.insert(
            0,
            RunDrawingResult::TextBox(Textbox {
                width_pt: box_style.width,
                height_pt: box_style.height,
                wrap_type: WrapType::TopAndBottom,
                no_text_wrap: true,
                on_line: true,
                ..Textbox::default()
            }),
        );
        return Some(RunDrawingResult::Group(out));
    }
    // A wrapping group moves text as one box over its extent, as an anchored
    // DrawingML group does (italian_school_exit_authorization's topAndBottom
    // box pushes the next paragraphs below it).
    if let Some(wrap_type) = super::vml_object::vml_wrap_type(group) {
        let [dist_top, dist_bottom, dist_left, dist_right] =
            super::vml_object::vml_wrap_dists(style);
        out.insert(
            0,
            RunDrawingResult::TextBox(Textbox {
                width_pt: box_style.width,
                height_pt: box_style.height,
                h_position: HorizontalPosition::Offset(box_style.margin_left),
                h_relative_from: box_style.h_relative,
                v_offset_pt: box_style.margin_top,
                v_position: VerticalPosition::Offset(box_style.margin_top),
                v_relative_from: box_style.v_relative,
                wrap_type,
                dist_top,
                dist_bottom,
                dist_left,
                dist_right,
                no_text_wrap: true,
                behind_doc,
                ..Textbox::default()
            }),
        );
    }
    Some(RunDrawingResult::Group(out))
}

fn walk_vml_group<R: Read + Seek>(
    node: roxmltree::Node,
    parent: GroupTransform,
    base: &BaseAnchor,
    depth: usize,
    ctx: &mut ParseContext<'_, R>,
    out: &mut Vec<RunDrawingResult>,
) {
    if depth > 32 {
        return;
    }
    let style = node.attribute("style").unwrap_or("");
    if vml_style_prop(style, "visibility") == Some("hidden")
        || vml_style_prop(style, "rotation").is_some()
        || vml_style_prop(style, "flip").is_some()
    {
        return;
    }
    let number = |key: &str| vml_style_prop(style, key).and_then(parse_pt).unwrap_or(0.0);
    let x = number("left") + number("margin-left");
    let y = number("top") + number("margin-top");
    let w = number("width");
    let h = number("height");
    if ![x, y, w, h].iter().all(|v| v.is_finite()) || w < 0.0 || h < 0.0 {
        return;
    }
    if node.has_tag_name((VML_NS, "group")) {
        let Some(ch_ext) = node.attribute("coordsize").and_then(pair) else {
            return;
        };
        let ch_off = node
            .attribute("coordorigin")
            .and_then(pair)
            .unwrap_or((0.0, 0.0));
        if ![ch_ext.0, ch_ext.1, ch_off.0, ch_off.1]
            .iter()
            .all(|v| v.is_finite())
            || ch_ext.0 <= 0.0
            || ch_ext.1 <= 0.0
        {
            return;
        }
        let xfrm = Xfrm {
            off: (x, y),
            ext: (w, h),
            ch_off,
            ch_ext,
            flip_h: false,
            flip_v: false,
        };
        let t = compose(parent, &xfrm);
        for child in node.children().filter(|n| n.is_element()) {
            walk_vml_group(child, t, base, depth + 1, ctx, out);
        }
    } else if super::vml_shape::is_vml_shape_element(node) {
        let (x, y) = parent.apply(x, y);
        let (w, h) = parent.scale(w, h);
        if let Some(mut conn) = parse_vml_line(node) {
            conn.width = w;
            conn.height = h;
            place_connector(&mut conn, x, y, base);
            out.push(RunDrawingResult::Connector(conn));
        } else if let Some(data) = node
            .children()
            .find(|n| n.has_tag_name((VML_NS, "imagedata")))
            && let Some(mut img) = data
                .attribute((REL_NS, "id"))
                .and_then(|id| read_image_from_zip(id, ctx.rels, ctx.zip, ctx.media, w, h))
        {
            (img.src_rect, img.lum) = vml_imagedata_props(data);
            img.outline = super::vml_object::vml_picture_outline(node);
            out.push(RunDrawingResult::Floating(group_image(img, x, y, base)));
        } else if let Some(img) = vml_frame_fill_image(node, ctx, w, h) {
            out.push(RunDrawingResult::Floating(group_image(img, x, y, base)));
        } else if let Some(shape) = node
            .children()
            .any(|n| n.has_tag_name((VML_NS, "textbox")) || n.has_tag_name((VML_NS, "textpath")))
            .then(|| super::vml_shape::vml_shape_textbox(node, ctx))
            .flatten()
            .filter(|tb| !tb.paragraphs.is_empty())
            .or_else(|| vml_path_shape(node))
            .or_else(|| vml_element_shape(node))
        {
            out.push(RunDrawingResult::TextBox(group_textbox(
                shape,
                (x, y, w, h),
                base,
            )));
        }
    }
}

/// A freeform VML shape (`path` in its `coordsize` space) drawn with its fill
/// and stroke, e.g. italian_school_exit_authorization's box outline built
/// from thin filled strips.
pub(super) fn vml_path_shape(node: roxmltree::Node) -> Option<Textbox> {
    let size = node
        .attribute("coordsize")
        .and_then(pair)
        .unwrap_or((1000.0, 1000.0));
    let origin = node
        .attribute("coordorigin")
        .and_then(pair)
        .unwrap_or((0.0, 0.0));
    let custom = super::vml_shape::parse_vml_path(node.attribute("path")?, origin, size)?;
    let fill = (!vml_off(node.attribute("filled")))
        .then(|| {
            node.attribute("fillcolor")
                .map_or(Some([255, 255, 255]), super::vml_shape::parse_vml_color)
        })
        .flatten()
        .map(crate::model::ShapeFill::Solid);
    let shape_type = crate::model::ShapeGeometry {
        preset: None,
        adjustments: Vec::new(),
        custom: Some(custom),
    };
    Some(vml_stroked_shape(node, shape_type, fill))
}

/// A text-less shape of `shape_type` and `fill` with `node`'s VML stroke.
fn vml_stroked_shape(
    node: roxmltree::Node,
    shape_type: crate::model::ShapeGeometry,
    fill: Option<crate::model::ShapeFill>,
) -> Textbox {
    let stroked = !vml_off(node.attribute("stroked"));
    let (stroke_color, stroke_width) = super::vml_shape::vml_stroke(node);
    Textbox {
        shape_type,
        fill,
        stroke_color: stroked.then_some(stroke_color),
        stroke_width: if stroked { stroke_width } else { 0.0 },
        stroke_compound: super::vml_shape::vml_compound(node),
        ..Textbox::default()
    }
}

/// A `v:rect`, `v:oval` or `v:roundrect` group member without text or a
/// path: the element's own geometry with VML's defaults, a white fill and a
/// black 0.75pt outline, unless written off. toporec_death_register_2014
/// covers the "VZOR 22" of its background picture with an unstroked `v:oval`
/// that names no fill colour: Word's PDF fills a white ellipse right after
/// the picture.
fn vml_element_shape(node: roxmltree::Node) -> Option<Textbox> {
    let name = node.tag_name().name();
    let preset = super::vml_shape::vml_element_preset(name)?;
    let adjustments = if name == "roundrect" {
        vec![("adj".to_string(), vml_arcsize(node.attribute("arcsize")))]
    } else {
        Vec::new()
    };
    let shape_type = crate::model::ShapeGeometry {
        preset: Some(preset.to_string()),
        adjustments,
        custom: None,
    };
    let fill = super::vml_shape::parse_vml_textbox_fill(node);
    let shape = vml_stroked_shape(node, shape_type, fill);
    (shape.fill.is_some() || shape.stroke_color.is_some()).then_some(shape)
}

/// `v:roundrect@arcsize` as a roundRect `adj`: the corner radius as a share
/// of half the shorter side (a fraction, a percentage or 16.16 fixed point
/// with an `f` suffix; 0.2 when absent), where `adj` counts 100000ths of
/// the whole shorter side.
fn vml_arcsize(value: Option<&str>) -> i64 {
    let share = value
        .map(str::trim)
        .and_then(|v| {
            if let Some(fixed) = v.strip_suffix('f') {
                fixed.parse::<f32>().ok().map(|f| f / 65536.0)
            } else if let Some(pct) = v.strip_suffix('%') {
                pct.parse::<f32>().ok().map(|p| p / 100.0)
            } else {
                v.parse::<f32>().ok()
            }
        })
        .unwrap_or(0.2);
    (share.clamp(0.0, 1.0) * 50_000.0).round() as i64
}

/// A VML vector ("x,y"); a component left out is 0, an empty value no
/// vector at all. toporec_death_register_2014's group has
/// `coordorigin="273"` and Word draws its picture at `left:273` on the
/// group's left edge (x 15.35pt).
pub(super) fn pair(value: &str) -> Option<(f32, f32)> {
    if value.trim().is_empty() {
        return None;
    }
    let (x, y) = value.split_once(',').unwrap_or((value, ""));
    let component = |s: &str| match s.trim() {
        "" => Some(0.0),
        s => s.parse().ok(),
    };
    Some((component(x)?, component(y)?))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vml_element_shapes_take_vml_defaults() {
        let shape = |xml: &str| {
            let xml = format!(r#"<v:group xmlns:v="{VML_NS}">{xml}</v:group>"#);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            vml_element_shape(doc.root_element().first_element_child().unwrap())
        };
        // toporec's oval: no fill colour, stroke off.
        let oval =
            shape(r#"<v:oval style="left:6278;top:5220;width:4860;height:1440" stroked="f"/>"#)
                .unwrap();
        assert_eq!(oval.shape_type.preset.as_deref(), Some("ellipse"));
        assert!(matches!(
            oval.fill,
            Some(crate::model::ShapeFill::Solid([255, 255, 255]))
        ));
        assert_eq!((oval.stroke_color, oval.stroke_width), (None, 0.0));
        let rect = shape(r#"<v:rect fillcolor="red"/>"#).unwrap();
        assert!(matches!(
            rect.fill,
            Some(crate::model::ShapeFill::Solid([255, 0, 0]))
        ));
        assert_eq!(
            (rect.stroke_color, rect.stroke_width),
            (Some([0, 0, 0]), 0.75)
        );
        // Neither filled nor stroked: nothing to draw.
        assert!(shape(r#"<v:rect filled="f" stroked="f"/>"#).is_none());
        assert!(shape(r#"<v:line/>"#).is_none());
        let round = shape(r#"<v:roundrect arcsize="0.5"/>"#).unwrap();
        assert_eq!(round.shape_type.adjustments, [("adj".to_string(), 25_000)]);
    }

    #[test]
    fn a_groups_picture_keeps_its_blip_adjustments() {
        let doc = crate::docx::parse_bytes(
            include_bytes!(
                "../../tests/fixtures/scraped/okay_not_okay_mental_health_flyer/input.docx"
            ),
            crate::RevisionView::Final,
        )
        .unwrap();
        // The QR code in the footer group: white keyed to transparent.
        let keyed: Vec<_> = doc
            .sections
            .iter()
            .flat_map(|s| &s.blocks)
            .filter_map(|b| match b {
                crate::model::Block::Paragraph(p) => Some(p),
                crate::model::Block::Table(_) => None,
            })
            .flat_map(|p| &p.floating_images)
            .filter_map(|fi| fi.image.clr_change)
            .collect();
        assert!(!keyed.is_empty());
        for change in keyed {
            assert_eq!(
                (change.from, change.to, change.use_alpha),
                ([255; 4], [255, 255, 255, 0], true)
            );
        }
    }

    #[test]
    fn a_vml_vector_component_left_out_is_zero() {
        assert_eq!(pair("273"), Some((273.0, 0.0)));
        assert_eq!(pair(",5"), Some((0.0, 5.0)));
        assert_eq!(pair("16440,11850"), Some((16440.0, 11850.0)));
        assert_eq!(pair("a,1"), None);
        assert_eq!(pair(""), None);
    }

    #[test]
    fn vml_arcsize_is_a_share_of_half_the_shorter_side() {
        assert_eq!(vml_arcsize(None), 10_000);
        assert_eq!(vml_arcsize(Some("10923f")), 8_334);
        assert_eq!(vml_arcsize(Some("50%")), 25_000);
        assert_eq!(vml_arcsize(Some("1")), 50_000);
    }

    fn xfrm(off: (f32, f32), ext: (f32, f32), ch_off: (f32, f32), ch_ext: (f32, f32)) -> Xfrm {
        Xfrm {
            off,
            ext,
            ch_off,
            ch_ext,
            flip_h: false,
            flip_v: false,
        }
    }

    #[test]
    fn compose_maps_child_space_onto_group_extent() {
        // isla drawing#3: group at (0,0) 489.6x202.5 with child space
        // chOff=(-6.2,0) chExt=479.2x322.5
        let t = compose(
            GroupTransform::IDENTITY,
            &xfrm((0.0, 0.0), (489.6, 202.5), (-6.2, 0.0), (479.2, 322.5)),
        );
        // Child-space origin corner maps to the group's top-left
        let (x, y) = t.apply(-6.2, 0.0);
        assert!((x - 0.0).abs() < 1e-3 && (y - 0.0).abs() < 1e-3);
        // Child-space far corner maps to the group's bottom-right
        let (x, y) = t.apply(-6.2 + 479.2, 322.5);
        assert!((x - 489.6).abs() < 1e-2 && (y - 202.5).abs() < 1e-2);
        // Sizes scale by ext/chExt
        let (w, h) = t.scale(479.2, 322.5);
        assert!((w - 489.6).abs() < 1e-2 && (h - 202.5).abs() < 1e-2);
    }

    #[test]
    fn reflected_group_maps_zero_height_lines_to_opposite_edges() {
        let mut group = xfrm((5.0, 7.0), (200.0, 20.0), (0.0, 0.0), (200.0, 16.0));
        group.flip_v = true;
        let t = compose(GroupTransform::IDENTITY, &group);
        // A bottom-edge horizontal line becomes the top-edge line; the
        // former top edge moves to the bottom. Zero height must stay zero.
        assert!((t.connector_ty + t.connector_sy * 16.0 - 7.0).abs() < 1e-4);
        assert!((t.connector_ty - 27.0).abs() < 1e-4);
        assert!((t.connector_tx - 5.0).abs() < 1e-4);
        assert_eq!(t.connector_sy * 0.0, 0.0);
    }

    #[test]
    fn nested_reflections_cancel_and_preserve_child_offset() {
        let mut outer = xfrm((0.0, 0.0), (100.0, 100.0), (0.0, 0.0), (100.0, 100.0));
        outer.flip_h = true;
        outer.flip_v = true;
        let mut inner = xfrm((10.0, 20.0), (30.0, 40.0), (0.0, 0.0), (30.0, 40.0));
        inner.flip_h = true;
        inner.flip_v = true;
        let t = compose(compose(GroupTransform::IDENTITY, &outer), &inner);
        assert_eq!((t.connector_sx, t.connector_sy), (1.0, 1.0));
        assert_eq!((t.connector_tx, t.connector_ty), (60.0, 40.0));
    }

    #[test]
    fn compose_nests_transforms() {
        // Outer group halves both axes; inner group translates by (10, 20)
        let outer = compose(
            GroupTransform::IDENTITY,
            &xfrm((0.0, 0.0), (50.0, 50.0), (0.0, 0.0), (100.0, 100.0)),
        );
        let inner = compose(
            outer,
            &xfrm((10.0, 20.0), (30.0, 30.0), (0.0, 0.0), (30.0, 30.0)),
        );
        // Child point (0,0) in inner space → inner offset scaled by outer
        let (x, y) = inner.apply(0.0, 0.0);
        assert!((x - 5.0).abs() < 1e-3 && (y - 10.0).abs() < 1e-3);
        let (w, h) = inner.scale(30.0, 30.0);
        assert!((w - 15.0).abs() < 1e-3 && (h - 15.0).abs() < 1e-3);
    }

    #[test]
    fn empty_inline_canvas_keeps_its_line() {
        let xml = format!(
            r#"<w:document xmlns:w="{}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpc="{WPC_NS}"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="5257800" cy="3086100"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"><wpc:wpc><wpc:bg/></wpc:wpc></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#,
            crate::docx::WML_NS
        );
        let doc = crate::docx::parse_document_xml(&xml);
        let crate::model::Block::Paragraph(p) = &doc.sections[0].blocks[0] else {
            panic!("expected a paragraph");
        };
        let heights: Vec<f32> = p.textboxes.iter().map(|t| t.height_pt).collect();
        assert_eq!(heights, [243.0]);
    }

    #[test]
    fn compose_defaults_when_child_extent_zero() {
        let t = compose(
            GroupTransform::IDENTITY,
            &xfrm((5.0, 5.0), (10.0, 10.0), (0.0, 0.0), (0.0, 0.0)),
        );
        let (x, y) = t.apply(1.0, 1.0);
        assert!((x - 6.0).abs() < 1e-3 && (y - 6.0).abs() < 1e-3);
    }
}
