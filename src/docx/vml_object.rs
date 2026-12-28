//! Legacy VML pictures and `w:object` OLE embeddings.

use std::io::{Read, Seek};

use crate::model::{
    EmbeddedImage, FloatingImage, HorizontalPosition, VerticalPosition, WrapText, WrapType,
};

use super::media::read_image_from_zip;
use super::vml_shape::{parse_vml_box_style, vml_style_prop};
use super::{ParseContext, REL_NS, VML_NS, W10_NS, WML_NS, parse_pt, twips_attr};

/// Extract an inline image from a `<w:object>` VML fallback.
///
/// Word's OLE static-metafile embeddings use a `<v:imagedata r:id="..."/>`
/// child to point at a WMF/EMF/raster fallback. For WMFs whose content is one
/// or more DIB-bearing records we can rasterize them in `wmf::wmf_to_raster`
/// and render normally; this function finds the imagedata reference and
/// pulls the image with the display dimensions declared on the surrounding
/// VML shape (or on the `<w:object>` itself as a fallback).
pub(super) fn parse_object_inline_image<R: Read + Seek>(
    obj: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Option<EmbeddedImage> {
    let picture = vml_picture_source(obj)?;
    let embed_id = picture.attribute((REL_NS, "id"))?;
    let (w, h) = object_dimensions(obj)?;
    let mut img = read_image_from_zip(embed_id, ctx.rels, ctx.zip, ctx.media, w, h)?;
    (img.src_rect, img.lum) = vml_imagedata_props(picture);
    img.outline = first_vml_shape(obj).and_then(vml_picture_outline);
    Some(with_object_alt(obj, img))
}

/// A VML picture's outline, drawn only when the shape itself says
/// `stroked="t"`: Word's picture shapetype (`_x0000_t75`) is unstroked.
pub(super) fn vml_picture_outline(shape: roxmltree::Node) -> Option<crate::model::PictureOutline> {
    if !matches!(shape.attribute("stroked"), Some("t" | "true" | "on" | "1")) {
        return None;
    }
    let (color, width) = super::vml_shape::vml_stroke(shape);
    Some(crate::model::PictureOutline {
        color,
        width,
        compound: super::vml_shape::vml_compound(shape),
        outside: false,
    })
}

/// The element holding a VML picture's relationship id: its `v:imagedata`, or
/// else the frame fill of the shape itself (not of a `v:shapetype` beside it).
fn vml_picture_source<'a, 'i>(obj: roxmltree::Node<'a, 'i>) -> Option<roxmltree::Node<'a, 'i>> {
    obj.descendants()
        .find(|n| n.has_tag_name((VML_NS, "imagedata")))
        .or_else(|| {
            first_vml_shape(obj)?
                .children()
                .find(|c| is_vml_frame_fill(*c))
        })
}

/// The picture a VML shape's own frame fill stretches over its `w`×`h` box.
pub(super) fn vml_frame_fill_image<R: Read + Seek>(
    shape: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
    w: f32,
    h: f32,
) -> Option<EmbeddedImage> {
    let fill = shape.children().find(|c| is_vml_frame_fill(*c))?;
    read_image_from_zip(
        fill.attribute((REL_NS, "id"))?,
        ctx.rels,
        ctx.zip,
        ctx.media,
        w,
        h,
    )
}

/// A legacy VML picture: a `w:pict` whose shape shows only an image (no text
/// box), as `v:imagedata` or as a fill stretched over the shape. Laid out like
/// an OLE object's preview picture.
pub(super) fn is_vml_picture(pict: roxmltree::Node) -> bool {
    pict.children().any(|n| {
        n.tag_name().namespace() == Some(VML_NS)
            && matches!(n.tag_name().name(), "shape" | "rect")
            && n.children()
                .any(|c| c.has_tag_name((VML_NS, "imagedata")) || is_vml_frame_fill(c))
            && !n.children().any(|c| {
                c.has_tag_name((VML_NS, "textbox")) || c.has_tag_name((VML_NS, "textpath"))
            })
    })
}

/// A VML boolean (`filled`, `stroked`, `v:fill @on`) written as false.
pub(super) fn vml_off(value: Option<&str>) -> bool {
    matches!(value, Some("f" | "false" | "0"))
}

/// A VML boolean written as true.
pub(super) fn vml_on(value: Option<&str>) -> bool {
    matches!(value, Some("t" | "true" | "1"))
}

/// `<v:fill type="frame" r:id="..."/>`: a picture stretched over the whole
/// shape.
fn is_vml_frame_fill(node: roxmltree::Node) -> bool {
    node.has_tag_name((VML_NS, "fill"))
        && node.attribute("type") == Some("frame")
        && node.attribute((REL_NS, "id")).is_some()
        && !vml_off(node.attribute("on"))
        && !node
            .parent()
            .is_some_and(|shape| vml_off(shape.attribute("filled")))
}

/// VML fractions are plain decimals (".5"), percentages ("50%") or 16.16 fixed
/// point with an `f` suffix ("19661f" = 0.3).
pub(super) fn vml_fraction(v: &str) -> Option<f32> {
    let v = v.trim();
    if let Some(fixed) = v.strip_suffix('f') {
        return fixed.parse::<f32>().ok().map(|f| f / 65536.0);
    }
    if let Some(pct) = v.strip_suffix('%') {
        return pct.parse::<f32>().ok().map(|p| p / 100.0);
    }
    v.parse().ok()
}

/// VML stacks by z-index; a negative one is behind the text. Word's VML
/// fallbacks write a front shape's DrawingML relativeHeight as its z-index and a
/// behind-text one as 503316480 minus it, so the least negative behind-text
/// z-index draws on top (57 fallback pairs in the fixtures, and Word's own
/// rendering of vml-group-behind-order-*).
pub(super) fn vml_z_order(z_index: i64) -> (bool, u32) {
    let relative_height = if z_index < 0 {
        503_316_480 + z_index
    } else {
        z_index
    };
    (
        z_index < 0,
        relative_height.clamp(0, u32::MAX as i64) as u32,
    )
}

/// `v:imagedata` crop and colour adjustments in DrawingML terms. Word writes its
/// Washout preset (`a:lum bright=70% contrast=-70%`) as gain 0.3 / blacklevel
/// 0.35, so contrast = gain − 1 and brightness = 2 × blacklevel.
pub(super) fn vml_imagedata_props(
    imagedata: roxmltree::Node,
) -> (Option<[f32; 4]>, Option<(f32, f32)>) {
    let frac = |name| imagedata.attribute(name).and_then(vml_fraction);
    let crop = [
        frac("cropleft").unwrap_or(0.0),
        frac("croptop").unwrap_or(0.0),
        frac("cropright").unwrap_or(0.0),
        frac("cropbottom").unwrap_or(0.0),
    ];
    let src_rect =
        (crop != [0.0; 4] && crop[0] + crop[2] < 1.0 && crop[1] + crop[3] < 1.0).then_some(crop);
    let contrast = frac("gain").map_or(0.0, |g| g - 1.0);
    let bright = frac("blacklevel").map_or(0.0, |b| 2.0 * b);
    let lum = (bright != 0.0 || contrast != 0.0).then_some((bright, contrast));
    (src_rect, lum)
}

fn has_ole_object(obj: roxmltree::Node) -> bool {
    obj.children()
        .any(|n| n.has_tag_name(("urn:schemas-microsoft-com:office:office", "OLEObject")))
}

/// Word tags an OLE object as a Sect in its paragraph, with the VML shape's alt
/// text or a blank one. One with alt text becomes a Figure with it; one without
/// an artifact rather than a Figure with nothing to say (7.3-1).
fn with_object_alt(obj: roxmltree::Node, mut img: EmbeddedImage) -> EmbeddedImage {
    img.is_ole_preview = has_ole_object(obj);
    img.alt = obj
        .children()
        .filter(|n| n.tag_name().namespace() == Some(VML_NS))
        .find_map(|n| n.attribute("alt"))
        .filter(|a| !a.trim().is_empty())
        .map(str::to_string);
    img.decorative = img.alt.is_none();
    img
}

/// A VML shape's or group's `w10:wrap` type when it wraps text.
pub(super) fn vml_wrap_type(node: roxmltree::Node) -> Option<WrapType> {
    match node
        .children()
        .find(|n| n.has_tag_name((W10_NS, "wrap")))?
        .attribute("type")?
    {
        "square" => Some(WrapType::Square),
        "tight" => Some(WrapType::Tight),
        "through" => Some(WrapType::Through),
        "topAndBottom" => Some(WrapType::TopAndBottom),
        _ => None,
    }
}

/// A VML shape's `wrapcoords`: the polygon tight and through wrapping keep
/// text out of, as x y pairs in 1/21600 of the shape's box, which it may leave
/// (podenzana's WordArt banner with a shadow ends at 22255).
pub(super) fn vml_wrap_polygon(shape: roxmltree::Node) -> Option<Vec<(i32, i32)>> {
    let coords: Vec<i32> = shape
        .attribute("wrapcoords")?
        .split([' ', ','])
        .filter(|s| !s.is_empty())
        .map(str::parse)
        .collect::<Result<_, _>>()
        .ok()?;
    let verts: Vec<(i32, i32)> = coords.as_chunks().0.iter().map(|&[x, y]| (x, y)).collect();
    (verts.len() >= 3).then_some(verts)
}

/// The `mso-wrap-distance-*` of a VML style: top, bottom, left, right.
pub(super) fn vml_wrap_dists(style: &str) -> [f32; 4] {
    [("top", 0.0), ("bottom", 0.0), ("left", 9.0), ("right", 9.0)].map(|(side, default)| {
        vml_style_prop(style, &format!("mso-wrap-distance-{side}"))
            .and_then(parse_pt)
            .unwrap_or(default)
    })
}

/// Extract a *floating* image from a `<w:object>` whose VML shape is absolutely
/// positioned (`style="position:absolute;margin-left:..;margin-top:.."`). Word
/// uses this for OLE-embedded logos placed at a fixed page location (e.g. a
/// right-anchored faculty emblem). Without this they fall to the inline path and
/// get dumped into the centered header paragraph, pushing the heading down.
/// Returns None for inline objects (no `position:absolute`), which keep the
/// existing inline behavior.
pub(super) fn parse_object_floating_image<R: Read + Seek>(
    obj: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> Option<FloatingImage> {
    let shape = first_vml_shape(obj)?;
    let style = shape.attribute("style")?;
    if !style.contains("position:absolute") {
        return None;
    }
    let b = parse_vml_box_style(style);
    let prop = |key| vml_style_prop(style, key);
    // Word's VML wrap distances default to 9pt at the sides, 0 above and below
    // (slovak_pedagogical's header logo: centred text stops 9pt short of it).
    let [dist_top, dist_bottom, dist_left, dist_right] = vml_wrap_dists(style);
    // "absolute" (or no value) means the margin offsets place it.
    let h_align = match prop("mso-position-horizontal") {
        Some("left" | "inside") => Some(HorizontalPosition::AlignLeft),
        Some("center") => Some(HorizontalPosition::AlignCenter),
        Some("right" | "outside") => Some(HorizontalPosition::AlignRight),
        _ => None,
    };
    let v_align = match prop("mso-position-vertical") {
        Some("top" | "inside") => Some(VerticalPosition::AlignTop),
        Some("center") => Some(VerticalPosition::AlignCenter),
        Some("bottom" | "outside") => Some(VerticalPosition::AlignBottom),
        _ => None,
    };
    let image = parse_object_inline_image(obj, ctx)?;
    let (behind_doc, z_index) = vml_z_order(b.z_index);
    // An explicit <w10:wrap type="square"/> means the object reflows text
    // (Word wraps centered header text between such logos); without it the
    // logo sits over/beside the text and None keeps the text full-width.
    let wrap_type = vml_wrap_type(shape).unwrap_or(WrapType::None);
    Some(FloatingImage {
        image,
        h_position: h_align.unwrap_or(HorizontalPosition::Offset(b.margin_left)),
        h_relative_from: b.h_relative,
        v_position: v_align.unwrap_or(VerticalPosition::Offset(b.margin_top)),
        v_relative_from: b.v_relative,
        wrap_type,
        wrap_text: WrapText::BothSides,
        wrap_polygon: None,
        behind_doc,
        behind_doc_attr: behind_doc,
        dist_top,
        dist_bottom,
        dist_left,
        dist_right,
        z_index,
        anchor_seq: 0,
        anchor_at_start: false,
        anchor_run: 0,
        on_line: false,
        v_from_line: false,
        effect_extent: Default::default(),
    })
}

/// Reserve space for `<w:object>` legacy OLE embeddings (we don't render the
/// content, but the following paragraphs need to land at the right position).
pub(super) fn compute_object_height(para_node: roxmltree::Node) -> f32 {
    let mut max_height: f32 = 0.0;
    for r in para_node
        .children()
        .filter(|n| n.has_tag_name((WML_NS, "r")))
    {
        for obj in r.children().filter(|n| n.has_tag_name((WML_NS, "object"))) {
            // Absolutely-positioned objects float (see parse_object_floating_image)
            // and must not reserve inline line height.
            if object_is_absolute(obj) {
                continue;
            }
            if let Some((_w, h)) = object_dimensions(obj) {
                max_height = max_height.max(h);
            }
        }
    }
    max_height
}

fn object_is_absolute(obj: roxmltree::Node) -> bool {
    first_vml_shape(obj)
        .and_then(|s| s.attribute("style"))
        .is_some_and(|style| style.contains("position:absolute"))
}

fn first_vml_shape<'a, 'i>(obj: roxmltree::Node<'a, 'i>) -> Option<roxmltree::Node<'a, 'i>> {
    obj.children()
        .find(|n| super::vml_shape::is_vml_shape_element(*n))
}

fn object_dimensions(obj: roxmltree::Node) -> Option<(f32, f32)> {
    let style = first_vml_shape(obj).and_then(|s| s.attribute("style"));
    let pt = |key| vml_style_prop(style?, key).and_then(parse_pt);
    pt("width")
        .zip(pt("height"))
        .or_else(|| twips_attr(obj, "dxaOrig").zip(twips_attr(obj, "dyaOrig")))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vml_z_index_maps_to_word_relative_height() {
        // Pairs Word wrote as relativeHeight + VML fallback z-index.
        assert_eq!(vml_z_order(-251658240), (true, 251658240));
        assert_eq!(vml_z_order(-251657216), (true, 251659264));
        assert_eq!(vml_z_order(251659264), (false, 251659264));
        assert_eq!(vml_z_order(0), (false, 0));
    }

    #[test]
    fn vml_washout_maps_to_word_lum_preset() {
        let xml = format!(
            r#"<v:imagedata xmlns:v="{VML_NS}" gain="19661f" blacklevel="22938f" cropleft="0.25" cropbottom="6554f"/>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let (src_rect, lum) = vml_imagedata_props(doc.root_element());
        let (bright, contrast) = lum.unwrap();
        assert!((bright - 0.70).abs() < 0.001 && (contrast + 0.70).abs() < 0.001);
        let r = src_rect.unwrap();
        assert!((r[0] - 0.25).abs() < 1e-6 && (r[3] - 0.1).abs() < 1e-4 && r[1] == 0.0);
    }

    #[test]
    fn ole_preview_requires_office_object_not_just_vml_shape() {
        for (child, expected) in [
            (r#"<v:shape><v:imagedata r:id="image"/></v:shape>"#, false),
            (r#"<v:shape/><o:OLEObject Type="Embed"/>"#, true),
            (
                r#"<v:shape/><alias:OLEObject xmlns:alias="urn:schemas-microsoft-com:office:office"/>"#,
                true,
            ),
            (
                r#"<v:shape/><wrong:OLEObject xmlns:wrong="urn:other"/>"#,
                false,
            ),
        ] {
            let xml = format!(
                r#"<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="{VML_NS}" xmlns:r="{REL_NS}" xmlns:o="urn:schemas-microsoft-com:office:office">{child}</w:object>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            assert_eq!(has_ole_object(doc.root_element()), expected, "{child}");
        }
    }

    #[test]
    fn vml_picture_outline_needs_stroked_on_the_shape() {
        use crate::model::CompoundLine;
        let outline = |shape: &str| {
            let xml = format!(
                r#"<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="{VML_NS}">{shape}</w:object>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            first_vml_shape(doc.root_element()).and_then(vml_picture_outline)
        };
        assert_eq!(outline(r##"<v:shape type="#_x0000_t75"/>"##), None);
        let o = outline(r##"<v:shape stroked="t" strokeweight="8pt" strokecolor="#1f3864"><v:stroke linestyle="thinThin"/></v:shape>"##).unwrap();
        assert_eq!(
            (o.color, o.width, o.compound, o.outside),
            ([0x1f, 0x38, 0x64], 8.0, CompoundLine::Double, false)
        );
    }

    #[test]
    fn frame_fill_makes_a_vml_picture() {
        for (shape, expected) in [
            (r#"<v:rect><v:fill r:id="p" type="frame"/></v:rect>"#, true),
            (r#"<v:rect><v:imagedata r:id="p"/></v:rect>"#, true),
            (r#"<v:rect><v:fill r:id="p" type="tile"/></v:rect>"#, false),
            (
                r#"<v:rect><v:fill r:id="p" type="frame" on="f"/></v:rect>"#,
                false,
            ),
            // Word for Mac draws no picture here either: on="t" does not override filled="f".
            (
                r#"<v:rect filled="f"><v:fill r:id="p" type="frame" on="t"/></v:rect>"#,
                false,
            ),
            (
                r#"<v:shape><v:fill r:id="p" type="frame"/><v:textpath string="A"/></v:shape>"#,
                false,
            ),
            (
                r#"<v:rect><v:fill r:id="p" type="frame"/><v:textbox/></v:rect>"#,
                false,
            ),
        ] {
            let xml = format!(
                r#"<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="{VML_NS}" xmlns:r="{REL_NS}">{shape}</w:pict>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            assert_eq!(is_vml_picture(doc.root_element()), expected, "{shape}");
        }
    }

    #[test]
    fn a_vml_shape_reads_its_wrap_type_and_wrapcoords() {
        // podenzana's WordArt banner: tight, the polygon reaching past the box.
        let xml = format!(
            r#"<v:shape xmlns:v="{VML_NS}" xmlns:w10="{W10_NS}" wrapcoords="439 -327 -34 14400 135 22255 21431 22255 21701 0 439 -327"><w10:wrap type="tight"/></v:shape>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert_eq!(vml_wrap_type(doc.root_element()), Some(WrapType::Tight));
        let polygon = vml_wrap_polygon(doc.root_element()).unwrap();
        assert_eq!(polygon.len(), 6);
        assert_eq!(polygon[2], (135, 22255));
        // Without the attribute, or with an odd one out, the box wraps.
        for shape in [r#"<shape/>"#, r#"<shape wrapcoords="0 0 x 1 2 2"/>"#] {
            let doc = roxmltree::Document::parse(shape).unwrap();
            assert!(vml_wrap_polygon(doc.root_element()).is_none(), "{shape}");
        }
    }

    #[test]
    fn picture_comes_from_the_shape_not_its_shapetype() {
        let xml = format!(
            r#"<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="{VML_NS}" xmlns:r="{REL_NS}"><v:shapetype><v:fill r:id="type" type="frame"/></v:shapetype><v:rect><v:fill r:id="shape" type="frame"/></v:rect></w:pict>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let source = vml_picture_source(doc.root_element()).unwrap();
        assert_eq!(source.attribute((REL_NS, "id")), Some("shape"));
    }
}
