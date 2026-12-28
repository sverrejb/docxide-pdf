use crate::model::{
    Alignment, AutoFit, HorizontalPosition, Paragraph, Run, TextFill, TextGlow, TextOutline,
    TextShadow, TextWarp, Textbox, VerticalPosition, WrapType,
};

use super::color::{apply_color_transforms, parse_color_transforms, resolve_dml_color};
use super::styles::ThemeFonts;
use super::textbox::parse_avlst;
use super::vml_object::vml_off;
use super::vml_shape::{parse_vml_box_style, parse_vml_color, vml_stroke, vml_style_prop};
use super::{
    W14_NS, angle_attr, dml as find_dml, emu_attr_opt, find_child, frac_attr, parse_hex_color,
    parse_pt, resolve_theme_color_key,
};

fn find_w14<'a>(parent: roxmltree::Node<'a, 'a>, name: &str) -> Option<roxmltree::Node<'a, 'a>> {
    find_child(parent, name, W14_NS)
}

/// Parsed WordArt-specific properties from wps:bodyPr.
pub(super) struct WordArtBodyProps {
    pub text_warp: Option<TextWarp>,
    pub auto_fit: AutoFit,
}

/// Parse WordArt-related attributes from a wps:bodyPr node.
pub(super) fn parse_wordart_body_pr(body_pr: roxmltree::Node) -> WordArtBodyProps {
    let text_warp = find_dml(body_pr, "prstTxWarp").and_then(|prst| {
        let preset = prst.attribute("prst")?.to_string();
        let adjustments = parse_avlst(prst);
        Some(TextWarp {
            preset,
            adjustments,
        })
    });

    let auto_fit = if find_dml(body_pr, "spAutoFit").is_some() {
        AutoFit::Shape
    } else if find_dml(body_pr, "normAutofit").is_some() {
        AutoFit::Normal
    } else {
        AutoFit::None
    };

    WordArtBodyProps {
        text_warp,
        auto_fit,
    }
}

/// Parse w14:textOutline from a w:rPr node.
pub(super) fn parse_text_outline(rpr: roxmltree::Node, theme: &ThemeFonts) -> Option<TextOutline> {
    let outline = find_w14(rpr, "textOutline")?;

    let width_pt = emu_attr_opt(outline, (W14_NS, "w")).unwrap_or(0.75);

    let color = find_w14_solid_fill_color(outline, theme)?;
    Some(TextOutline {
        width_pt,
        color,
        round_join: find_w14(outline, "round").is_some(),
    })
}

/// Parse w14:textFill from a w:rPr node.
pub(super) fn parse_text_fill(rpr: roxmltree::Node, theme: &ThemeFonts) -> Option<TextFill> {
    let text_fill = find_w14(rpr, "textFill")?;

    if find_w14(text_fill, "noFill").is_some() {
        return Some(TextFill::NoFill);
    }

    if let Some(color) = find_w14(text_fill, "solidFill").and_then(|n| resolve_w14_color(n, theme))
    {
        return Some(TextFill::Solid(color));
    }

    if let Some(grad) = find_w14(text_fill, "gradFill") {
        return parse_w14_gradient(grad, theme);
    }

    None
}

/// Parse w14:shadow from a w:rPr node. Its colour is a direct child, its
/// `w14:alpha` a transparency (dreher's 20% shadow: Word's mask is 204/255).
pub(super) fn parse_text_shadow(rpr: roxmltree::Node, theme: &ThemeFonts) -> Option<TextShadow> {
    let shadow = find_w14(rpr, "shadow")?;

    let color = resolve_w14_color(shadow, theme).unwrap_or([128, 128, 128]);

    let blur_pt = emu_attr_opt(shadow, (W14_NS, "blurRad")).unwrap_or(0.0);

    let dist = emu_attr_opt(shadow, (W14_NS, "dist")).unwrap_or(0.0);

    // Direction in 60000ths of a degree, clockwise from right
    let dir = angle_attr(shadow, (W14_NS, "dir")).unwrap_or(0.0);

    let transparency = w14_color_transparency(shadow);
    let pct = |name| frac_attr(shadow, (W14_NS, name)).unwrap_or(1.0);

    // Clockwise in a y-down space: down is negative PDF y.
    let (sin, cos) = dir.to_radians().sin_cos();
    Some(TextShadow {
        color,
        offset_x: dist * cos,
        offset_y: -dist * sin,
        alpha: 1.0 - transparency,
        blur_pt,
        scale: (pct("sx"), pct("sy")),
        anchor: shadow
            .attribute((W14_NS, "algn"))
            .and_then(rect_alignment)
            .unwrap_or((0.5, 1.0)),
        ..TextShadow::default()
    })
}

/// A DrawingML `algn` as fractions of a box from its left and its top.
fn rect_alignment(algn: &str) -> Option<(f32, f32)> {
    let fx = match algn {
        "tl" | "l" | "bl" => 0.0,
        "t" | "ctr" | "b" => 0.5,
        "tr" | "r" | "br" => 1.0,
        _ => return None,
    };
    let fy = match algn {
        "tl" | "t" | "tr" => 0.0,
        "l" | "ctr" | "r" => 0.5,
        _ => 1.0,
    };
    Some((fx, fy))
}

/// Parse w14:glow from a w:rPr node.
pub(super) fn parse_text_glow(rpr: roxmltree::Node, theme: &ThemeFonts) -> Option<TextGlow> {
    let glow = find_w14(rpr, "glow")?;

    let radius_pt = emu_attr_opt(glow, (W14_NS, "rad")).unwrap_or(0.0);

    if radius_pt <= 0.0 {
        return None;
    }

    let color = resolve_w14_color(glow, theme).unwrap_or([255, 255, 0]);

    Some(TextGlow { color, radius_pt })
}

/// A VML shape's stroke as its WordArt's outline: black, 0.75pt and round
/// at the corners unless written otherwise, none with `stroked="f"`.
/// podenzana's banner (strokeweight 1.25pt, no `v:stroke`): Word strokes
/// each glyph's outline 1.25pt wide in black with round joins, centred on it.
fn vml_text_outline(shape: roxmltree::Node) -> Option<TextOutline> {
    let stroke = |node| find_child(node, "stroke", super::VML_NS);
    let off = stroke(shape).is_some_and(|s| vml_off(s.attribute("on")));
    if off || vml_off(shape.attribute("stroked")) {
        return None;
    }
    // The join is the shape's own or its type's (the text box type's is
    // miter), VML's default being round.
    let shapetype = shape
        .attribute("type")
        .and_then(|t| t.strip_prefix('#'))
        .and_then(|id| {
            shape.document().descendants().find(|n| {
                n.has_tag_name((super::VML_NS, "shapetype")) && n.attribute("id") == Some(id)
            })
        });
    let join = [Some(shape), shapetype]
        .into_iter()
        .flatten()
        .find_map(|n| stroke(n)?.attribute("joinstyle"));
    let (color, width_pt) = vml_stroke(shape);
    Some(TextOutline {
        width_pt,
        color,
        round_join: join.is_none_or(|j| j == "round"),
    })
}

/// A VML shape's `v:shadow` under its WordArt: a sharp copy of the filled
/// glyphs, gray and 2pt right and down unless written otherwise. podenzana's
/// banner (`on="t" color="#900"`): Word fills each glyph again in 0.6 0 0,
/// 2.00pt right and 2.00pt down, under the fill and with no stroke of its own.
/// ponytail: the double, perspective and emboss types are not drawn.
fn vml_text_shadow(shape: roxmltree::Node) -> Option<TextShadow> {
    let shadow = find_child(shape, "shadow", super::VML_NS)?;
    let single = matches!(shadow.attribute("type"), None | Some("single"));
    if !super::vml_object::vml_on(shadow.attribute("on")) || !single {
        return None;
    }
    let mut offset = (shadow.attribute("offset").unwrap_or(""))
        .split(',')
        .map(parse_pt);
    let mut next = || offset.next().flatten().unwrap_or(2.0);
    let (right, down) = (next(), next());
    Some(TextShadow {
        color: shadow
            .attribute("color")
            .and_then(parse_vml_color)
            .unwrap_or([128, 128, 128]),
        offset_x: right,
        offset_y: -down,
        alpha: shadow
            .attribute("opacity")
            .and_then(super::vml_object::vml_fraction)
            .unwrap_or(1.0),
        glyphs_only: true,
        ..TextShadow::default()
    })
}

/// Parse VML WordArt when v:textpath is present instead of v:textbox.
pub(super) fn parse_vml_wordart(
    shape: roxmltree::Node,
    textpath: roxmltree::Node,
    default_font: &str,
) -> Option<Textbox> {
    let text = textpath.attribute("string")?;
    if text.is_empty() {
        return None;
    }

    let style_str = textpath.attribute("style").unwrap_or("");
    let font_prop =
        |key| vml_style_prop(style_str, key).map(|v| v.trim_matches('"').trim_matches('\''));
    // Regular unless the textpath style asks for a weight (swiss_materials'
    // watermark is plain Arial; it used to be drawn bold).
    let bold = vml_style_prop(style_str, "font-weight")
        .is_some_and(|w| w == "bold" || w.parse::<u32>().is_ok_and(|n| n >= 600));

    // The fill's opacity is blended into the colour: WordArt sits on the page
    // background (swiss_materials' watermark is red at 50%, drawn pink).
    let fill_color = shape
        .attribute("fillcolor")
        .and_then(parse_vml_color)
        .map(|c| {
            let a = shape
                .children()
                .find(|n| n.has_tag_name((super::VML_NS, "fill")))
                .and_then(|f| f.attribute("opacity"))
                .and_then(super::vml_object::vml_fraction)
                .unwrap_or(1.0);
            c.map(|v| (v as f32 * a + 255.0 * (1.0 - a)).round() as u8)
        });

    let run = Run {
        text: text.to_string(),
        font_name: font_prop("font-family")
            .map_or(default_font, |name| name)
            .to_string(),
        font_size: font_prop("font-size").and_then(parse_pt).unwrap_or(36.0),
        bold,
        italic: matches!(font_prop("font-style"), Some("italic" | "oblique")),
        // `v-text-kern` has no size threshold: any size kerns.
        kern_threshold: (font_prop("v-text-kern").map(Some))
            .is_some_and(super::vml_object::vml_on)
            .then_some(f32::MIN_POSITIVE),
        color: fill_color,
        text_outline: vml_text_outline(shape),
        text_shadow: vml_text_shadow(shape),
        ..Run::default()
    };

    let para = Paragraph {
        runs: vec![run],
        alignment: Alignment::Center,
        ..Paragraph::default()
    };

    let shape_style = shape.attribute("style").unwrap_or("");
    let bs = parse_vml_box_style(shape_style);
    let (behind_doc, z_index) = super::vml_object::vml_z_order(bs.z_index);
    // `w10:wrap` moves text whatever the z-index: podenzana's banner is
    // tight at z-index -1 and Word starts its anchor's line below it.
    let wrap_type = super::vml_object::vml_wrap_type(shape).unwrap_or_default();
    let [dist_top, dist_bottom, dist_left, dist_right] =
        super::vml_object::vml_wrap_dists(shape_style);
    // `fitshape` stretches the glyphs to the shape box (both ways), which is
    // what the textPlain warp draws; the 1pt `font-size` Word writes is moot.
    // The flag usually sits on the shapetype's textpath (every WordArt preset
    // sets it), so it is on unless the shape's own textpath turns it off.
    // ponytail: fitpath / unfitted WordArt would need the shapetype looked up.
    let fit_shape = !matches!(textpath.attribute("fitshape"), Some("f" | "false" | "0"));
    // Classic WordArt writes both `fitpath` and `trim`, a watermark neither.
    // ponytail: the one reference with them (podenzana) has both, so which
    // of the two tightens the sides is taken from their names.
    let on = |name| super::vml_object::vml_on(textpath.attribute(name));
    let fit_ink = (on("fitpath"), on("trim"));

    Some(Textbox {
        paragraphs: vec![para],
        width_pt: bs.width,
        height_pt: bs.height,
        h_position: if bs.h_center {
            HorizontalPosition::AlignCenter
        } else {
            HorizontalPosition::Offset(bs.margin_left)
        },
        h_relative_from: bs.h_relative,
        v_offset_pt: bs.margin_top,
        v_position: if bs.v_center {
            VerticalPosition::AlignCenter
        } else {
            VerticalPosition::Offset(bs.margin_top)
        },
        v_relative_from: bs.v_relative,
        wrap_type,
        wrap_polygon: matches!(wrap_type, WrapType::Tight | WrapType::Through)
            .then(|| super::vml_object::vml_wrap_polygon(shape))
            .flatten(),
        dist_top,
        dist_bottom,
        dist_left,
        dist_right,
        behind_doc,
        z_index,
        rotation_deg: bs.rotation_deg,
        fit_shape,
        fit_ink,
        no_text_wrap: true,
        auto_fit: if fit_shape {
            AutoFit::None
        } else {
            AutoFit::Shape
        },
        text_warp: fit_shape.then(|| TextWarp {
            preset: "textPlain".to_string(),
            adjustments: Vec::new(),
        }),
        ..Textbox::default()
    })
}

/// Resolve a `w14:srgbClr` or `w14:schemeClr` child of `fill_node`.
/// Theme colors are looked up in `theme.colors`; either form is modified by
/// its `w14:lumMod`/`lumOff`/`tint`/`shade` transforms.
fn resolve_w14_color(fill_node: roxmltree::Node, theme: &ThemeFonts) -> Option<[u8; 3]> {
    if let Some(srgb) = find_w14(fill_node, "srgbClr") {
        let base = parse_hex_color(srgb.attribute((W14_NS, "val"))?)?;
        return Some(apply_color_transforms(base, &parse_color_transforms(srgb)));
    }
    if let Some(scheme) = find_w14(fill_node, "schemeClr") {
        let val = scheme.attribute((W14_NS, "val"))?;
        let theme_key = resolve_theme_color_key(val);
        let base = *theme.colors.get(theme_key)?;
        let transforms = parse_color_transforms(scheme);
        return Some(apply_color_transforms(base, &transforms));
    }
    // DML fallback (rare; resolve_dml_color also covers prstClr).
    resolve_dml_color(fill_node, theme)
}

fn find_w14_solid_fill_color(parent: roxmltree::Node, theme: &ThemeFonts) -> Option<[u8; 3]> {
    find_w14(parent, "solidFill")
        .and_then(|n| resolve_w14_color(n, theme))
        .or_else(|| find_dml(parent, "solidFill").and_then(|n| resolve_w14_color(n, theme)))
}

fn parse_w14_gradient(grad: roxmltree::Node, theme: &ThemeFonts) -> Option<TextFill> {
    let gs_lst = find_w14(grad, "gsLst")?;

    let mut stops = Vec::new();
    let mut opacity = Vec::new();
    for gs in gs_lst.children().filter(|n| n.has_tag_name((W14_NS, "gs"))) {
        let pos = frac_attr(gs, (W14_NS, "pos")).unwrap_or(0.0);
        if let Some(color) = resolve_w14_color(gs, theme) {
            stops.push((color, pos));
            opacity.push(1.0 - w14_color_transparency(gs));
        }
    }

    if stops.is_empty() {
        return None;
    }

    let angle_deg = find_w14(grad, "lin")
        .and_then(|lin| angle_attr(lin, (W14_NS, "ang")))
        .unwrap_or(0.0);

    Some(TextFill::Gradient {
        stops,
        angle_deg,
        opacity: opacity.iter().any(|&a| a < 1.0).then_some(opacity),
    })
}

/// The `w14:alpha` (a transparency) of the colour child of `node`; 0 without.
fn w14_color_transparency(node: roxmltree::Node) -> f32 {
    ["srgbClr", "schemeClr"]
        .iter()
        .find_map(|c| find_w14(node, c))
        .and_then(|c| find_w14(c, "alpha"))
        .and_then(|a| frac_attr(a, (W14_NS, "val")))
        .unwrap_or(0.0)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn shadow(xml: &str) -> TextShadow {
        let doc = format!(
            r#"<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="{W14_NS}">{xml}</w:rPr>"#
        );
        let doc = roxmltree::Document::parse(&doc).unwrap();
        parse_text_shadow(doc.root_element(), &ThemeFonts::default()).unwrap()
    }

    /// podenzana_municipality_report_form's banner with `attrs` on the shape
    /// and `children` in it.
    fn banner(attrs: &str, children: &str) -> Textbox {
        let xml = format!(
            r##"<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word"><v:shapetype id="_x0000_t136"><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape type="#_x0000_t136" style="position:absolute;margin-left:-7.5pt;margin-top:7.45pt;width:480pt;height:49.8pt;z-index:-1" wrapcoords="439 -327 -34 14400 135 22255 21701 0" fillcolor="gray" {attrs}>{children}<v:textpath style="font-family:&quot;Impact&quot;;font-size:24pt;font-style:italic;v-text-kern:t" trim="t" fitpath="t" string="SEGNALAZIONI"/><w10:wrap type="tight"/></v:shape></w:pict>"##
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let shape = doc.root_element().last_element_child().unwrap();
        let textpath = find_child(shape, "textpath", super::super::VML_NS).unwrap();
        parse_vml_wordart(shape, textpath, "Arial").unwrap()
    }

    #[test]
    fn vml_wordart_reads_its_wrap_its_fit_and_its_text_style() {
        let tb = banner("", "");
        assert_eq!(tb.wrap_type, WrapType::Tight);
        assert_eq!(tb.wrap_polygon.as_ref().map(Vec::len), Some(4));
        assert_eq!((tb.dist_top, tb.dist_left), (0.0, 9.0));
        assert!(tb.behind_doc && tb.fit_shape);
        assert_eq!(tb.fit_ink, (true, true));
        let run = &tb.paragraphs[0].runs[0];
        assert_eq!(run.font_name, "Impact");
        assert!(run.italic && !run.bold && run.kerns_at(24.0));
        assert_eq!(run.color, Some([128, 128, 128]));
    }

    #[test]
    fn vml_wordart_is_outlined_by_its_shapes_stroke() {
        let outline = |attrs, children| {
            let tb = banner(attrs, children);
            tb.paragraphs[0].runs[0].text_outline.clone()
        };
        let black = |width_pt, round_join| {
            Some(TextOutline {
                width_pt,
                color: [0, 0, 0],
                round_join,
            })
        };
        // Word's PDF: 1.25pt black strokes with round joins.
        assert_eq!(outline(r#"strokeweight="1.25pt""#, ""), black(1.25, true));
        assert_eq!(outline("", ""), black(0.75, true));
        assert_eq!(
            outline("", r#"<v:stroke joinstyle="miter"/>"#),
            black(0.75, false)
        );
        assert_eq!(
            outline(r##"strokecolor="#900""##, "").map(|o| o.color),
            Some([0x99, 0, 0])
        );
        // Watermarks are written unstroked.
        assert_eq!(outline(r#"stroked="f""#, ""), None);
        assert_eq!(outline("", r#"<v:stroke on="f"/>"#), None);
    }

    #[test]
    fn vml_wordart_takes_its_shapes_shadow() {
        let shadow = |children| {
            let tb = banner("", children);
            tb.paragraphs[0].runs[0].text_shadow.clone()
        };
        // Word's PDF: each glyph again in 0.6 0 0, 2pt right and 2pt down.
        let s = shadow(r##"<v:shadow on="t" color="#900"/>"##).unwrap();
        assert_eq!(s.color, [0x99, 0, 0]);
        assert_eq!((s.offset_x, s.offset_y), (2.0, -2.0));
        assert!(s.alpha == 1.0 && s.blur_pt == 0.0 && s.glyphs_only);
        let s = shadow(r#"<v:shadow on="t" offset="-1pt,3pt" opacity=".5"/>"#).unwrap();
        assert_eq!(s.color, [128, 128, 128]);
        assert_eq!((s.offset_x, s.offset_y, s.alpha), (-1.0, -3.0, 0.5));
        let s = shadow(r#"<v:shadow on="t" offset=",4pt"/>"#).unwrap();
        assert_eq!((s.offset_x, s.offset_y), (2.0, -4.0));
        assert_eq!(shadow(r#"<v:shadow color="red"/>"#), None);
        assert_eq!(shadow(r#"<v:shadow on="t" type="perspective"/>"#), None);
        assert_eq!(shadow(""), None);
    }

    #[test]
    fn w14_shadow_reads_its_colour_transparency_scale_and_direction() {
        // dreher's AAAA: 20% transparent, 125%, 44.4pt up-left, anchored top-left.
        let s = shadow(
            r#"<w14:shadow w14:blurRad="0" w14:dist="564007" w14:dir="14049741" w14:sx="125000" w14:sy="125000" w14:algn="tl"><w14:srgbClr w14:val="558DD3"><w14:alpha w14:val="20000"/></w14:srgbClr></w14:shadow>"#,
        );
        assert_eq!(s.color, [0x55, 0x8D, 0xD3]);
        assert!((s.alpha - 0.8).abs() < 1e-6);
        assert_eq!(s.scale, (1.25, 1.25));
        assert_eq!(s.anchor, (0.0, 0.0));
        // Up-left: left is negative x, up positive PDF y.
        assert!((s.offset_x + 26.0).abs() < 0.05, "{}", s.offset_x);
        assert!((s.offset_y - 36.0).abs() < 0.05, "{}", s.offset_y);
        // Without w14:alpha the shadow is opaque.
        let s = shadow(
            r#"<w14:shadow w14:dist="25400" w14:dir="5400000"><w14:srgbClr w14:val="9999FF"/></w14:shadow>"#,
        );
        assert_eq!(s.alpha, 1.0);
        assert!((s.offset_y + 2.0).abs() < 1e-4);
    }
}
