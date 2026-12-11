use super::styles::ThemeFonts;
use super::{
    DML_NS, W14_NS, dml as find_dml, emu_attr_opt, f32_attr, frac_attr, parse_hex_color,
    resolve_theme_color_key,
};

#[derive(Clone, Default)]
pub(super) struct ColorTransforms {
    pub(super) lum_mod: Option<f32>,
    pub(super) lum_off: Option<f32>,
    pub(super) sat_mod: Option<f32>,
    pub(super) tint: Option<f32>,
    pub(super) shade: Option<f32>,
    /// Hue offset in 60,000ths of a degree (SmartArt per-shape color variation)
    pub(super) hue_off: Option<f32>,
    /// Saturation offset in 1/1000ths of a percent
    pub(super) sat_off: Option<f32>,
}

pub(super) fn parse_color_transforms(scheme_clr: roxmltree::Node) -> ColorTransforms {
    let mut t = ColorTransforms::default();
    for child in scheme_clr
        .children()
        .filter(|n| matches!(n.tag_name().namespace(), Some(DML_NS) | Some(W14_NS)))
    {
        let val = frac_attr(child, "val");
        // hueOff/satOff/lumOff use raw integer units, not the /100_000 scaling
        let raw_val = f32_attr(child, "val");
        match child.tag_name().name() {
            "lumMod" => t.lum_mod = val,
            "lumOff" => t.lum_off = val,
            "satMod" => t.sat_mod = val,
            "tint" => t.tint = val,
            "shade" => t.shade = val,
            "hueOff" => t.hue_off = raw_val,
            "satOff" => t.sat_off = raw_val,
            _ => {}
        }
    }
    t
}

pub(crate) fn srgb_to_linear(c: u8) -> f32 {
    let s = c as f32 / 255.0;
    if s <= 0.04045 {
        s / 12.92
    } else {
        ((s + 0.055) / 1.055).powf(2.4)
    }
}

pub(crate) fn linear_to_srgb(l: f32) -> u8 {
    let s = if l <= 0.003_130_8 {
        l * 12.92
    } else {
        1.055 * l.powf(1.0 / 2.4) - 0.055
    };
    (s * 255.0).round().clamp(0.0, 255.0) as u8
}

pub(super) fn apply_color_transforms(base: [u8; 3], t: &ColorTransforms) -> [u8; 3] {
    let mut color = base;
    // Tint lightens in linear RGB too (Word online probe 2026-12-05:
    // 000000 at tint 50% prints BCBCBC, 4F81BD at 25/50/75% E3E8F1, C2CDE1,
    // 97ACD0, C00000 at 40% E8CBCB; the gamma-space blend gave 7F7F7F).
    if let Some(tint) = t.tint {
        color = color.map(|c| linear_to_srgb(1.0 - tint * (1.0 - srgb_to_linear(c))));
    }
    // Word darkens in linear RGB: 4F81BD at shade 50% prints #385D8A
    // (tokyo_welfare_infrastructure_briefing), not the gamma-space #28405E.
    if let Some(shade) = t.shade {
        color = color.map(|c| linear_to_srgb(srgb_to_linear(c) * shade));
    }
    if let Some(sat_mod) = t.sat_mod
        && (sat_mod - 1.0).abs() > 0.001
    {
        let (h, s, l) = rgb_to_hsl(color);
        color = hsl_to_rgb(h, (s * sat_mod).clamp(0.0, 1.0), l);
    }
    // Luminance in HSL (Word online probe 2026-12-05: 4F81BD at lumMod 75%
    // prints 376092 and C0504D at 50% 632523, where scaling each channel
    // gave 3B608D and 602826; with a lumOff the two agree).
    if t.lum_mod.is_some() || t.lum_off.is_some() {
        let m = t.lum_mod.unwrap_or(1.0);
        let o = t.lum_off.unwrap_or(0.0);
        let (h, s, l) = rgb_to_hsl(color);
        color = hsl_to_rgb(h, s, (l * m + o).clamp(0.0, 1.0));
    }
    // HSL offsets (used by SmartArt for per-shape color variation)
    if t.hue_off.is_some() || t.sat_off.is_some() {
        let (h, s, l) = rgb_to_hsl(color);
        // hueOff is in 60,000ths of a degree; convert to 0..1 range
        let h2 = if let Some(ho) = t.hue_off {
            (h + ho / (360.0 * 60_000.0)).rem_euclid(1.0)
        } else {
            h
        };
        // satOff is in 1/1000ths of a percent; convert to 0..1 range
        let s2 = if let Some(so) = t.sat_off {
            (s + so / 100_000.0).clamp(0.0, 1.0)
        } else {
            s
        };
        color = hsl_to_rgb(h2, s2, l);
    }
    color
}

/// Resolve a DrawingML color child (srgbClr or schemeClr with transforms).
pub(super) fn resolve_dml_color(parent: roxmltree::Node, theme: &ThemeFonts) -> Option<[u8; 3]> {
    let (node, base) = if let Some(n) = find_dml(parent, "srgbClr") {
        (n, parse_hex_color(n.attribute("val")?)?)
    } else if let Some(n) = find_dml(parent, "schemeClr") {
        (
            n,
            *theme
                .colors
                .get(resolve_theme_color_key(n.attribute("val")?))?,
        )
    } else if let Some(n) = find_dml(parent, "sysClr") {
        (n, system_color_rgb(n)?)
    } else {
        let n = find_dml(parent, "prstClr")?;
        (n, preset_color_rgb(n.attribute("val")?)?)
    };
    Some(apply_color_transforms(base, &parse_color_transforms(node)))
}

/// A `a:sysClr`'s colour: the `lastClr` its writer resolved, else Windows'
/// defaults for the two that text boxes use. Word exports the flowchart
/// boxes' `sysClr windowText` outlines black (pediatric_triage reference:
/// 2pt DeviceGray 0 strokes).
fn system_color_rgb(sys: roxmltree::Node) -> Option<[u8; 3]> {
    if let Some(rgb) = sys.attribute("lastClr").and_then(parse_hex_color) {
        return Some(rgb);
    }
    match sys.attribute("val")? {
        "windowText" => Some([0, 0, 0]),
        "window" => Some([255, 255, 255]),
        _ => None,
    }
}

/// Map an OOXML `ST_PresetColorVal` name to an RGB triple. Covers the common
/// presets (Word emits `prstClr` for shape outlines/fills — e.g. `black` for the
/// boxes in the isla Venn diagram). Unknown names return None so the caller can
/// fall back rather than guess.
fn preset_color_rgb(name: &str) -> Option<[u8; 3]> {
    Some(match name {
        "black" => [0, 0, 0],
        "white" => [255, 255, 255],
        "red" => [255, 0, 0],
        "green" => [0, 128, 0],
        "blue" => [0, 0, 255],
        "yellow" => [255, 255, 0],
        "cyan" | "aqua" => [0, 255, 255],
        "magenta" | "fuchsia" => [255, 0, 255],
        "gray" | "grey" => [128, 128, 128],
        "ltGray" | "lightGray" | "lightGrey" => [211, 211, 211],
        "dkGray" | "darkGray" | "darkGrey" => [169, 169, 169],
        "silver" => [192, 192, 192],
        "orange" => [255, 165, 0],
        "purple" => [128, 0, 128],
        "brown" => [165, 42, 42],
        "pink" => [255, 192, 203],
        "gold" => [255, 215, 0],
        "navy" => [0, 0, 128],
        "teal" => [0, 128, 128],
        "lime" => [0, 255, 0],
        "maroon" => [128, 0, 0],
        "olive" => [128, 128, 0],
        "darkRed" => [139, 0, 0],
        "darkGreen" => [0, 100, 0],
        "darkBlue" => [0, 0, 139],
        _ => return None,
    })
}

/// Extract solid fill color from a shape/text properties node.
pub(super) fn parse_solid_fill(sp_pr: roxmltree::Node, theme: &ThemeFonts) -> Option<[u8; 3]> {
    let fill = find_dml(sp_pr, "solidFill")?;
    resolve_dml_color(fill, theme)
}

/// The opacity a shape's own `a:solidFill` colour gives with `a:alpha`,
/// when below 1. Word paints such a fill through a /ca graphics state
/// (pediatric_triage: FF0000 alpha 45098 exports as fill 1 0 0, alpha .45098).
pub(super) fn solid_fill_alpha(sp_pr: roxmltree::Node) -> Option<f32> {
    let colour = find_dml(sp_pr, "solidFill")?
        .children()
        .find(|n| n.is_element())?;
    find_dml(colour, "alpha")
        .and_then(|a| frac_attr(a, "val"))
        .filter(|&a| a < 1.0)
}

/// Parse an `a:ln` stroke node into (color, width-in-points). `a:noFill` → None;
/// width defaults to 0.75pt when the `w` attribute is absent.
pub(super) fn parse_line_stroke(ln: roxmltree::Node, theme: &ThemeFonts) -> Option<([u8; 3], f32)> {
    if find_dml(ln, "noFill").is_some() {
        return None;
    }
    let color = parse_solid_fill(ln, theme)?;
    let width = emu_attr_opt(ln, "w").unwrap_or(0.75);
    Some((color, width))
}

fn rgb_to_hsl(c: [u8; 3]) -> (f32, f32, f32) {
    let r = c[0] as f32 / 255.0;
    let g = c[1] as f32 / 255.0;
    let b = c[2] as f32 / 255.0;
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    if (max - min).abs() < f32::EPSILON {
        return (0.0, 0.0, l);
    }
    let d = max - min;
    let s = if l > 0.5 {
        d / (2.0 - max - min)
    } else {
        d / (max + min)
    };
    let h = if (max - r).abs() < f32::EPSILON {
        ((g - b) / d + if g < b { 6.0 } else { 0.0 }) / 6.0
    } else if (max - g).abs() < f32::EPSILON {
        ((b - r) / d + 2.0) / 6.0
    } else {
        ((r - g) / d + 4.0) / 6.0
    };
    (h, s, l)
}

fn hsl_to_rgb(h: f32, s: f32, l: f32) -> [u8; 3] {
    if s.abs() < f32::EPSILON {
        let v = (l * 255.0).round().clamp(0.0, 255.0) as u8;
        return [v, v, v];
    }
    let q = if l < 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let p = 2.0 * l - q;
    let hue_to_rgb = |t: f32| -> f32 {
        let t = ((t % 1.0) + 1.0) % 1.0;
        if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 1.0 / 2.0 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        }
    };
    [
        (hue_to_rgb(h + 1.0 / 3.0) * 255.0)
            .round()
            .clamp(0.0, 255.0) as u8,
        (hue_to_rgb(h) * 255.0).round().clamp(0.0, 255.0) as u8,
        (hue_to_rgb(h - 1.0 / 3.0) * 255.0)
            .round()
            .clamp(0.0, 255.0) as u8,
    ]
}

#[cfg(test)]
mod tests {
    use super::*;

    fn resolve(fill: &str) -> Option<[u8; 3]> {
        let xml = format!(
            r#"<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{fill}</a:solidFill>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        resolve_dml_color(doc.root_element(), &ThemeFonts::default())
    }

    #[test]
    fn system_colour_takes_its_last_value_or_the_windows_default() {
        assert_eq!(
            resolve(r#"<a:sysClr val="windowText" lastClr="000000"/>"#),
            Some([0, 0, 0])
        );
        assert_eq!(
            resolve(r#"<a:sysClr val="window" lastClr="FFFFFE"/>"#),
            Some([255, 255, 254])
        );
        assert_eq!(
            resolve(r#"<a:sysClr val="window"/>"#),
            Some([255, 255, 255])
        );
        assert_eq!(resolve(r#"<a:sysClr val="hotLight"/>"#), None);
    }

    #[test]
    fn solid_fill_alpha_below_one_is_the_fill_opacity() {
        let alpha = |fill: &str| {
            let xml = format!(
                r#"<wps:spPr xmlns:wps="w" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill>{fill}</a:solidFill><a:ln><a:solidFill><a:srgbClr val="000000"><a:alpha val="10000"/></a:srgbClr></a:solidFill></a:ln></wps:spPr>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            solid_fill_alpha(doc.root_element())
        };
        assert_eq!(
            alpha(r#"<a:srgbClr val="FF0000"><a:alpha val="45098"/></a:srgbClr>"#),
            Some(0.45098)
        );
        assert_eq!(alpha(r#"<a:srgbClr val="FF0000"/>"#), None);
        assert_eq!(
            alpha(r#"<a:schemeClr val="accent1"><a:alpha val="100000"/></a:schemeClr>"#),
            None
        );
    }
}
