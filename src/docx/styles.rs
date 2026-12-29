use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};

use crate::fast_hash::FastMap;
use crate::model::{
    Alignment, CellBorder, CellVAlign, LineSpacing, TabStop, TableAlignment, TextFill, TextGlow,
    TextOutline, TextShadow,
};

pub(super) use super::theme::*;
use super::wordart::{parse_text_fill, parse_text_glow, parse_text_outline, parse_text_shadow};
use super::{
    WML_NS, extract_indent_chars, extract_indents, frame_attrs, highlight_color, merge_tab_stops,
    parse_cell_border, parse_cell_border_left, parse_cell_border_right, parse_on_off,
    parse_one_border, parse_paragraph_borders, parse_run_shd, parse_tab_stops_with_clears,
    parse_text_color, read_zip_text, twips_attr, twips_to_pts, wml, wml_attr, wml_bool,
};

/// `w:lang`: the languages of Latin (`val`), East Asian (`eastAsia`) and
/// complex-script (`bidi`) text. Only well-formed tags: Word writes "x-none"
/// for "no language".
pub(super) fn parse_lang(rpr: roxmltree::Node) -> (Option<String>, Option<String>, Option<String>) {
    let Some(lang) = wml(rpr, "lang") else {
        return (None, None, None);
    };
    let tag = |attr| {
        lang.attribute((WML_NS, attr))
            .filter(|v| is_lang_tag(v))
            .map(str::to_string)
    };
    (tag("val"), tag("eastAsia"), tag("bidi"))
}

/// A BCP 47-shaped language tag: a 2–3 letter language, then alphanumeric subtags.
fn is_lang_tag(tag: &str) -> bool {
    let mut parts = tag.split('-');
    parts
        .next()
        .is_some_and(|p| (2..=3).contains(&p.len()) && p.chars().all(|c| c.is_ascii_alphabetic()))
        && parts.all(|p| (1..=8).contains(&p.len()) && p.chars().all(|c| c.is_ascii_alphanumeric()))
}

type PlainComplexFace = Option<Option<&'static str>>;

#[derive(Default)]
pub(super) struct StyleDefaults {
    /// `doNotUseHTMLParagraphAutoSpacing` (settings): auto spacing flags off.
    pub(super) no_html_auto_spacing: bool,
    pub(super) no_indent_as_num_tab: bool,
    /// Before compatibilityMode 15 a wrapping frame without `w:vAnchor` is
    /// anchored to its paragraph (`parse_frame_props`).
    pub(super) frames_default_to_text: bool,
    /// From compatibilityMode 15 a float that text wraps around is stacked
    /// with the shapes in front of the text whatever its `behindDoc`
    /// (`images::anchor_z_order`).
    pub(super) wrapping_floats_in_front: bool,
    /// Before compatibilityMode 15 an anchor aligned left or right on the
    /// page goes beside the text (`HRelativeFrom::LegacyPage`).
    pub(super) legacy_page_align: bool,
    /// No docDefaults in a document from before Word 2010 layout: its lines may
    /// end in a hanging Latin mark (`paragraph::latin_marks_hang`).
    pub(super) latin_marks_hang: bool,
    /// The characters of a run Word writes as one text matrix
    /// (`runs::break_into_writer_pieces`).
    pub(super) writer_piece: usize,
    pub(super) font_size: f32,
    pub(super) font_name: String,
    pub(super) east_asia_font: Option<String>,
    pub(super) east_asia_slot: Option<String>,
    pub(super) cs_font: Option<String>,
    pub(super) space_before: f32,
    pub(super) space_after: f32,
    pub(super) before_autospacing: bool,
    pub(super) after_autospacing: bool,
    pub(super) line_spacing: LineSpacing,
    pub(super) kern_threshold: Option<f32>,
    /// `w14:ligatures` with standard ligatures on.
    pub(super) ligatures: bool,
    pub(super) number_forms: crate::model::NumberForms,
    /// Whether Word draws `w14:ligatures` at all: with
    /// `DocumentSettings::open_type_features` only (Word online probes
    /// 2026-12-03: Calibri "fi ti" draws its liga glyphs only then).
    pub(super) ligatures_allowed: bool,
    /// fontTable fonts whose `w:sig` declares no Latin-1 code page
    /// (`FontTableEntry::latin_code_page`), each with the face Word draws
    /// it in when missing: its altName, else `family_fallback`.
    pub(super) latinless_fonts: std::sync::Arc<HashMap<String, String>>,
    /// The fonts the conversion draws with, for what Word decides by a
    /// face's glyphs (`runs::split_run_by_script`); none in parser tests.
    pub(super) fonts: Option<&'static crate::fonts::FontIndex>,
    /// What `fonts` has answered `plain_complex_fonts`, by face (name, bold,
    /// italic) and letter; None for a letter that stays in the face.
    plain_complex: RefCell<FastMap<(String, bool, bool), FastMap<char, PlainComplexFace>>>,
    pub(super) position: Option<f32>,
    pub(super) bold: bool,
    pub(super) italic: bool,
    pub(super) caps: bool,
    pub(super) small_caps: bool,
    pub(super) vanish: bool,
    pub(super) strikethrough: bool,
    pub(super) dstrike: bool,
    pub(super) underline: bool,
    pub(super) underline_style: crate::model::UnderlineStyle,
    pub(super) underline_color: Option<[u8; 3]>,
    pub(super) color: Option<Option<[u8; 3]>>,
    pub(super) char_spacing: f32,
    pub(super) text_scale: Option<f32>,
    pub(super) lang: Option<String>,
    pub(super) lang_east_asia: Option<String>,
    pub(super) lang_bidi: Option<String>,
    pub(super) complex: ComplexProps,
    pub(super) bidi: bool,
    pub(super) widow_control: bool,
    pub(super) text_alignment: crate::model::TextAlignment,
    pub(super) indent_left: f32,
    pub(super) indent_right: f32,
    pub(super) indent_hanging: f32,
    pub(super) indent_first_line: f32,
    pub(super) alignment: Alignment,
}

#[derive(Default)]
pub(super) struct ParagraphStyle {
    /// The style's own `w:rPr`, inherited field by field along basedOn.
    pub(super) run: RunProps,
    /// `w:bidi`: a right-to-left paragraph.
    pub(super) bidi: Option<bool>,
    pub(super) space_before: Option<f32>,
    pub(super) space_after: Option<f32>,
    pub(super) space_before_autospacing: Option<bool>,
    pub(super) space_after_autospacing: Option<bool>,
    /// `w:beforeLines` / `w:afterLines` in hundredths of a line, resolved
    /// against the section's line unit in `parse_paragraph_spacing`.
    pub(super) space_before_lines: Option<f32>,
    pub(super) space_after_lines: Option<f32>,
    pub(super) alignment: Option<Alignment>,
    /// `kashida_fraction` of the `jc` that sets `alignment`, so the two
    /// inherit together.
    pub(super) kashida: Option<f32>,
    pub(super) contextual_spacing: Option<bool>,
    pub(super) keep_next: Option<bool>,
    pub(super) keep_lines: Option<bool>,
    /// `w:wordWrap`; false breaks words at the line end.
    pub(super) word_wrap: Option<bool>,
    pub(super) overflow_punct: Option<bool>,
    pub(super) widow_control: Option<bool>,
    pub(super) text_alignment: Option<crate::model::TextAlignment>,
    pub(super) page_break_before: Option<bool>,
    pub(super) line_spacing: Option<LineSpacing>,
    pub(super) indent_left: Option<f32>,
    pub(super) indent_right: Option<f32>,
    pub(super) indent_hanging: Option<f32>,
    pub(super) indent_first_line: Option<f32>,
    /// Character-unit indents, resolved per paragraph (`apply_indent_chars`).
    pub(super) indent_chars: super::IndentChars,
    pub(super) borders: super::ParagraphBorderSides,
    pub(super) shading: Option<[u8; 3]>,
    pub(super) based_on: Option<String>,
    /// `w:link`: the character half of a linked style. A run in this
    /// paragraph style whose rStyle names it takes nothing from it (own, never
    /// inherited).
    pub(super) link: Option<String>,
    pub(super) tab_stops: Vec<TabStop>,
    pub(super) clear_tab_positions: Vec<f32>,
    pub(super) num_id: Option<String>,
    pub(super) num_ilvl: Option<u8>,
    /// The style's indentation sits above its numbering's: walking up from
    /// this style, an own w:ind comes before (or with) an own w:numPr.
    pub(super) ind_over_numbering: bool,
    pub(super) outline_level: Option<u8>,
    pub(super) snap_to_grid: Option<bool>,
    pub(super) auto_space_de: Option<bool>,
    pub(super) auto_space_dn: Option<bool>,
    /// The style's framePr attributes; ponytail: basedOn passes the closest
    /// one on whole, merge per attribute if a chain ever splits them.
    pub(super) frame_attrs: Option<super::FrameAttrs>,
}

/// Run properties read from one `w:rPr`; every field is `None` when the
/// element doesn't set it. Shared by docDefaults, paragraph styles,
/// character styles (which are exactly this) and inline runs.
#[derive(Clone, Default)]
pub(super) struct RunProps {
    pub(super) font_size: Option<f32>,
    pub(super) font_name: Option<String>,
    pub(super) east_asia_font: Option<String>,
    /// See `theme::east_asia_slot_from_node`.
    pub(super) east_asia_slot: Option<String>,
    /// `w:rFonts@hint="eastAsia"`: the ambiguous characters (curly quotes,
    /// dashes, …) are East Asian text, drawn full-width and spaced like
    /// ideographs.
    pub(super) east_asia_hint: Option<bool>,
    pub(super) cs_font: Option<String>,
    pub(super) bold: Option<bool>,
    pub(super) italic: Option<bool>,
    pub(super) underline: Option<bool>,
    pub(super) underline_style: Option<crate::model::UnderlineStyle>,
    /// The `w:u` colour; `None` (or `auto`) draws in the text colour.
    pub(super) underline_color: Option<[u8; 3]>,
    pub(super) strikethrough: Option<bool>,
    pub(super) dstrike: Option<bool>,
    pub(super) caps: Option<bool>,
    pub(super) small_caps: Option<bool>,
    pub(super) lang: Option<String>,
    pub(super) lang_east_asia: Option<String>,
    pub(super) lang_bidi: Option<String>,
    pub(super) vanish: Option<bool>,
    pub(super) color: Option<Option<[u8; 3]>>,
    pub(super) highlight: Option<[u8; 3]>,
    /// Run-level shading from `w:rPr/w:shd`. `None` means "no explicit color
    /// here"; callers inherit from basedOn. Word treats `w:val="nil"` and
    /// `w:fill="auto"` as "no color," not as a clearing override.
    pub(super) shading: Option<[u8; 3]>,
    pub(super) border: Option<crate::model::ParagraphBorder>,
    /// See `Run::words_apart`.
    pub(super) words_apart: Option<bool>,
    pub(super) char_spacing: Option<f32>,
    /// `w:w` in percent (`runs::text_scale`).
    pub(super) text_scale: Option<f32>,
    pub(super) kern_threshold: Option<f32>,
    /// `w14:ligatures`: whether its value includes standard ligatures.
    pub(super) ligatures: Option<bool>,
    /// `w14:numSpacing` and `w14:numForm` (`parse_number_feature`).
    pub(super) num_spacing: Option<Option<[u8; 4]>>,
    pub(super) num_form: Option<Option<[u8; 4]>>,
    /// `w:position`: points the run is raised (negative: lowered).
    pub(super) position: Option<f32>,
    pub(super) text_outline: Option<TextOutline>,
    pub(super) text_fill: Option<TextFill>,
    pub(super) text_shadow: Option<TextShadow>,
    pub(super) text_glow: Option<TextGlow>,
    pub(super) complex: ComplexProps,
}

/// Complex-script formatting (`w:szCs`, `w:bCs`, `w:iCs`) and the two run
/// flags that switch a run over to it (`w:rtl`, `w:cs`). Inherited like the
/// other run properties, field by field.
#[derive(Clone, Copy, Default, PartialEq)]
pub(super) struct ComplexProps {
    pub(super) size: Option<f32>,
    pub(super) bold: Option<bool>,
    pub(super) italic: Option<bool>,
    pub(super) rtl: Option<bool>,
    pub(super) cs: Option<bool>,
}

impl ComplexProps {
    fn parse(rpr: roxmltree::Node) -> Self {
        Self {
            size: half_points(rpr, "szCs"),
            bold: wml_bool(rpr, "bCs"),
            italic: wml_bool(rpr, "iCs"),
            rtl: wml_bool(rpr, "rtl"),
            cs: wml_bool(rpr, "cs"),
        }
    }

    /// Each property from `self`, else from `fallback` (the next level up).
    pub(super) fn or(self, fallback: Self) -> Self {
        Self {
            size: self.size.or(fallback.size),
            bold: self.bold.or(fallback.bold),
            italic: self.italic.or(fallback.italic),
            rtl: self.rtl.or(fallback.rtl),
            cs: self.cs.or(fallback.cs),
        }
    }

    /// Word formats a run with its complex-script properties (cs font,
    /// szCs, bCs, iCs) only when it is marked `w:rtl` or `w:cs`, and then
    /// all of its text, Latin included. Arabic letters in a plain run take
    /// the run's own size, bold and italic (Word probes 2026-10-13: szCs 20
    /// on a plain run leaves its Arabic at sz 12; bCs alone bolds nothing).
    pub(super) fn applies(self) -> bool {
        self.rtl == Some(true) || self.cs == Some(true)
    }
}

pub(super) fn parse_run_props(rpr: roxmltree::Node, theme: &ThemeFonts) -> RunProps {
    let rfonts = wml(rpr, "rFonts");
    let (lang, lang_east_asia, lang_bidi) = parse_lang(rpr);
    RunProps {
        font_size: parse_font_size(rpr),
        font_name: rfonts.and_then(|rf| resolve_font_from_node_opt(rf, theme)),
        east_asia_font: rfonts.and_then(|rf| resolve_east_asia_font_from_node(rf, theme)),
        east_asia_slot: rfonts.and_then(|rf| super::theme::east_asia_slot_from_node(rf, theme)),
        east_asia_hint: rfonts
            .and_then(|rf| rf.attribute((WML_NS, "hint")))
            .map(|hint| hint == "eastAsia"),
        cs_font: rfonts.and_then(|rf| resolve_cs_font_from_node(rf, theme)),
        bold: wml_bool(rpr, "b"),
        italic: wml_bool(rpr, "i"),
        underline: parse_underline(rpr),
        underline_style: parse_underline_style(rpr),
        underline_color: parse_underline_color(rpr, theme),
        strikethrough: wml_bool(rpr, "strike"),
        dstrike: wml_bool(rpr, "dstrike"),
        caps: wml_bool(rpr, "caps"),
        small_caps: wml_bool(rpr, "smallCaps"),
        lang,
        lang_east_asia,
        lang_bidi,
        vanish: wml_bool(rpr, "vanish"),
        color: wml_attr(rpr, "color").and_then(parse_text_color),
        highlight: wml_attr(rpr, "highlight")
            .and_then(|n| highlight_color(n, theme.css_highlights)),
        shading: parse_run_shd(rpr),
        border: wml(rpr, "bdr").and_then(parse_one_border),
        words_apart: wml(rpr, "bdr")
            .map(|b| b.attribute((WML_NS, "frame")).is_some_and(parse_on_off)),
        char_spacing: parse_char_spacing(rpr),
        text_scale: wml_attr(rpr, "w").map(super::runs::text_scale),
        kern_threshold: parse_kern(rpr),
        ligatures: parse_ligatures(rpr),
        num_spacing: parse_number_feature(
            rpr,
            "numSpacing",
            [("proportional", *b"pnum"), ("tabular", *b"tnum")],
        ),
        num_form: parse_number_feature(
            rpr,
            "numForm",
            [("lining", *b"lnum"), ("oldStyle", *b"onum")],
        ),
        position: half_points(rpr, "position"),
        text_outline: parse_text_outline(rpr, theme),
        text_fill: parse_text_fill(rpr, theme),
        text_shadow: parse_text_shadow(rpr, theme),
        text_glow: parse_text_glow(rpr, theme),
        complex: ComplexProps::parse(rpr),
    }
}

impl RunProps {
    /// Takes every property this style leaves unset from its basedOn parent.
    fn inherit(&mut self, parent: &RunProps) {
        macro_rules! fill {
            ($($f:ident),+ $(,)?) => {{
                // Exhaustive on purpose: a new field fails to compile until it is listed here.
                let RunProps { $($f),+, complex } = parent;
                $(if self.$f.is_none() { self.$f = $f.clone(); })+
                self.complex = self.complex.or(*complex);
            }};
        }
        fill!(
            font_size,
            font_name,
            east_asia_font,
            east_asia_slot,
            east_asia_hint,
            cs_font,
            bold,
            italic,
            underline,
            underline_style,
            underline_color,
            strikethrough,
            dstrike,
            caps,
            small_caps,
            lang,
            lang_east_asia,
            lang_bidi,
            vanish,
            color,
            highlight,
            shading,
            border,
            words_apart,
            char_spacing,
            text_scale,
            kern_threshold,
            ligatures,
            num_spacing,
            num_form,
            position,
            text_outline,
            text_fill,
            text_shadow,
            text_glow,
        );
    }
}

#[derive(Clone, Copy)]
pub(super) struct TableBordersDef {
    pub(super) top: CellBorder,
    pub(super) bottom: CellBorder,
    pub(super) left: CellBorder,
    pub(super) right: CellBorder,
    pub(super) inside_h: CellBorder,
    pub(super) inside_v: CellBorder,
}

/// A `w:tblBorders` or `w:tcBorders` set.
pub(super) fn parse_table_borders_def(bdr_node: roxmltree::Node) -> TableBordersDef {
    TableBordersDef {
        top: parse_cell_border(bdr_node, "top"),
        bottom: parse_cell_border(bdr_node, "bottom"),
        left: parse_cell_border_left(bdr_node),
        right: parse_cell_border_right(bdr_node),
        inside_h: parse_cell_border(bdr_node, "insideH"),
        inside_v: parse_cell_border(bdr_node, "insideV"),
    }
}

/// A table style's complex-script run formatting, whole or for one region:
/// `w:rFonts@cs` with `w:szCs`, `w:bCs`, `w:iCs`. A `w:rtl` or `w:cs` run in
/// a cell inherits these where a plain run inherits the Latin ones.
#[derive(Clone, Default)]
pub(in crate::docx) struct TableComplexRun {
    pub(super) font: Option<String>,
    pub(super) props: ComplexProps,
}

impl TableComplexRun {
    fn parse(rpr: roxmltree::Node, theme: &ThemeFonts) -> Self {
        Self {
            font: wml(rpr, "rFonts").and_then(|rf| resolve_cs_font_from_node(rf, theme)),
            props: ComplexProps::parse(rpr),
        }
    }

    /// Each property from `self`, else from `fallback`.
    pub(super) fn or(self, fallback: &Self) -> Self {
        Self {
            font: self.font.or_else(|| fallback.font.clone()),
            props: self.props.or(fallback.props),
        }
    }

    fn is_empty(&self) -> bool {
        self.font.is_none() && self.props == ComplexProps::default()
    }
}

/// Conditional formatting for a specific table region (e.g. firstRow, band1Horz).
pub(super) struct TableConditionalFormat {
    pub(super) borders: Option<TableBordersDef>,
    pub(super) shading: Option<[u8; 3]>,
    pub(super) bold: Option<bool>,
    pub(super) italic: Option<bool>,
    pub(super) color: Option<Option<[u8; 3]>>,
    pub(super) font_size: Option<f32>,
    pub(super) font_name: Option<String>,
    pub(super) complex: TableComplexRun,
}

/// Full table style definition including conditional overrides.
pub(super) struct TableStyleDef {
    pub(super) base_borders: Option<TableBordersDef>,
    pub(super) base_font_size: Option<f32>,
    pub(super) base_font_name: Option<String>,
    pub(super) base_bold: Option<bool>,
    pub(super) base_italic: Option<bool>,
    pub(super) base_complex: TableComplexRun,
    /// Conditional overrides keyed by type: "firstRow", "lastRow", "firstCol",
    /// "lastCol", "band1Horz", "band2Horz", "band1Vert", "band2Vert",
    /// "nwCell", "neCell", "swCell", "seCell"
    pub(super) conditionals: HashMap<String, TableConditionalFormat>,
    /// `w:tblPr/w:tblCellMar`, top/left/bottom/right, unset sides `None`.
    pub(super) cell_margins: [Option<f32>; 4],
    /// `w:tblPr/w:jc`: tables in the style centre or right-align like a
    /// direct jc (issue #145's "Centered table" style).
    pub(super) jc: Option<TableAlignment>,
    /// `w:tcPr/w:vAlign`: every cell's vertical alignment unless it sets its
    /// own (issue #145's vertically merged "Vertical group" cell).
    pub(super) v_align: Option<CellVAlign>,
    /// The style's `w:pPr/w:spacing` before/after and line rule: cell
    /// paragraphs take them over docDefaults.
    pub(super) space_before: Option<f32>,
    pub(super) space_after: Option<f32>,
    pub(super) line_spacing: Option<LineSpacing>,
    /// The style's `w:pPr/w:jc`: cell paragraphs that set no alignment of
    /// their own or through their paragraph style take it (a two-column
    /// letter in a "Table Grid" whose style justifies: Word's lines reach
    /// the column edge, ours stopped short by a word).
    pub(super) alignment: Option<Alignment>,
    pub(super) based_on: Option<String>,
}

impl StyleDefaults {
    /// `fonts::plain_complex_fonts` for a run's text, asking about each
    /// letter of a face once a document: an answer depends on the face and
    /// the letter alone, and every question opens two font files.
    pub(super) fn plain_complex_fonts(
        &self,
        name: &str,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Vec<(char, Option<&'static str>)> {
        let mut answered = self.plain_complex.borrow_mut();
        let known = answered.entry((name.to_owned(), bold, italic)).or_default();
        let unasked: String = text
            .chars()
            .filter(|c| super::is_complex_script_char(*c) && !known.contains_key(c))
            .collect();
        if !unasked.is_empty() {
            known.extend(unasked.chars().map(|c| (c, None)));
            let leaving =
                crate::fonts::plain_complex_fonts(self.fonts, name, bold, italic, &unasked);
            known.extend(leaving.into_iter().map(|(c, face)| (c, Some(face))));
        }
        text.chars()
            .filter_map(|c| Some((c, (*known.get(&c)?)?)))
            .collect()
    }
}

pub(super) struct StylesInfo {
    pub(super) defaults: StyleDefaults,
    pub(super) paragraph_styles: HashMap<String, ParagraphStyle>,
    pub(super) character_styles: HashMap<String, RunProps>,
    pub(super) table_styles: HashMap<String, TableStyleDef>,
    /// A `w:type="table"` style marked `w:default="1"` exists.
    pub(super) has_default_table_style: bool,
    /// Maps style ID → display name (for STYLEREF resolution)
    pub(super) style_id_to_name: HashMap<String, String>,
    /// The styleId of the default paragraph style (w:default="1" w:type="paragraph").
    /// Locale-dependent: "Normal" (English), "Normalny" (Polish), "Standard" (German/LibreOffice), etc.
    pub(super) default_paragraph_style_id: String,
}

impl StylesInfo {
    /// The paragraph style `ppr`'s `w:pStyle` names, with its id, else the
    /// default paragraph style: Word falls back to Normal, not to docDefaults,
    /// when the id is missing or names a character style (a header whose
    /// pStyle is "BodyTextIndentChar" prints in Normal's Arial 9 with no
    /// space after, not docDefaults' Calibri 11 with 8pt; its extra height
    /// pushed a whole body 4pt down).
    pub(super) fn paragraph_style_of<'a>(
        &'a self,
        ppr: Option<roxmltree::Node<'a, 'a>>,
    ) -> (&'a str, Option<&'a ParagraphStyle>) {
        let id = ppr
            .and_then(|ppr| wml_attr(ppr, "pStyle"))
            .filter(|id| self.paragraph_styles.contains_key(*id))
            .unwrap_or(&self.default_paragraph_style_id);
        (id, self.paragraph_styles.get(id))
    }
}

/// The share of the section's text width a kashida `jc` keeps free when
/// breaking lines (Word probes 2026-11-08, Latin text: mediumKashida breaks
/// as if 10% of the text width were gone, highKashida 20%, lowKashida none;
/// indents and font size don't change it, and lines still justify to the
/// full measure). ponytail: Arabic text not probed.
pub(super) fn kashida_fraction(val: &str) -> f32 {
    match val {
        "mediumKashida" => 0.1,
        "highKashida" => 0.2,
        _ => 0.0,
    }
}

pub(super) fn parse_alignment(val: &str) -> Alignment {
    match val {
        "center" => Alignment::Center,
        "right" | "end" => Alignment::Right,
        // Kashida variants are Arabic justification flavors: without shaping we
        // can't elongate glyphs, but plain justify beats falling back to left.
        //
        // thaiDistribute is Thai-specific: case77's reference shows Word leaving
        // a Latin thaiDistribute line at its natural width while stretching a
        // plain `distribute` line of the same shape, so it behaves as ordinary
        // justify here. Whether Thai script triggers real distribution is
        // untested — no Thai fixture yet.
        "both" | "mediumKashida" | "highKashida" | "lowKashida" | "thaiDistribute" => {
            Alignment::Justify
        }
        "distribute" => Alignment::Distribute,
        _ => Alignment::Left,
    }
}

/// A half-point child value (`w:sz`, `w:kern`) in points.
pub(super) fn half_points(rpr: roxmltree::Node, name: &str) -> Option<f32> {
    wml_attr(rpr, name)
        .and_then(|v| v.parse::<f32>().ok())
        .map(|hp| hp / 2.0)
}

pub(super) fn parse_font_size(rpr: roxmltree::Node) -> Option<f32> {
    half_points(rpr, "sz")
}

fn parse_kern(rpr: roxmltree::Node) -> Option<f32> {
    half_points(rpr, "kern")
}

/// `w14:ligatures`: whether the value includes standard ligatures (the
/// OpenType `liga` feature). The contextual, historical and discretional
/// parts are left out: Word online drew Calibri "fi ti" alike with
/// `contextual`, `historicalDiscretional` and `none` (probes 2026-12-03).
fn parse_ligatures(rpr: roxmltree::Node) -> Option<bool> {
    let node = super::xml::find_child(rpr, "ligatures", super::xml::W14_NS)?;
    let val = node.attribute((super::xml::W14_NS, "val"))?;
    Some(val.starts_with("standard") || val == "all")
}

/// `w14:numSpacing` / `w14:numForm`: the OpenType feature its value turns
/// on, `Some(None)` for `default` (the font's own figures), which a style
/// below can set to undo one inherited.
fn parse_number_feature(
    rpr: roxmltree::Node,
    name: &str,
    features: [(&str, [u8; 4]); 2],
) -> Option<Option<[u8; 4]>> {
    let node = super::xml::find_child(rpr, name, super::xml::W14_NS)?;
    let val = node.attribute((super::xml::W14_NS, "val"))?;
    Some(
        features
            .iter()
            .find(|(v, _)| *v == val)
            .map(|&(_, tag)| tag),
    )
}

/// rFonts ascii (falling back to hAnsi) typeface name. Deliberately ignores
/// theme fonts — callers needing theme resolution use resolve_font_from_node.
pub(super) fn rfonts_ascii_name(rpr: roxmltree::Node) -> Option<String> {
    wml(rpr, "rFonts")
        .and_then(|rf| {
            rf.attribute((WML_NS, "ascii"))
                .or_else(|| rf.attribute((WML_NS, "hAnsi")))
        })
        .map(|s| s.to_string())
}

// Underline state comes from the w:val attribute, not the presence of <w:u>.
// A bare <w:u> with no val is "no underline applied" in Word (inherit), so
// returning None lets basedOn/defaults resolve it instead of forcing it on.
fn parse_underline(rpr: roxmltree::Node) -> Option<bool> {
    wml_attr(rpr, "u").map(|v| v != "none")
}

/// `w:u`'s colour: its `w:themeColor` beats `w:color`, as in Word's online
/// export (underline-color: accent2 drawn over a stated 000000); `auto`
/// leaves the text colour. ponytail: themeTint/themeShade are not applied.
fn parse_underline_color(rpr: roxmltree::Node, theme: &ThemeFonts) -> Option<[u8; 3]> {
    let u = wml(rpr, "u")?;
    u.attribute((WML_NS, "themeColor"))
        .and_then(|t| theme.colors.get(super::resolve_theme_color_key(t)).copied())
        .or_else(|| {
            u.attribute((WML_NS, "color"))
                .filter(|c| *c != "auto")
                .and_then(super::parse_hex_color)
        })
}

fn parse_underline_style(rpr: roxmltree::Node) -> Option<crate::model::UnderlineStyle> {
    wml_attr(rpr, "u").map(crate::model::UnderlineStyle::parse)
}

pub(super) fn parse_char_spacing(rpr: roxmltree::Node) -> Option<f32> {
    wml(rpr, "spacing").and_then(|n| twips_attr(n, "val"))
}

/// `w:spacing @line/@lineRule`, or None when `@line` is absent.
pub(super) fn parse_line_spacing(spacing_node: roxmltree::Node) -> Option<LineSpacing> {
    let line_val = spacing_node
        .attribute((WML_NS, "line"))?
        .parse::<f32>()
        .ok()?;
    Some(match spacing_node.attribute((WML_NS, "lineRule")) {
        Some("exact") => LineSpacing::Exact(twips_to_pts(line_val)),
        Some("atLeast") => LineSpacing::AtLeast(twips_to_pts(line_val)),
        _ => LineSpacing::Auto(line_val / 240.0),
    })
}

/// Word gives its built-in "heading N" styles outline level N−1 even when the
/// style omits `w:outlineLvl` (it tags and bookmarks them as headings).
pub(super) fn builtin_heading_level(name: &str) -> Option<u8> {
    let level = name
        .to_ascii_lowercase()
        .strip_prefix("heading ")?
        .parse::<u8>()
        .ok()?;
    (1..=9).contains(&level).then(|| level - 1)
}

/// The stock Normal.dotm's docDefaults: theme fonts, 12pt, kerning from 1pt,
/// 8pt after, 278 auto lines.
const NORMAL_TEMPLATE_DEFAULTS: &str = concat!(
    r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" "#,
    r#"w:eastAsiaTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>"#,
    r#"<w:kern w:val="2"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault>"#,
    r#"<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/>"#,
    r#"</w:pPr></w:pPrDefault></w:docDefaults>"#,
);

/// styles.xml after Word refreshed it from Normal.dotm: the template's
/// docDefaults and a default paragraph style with no formatting of its own
/// (Word then sets 12pt text under an 11pt Normal and steps 278 lines under
/// a 259 Normal). The template's other styles are Word's
/// built-in ones, which the file already carries.
fn with_normal_template(xml: &str) -> String {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return xml.to_string();
    };
    let root = doc.root_element();
    if !root.has_children() {
        // `with_template_doc_defaults` replaces it whole.
        return xml.to_string();
    }
    let defaults = template_defaults_for(root);
    let mut edits: Vec<(std::ops::Range<usize>, String)> = Vec::new();
    match wml(root, "docDefaults") {
        Some(n) => edits.push((n.range(), defaults)),
        None => edits.push((doc_defaults_insertion_point(root), defaults)),
    }
    if let Some(normal) = root.children().find(|n| {
        n.tag_name().name() == "style"
            && n.attribute((WML_NS, "type")) == Some("paragraph")
            && n.attribute((WML_NS, "default"))
                .is_some_and(super::parse_on_off)
    }) {
        for pr in ["pPr", "rPr"]
            .into_iter()
            .filter_map(|name| wml(normal, name))
        {
            edits.push((pr.range(), String::new()));
        }
    }
    edits.sort_by_key(|(r, _)| std::cmp::Reverse(r.start));
    let mut out = xml.to_string();
    for (range, text) in edits {
        out.replace_range(range, &text);
    }
    out
}

/// NORMAL_TEMPLATE_DEFAULTS written with the styles part's own WML prefix.
fn template_defaults_for(root: roxmltree::Node) -> String {
    let prefix = match root.lookup_prefix(WML_NS) {
        Some("") | None => String::new(),
        Some(p) => format!("{p}:"),
    };
    NORMAL_TEMPLATE_DEFAULTS.replace("w:", &prefix)
}

fn doc_defaults_insertion_point(root: roxmltree::Node) -> std::ops::Range<usize> {
    let at = root
        .first_child()
        .map_or(root.range().end, |c| c.range().start);
    at..at
}

/// Without docDefaults (or without a styles part at all) Word lays the
/// document out with Normal.dotm's: 12pt theme minor font, 8pt after, 278
/// auto lines (a bare 16pt Calibri Light paragraph steps 30.48 = 19.5 ×
/// 1.158 + 8, not 19.5).
fn with_template_doc_defaults(xml: Option<String>) -> String {
    let template_only =
        || format!(r#"<w:styles xmlns:w="{WML_NS}">{NORMAL_TEMPLATE_DEFAULTS}</w:styles>"#);
    let Some(xml) = xml else {
        return template_only();
    };
    let Ok(doc) = roxmltree::Document::parse(&xml) else {
        return xml;
    };
    let root = doc.root_element();
    // A bare `<w:styles/>` says no more than a missing part, and has no inside
    // to insert the template's docDefaults into.
    if !root.has_children() {
        return template_only();
    }
    if wml(root, "docDefaults").is_some() {
        return xml;
    }
    let mut out = xml.clone();
    out.replace_range(
        doc_defaults_insertion_point(root),
        &template_defaults_for(root),
    );
    out
}

pub(super) fn parse_styles<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    theme: &ThemeFonts,
    from_normal_template: bool,
) -> StylesInfo {
    let mut defaults = StyleDefaults {
        font_size: 10.0,
        font_name: theme.minor.clone(),
        line_spacing: LineSpacing::Auto(1.0),
        widow_control: true,
        ..Default::default()
    };
    let mut paragraph_styles = HashMap::new();
    let mut character_styles = HashMap::new();
    let mut character_parents = HashMap::new();
    let mut style_id_to_name = HashMap::new();
    let mut default_paragraph_style_id = String::from("Normal");

    let xml_content = read_zip_text(zip, "word/styles.xml").map(|xml| {
        if from_normal_template {
            with_normal_template(&xml)
        } else {
            xml
        }
    });
    defaults.latin_marks_hang = xml_content
        .as_ref()
        .is_none_or(|xml| !xml.contains("docDefaults"));
    let xml_content = with_template_doc_defaults(xml_content);
    let Some(xml) = roxmltree::Document::parse(&xml_content).ok() else {
        return StylesInfo {
            defaults,
            paragraph_styles,
            character_styles,
            table_styles: HashMap::new(),
            has_default_table_style: false,
            style_id_to_name,
            default_paragraph_style_id,
        };
    };

    let root = xml.root_element();

    if let Some(doc_defaults) = wml(root, "docDefaults") {
        if let Some(rpr) = wml(doc_defaults, "rPrDefault").and_then(|n| wml(n, "rPr")) {
            let r = parse_run_props(rpr, theme);
            defaults.font_size = r.font_size.unwrap_or(defaults.font_size);
            // A run default naming no font is Times New Roman, not the theme's
            // minor font (Word online probe: an empty rPrDefault prints Times
            // New Roman with the theme part present or removed).
            defaults.font_name = r.font_name.unwrap_or_else(|| "Times New Roman".into());
            defaults.east_asia_font = r.east_asia_font;
            defaults.east_asia_slot = r.east_asia_slot;
            defaults.cs_font = r.cs_font;
            defaults.kern_threshold = r.kern_threshold;
            defaults.ligatures = r.ligatures.unwrap_or(false);
            defaults.number_forms = crate::model::NumberForms {
                spacing: r.num_spacing.flatten(),
                form: r.num_form.flatten(),
            };
            defaults.position = r.position;
            defaults.bold = r.bold.unwrap_or(false);
            defaults.italic = r.italic.unwrap_or(false);
            defaults.caps = r.caps.unwrap_or(false);
            defaults.small_caps = r.small_caps.unwrap_or(false);
            defaults.vanish = r.vanish.unwrap_or(false);
            defaults.strikethrough = r.strikethrough.unwrap_or(false);
            defaults.dstrike = r.dstrike.unwrap_or(false);
            defaults.underline = r.underline.unwrap_or(false);
            defaults.underline_style = r.underline_style.unwrap_or_default();
            defaults.underline_color = r.underline_color;
            defaults.color = r.color;
            defaults.char_spacing = r.char_spacing.unwrap_or(0.0);
            defaults.text_scale = r.text_scale;
            (defaults.lang, defaults.lang_east_asia, defaults.lang_bidi) =
                (r.lang, r.lang_east_asia, r.lang_bidi);
            defaults.complex = r.complex;
        }
        // A docDefaults with no pPrDefault at all (PHPWord writes these) takes
        // Word's built-in paragraph defaults, 8pt after and line 278 auto:
        // 12pt Arial steps 24.0 and 10pt 21.36, i.e.
        // 13.79 × 1.158 + 8 and 11.49 × 1.158 + 8. An empty pPrDefault keeps
        // the OOXML defaults (single, nothing after).
        if wml(doc_defaults, "pPrDefault").is_none() {
            defaults.space_after = 8.0;
            defaults.line_spacing = LineSpacing::Auto(278.0 / 240.0);
        }
        let default_ppr = wml(doc_defaults, "pPrDefault").and_then(|n| wml(n, "pPr"));
        defaults.bidi = default_ppr
            .and_then(|ppr| wml_bool(ppr, "bidi"))
            .unwrap_or(false);
        if let Some(wc) = default_ppr.and_then(|ppr| wml_bool(ppr, "widowControl")) {
            defaults.widow_control = wc;
        }
        defaults.text_alignment = default_ppr
            .and_then(|ppr| wml_attr(ppr, "textAlignment"))
            .map_or_else(Default::default, crate::model::TextAlignment::parse);
        let default_spacing = default_ppr.and_then(|n| wml(n, "spacing"));
        if let Some(spacing) = default_spacing {
            if let Some(before_val) = twips_attr(spacing, "before") {
                defaults.space_before = before_val;
            }
            if let Some(after_val) = twips_attr(spacing, "after") {
                defaults.space_after = after_val;
            }
            let auto = |attr| spacing.attribute((WML_NS, attr)).is_some_and(parse_on_off);
            defaults.before_autospacing = auto("beforeAutospacing");
            defaults.after_autospacing = auto("afterAutospacing");
            if let Some(ls) = parse_line_spacing(spacing) {
                defaults.line_spacing = ls;
            }
        }
        if let Some(ind) = default_ppr.and_then(|n| wml(n, "ind")) {
            let (left, right, hanging, first) = extract_indents(ind, Some(defaults.font_size));
            if let Some(v) = left {
                defaults.indent_left = v;
            }
            if let Some(v) = right {
                defaults.indent_right = v;
            }
            if let Some(v) = hanging {
                defaults.indent_hanging = v;
            }
            if let Some(v) = first {
                defaults.indent_first_line = v;
            }
        }
        if let Some(jc) = default_ppr.and_then(|ppr| wml_attr(ppr, "jc")) {
            defaults.alignment = parse_alignment(jc);
        }
    }

    let mut table_styles = HashMap::new();
    let mut has_default_table_style = false;

    for style_node in root.children() {
        if !style_node.has_tag_name((WML_NS, "style")) {
            continue;
        }

        // Collect style ID -> display name for all style types (used by STYLEREF)
        if let Some(id) = style_node.attribute((WML_NS, "styleId"))
            && let Some(name) = wml_attr(style_node, "name")
        {
            style_id_to_name.insert(id.to_string(), name.to_string());
        }

        let Some(style_id) = style_node.attribute((WML_NS, "styleId")) else {
            continue;
        };

        match style_node.attribute((WML_NS, "type")) {
            Some("paragraph") => {
                if style_node
                    .attribute((WML_NS, "default"))
                    .is_some_and(super::parse_on_off)
                {
                    default_paragraph_style_id = style_id.to_string();
                }

                let ppr = wml(style_node, "pPr");
                let spacing = ppr.and_then(|n| wml(n, "spacing"));
                let space_before = spacing.and_then(|n| twips_attr(n, "before"));
                let space_after = spacing.and_then(|n| twips_attr(n, "after"));
                let space_before_lines =
                    spacing.and_then(|n| super::spacing_lines(n, "beforeLines"));
                let space_after_lines = spacing.and_then(|n| super::spacing_lines(n, "afterLines"));
                let space_before_autospacing = spacing
                    .and_then(|n| n.attribute((WML_NS, "beforeAutospacing")).map(parse_on_off));
                let space_after_autospacing = spacing
                    .and_then(|n| n.attribute((WML_NS, "afterAutospacing")).map(parse_on_off));
                let borders = ppr.map(parse_paragraph_borders).unwrap_or_default();
                let shading = ppr.and_then(|n| wml(n, "shd")).and_then(super::shd_color);

                let run = wml(style_node, "rPr")
                    .map(|rpr| parse_run_props(rpr, theme))
                    .unwrap_or_default();

                let alignment = ppr.and_then(|ppr| wml_attr(ppr, "jc")).map(parse_alignment);
                let kashida = ppr
                    .and_then(|ppr| wml_attr(ppr, "jc"))
                    .map(kashida_fraction);

                // Kept as Option so a basedOn chain inherits them and an explicit
                // w:val="0" still turns an ancestor's off.
                let contextual_spacing = ppr.and_then(|ppr| wml_bool(ppr, "contextualSpacing"));
                let keep_next = ppr.and_then(|ppr| wml_bool(ppr, "keepNext"));
                let keep_lines = ppr.and_then(|ppr| wml_bool(ppr, "keepLines"));
                let word_wrap = ppr.and_then(|ppr| wml_bool(ppr, "wordWrap"));
                let overflow_punct = ppr.and_then(|ppr| wml_bool(ppr, "overflowPunct"));
                let widow_control = ppr.and_then(|ppr| wml_bool(ppr, "widowControl"));
                let text_alignment = ppr
                    .and_then(|ppr| wml_attr(ppr, "textAlignment"))
                    .map(crate::model::TextAlignment::parse);
                let page_break_before = ppr.and_then(|ppr| wml_bool(ppr, "pageBreakBefore"));

                let line_spacing = spacing.and_then(parse_line_spacing);

                let ind = ppr.and_then(|n| wml(n, "ind"));
                let (indent_left, indent_right, indent_hanging, indent_first_line) = ind
                    .map(|ind| extract_indents(ind, None))
                    .unwrap_or_default();
                let indent_chars = ind.map(extract_indent_chars).unwrap_or_default();

                let (tab_stops, clear_tab_positions) =
                    ppr.map(parse_tab_stops_with_clears).unwrap_or_default();

                let style_num_pr = ppr.and_then(|p| wml(p, "numPr"));
                let num_id = style_num_pr
                    .and_then(|np| wml_attr(np, "numId"))
                    .map(|s| s.to_string());
                let num_ilvl = style_num_pr
                    .and_then(|np| wml_attr(np, "ilvl"))
                    .and_then(|v| v.parse::<u8>().ok());

                // 9 is kept: it is explicit body text and must stop a basedOn
                // heading's level (TOC Heading is basedOn Heading 1 with level 9).
                let outline_level = ppr
                    .and_then(|p| wml_attr(p, "outlineLvl"))
                    .and_then(|v| v.parse::<u8>().ok())
                    .filter(|&lvl| lvl <= 9)
                    .or_else(|| builtin_heading_level(wml_attr(style_node, "name")?));

                let bidi = ppr.and_then(|ppr| wml_bool(ppr, "bidi"));
                let snap_to_grid = ppr.and_then(|ppr| wml_bool(ppr, "snapToGrid"));
                let auto_space_de = ppr.and_then(|ppr| wml_bool(ppr, "autoSpaceDE"));
                let auto_space_dn = ppr.and_then(|ppr| wml_bool(ppr, "autoSpaceDN"));
                let frame_attrs = ppr.and_then(|ppr| wml(ppr, "framePr")).map(frame_attrs);

                let based_on = wml_attr(style_node, "basedOn").map(|s| s.to_string());
                let link = wml_attr(style_node, "link").map(str::to_string);

                paragraph_styles.insert(
                    style_id.to_string(),
                    ParagraphStyle {
                        run,
                        bidi,
                        space_before,
                        space_after,
                        space_before_autospacing,
                        space_after_autospacing,
                        space_before_lines,
                        space_after_lines,
                        alignment,
                        kashida,
                        contextual_spacing,
                        keep_next,
                        keep_lines,
                        word_wrap,
                        overflow_punct,
                        widow_control,
                        text_alignment,
                        page_break_before,
                        line_spacing,
                        indent_left,
                        indent_right,
                        indent_hanging,
                        indent_first_line,
                        indent_chars,
                        borders,
                        shading,
                        based_on,
                        link,
                        tab_stops,
                        clear_tab_positions,
                        num_id,
                        num_ilvl,
                        ind_over_numbering: false,
                        outline_level,
                        snap_to_grid,
                        auto_space_de,
                        auto_space_dn,
                        frame_attrs,
                    },
                );
            }
            Some("character") => {
                let props = wml(style_node, "rPr")
                    .map(|rpr| parse_run_props(rpr, theme))
                    .unwrap_or_default();
                character_styles.insert(style_id.to_string(), props);
                if let Some(parent) = wml_attr(style_node, "basedOn") {
                    character_parents.insert(style_id.to_string(), parent.to_string());
                }
            }
            Some("table") => {
                has_default_table_style |= style_node
                    .attribute((WML_NS, "default"))
                    .is_some_and(super::parse_on_off);
                let base_borders = wml(style_node, "tblPr")
                    .and_then(|pr| wml(pr, "tblBorders"))
                    .map(parse_table_borders_def);

                // Parse base rPr from the table style
                let base_rpr = wml(style_node, "rPr");
                let base_font_size = base_rpr.and_then(parse_font_size);
                let base_font_name = base_rpr.and_then(rfonts_ascii_name);
                let base_bold = base_rpr.and_then(|rpr| wml_bool(rpr, "b"));
                let base_italic = base_rpr.and_then(|rpr| wml_bool(rpr, "i"));
                let base_complex = base_rpr
                    .map(|rpr| TableComplexRun::parse(rpr, theme))
                    .unwrap_or_default();

                let cell_mar = wml(style_node, "tblPr").and_then(|pr| wml(pr, "tblCellMar"));
                let side =
                    |a: &str, b: &str| cell_mar.and_then(|m| super::tables::margin_twips(m, a, b));
                let cell_margins = [
                    side("top", "top"),
                    side("left", "start"),
                    side("bottom", "bottom"),
                    side("right", "end"),
                ];
                let style_spacing = wml(style_node, "pPr").and_then(|p| wml(p, "spacing"));
                let style_line_spacing = style_spacing.and_then(parse_line_spacing);

                let mut conditionals = HashMap::new();
                for child in style_node.children() {
                    if !child.has_tag_name((WML_NS, "tblStylePr")) {
                        continue;
                    }
                    let Some(cond_type) = child.attribute((WML_NS, "type")) else {
                        continue;
                    };
                    let cond_borders = wml(child, "tcPr")
                        .and_then(|tc| wml(tc, "tcBorders"))
                        .map(parse_table_borders_def);
                    let cond_shading = wml(child, "tcPr")
                        .and_then(|tc| wml(tc, "shd"))
                        .and_then(super::shd_color);
                    let cond_rpr = wml(child, "rPr");
                    let cond_bold = cond_rpr.and_then(|rpr| wml_bool(rpr, "b"));
                    let cond_italic = cond_rpr.and_then(|rpr| wml_bool(rpr, "i"));
                    let cond_color = cond_rpr
                        .and_then(|rpr| wml_attr(rpr, "color"))
                        .and_then(parse_text_color);
                    let cond_font_size = cond_rpr.and_then(parse_font_size);
                    let cond_font_name = cond_rpr.and_then(rfonts_ascii_name);
                    let cond_complex = cond_rpr
                        .map(|rpr| TableComplexRun::parse(rpr, theme))
                        .unwrap_or_default();
                    if cond_borders.is_some()
                        || !cond_complex.is_empty()
                        || cond_shading.is_some()
                        || cond_bold.is_some()
                        || cond_color.is_some()
                        || cond_font_size.is_some()
                        || cond_font_name.is_some()
                        || cond_italic.is_some()
                    {
                        conditionals.insert(
                            cond_type.to_string(),
                            TableConditionalFormat {
                                borders: cond_borders,
                                shading: cond_shading,
                                bold: cond_bold,
                                italic: cond_italic,
                                color: cond_color,
                                font_size: cond_font_size,
                                font_name: cond_font_name,
                                complex: cond_complex,
                            },
                        );
                    }
                }

                table_styles.insert(
                    style_id.to_string(),
                    TableStyleDef {
                        base_borders,
                        base_font_size,
                        base_font_name,
                        base_bold,
                        base_italic,
                        base_complex,
                        conditionals,
                        cell_margins,
                        jc: wml(style_node, "tblPr").and_then(super::tables::table_jc),
                        v_align: wml(style_node, "tcPr").and_then(super::tables::cell_v_align),
                        space_before: style_spacing.and_then(|n| twips_attr(n, "before")),
                        space_after: style_spacing.and_then(|n| twips_attr(n, "after")),
                        line_spacing: style_line_spacing,
                        alignment: wml(style_node, "pPr")
                            .and_then(|p| wml_attr(p, "jc"))
                            .map(parse_alignment),
                        based_on: wml_attr(style_node, "basedOn").map(str::to_string),
                    },
                );
            }
            _ => {}
        }
    }

    resolve_based_on(&mut paragraph_styles);
    resolve_character_based_on(&mut character_styles, &character_parents);

    // The default paragraph style (w:default="1") may carry properties like w:kern
    // that aren't in docDefaults. Merge kern_threshold into defaults if missing.
    if defaults.kern_threshold.is_none()
        && let Some(default_para) = paragraph_styles.get(&default_paragraph_style_id)
    {
        defaults.kern_threshold = default_para.run.kern_threshold;
    }

    StylesInfo {
        defaults,
        paragraph_styles,
        character_styles,
        table_styles,
        has_default_table_style,
        style_id_to_name,
        default_paragraph_style_id,
    }
}

fn resolve_character_based_on(
    styles: &mut HashMap<String, RunProps>,
    parents: &HashMap<String, String>,
) {
    let resolved: Vec<(String, RunProps)> = parents
        .keys()
        .filter_map(|id| {
            let mut props = styles.get(id)?.clone();
            let mut seen = HashSet::from([id.as_str()]);
            let mut current = id.as_str();
            while let Some(parent) = parents.get(current).map(String::as_str) {
                if !seen.insert(parent) {
                    break;
                }
                if let Some(p) = styles.get(parent) {
                    props.inherit(p);
                }
                current = parent;
            }
            Some((id.clone(), props))
        })
        .collect();
    styles.extend(resolved);
}

fn resolve_based_on(styles: &mut HashMap<String, ParagraphStyle>) {
    let ids: Vec<String> = styles.keys().cloned().collect();
    // Some(true) = own w:ind, Some(false) = own w:numPr only.
    let own_ind_or_num: HashMap<String, Option<bool>> = styles
        .iter()
        .map(|(id, s)| {
            let ind = s.indent_left.is_some()
                || s.indent_hanging.is_some()
                || s.indent_first_line.is_some()
                || s.indent_chars.left.is_some()
                || s.indent_chars.hanging.is_some()
                || s.indent_chars.first_line.is_some();
            let num = s.num_id.is_some() || s.num_ilvl.is_some();
            (
                id.clone(),
                if ind {
                    Some(true)
                } else if num {
                    Some(false)
                } else {
                    None
                },
            )
        })
        .collect();
    for id in ids {
        let mut visited: HashSet<String> = HashSet::new();
        let mut chain: Vec<String> = Vec::new();
        let mut current = id.clone();
        loop {
            if !visited.insert(current.clone()) {
                break;
            }
            chain.push(current.clone());
            match styles.get(&current).and_then(|s| s.based_on.clone()) {
                Some(parent) => current = parent,
                None => break,
            }
        }

        // Walk ancestors from furthest to closest, accumulating inherited values.
        // Each closer ancestor overrides the further one.
        macro_rules! inherit {
            (@fields $dst:expr, $src:expr, $($field:ident),+ $(,)?) => {
                $(if $src.$field.is_some() { $dst.$field = $src.$field.clone(); })+
            };
            ($dst:expr, $src:expr) => {
                inherit!(
                    @fields
                    $dst,
                    $src,
                    bidi,
                    alignment,
                    kashida,
                    space_before,
                    space_after,
                    space_before_autospacing,
                    space_after_autospacing,
                    space_before_lines,
                    space_after_lines,
                    line_spacing,
                    indent_left,
                    indent_right,
                    indent_hanging,
                    indent_first_line,
                    widow_control,
                    text_alignment,
                    contextual_spacing,
                    keep_next,
                    keep_lines,
                    word_wrap,
                    overflow_punct,
                    page_break_before,
                    num_id,
                    num_ilvl,
                    outline_level,
                    snap_to_grid,
                    auto_space_de,
                    auto_space_dn,
                    shading,
                    frame_attrs,
                )
            };
        }

        let mut inh = ParagraphStyle::default();

        for ancestor_id in chain.iter().rev() {
            if let Some(s) = styles.get(ancestor_id) {
                // numId 0 on a style drops the left, hanging and first-line
                // indents its ancestors set, numbered or not; its own and its
                // descendants' stay, the right indent too (Word probes).
                if s.num_id.as_deref() == Some("0") {
                    inh.indent_left = None;
                    inh.indent_hanging = None;
                    inh.indent_first_line = None;
                    inh.indent_chars = inh.indent_chars.right_only();
                }
                inherit!(inh, s);
                // The closer style wins, so it fills its gaps from what the
                // farther ancestors accumulated.
                inh.run = {
                    let mut r = s.run.clone();
                    r.inherit(&inh.run);
                    r
                };
                // firstLine and hanging are one value: a style setting either
                // replaces both of its parent's.
                if s.indent_hanging.is_some() || s.indent_first_line.is_some() {
                    inh.indent_hanging = s.indent_hanging;
                    inh.indent_first_line = s.indent_first_line;
                }
                let (c, ic) = (&s.indent_chars, &mut inh.indent_chars);
                ic.left = c.left.or(ic.left);
                ic.right = c.right.or(ic.right);
                if c.hanging.is_some() || c.first_line.is_some() {
                    ic.hanging = c.hanging;
                    ic.first_line = c.first_line;
                }
                inh.borders = s.borders.over(&inh.borders);
                // Tab stops are additive: accumulate from ancestors, child overrides at same pos
                // Clear tabs remove inherited tabs at matching positions
                merge_tab_stops(
                    &mut inh.tab_stops,
                    &s.clear_tab_positions,
                    s.tab_stops.clone(),
                );
            }
        }
        inh.tab_stops
            .sort_by(|a, b| a.position.total_cmp(&b.position));

        let ind_over_numbering = chain
            .iter()
            .find_map(|c| own_ind_or_num.get(c).copied().flatten())
            .unwrap_or(false);
        if let Some(s) = styles.get_mut(&id) {
            // The chain starts with the style itself, so `inh` already holds
            // its own values; replacing the whole style means no accumulated
            // field can be left behind (#144). Only the uninherited ones stay.
            inh.ind_over_numbering = ind_over_numbering;
            inh.based_on = s.based_on.take();
            inh.link = s.link.take();
            inh.clear_tab_positions = std::mem::take(&mut s.clear_tab_positions);
            *s = inh;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn missing_doc_defaults_take_the_template_ones() {
        let has_template_defaults = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).unwrap();
            let spacing = wml(doc.root_element(), "docDefaults")
                .and_then(|d| wml(d, "pPrDefault"))
                .and_then(|p| wml(p, "pPr"))
                .and_then(|p| wml(p, "spacing"));
            spacing.and_then(|s| s.attribute((WML_NS, "after"))) == Some("160")
        };
        assert!(has_template_defaults(&with_template_doc_defaults(None)));
        let bare =
            format!(r#"<x:styles xmlns:x="{WML_NS}"><x:style x:styleId="Normal"/></x:styles>"#);
        assert!(has_template_defaults(&with_template_doc_defaults(Some(
            bare
        ))));
        let own = format!(r#"<w:styles xmlns:w="{WML_NS}"><w:docDefaults/></w:styles>"#);
        assert_eq!(with_template_doc_defaults(Some(own.clone())), own);
    }

    /// alfies_arc_adult_safeguarding_policy: Word kerns its Arial, so "policy
    /// and related procedures" fits its line.
    #[test]
    fn an_empty_styles_part_takes_the_template_defaults() {
        let document = format!(
            r#"<w:document xmlns:w="{WML_NS}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        );
        for styles in [
            format!(r#"<w:styles xmlns:w="{WML_NS}"/>"#),
            format!(r#"<w:styles xmlns:w="{WML_NS}"></w:styles>"#),
        ] {
            let parsed = crate::docx::parse_parts(&[
                ("word/document.xml", &document),
                ("word/styles.xml", &styles),
            ]);
            let crate::model::Block::Paragraph(p) = &parsed.sections[0].blocks[0] else {
                panic!("expected a paragraph");
            };
            assert!(p.runs[0].kerns_at(p.runs[0].font_size), "{styles}");
            assert_eq!((p.runs[0].font_size, p.space_after), (12.0, 8.0));
        }
    }

    #[test]
    fn latin_marks_hang_only_without_doc_defaults_or_a_mode() {
        let hangs = |defaults: &str, settings: &str, style: &str, direct: &str| {
            let parsed = crate::docx::parse_parts(&[
                (
                    "word/document.xml",
                    format!(
                        r#"<w:document xmlns:w="{WML_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="b"/>{direct}</w:pPr><w:r><w:t>a</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
                    ),
                ),
                (
                    "word/styles.xml",
                    format!(
                        r#"<w:styles xmlns:w="{WML_NS}">{defaults}<w:style w:type="paragraph" w:styleId="a"><w:pPr>{style}</w:pPr></w:style><w:style w:type="paragraph" w:styleId="b"><w:basedOn w:val="a"/></w:style></w:styles>"#
                    ),
                ),
                (
                    "word/settings.xml",
                    format!(r#"<w:settings xmlns:w="{WML_NS}">{settings}</w:settings>"#),
                ),
            ]);
            let crate::model::Block::Paragraph(p) = &parsed.sections[0].blocks[0] else {
                panic!("expected a paragraph");
            };
            p.latin_marks_hang
        };
        let off = r#"<w:overflowPunct w:val="0"/>"#;
        let mode = r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>"#;
        assert!(hangs("", "", "", ""));
        assert!(hangs("", "", off, "<w:overflowPunct/>"));
        assert!(!hangs("", "", off, ""));
        assert!(!hangs("", "", "", off));
        assert!(!hangs("<w:docDefaults/>", "", "", ""));
        assert!(!hangs("", mode, "", ""));
    }

    #[test]
    fn normal_template_replaces_defaults_and_empties_normal() {
        let xml = format!(
            r#"<w:styles xmlns:w="{WML_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="259"/></w:pPr><w:rPr><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Title"><w:rPr><w:sz w:val="56"/></w:rPr></w:style></w:styles>"#
        );
        let out = with_normal_template(&xml);
        assert!(roxmltree::Document::parse(&out).is_ok());
        assert!(out.contains(r#"<w:sz w:val="24"/>"#) && out.contains(r#"w:line="278""#));
        assert!(!out.contains(r#"w:val="20""#) && !out.contains(r#"w:val="22""#));
        assert!(!out.contains(r#"w:line="259""#) && out.contains(r#"<w:sz w:val="56"/>"#));
    }

    #[test]
    fn number_features_parse_with_default_as_an_explicit_reset() {
        let parse = |val: &str| {
            let xml = format!(
                r#"<w:rPr xmlns:w="{WML_NS}" xmlns:w14="{}"><w14:numSpacing w14:val="{val}"/></w:rPr>"#,
                super::super::xml::W14_NS
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rpr = doc.root_element();
            let features = [("proportional", *b"pnum"), ("tabular", *b"tnum")];
            (
                parse_number_feature(rpr, "numSpacing", features),
                parse_number_feature(rpr, "numForm", features),
            )
        };
        assert_eq!(parse("proportional"), (Some(Some(*b"pnum")), None));
        assert_eq!(parse("tabular"), (Some(Some(*b"tnum")), None));
        assert_eq!(parse("default"), (Some(None), None));
    }

    #[test]
    fn test_parse_alignment() {
        assert_eq!(parse_alignment("center"), Alignment::Center);
        assert_eq!(parse_alignment("right"), Alignment::Right);
        assert_eq!(parse_alignment("end"), Alignment::Right);
        assert_eq!(parse_alignment("both"), Alignment::Justify);
        assert_eq!(parse_alignment("distribute"), Alignment::Distribute);
        // Word leaves Latin thaiDistribute at natural width (case77 reference).
        assert_eq!(parse_alignment("thaiDistribute"), Alignment::Justify);
        // Kashida elongation needs shaping we don't have; justify is the
        // closest renderable behavior.
        assert_eq!(parse_alignment("mediumKashida"), Alignment::Justify);
        assert_eq!(parse_alignment("highKashida"), Alignment::Justify);
        assert_eq!(parse_alignment("lowKashida"), Alignment::Justify);
        assert_eq!(parse_alignment("left"), Alignment::Left);
        assert_eq!(parse_alignment("start"), Alignment::Left); // unknown → Left
        assert_eq!(parse_alignment(""), Alignment::Left);
    }

    #[test]
    fn builtin_heading_styles_have_outline_levels() {
        assert_eq!(builtin_heading_level("heading 1"), Some(0));
        assert_eq!(builtin_heading_level("Heading 9"), Some(8));
        assert_eq!(builtin_heading_level("heading 10"), None);
        assert_eq!(builtin_heading_level("Heading"), None);
        assert_eq!(builtin_heading_level("TOC Heading"), None);
    }

    #[test]
    fn vertical_center_is_inherited_and_explicit_baseline_resets_it() {
        let mut styles = HashMap::from([
            (
                "Base".to_string(),
                ParagraphStyle {
                    text_alignment: Some(crate::model::TextAlignment::Center),
                    ..Default::default()
                },
            ),
            (
                "Child".to_string(),
                ParagraphStyle {
                    based_on: Some("Base".to_string()),
                    ..Default::default()
                },
            ),
            (
                "Reset".to_string(),
                ParagraphStyle {
                    based_on: Some("Child".to_string()),
                    text_alignment: Some(crate::model::TextAlignment::Auto),
                    ..Default::default()
                },
            ),
        ]);
        resolve_based_on(&mut styles);
        assert_eq!(
            styles["Child"].text_alignment,
            Some(crate::model::TextAlignment::Center)
        );
        assert_eq!(
            styles["Reset"].text_alignment,
            Some(crate::model::TextAlignment::Auto)
        );
    }

    #[test]
    fn based_on_styles_inherit_language() {
        let mut styles = HashMap::new();
        styles.insert(
            "Normal".to_string(),
            ParagraphStyle {
                run: RunProps {
                    lang: Some("lt-LT".into()),
                    lang_east_asia: Some("ja-JP".into()),
                    ..Default::default()
                },
                ..Default::default()
            },
        );
        styles.insert(
            "BodyText3".to_string(),
            ParagraphStyle {
                based_on: Some("Normal".into()),
                ..Default::default()
            },
        );
        resolve_based_on(&mut styles);
        assert_eq!(styles["BodyText3"].run.lang.as_deref(), Some("lt-LT"));
        assert_eq!(
            styles["BodyText3"].run.lang_east_asia.as_deref(),
            Some("ja-JP")
        );
    }

    #[test]
    fn based_on_styles_inherit_indent_chars() {
        let mut styles = HashMap::from([
            (
                "Parent".to_string(),
                ParagraphStyle {
                    indent_chars: super::super::IndentChars {
                        first_line: Some(2.0),
                        ..Default::default()
                    },
                    ..Default::default()
                },
            ),
            (
                "Child".to_string(),
                ParagraphStyle {
                    based_on: Some("Parent".into()),
                    ..Default::default()
                },
            ),
        ]);
        resolve_based_on(&mut styles);
        assert_eq!(styles["Child"].indent_chars.first_line, Some(2.0));
    }

    #[test]
    fn character_styles_inherit_through_based_on_chain() {
        let mut styles = HashMap::from([
            (
                "Base".to_string(),
                RunProps {
                    font_name: Some("Georgia".into()),
                    bold: Some(true),
                    font_size: Some(14.0),
                    ..Default::default()
                },
            ),
            (
                "Mid".to_string(),
                RunProps {
                    italic: Some(true),
                    font_size: Some(12.0),
                    ..Default::default()
                },
            ),
            (
                "Leaf".to_string(),
                RunProps {
                    underline: Some(true),
                    ..Default::default()
                },
            ),
        ]);
        let parents = HashMap::from([
            ("Mid".to_string(), "Base".to_string()),
            ("Leaf".to_string(), "Mid".to_string()),
            ("Base".to_string(), "Leaf".to_string()), // a cycle must not hang
        ]);
        resolve_character_based_on(&mut styles, &parents);
        let leaf = &styles["Leaf"];
        assert_eq!(leaf.font_name.as_deref(), Some("Georgia"));
        assert_eq!(
            (leaf.bold, leaf.italic, leaf.underline),
            (Some(true), Some(true), Some(true))
        );
        assert_eq!(leaf.font_size, Some(12.0), "the closer ancestor wins");
    }
}
