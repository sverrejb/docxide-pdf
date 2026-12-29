use std::collections::HashMap;
use std::io::{Read, Seek};
use std::sync::Arc;

use crate::model::{
    ConnectorShape, EmbeddedImage, FieldCode, FitText, FloatingImage, FormCheckbox,
    HorizontalPosition, HorizontalRule, IfPart, InlineChart, Ruby, Run, SmartArtDiagram,
    TabAlignment, TextFill, TextGlow, TextOutline, TextShadow, Textbox, VertAlign,
    VerticalPosition,
};

use super::field_code::{
    has_switch, is_toc_instr, macrobutton_display, parse_advance, parse_checkbox,
    parse_eq_overstrike, parse_field_code, switch_args,
};
use super::images::{RunDrawingResult, parse_run_drawing};
use super::styles::{
    ComplexProps, ParagraphStyle, RunProps, StyleDefaults, ThemeFonts, half_points, parse_run_props,
};
use super::vml_object::{is_vml_picture, parse_object_floating_image, parse_object_inline_image};
use super::vml_shape::{parse_connector_from_vml, parse_textbox_from_vml};
use super::{
    MATH_NS, MC_NS_TOP, OFFICE_NS, ParseContext, REL_NS, VML_NS, WML_NS, math_run_text, math_val,
    parse_hex_color, parse_pt, revision_of, twips_attr, wml, wml_attr, wml_bool, wml_text,
};
use super::{is_complex_script_char, is_east_asian_char};

fn custom_note_mark(note_ref: roxmltree::Node) -> bool {
    note_ref
        .attribute((WML_NS, "customMarkFollows"))
        .is_some_and(super::parse_on_off)
}

/// One open complex field while parsing runs. Word fields nest: a field that
/// begins inside another field's *instruction* region (before its `separate`)
/// is an argument to the parent (e.g. a `PAGE` field used inside an `IF`
/// expression) and must never display on its own — Word substitutes the
/// parent's evaluated result. A field that begins inside a parent's *result*
/// region (after `separate`, e.g. a `PAGEREF` inside a `TOC` result) is visible
/// content and is processed normally. `visible` records which case applies.
#[derive(Default)]
struct FieldFrame {
    seen_sep: bool,
    visible: bool,
    /// Opened in an earlier paragraph (`FieldCarry`).
    carried: bool,
    instr: String,
    result: String,
    /// The instruction as text and nested fields, for `FieldCode::If`.
    parts: Vec<IfPart>,
    /// A nested field we cannot evaluate: an `IF` keeps its cached result.
    opaque: bool,
    checkbox: Option<FormCheckbox>,
    /// A MACROBUTTON: its value is what follows the macro name, with no separator.
    macrobutton: bool,
    /// The code came as `w:delInstrText`: a deleted field keeps only its
    /// cached result (markup view), never a regenerated one.
    instr_deleted: bool,
    /// The formatting of the instruction's first character and of the cached
    /// result's (`FieldFrame::result_format`).
    instr_fmt: Option<Run>,
    result_fmt: Option<Run>,
}

/// Fields still open when a paragraph ends, carried into the next one: a
/// field's code (or result) may span paragraphs. Paragraph marks inside the
/// code are hidden with it (geneva_waste's six-paragraph IF/REF letterhead).
#[derive(Default)]
pub(in crate::docx) struct FieldCarry {
    frames: Vec<FieldFrame>,
    /// Paragraphs the open code has spanned so far.
    age: usize,
}

// ponytail: a stray begin in a broken document would hide everything after
// it; the carry is dropped after this many paragraphs instead.
const MAX_FIELD_CODE_PARAGRAPHS: usize = 12;

/// Visible content: every open field has reached its result part.
fn fields_visible(stack: &[FieldFrame]) -> bool {
    stack.iter().all(|f| f.seen_sep)
}

/// Inside the cached result of a field that is re-evaluated at render time.
fn dynamic_result(stack: &[FieldFrame]) -> bool {
    stack.last().is_some_and(|f| f.seen_sep && f.dynamic())
}

/// Text a run adds where it shows: a dynamic field's cached result, the
/// visible text, or nothing inside a field instruction.
fn push_field_text(stack: &mut [FieldFrame], pending: &mut String, text: &str) {
    if dynamic_result(stack) {
        stack.last_mut().unwrap().result.push_str(text);
    } else if fields_visible(stack) {
        pending.push_str(text);
    }
}

impl FieldFrame {
    /// Word lays a regenerated result out in the formatting of the
    /// instruction's first character, or with `\* MERGEFORMAT` in that of
    /// the cached result's; hidden when the instruction is
    /// (field-result-format-source). `end` stands in for a missing instruction.
    fn result_format(&self, end: &Run) -> Run {
        let instr = self.instr_fmt.as_ref().unwrap_or(end);
        let merge = switch_args(&self.instr, "\\*").any(|a| a.eq_ignore_ascii_case("MERGEFORMAT"));
        let src = self.result_fmt.as_ref().filter(|_| merge).unwrap_or(instr);
        Run {
            vanish: src.vanish || instr.vanish,
            ..src.clone()
        }
    }

    /// A field nested in this one's instruction.
    fn nest(&mut self, instr: &str) {
        match parse_field_code(instr) {
            None | Some(FieldCode::PageRef(_)) => self.opaque = true,
            Some(code) => self.parts.push(IfPart::Field(code)),
        }
    }

    /// Instruction text; a nested field's cached value only joins `instr`.
    fn push_instr(&mut self, t: &str, nested_value: bool) {
        self.instr.push_str(t);
        if nested_value {
            return;
        }
        match self.parts.last_mut() {
            Some(IfPart::Text(s)) => s.push_str(t),
            _ => self.parts.push(IfPart::Text(t.to_string())),
        }
    }

    fn evaluable_if(&self) -> bool {
        !self.opaque
            && self
                .instr
                .split_whitespace()
                .next()
                .is_some_and(|k| k.eq_ignore_ascii_case("IF"))
            && self.parts.iter().any(|p| matches!(p, IfPart::Field(_)))
    }

    /// The cached result is replaced at render time.
    fn dynamic(&self) -> bool {
        self.evaluable_if() || parse_field_code(&self.instr).is_some()
    }
}

pub(super) struct ParsedRuns {
    pub(super) runs: Vec<Run>,
    /// `Paragraph::deleted_text`.
    pub(super) deleted_text: Vec<Run>,
    /// True only when the break came from `<w:br w:type="page"/>` at the
    /// start of the paragraph, not from the `<w:pageBreakBefore/>` style
    /// property. The renderer treats these differently — see
    /// `Paragraph.page_break_before_explicit`.
    pub(super) has_explicit_page_break_before: bool,
    pub(super) has_page_break_after: bool,
    /// Index into `runs` of the first run after a `<w:br w:type="page"/>`
    /// that has visible content after it in the same paragraph.
    /// Mid-paragraph break index (`page_break_at`) is a column break.
    pub(super) column_break_at: bool,
    pub(super) page_break_at: Option<usize>,
    pub(super) has_column_break: bool,
    pub(super) has_clear_break: bool,
    pub(super) floating_images: Vec<FloatingImage>,
    pub(super) textboxes: Vec<Textbox>,
    pub(super) connectors: Vec<ConnectorShape>,
    pub(super) inline_chart: Option<InlineChart>,
    pub(super) smartart: Vec<SmartArtDiagram>,
    pub(super) horizontal_rule: Option<HorizontalRule>,
    pub(super) horizontal_rule_at: Option<usize>,
    /// The paragraph mark lies inside a field's code: hidden, the next
    /// paragraph continues this one.
    pub(super) mark_in_field_code: bool,
    /// `Paragraph::toc_field`.
    pub(super) toc_instr: Option<String>,
}

/// A `Run` doubles as the resolved formatting of one `w:r`: every run the
/// element yields is built from that template with struct update syntax.
impl Run {
    fn text_run(&self, text: String, hyperlink_url: Option<String>) -> Run {
        Run {
            text,
            hyperlink_url,
            ..self.clone()
        }
    }

    /// Build a minimal run that only carries font identity (for images, tabs, field codes).
    fn minimal_run(&self) -> Run {
        // A hidden run's breaks and tabs are hidden with it (bench #188
        // clean/52545bbf00: hidden notes' w:br lines pushed the body 96pt down).
        Run {
            font_size: self.font_size,
            font_name: self.font_name.clone(),
            vanish: self.vanish,
            ..Run::default()
        }
    }

    /// Build an inline picture's run: Word underlines the picture in the
    /// run's colour, hides it with the run and raises or lowers it by the
    /// run's `w:position`.
    fn picture_run(&self, img: EmbeddedImage) -> Run {
        Run {
            inline_image: Some(img),
            position: self.position,
            underline: self.underline,
            underline_style: self.underline_style,
            color: self.color,
            vanish: self.vanish,
            ..self.minimal_run()
        }
    }

    /// Build a tab run that retains underline + color so a `<w:tab/>` with
    /// `<w:u w:val="single"/>` renders an underlined span across the tab gap —
    /// Word uses this to draw horizontal rules in signature lines etc. Its
    /// leader is drawn in its face too (a bold tab draws bold dots).
    fn tab_run(&self) -> Run {
        Run {
            is_tab: true,
            bold: self.bold,
            italic: self.italic,
            underline: self.underline,
            underline_style: self.underline_style,
            color: self.color,
            ..self.minimal_run()
        }
    }

    /// Build a positional-tab run (`w:ptab`). It is a tab (splits segments) that
    /// carries its own alignment, resolved against the margin box in layout.
    fn ptab_run(&self, alignment: TabAlignment) -> Run {
        Run {
            is_tab: true,
            ptab_alignment: Some(alignment),
            color: self.color,
            ..self.minimal_run()
        }
    }

    fn styled_run(&self) -> Run {
        Run {
            bold: self.bold,
            italic: self.italic,
            color: self.color,
            highlight: self.highlight,
            shading: self.shading,
            ..self.minimal_run()
        }
    }

    fn superscript_run(&self) -> Run {
        Run {
            vertical_align: VertAlign::Superscript,
            ..self.styled_run()
        }
    }
}

/// Paragraph-level formatting defaults resolved from the paragraph style chain
/// and document defaults. Used as fallbacks when run-level properties are absent.
struct ParagraphRunDefaults {
    font_size: f32,
    font_name: String,
    /// True when font_size came from doc defaults, not from the paragraph style
    font_size_is_doc_default: bool,
    /// True when font_name came from doc defaults, not from the paragraph style
    font_name_is_doc_default: bool,
    bold: bool,
    italic: bool,
    caps: bool,
    small_caps: bool,
    vanish: bool,
    underline: bool,
    underline_style: crate::model::UnderlineStyle,
    underline_color: Option<[u8; 3]>,
    strikethrough: bool,
    dstrike: bool,
    color: Option<Option<[u8; 3]>>,
    char_spacing: f32,
    text_scale: Option<f32>,
    kern_threshold: Option<f32>,
    ligatures: bool,
    number_forms: crate::model::NumberForms,
    ligatures_allowed: bool,
    latinless_fonts: std::sync::Arc<HashMap<String, String>>,
    position: Option<f32>,
    east_asia_font: Option<String>,
    east_asia_slot: Option<String>,
    cs_font: Option<String>,
    text_outline: Option<TextOutline>,
    text_fill: Option<TextFill>,
    text_shadow: Option<TextShadow>,
    text_glow: Option<TextGlow>,
    lang: Option<String>,
    lang_east_asia: Option<String>,
    lang_bidi: Option<String>,
    complex: ComplexProps,
}

/// The paragraph mark's formatting, resolved like any run: its rPr, its
/// rStyle, the paragraph style, then docDefaults.
pub(super) fn paragraph_mark_run<R: Read + Seek>(
    ppr: Option<roxmltree::Node>,
    para_style: Option<&ParagraphStyle>,
    ctx: &ParseContext<'_, R>,
) -> Run {
    let rpr = ppr.and_then(|ppr| wml(ppr, "rPr"));
    let char_style = rpr
        .and_then(|rpr| wml_attr(rpr, "rStyle"))
        .and_then(|id| ctx.styles.character_styles.get(id));
    let defaults = ParagraphRunDefaults::from_style(para_style, ctx);
    let mark = defaults.resolve_run_format(rpr, char_style, None, ctx.theme);
    // A w:rtl mark is complex-script text like any run; the mark of a
    // right-to-left paragraph without one keeps its Latin font but takes the
    // complex-script size (mark-probe, Word online 2026-12-15: empty marks of
    // Calibri/Times New Roman 40pt and Arial sz 20/szCs 40;
    // arabic_morocco_consumer_price_index: sz 10/szCs 16 is an 18.25pt line).
    if mark.rtl || !super::paragraph::paragraph_bidi(ppr, para_style, ctx) {
        return mark;
    }
    let mut cs_defaults = ParagraphRunDefaults::from_style(para_style, ctx);
    cs_defaults.complex.rtl = Some(true);
    let cs = cs_defaults.resolve_run_format(rpr, char_style, None, ctx.theme);
    Run {
        font_size: cs.font_size,
        ..mark
    }
}

impl ParagraphRunDefaults {
    fn from_style<R: Read + Seek>(
        para_style: Option<&ParagraphStyle>,
        ctx: &ParseContext<'_, R>,
    ) -> Self {
        let defaults = &ctx.styles.defaults;
        // A text box anchored in a cell is not the cell's text.
        let cell = ctx.cell_complex.as_ref().filter(|_| !ctx.in_text_box);
        let run = para_style.map(|s| &s.run);
        let para_font_size = run.and_then(|r| r.font_size);
        let para_font_name = run.and_then(|r| r.font_name.as_deref());
        let style_or =
            |f: fn(&RunProps) -> Option<bool>, default: bool| run.and_then(f).unwrap_or(default);
        let style_or_clone = |f: fn(&RunProps) -> Option<&String>, default: &Option<String>| {
            run.and_then(f).or(default.as_ref()).cloned()
        };
        Self {
            font_size: para_font_size.unwrap_or(defaults.font_size),
            font_name: para_font_name.unwrap_or(&defaults.font_name).to_string(),
            font_size_is_doc_default: para_font_size.is_none(),
            font_name_is_doc_default: para_font_name.is_none(),
            bold: style_or(|r| r.bold, defaults.bold),
            italic: style_or(|r| r.italic, defaults.italic),
            caps: style_or(|r| r.caps, defaults.caps),
            small_caps: style_or(|r| r.small_caps, defaults.small_caps),
            vanish: style_or(|r| r.vanish, defaults.vanish),
            underline: style_or(|r| r.underline, defaults.underline),
            underline_style: run
                .and_then(|r| r.underline_style)
                .unwrap_or(defaults.underline_style),
            underline_color: run
                .and_then(|r| r.underline_color)
                .or(defaults.underline_color),
            strikethrough: style_or(|r| r.strikethrough, defaults.strikethrough),
            dstrike: style_or(|r| r.dstrike, defaults.dstrike),
            color: run.and_then(|r| r.color).or(defaults.color),
            char_spacing: run
                .and_then(|r| r.char_spacing)
                .unwrap_or(defaults.char_spacing),
            text_scale: run.and_then(|r| r.text_scale).or(defaults.text_scale),
            lang: style_or_clone(|r| r.lang.as_ref(), &defaults.lang),
            lang_east_asia: style_or_clone(|r| r.lang_east_asia.as_ref(), &defaults.lang_east_asia),
            lang_bidi: style_or_clone(|r| r.lang_bidi.as_ref(), &defaults.lang_bidi),
            complex: run
                .map_or(ComplexProps::default(), |r| r.complex)
                .or(cell.map_or(ComplexProps::default(), |c| c.props))
                .or(defaults.complex),
            kern_threshold: run
                .and_then(|r| r.kern_threshold)
                .or(defaults.kern_threshold),
            ligatures: style_or(|r| r.ligatures, defaults.ligatures),
            number_forms: crate::model::NumberForms {
                spacing: run
                    .and_then(|r| r.num_spacing)
                    .unwrap_or(defaults.number_forms.spacing),
                form: run
                    .and_then(|r| r.num_form)
                    .unwrap_or(defaults.number_forms.form),
            },
            ligatures_allowed: defaults.ligatures_allowed,
            latinless_fonts: defaults.latinless_fonts.clone(),
            position: run.and_then(|r| r.position).or(defaults.position),
            east_asia_font: style_or_clone(|r| r.east_asia_font.as_ref(), &defaults.east_asia_font),
            east_asia_slot: style_or_clone(|r| r.east_asia_slot.as_ref(), &defaults.east_asia_slot),
            cs_font: run
                .and_then(|r| r.cs_font.as_ref())
                .or(cell.and_then(|c| c.font.as_ref()))
                .or(defaults.cs_font.as_ref())
                .cloned(),
            text_outline: run.and_then(|r| r.text_outline.clone()),
            text_fill: run.and_then(|r| r.text_fill.clone()),
            text_shadow: run.and_then(|r| r.text_shadow.clone()),
            text_glow: run.and_then(|r| r.text_glow.clone()),
        }
    }

    /// The formatting template for one `w:r`: its own `rpr`, then the
    /// character style, then this paragraph's defaults.
    fn resolve_run_format(
        &self,
        rpr: Option<roxmltree::Node>,
        char_style: Option<&RunProps>,
        char_style_id_str: Option<&str>,
        theme: &ThemeFonts,
    ) -> Run {
        let own = rpr.map(|n| parse_run_props(n, theme)).unwrap_or_default();
        let cs = |f: fn(&RunProps) -> Option<bool>| char_style.and_then(f);
        let char_style_font_size = char_style.and_then(|cs| cs.font_size);
        let char_style_font_name = char_style.and_then(|cs| cs.font_name.clone());
        // True only when font_size/name came from doc defaults — not from inline rPr,
        // character style, OR paragraph style.  Table style overrides apply only here.
        let font_size_from_default = own.font_size.is_none()
            && char_style_font_size.is_none()
            && self.font_size_is_doc_default;
        let font_name_from_default = own.font_name.is_none()
            && char_style_font_name.is_none()
            && self.font_name_is_doc_default;

        // Legacy Word-97 run text-effect toggles (§17.3.2.23/.31/.13/.18). These
        // are independent of the modern w14 DrawingML effects parsed below: a
        // plain <w:outline/>/<w:shadow/>/<w:emboss/>/<w:imprint/> draws as hollow
        // / dropshadowed / raised / engraved text. `w:effect` (animated shimmer)
        // has no print form, so we deliberately don't read it — base text only.
        let font_size = own
            .font_size
            .or(char_style_font_size)
            .unwrap_or(self.font_size);
        let color = own
            .color
            .or_else(|| char_style.and_then(|cs| cs.color))
            .or(self.color);
        let legacy_outline = rpr.and_then(|n| wml_bool(n, "outline")).unwrap_or(false);
        let legacy_shadow = rpr.and_then(|n| wml_bool(n, "shadow")).unwrap_or(false);
        let legacy_emboss = rpr.and_then(|n| wml_bool(n, "emboss")).unwrap_or(false);
        let legacy_imprint = rpr.and_then(|n| wml_bool(n, "imprint")).unwrap_or(false);
        let complex = own
            .complex
            .or(char_style.map_or(ComplexProps::default(), |c| c.complex))
            .or(self.complex);
        let cs_font_name = own
            .cs_font
            .or_else(|| char_style.and_then(|cs| cs.cs_font.clone()))
            .or_else(|| self.cs_font.clone());
        let latin_font = own
            .font_name
            .clone()
            .or_else(|| char_style_font_name.clone())
            .unwrap_or_else(|| self.font_name.clone());
        let (font_name, font_size, bold, italic) = if complex.applies() {
            (
                cs_font_name
                    .clone()
                    .unwrap_or_else(|| DEFAULT_CS_FONT.into()),
                // ponytail: no szCs anywhere keeps sz; Word may use its own 10pt default
                complex.size.unwrap_or(font_size),
                complex.bold.unwrap_or(false),
                complex.italic.unwrap_or(false),
            )
        } else {
            (
                own.font_name
                    .or(char_style_font_name)
                    .unwrap_or_else(|| self.font_name.clone()),
                font_size,
                own.bold.or_else(|| cs(|c| c.bold)).unwrap_or(self.bold),
                own.italic
                    .or_else(|| cs(|c| c.italic))
                    .unwrap_or(self.italic),
            )
        };

        // Persian "B Zar" / "B Nazanin" declare only the Arabic code page: Word
        // draws a w:rtl run's Latin letters and digits in it in the Latin font
        // (persian_watershed: "6014226" in Calibri Bold, Courier New once the
        // theme's Latin font is; persian_thesis: "EEG", "29" in Calibri).
        // Only when Word has the Latin font: persian_classroom's digits in
        // "B Mitra" (altName Arial) runs whose Latin "IRANYekan" is missing
        // stay Arial. The chain lets `register_font` pick the first installed.
        let latin_font_name = self
            .latinless_fonts
            .get(&font_name)
            .filter(|_| complex.applies())
            .map(|stand_in| format!("{latin_font};{font_name};{stand_in}"));
        let ambiguous_apart = own
            .east_asia_slot
            .as_ref()
            .or_else(|| char_style.and_then(|cs| cs.east_asia_slot.as_ref()))
            .or(self.east_asia_slot.as_ref())
            .is_some_and(|slot| *slot != font_name);
        Run {
            font_size,
            latin_font_name,
            font_name,
            ambiguous_apart,
            east_asia_font_name: own
                .east_asia_font
                .or_else(|| char_style.and_then(|cs| cs.east_asia_font.clone()))
                .or_else(|| self.east_asia_font.clone()),
            // ponytail: run and character style only; a paragraph style's hint
            // needs a fixture that shows it.
            east_asia_hint: own
                .east_asia_hint
                .or_else(|| char_style.and_then(|cs| cs.east_asia_hint))
                .unwrap_or(false),
            cs_font_name,
            bold,
            italic,
            rtl: complex.rtl == Some(true),
            complex_script: complex.applies(),
            // Decide underline from the w:val attribute, not the mere presence
            // of <w:u>. Word treats a bare <w:u> with no val (e.g.
            // <w:u w:color="000000"/>) as "no underline applied" and inherits,
            // so keying off presence wrongly underlines such runs.
            underline: own
                .underline
                .or_else(|| cs(|c| c.underline))
                .unwrap_or(self.underline),
            underline_style: own
                .underline_style
                .or_else(|| char_style.and_then(|c| c.underline_style))
                .unwrap_or(self.underline_style),
            strikethrough: own
                .strikethrough
                .or_else(|| cs(|c| c.strikethrough))
                .unwrap_or(self.strikethrough),
            dstrike: own.dstrike.unwrap_or(self.dstrike),
            char_spacing: own.char_spacing.unwrap_or(self.char_spacing),
            // Letter spacing turns ligatures off: Word online drew Calibri
            // "fi ti" unligated with 1pt and −0.2pt spacing, ligated with an
            // explicit 0 (probes 2026-12-03).
            ligatures: self.ligatures_allowed
                && own.char_spacing.unwrap_or(self.char_spacing) == 0.0
                && own
                    .ligatures
                    .or_else(|| cs(|c| c.ligatures))
                    .unwrap_or(self.ligatures),
            // ponytail: the number features take the ligatures' gate, both
            // being OpenType features; only compatibility mode 15 with
            // enableOpenTypeFeatures is measured (swedish_family_economic_security_bill).
            number_forms: if self.ligatures_allowed {
                crate::model::NumberForms {
                    spacing: own
                        .num_spacing
                        .or_else(|| char_style.and_then(|c| c.num_spacing))
                        .unwrap_or(self.number_forms.spacing),
                    form: own
                        .num_form
                        .or_else(|| char_style.and_then(|c| c.num_form))
                        .unwrap_or(self.number_forms.form),
                }
            } else {
                Default::default()
            },
            fit_text: rpr.and_then(|n| wml(n, "fitText")).and_then(|ft| {
                Some(FitText {
                    width: Some(twips_attr(ft, "val")?),
                    id: wml_attr(ft, "id").and_then(|v| v.parse().ok()).unwrap_or(0),
                })
            }),
            // ponytail: direct formatting only, as in tokyo_welfare.
            snap_to_grid: rpr.and_then(|n| wml_bool(n, "snapToGrid")) != Some(false),
            text_scale: own
                .text_scale
                .or_else(|| char_style.and_then(|cs| cs.text_scale))
                .or(self.text_scale)
                .unwrap_or(100.0),
            caps: own.caps.or_else(|| cs(|c| c.caps)).unwrap_or(self.caps),
            small_caps: own
                .small_caps
                .or_else(|| cs(|c| c.small_caps))
                .unwrap_or(self.small_caps),
            vanish: own
                .vanish
                .or_else(|| cs(|c| c.vanish))
                .unwrap_or(self.vanish),
            color: color.map(|c| c.unwrap_or([0, 0, 0])),
            auto_color: color == Some(None),
            underline_color: own
                .underline_color
                .or_else(|| char_style.and_then(|c| c.underline_color))
                .or(self.underline_color),
            vertical_align: rpr
                .and_then(|n| wml_attr(n, "vertAlign"))
                .map(|v| match v {
                    "superscript" => VertAlign::Superscript,
                    "subscript" => VertAlign::Subscript,
                    _ => VertAlign::Baseline,
                })
                .unwrap_or(VertAlign::Baseline),
            highlight: own
                .highlight
                .or_else(|| char_style.and_then(|cs| cs.highlight)),
            shading: own.shading.or_else(|| char_style.and_then(|cs| cs.shading)),
            border: own
                .border
                .or_else(|| char_style.and_then(|cs| cs.border.clone())),
            words_apart: own
                .words_apart
                .or_else(|| char_style.and_then(|cs| cs.words_apart))
                .unwrap_or(false),
            kern_threshold: own
                .kern_threshold
                .or_else(|| char_style.and_then(|cs| cs.kern_threshold))
                .or(self.kern_threshold),
            position: own
                .position
                .or_else(|| char_style.and_then(|cs| cs.position))
                .or(self.position)
                .unwrap_or(0.0),
            char_style_id: char_style_id_str.map(|s| s.to_string()),
            text_outline: own
                .text_outline
                .or_else(|| {
                    legacy_outline.then(|| TextOutline {
                        // Thin hairline: Word's outline antialiases to light gray,
                        // which only happens with a sub-pixel stroke width.
                        width_pt: (font_size * 0.014).max(0.3),
                        color: color.flatten().unwrap_or([0, 0, 0]),
                        round_join: false,
                    })
                })
                .or_else(|| char_style.and_then(|cs| cs.text_outline.clone()))
                .or_else(|| self.text_outline.clone()),
            text_fill: own
                .text_fill
                // <w:outline/> hollows the glyphs: stroke only, no fill.
                .or_else(|| legacy_outline.then_some(TextFill::NoFill))
                .or_else(|| char_style.and_then(|cs| cs.text_fill.clone()))
                .or_else(|| self.text_fill.clone()),
            text_shadow: own
                .text_shadow
                .or_else(|| {
                    legacy_text_shadow(legacy_shadow, legacy_emboss, legacy_imprint, font_size)
                })
                .or_else(|| char_style.and_then(|cs| cs.text_shadow.clone()))
                .or_else(|| self.text_shadow.clone()),
            text_glow: own
                .text_glow
                .or_else(|| char_style.and_then(|cs| cs.text_glow.clone()))
                .or_else(|| self.text_glow.clone()),
            lang: rpr.and_then(|n| wml_attr(n, "lang")).map(|s| s.to_string()),
            text_lang: own
                .lang
                .or_else(|| char_style.and_then(|cs| cs.lang.clone()))
                .or_else(|| self.lang.clone())
                .map(Into::into),
            text_lang_east_asia: own
                .lang_east_asia
                .or_else(|| char_style.and_then(|cs| cs.lang_east_asia.clone()))
                .or_else(|| self.lang_east_asia.clone())
                .map(Into::into),
            text_lang_bidi: own
                .lang_bidi
                .or_else(|| char_style.and_then(|cs| cs.lang_bidi.clone()))
                .or_else(|| self.lang_bidi.clone())
                .map(Into::into),
            font_size_from_default,
            font_name_from_default,
            bold_is_direct: own.bold.is_some(),
            italic_is_direct: own.italic.is_some(),
            ..Run::default()
        }
    }
}

/// Map the legacy Word-97 run toggles (mutually exclusive per spec) to the
/// gray copies Word's PDF export draws (online export probe, Arial 10/20/40pt,
/// and case66 at 28pt). Shadow: a C0C0C0 copy down-right by size/24 on a
/// 0.25pt grid. Emboss/imprint: a 0.6 gray copy 1pt down-right/up-left of the
/// face at every size, plus a black one 1pt the other way.
fn legacy_text_shadow(
    shadow: bool,
    emboss: bool,
    imprint: bool,
    font_size: f32,
) -> Option<TextShadow> {
    let (color, d) = if emboss || imprint {
        ([153, 153, 153], if imprint { -1.0 } else { 1.0 })
    } else {
        ([192, 192, 192], (font_size / 24.0 * 4.0).round() / 4.0)
    };
    (shadow || emboss || imprint).then_some(TextShadow {
        color,
        offset_x: d,
        offset_y: -d,
        relief: emboss || imprint,
        ..TextShadow::default()
    })
}

/// A soft hyphen is a break point only before text: one a space, a manual
/// break or the paragraph's end follows never shows nor takes room (Word
/// keeps "Wasser" on a line too short for "Wasser-"). Runs it leaves empty
/// at the paragraph's end go, so a paragraph holding only them stays empty.
fn drop_idle_soft_hyphens(runs: &mut Vec<Run>) {
    let mut idle = true;
    let mut tail = true;
    for i in (0..runs.len()).rev() {
        let run = &mut runs[i];
        if run.vanish {
            continue;
        }
        let had_soft = run.text.contains('\u{AD}');
        if had_soft {
            let mut kept: Vec<char> = Vec::with_capacity(run.text.len());
            for c in run.text.chars().rev() {
                if c == '\u{AD}' && idle {
                    continue;
                }
                idle = c == ' ';
                kept.push(c);
            }
            run.text = kept.into_iter().rev().collect();
        } else if let Some(c) = run.text.chars().next() {
            idle = c == ' ';
        } else if run.is_line_break {
            idle = true;
        } else if run.is_tab || run.inline_image.is_some() {
            idle = false;
        }
        let content = !run.text.is_empty()
            || run.is_tab
            || run.is_line_break
            || run.inline_image.is_some()
            || run.field_code.is_some();
        if tail && had_soft && !content {
            runs.remove(i);
        }
        tail &= !content;
    }
}

/// Create synthetic runs for empty paragraphs so the renderer computes the
/// correct line height from the paragraph mark's formatting.
fn ensure_nonempty_paragraph<R: Read + Seek>(
    runs: &mut Vec<Run>,
    ppr: Option<roxmltree::Node>,
    para_style: Option<&ParagraphStyle>,
    ctx: &ParseContext<'_, R>,
    has_page_break_before: bool,
) {
    if !runs.is_empty() || has_page_break_before {
        return;
    }
    runs.push(paragraph_mark_run(ppr, para_style, ctx));
}

/// The cs font of a document that names none (see `split_run_by_script`).
const DEFAULT_CS_FONT: &str = "Arial";

/// A Windows code-page variant name such as "Arial CYR" or "Courier New CE":
/// Word online draws its Latin text in the core face but its other letters
/// in Calibri, whatever the fontTable family (probe 2026-12-03: Cyrillic in
/// Arial CYR, Times New Roman CYR, Courier New CE and Arial Baltic is all
/// Calibri; "Arial Zqx" keeps Cyrillic in Arial).
fn is_code_page_variant(name: &str) -> bool {
    name.rsplit_once(' ').is_some_and(|(base, suffix)| {
        ["cyr", "ce", "baltic", "greek", "tur"]
            .iter()
            .any(|s| suffix.eq_ignore_ascii_case(s))
            && ["arial", "courier new", "times new roman"]
                .iter()
                .any(|b| base.eq_ignore_ascii_case(b))
    })
}

fn is_non_latin_letter(ch: char) -> bool {
    ch.is_alphabetic() && !matches!(ch, '\u{0}'..='\u{24F}' | '\u{1E00}'..='\u{1EFF}')
}

fn split_run_by_script(run: Run, defaults: &StyleDefaults) -> Vec<Run> {
    let ea_font = run
        .east_asia_font_name
        .clone()
        .filter(|f| f != &run.font_name);
    let has_cs = run.text.chars().any(is_complex_script_char);
    let code_page_fallback = (is_code_page_variant(&run.font_name)
        && run.text.chars().any(is_non_latin_letter))
    .then(|| "Calibri".to_string());
    let latin_font = run.latin_font_name.clone();
    if run.text.is_empty()
        || (ea_font.is_none() && !has_cs && code_page_fallback.is_none() && latin_font.is_none())
    {
        return vec![run];
    }
    // The cs font draws complex-script letters only where w:rtl or w:cs
    // makes the run complex script, Arial when the document names none
    // (rtl-tab-reorder has no styles part). In any other run Word ignores it:
    // a letter stays in the run's font unless that face lacks it, and takes
    // the cs font as before only where `plain_complex_fonts` has no answer.
    let cs_font = run
        .cs_font_name
        .clone()
        .unwrap_or_else(|| DEFAULT_CS_FONT.into());
    let plain_fonts: HashMap<char, String> = if run.complex_script || !has_cs {
        HashMap::new()
    } else {
        defaults
            .plain_complex_fonts(&run.font_name, run.bold, run.italic, &run.text)
            .into_iter()
            .map(|(ch, face)| (ch, face.map_or_else(|| cs_font.clone(), Into::into)))
            .collect()
    };
    // None: the run's own font.
    let script_font = |ch: char| {
        if is_complex_script_char(ch) {
            if run.complex_script {
                Some(&cs_font)
            } else {
                plain_fonts.get(&ch)
            }
        } else if is_east_asian_char(ch) {
            ea_font.as_ref()
        } else if run.east_asia_hint && !run.complex_script && super::is_hint_ambiguous(ch) {
            // The hint decides the characters both fonts could draw:
            // wencheng_innovation_enclave_rules has seven “…” pairs in
            // hint="eastAsia" runs drawn one em wide in the East Asian font
            // and one pair in a hint="default" run, between the same Chinese
            // text and in the same zh-CN language, drawn in Times New Roman.
            // A w:rtl run stays in its cs font all the same
            // (arabic_uae_food_security's hinted "•" is Dubai).
            ea_font.as_ref()
        } else if code_page_fallback.is_some() && is_non_latin_letter(ch) {
            code_page_fallback.as_ref()
        } else if ch.is_ascii_digit() || (ch.is_alphabetic() && !is_non_latin_letter(ch)) {
            latin_font.as_ref()
        } else {
            None
        }
    };
    let mut after_cs = false;
    split_run_by_font(&run, |i, ch, current| {
        // Whitespace inherits an East Asian context. Between complex-script
        // letters it keeps the run's font: arabic_rice's Arabic words step by
        // Aptos's 2.44pt space, not Arial's 3.33pt (its lines stay Arial-tall,
        // as whitespace never sizes a line).
        if ch.is_whitespace() && i > 0 && !after_cs {
            current
        } else {
            after_cs = is_complex_script_char(ch);
            script_font(ch)
        }
    })
}

/// Adds a field's result, put in after the runs were split by script, to
/// `out`: its East Asian characters take the run's East Asian font (issue #206:
/// a header's STYLEREF drew 摘要 in the font that rescues glyphs Times New Roman
/// lacks), and so do curly quotes among them, as in a hinted run (Word online:
/// full-width in 与“绪论”2, where the same typed text has Times's). Its spaces
/// stay in the run's font (styleref-number-only's "第 1 章").
/// ponytail: complex-script letters stay in the run's font.
pub(crate) fn split_field_result(mut run: Run, out: &mut Vec<Run>) {
    let ea_font = (run.east_asia_font_name.clone()).filter(|f| *f != run.font_name);
    if ea_font.is_none() || !run.text.chars().any(is_east_asian_char) {
        out.push(run);
        return;
    }
    // Offsets into the cached text.
    run.source_breaks.clear();
    out.extend(split_run_by_font(&run, |_, ch, _| {
        ea_font
            .as_ref()
            .filter(|_| is_east_asian_char(ch) || super::is_hint_ambiguous(ch))
    }));
}

/// `run` cut where `font_at` changes: the font (`None`: the run's own) of the
/// character at a byte offset, given the font of the one before it.
fn split_run_by_font<'a>(
    run: &Run,
    mut font_at: impl FnMut(usize, char, Option<&'a String>) -> Option<&'a String>,
) -> Vec<Run> {
    let segment = |range: std::ops::Range<usize>, font: Option<&String>| {
        let mut sub = run.clone();
        sub.text = run.text[range].to_string();
        if let Some(f) = font {
            sub.font_name = f.clone();
        }
        sub.east_asia_font_name = None;
        sub.cs_font_name = None;
        sub
    };

    let mut result = Vec::new();
    let mut segment_start = 0;
    let mut current = None;
    for (i, ch) in run.text.char_indices() {
        let font = font_at(i, ch, current);
        if i > 0 && font != current {
            result.push(segment(segment_start..i, current));
            segment_start = i;
        }
        current = font;
    }
    result.push(segment(segment_start..run.text.len(), current));
    result
}

/// PAGEREF \h is a hyperlink to its bookmark (TOC page numbers): Word tags it
/// as the TOCI's Link.
fn field_url(code: &FieldCode, instr: &str, hyperlink_url: &Option<String>) -> Option<String> {
    match code {
        FieldCode::PageRef(bookmark) if hyperlink_url.is_none() && has_switch(instr, "\\h") => {
            Some(format!("#{bookmark}"))
        }
        _ => hyperlink_url.clone(),
    }
}

/// Hangs each pending comment anchor whose reference follows at most `built`
/// run nodes on the last run built so far.
fn attach_comment_anchors(runs: &mut [Run], pending: &mut Vec<(usize, u32)>, built: usize) {
    let Some(last) = runs.last_mut() else { return };
    pending.retain(|&(k, id)| {
        let due = k <= built;
        if due {
            last.comment_anchor_ids.push(id);
        }
        !due
    });
}

fn is_comment_reference_run(node: roxmltree::Node) -> bool {
    node.children()
        .any(|c| c.has_tag_name((WML_NS, "commentReference")))
}

/// A run node with what its wrappers give it: hyperlink URL (and whether it
/// is an in-document anchor), open comments, and the ruby whose base it is.
type RunNode<'a> = (
    roxmltree::Node<'a, 'a>,
    Option<String>,
    bool,
    Vec<u32>,
    Option<Arc<Ruby>>,
);

fn collect_run_nodes<'a>(
    parent: roxmltree::Node<'a, 'a>,
    rels: &HashMap<String, String>,
    markup: bool,
    out: &mut Vec<RunNode<'a>>,
    active_comments: &mut Vec<u32>,
) {
    for child in parent.children() {
        let name = child.tag_name().name();
        let ns = child.tag_name().namespace();
        let is_wml = ns == Some(WML_NS);
        if is_wml && name == "commentRangeStart" {
            if let Some(id) = child
                .attribute((WML_NS, "id"))
                .and_then(|v| v.parse::<u32>().ok())
            {
                active_comments.push(id);
            }
            continue;
        }
        if is_wml && name == "commentRangeEnd" {
            if let Some(id) = child
                .attribute((WML_NS, "id"))
                .and_then(|v| v.parse::<u32>().ok())
                && let Some(pos) = active_comments.iter().rposition(|x| *x == id)
            {
                active_comments.remove(pos);
            }
            continue;
        }
        if is_wml && name == "r" {
            if is_comment_reference_run(child) {
                continue;
            }
            // A ruby's base text stands in the line, its runs sharing the guide.
            if let Some(ruby) = wml(child, "ruby") {
                let first = out.len();
                if let Some(base) = wml(ruby, "rubyBase") {
                    collect_run_nodes(base, rels, markup, out, active_comments);
                }
                let guide = ruby_of(ruby);
                for (.., r) in &mut out[first..] {
                    *r = Some(guide.clone());
                }
                continue;
            }
            out.push((child, None, false, active_comments.clone(), None));
        } else if is_wml && name == "br" {
            // A w:br straight under w:p is malformed, but Word breaks there
            // (a citation's URL then starts the next line).
            out.push((child, None, false, active_comments.clone(), None));
        } else if is_wml && name == "hyperlink" {
            let has_rid = child.attribute((REL_NS, "id")).is_some();
            let has_anchor = child.attribute((WML_NS, "anchor")).is_some();
            let is_anchor_only = has_anchor && !has_rid;
            let url = if is_anchor_only {
                child.attribute((WML_NS, "anchor")).map(|a| format!("#{a}"))
            } else {
                child
                    .attribute((REL_NS, "id"))
                    .and_then(|rid| rels.get(rid))
                    .cloned()
            };
            // Everything inside the link takes it, nested links and wrappers
            // included: croatian_grant's portal URL sits in a hyperlink
            // inside a hyperlink, and the inner one wins.
            let first = out.len();
            collect_run_nodes(child, rels, markup, out, active_comments);
            for (_, run_url, anchor_only, ..) in &mut out[first..] {
                if run_url.is_none() {
                    *run_url = url.clone();
                    *anchor_only = is_anchor_only;
                }
            }
        } else if is_wml && matches!(name, "ins" | "moveTo" | "smartTag" | "customXml") {
            // w:customXml inline-wraps runs transparently, like w:smartTag.
            // Final mode shows moved text at its destination (moveTo).
            collect_run_nodes(child, rels, markup, out, active_comments);
        } else if is_wml && matches!(name, "del" | "moveFrom") {
            // Final mode: skip deleted content and the source of moved text;
            // markup keeps them in the layout, struck through.
            if markup {
                collect_run_nodes(child, rels, markup, out, active_comments);
            }
        } else if is_wml && name == "sdt" {
            if let Some(content) = wml(child, "sdtContent") {
                collect_run_nodes(content, rels, markup, out, active_comments);
            }
        } else if is_wml && name == "fldSimple" {
            let first = out.len();
            collect_run_nodes(child, rels, markup, out, active_comments);
            // A field can omit its cached result and its formatting run entirely.
            if out.len() == first
                && child
                    .attribute((WML_NS, "instr"))
                    .and_then(parse_field_code)
                    .is_some()
            {
                out.push((child, None, false, active_comments.clone(), None));
            }
        } else if ns == Some(MC_NS_TOP) && name == "AlternateContent" {
            if let Some((branch, _)) = super::xml::mc_selected_branch(child) {
                collect_run_nodes(branch, rels, markup, out, active_comments);
            }
        } else if ns == Some(MATH_NS) && name == "oMathPara" {
            // A math paragraph wraps one or more m:oMath; emit each in order.
            for om in child
                .children()
                .filter(|n| n.has_tag_name((MATH_NS, "oMath")))
            {
                out.push((om, None, false, active_comments.clone(), None));
            }
        } else if ns == Some(MATH_NS) && name == "oMath" {
            out.push((child, None, false, active_comments.clone(), None));
        }
    }
}

/// Word's "by author" revision colours in the order new authors take them
/// (Word for Mac probe 2026-11-05, 24 fresh authors: a cycle of 20).
pub(super) const AUTHOR_COLORS: [[u8; 3]; 20] = [
    [0xD1, 0x34, 0x38],
    [0x00, 0x78, 0xD4],
    [0x5C, 0x2E, 0x91],
    [0x49, 0x82, 0x05],
    [0xCC, 0x35, 0x95],
    [0x71, 0x60, 0xE8],
    [0x03, 0x83, 0x87],
    [0x6D, 0x57, 0x00],
    [0xCF, 0x0F, 0x1F],
    [0x4E, 0x6A, 0xED],
    [0xB1, 0x46, 0xC2],
    [0x39, 0x41, 0x46],
    [0x0B, 0x6A, 0x0B],
    [0xCA, 0x50, 0x10],
    [0x75, 0x0B, 0x1C],
    [0x5D, 0x5A, 0x58],
    [0x88, 0x17, 0x98],
    [0x69, 0x79, 0x7E],
    [0x00, 0x5B, 0x70],
    [0x8E, 0x56, 0x2E],
];

/// Markup view: inserted text is underlined and deleted text struck through,
/// both in the author's colour, which replaces the run's own colour and its
/// underline or strike style (Word for Mac probes 2026-11-05: a double-
/// underlined insertion prints one single underline, a red deletion prints in
/// the author's colour). A run whose formatting changed (`w:rPrChange`) only
/// gets the change bar.
fn mark_revision(
    runs: &mut [Run],
    node: roxmltree::Node,
    rpr: Option<roxmltree::Node>,
    revisions: &super::Revisions,
) {
    if let Some((deleted, rev)) = revision_of(node) {
        // Moves print with double lines (corpus redlines: moved-from text
        // double struck, moved-to text double underlined).
        let moved = super::is_move(rev);
        let color = revisions.revision_color(rev);
        for r in runs.iter_mut() {
            r.revised = true;
            r.color = Some(color);
            r.underline_color = None;
            if deleted {
                r.strikethrough = !moved;
                r.dstrike = moved;
            } else {
                r.underline = true;
                r.underline_style = if moved {
                    crate::model::UnderlineStyle::Double
                } else {
                    crate::model::UnderlineStyle::Single
                };
            }
        }
    } else if rpr.is_some_and(|rpr| wml(rpr, "rPrChange").is_some()) {
        for r in runs.iter_mut() {
            r.revised = true;
        }
    }
}

fn anchor_precedes_text(runs: &[Run]) -> bool {
    runs.iter().all(|run| {
        run.text.trim().is_empty()
            && !run.is_line_break
            && !run.is_tab
            && run.inline_image.is_none()
    })
}

pub(super) fn push_floating(fis: &mut Vec<FloatingImage>, tbs: &[Textbox], mut fi: FloatingImage) {
    fi.anchor_seq = (fis.len() + tbs.len()) as u32;
    fis.push(fi);
}

pub(super) fn push_textbox(fis: &[FloatingImage], tbs: &mut Vec<Textbox>, mut tb: Textbox) {
    tb.anchor_seq = (fis.len() + tbs.len()) as u32;
    tbs.push(tb);
}

/// The inline drawings (text boxes, canvases) a paragraph's line holds so far:
/// where the next one starts and the tallest one's height.
#[derive(Default)]
struct DrawingLine {
    x: f32,
    height: f32,
}

/// Inline drawings flow along the line like characters: each starts where the
/// one before it ends, and all stand on the baseline, so a shorter one hangs
/// below a taller one's top. Word example (anchor_meadow_health_centre_letter's
/// letterhead): a 192 x 72pt address box after a 180.45 x 80.15pt name box
/// starts 180.6pt right of it and 8.26pt lower (8.15pt plus the baseline grid).
/// An inline drawing's first item is the box over its whole extent.
/// ponytail: text on the line doesn't move the boxes, and boxes wider than
/// the line together don't wrap; model both with a fixture that mixes them.
fn place_on_line(
    items: &mut [RunDrawingResult],
    line: &mut DrawingLine,
    textboxes: &mut [Textbox],
    floating_images: &mut [FloatingImage],
    connectors: &mut [ConnectorShape],
) {
    let Some(RunDrawingResult::TextBox(extent)) = items.first() else {
        return;
    };
    if !extent.on_line {
        return;
    }
    let (width, height) = (extent.width_pt, extent.height_pt);
    let x = line.x;
    let down = line.take(width, height, textboxes, floating_images, connectors);
    for item in items.iter_mut() {
        match item {
            RunDrawingResult::TextBox(tb) => shift_textbox(tb, x, down),
            RunDrawingResult::Floating(fi) => shift_floating(fi, x, down),
            RunDrawingResult::Connector(c) => shift_connector(c, x, down),
            _ => {}
        }
    }
}

impl DrawingLine {
    /// Adds a `width` x `height` box to the line and returns how far below
    /// the line's top it starts.
    fn take(
        &mut self,
        width: f32,
        height: f32,
        textboxes: &mut [Textbox],
        floating_images: &mut [FloatingImage],
        connectors: &mut [ConnectorShape],
    ) -> f32 {
        let drop = self.height - height;
        // A taller box lowers the baseline under the drawings already placed.
        if drop < 0.0 {
            textboxes
                .iter_mut()
                .for_each(|tb| shift_textbox(tb, 0.0, -drop));
            floating_images
                .iter_mut()
                .for_each(|fi| shift_floating(fi, 0.0, -drop));
            connectors
                .iter_mut()
                .for_each(|c| shift_connector(c, 0.0, -drop));
        }
        self.x += width;
        self.height = self.height.max(height);
        drop.max(0.0)
    }

    /// An inline picture is a character of the line like the drawings: the
    /// next drawing starts where it ends and stands on its baseline. Word
    /// example (stubbington_medical_practice_newsletter page 3): a 146.25 x
    /// 66.75pt box after 123.5 x 120.3pt and 172.5 x 113.3pt pictures starts
    /// 296.7pt right of the first picture's left edge, its foot 0.75pt above
    /// the pictures' feet.
    /// ponytail: that box has a 1pt outline, and the 0.75pt it sits right of
    /// and above the plain place is not modelled; measure boxes of other
    /// outline widths beside a picture first.
    /// The picture's run, formatted as `fmt`, then joins `runs`.
    fn push_picture(
        &mut self,
        fmt: &Run,
        img: EmbeddedImage,
        runs: &mut Vec<Run>,
        textboxes: &mut [Textbox],
        floating_images: &mut [FloatingImage],
        connectors: &mut [ConnectorShape],
    ) {
        if !fmt.vanish {
            let (width, height) = img.layout_size();
            self.take(width, height, textboxes, floating_images, connectors);
        }
        runs.push(fmt.picture_run(img));
    }
}

fn shift_offset(h: &mut HorizontalPosition, v: &mut VerticalPosition, dx: f32, dy: f32) {
    if let HorizontalPosition::Offset(x) = h {
        *x += dx;
    }
    if let VerticalPosition::Offset(y) = v {
        *y += dy;
    }
}

fn shift_textbox(tb: &mut Textbox, dx: f32, dy: f32) {
    if tb.on_line {
        shift_offset(&mut tb.h_position, &mut tb.v_position, dx, dy);
        tb.v_offset_pt += dy;
    }
}

fn shift_floating(fi: &mut FloatingImage, dx: f32, dy: f32) {
    if fi.on_line {
        shift_offset(&mut fi.h_position, &mut fi.v_position, dx, dy);
    }
}

fn shift_connector(c: &mut ConnectorShape, dx: f32, dy: f32) {
    if c.on_line {
        shift_offset(&mut c.h_position, &mut c.v_position, dx, dy);
    }
}

macro_rules! handle_drawing_result {
    ($result:expr, $fmt:expr, $runs:expr, $floating_images:expr, $textboxes:expr,
     $inline_chart:expr, $smartart:expr, $connectors:expr, $pending:expr, $line:expr) => {
        // Flattened groups contain only leaf shapes, never nested Groups
        let mut items = match $result {
            Some(RunDrawingResult::Group(items)) => items,
            Some(item) => vec![item],
            None => Vec::new(),
        };
        place_on_line(
            &mut items,
            &mut $line,
            &mut $textboxes,
            &mut $floating_images,
            &mut $connectors,
        );
        for item in items {
            match item {
                RunDrawingResult::Inline(img) => {
                    $line.push_picture(
                        &$fmt,
                        img,
                        &mut $runs,
                        &mut $textboxes,
                        &mut $floating_images,
                        &mut $connectors,
                    );
                }
                RunDrawingResult::Floating(mut fi) => {
                    fi.anchor_at_start = $pending.is_empty() && anchor_precedes_text(&$runs);
                    fi.anchor_run = $runs.len();
                    push_floating(&mut $floating_images, &$textboxes, fi)
                }
                RunDrawingResult::TextBox(tb) => {
                    push_textbox(&$floating_images, &mut $textboxes, tb)
                }
                RunDrawingResult::Chart(ic) => $inline_chart = Some(ic),
                RunDrawingResult::SmartArt(diagram) => $smartart.push(diagram),
                RunDrawingResult::Connector(c) => $connectors.push(c),
                RunDrawingResult::Group(_) => {}
            }
        }
    };
}

/// Merge consecutive text runs with identical visual properties.
/// Both absent, or the same shared value.
fn same_arc<T: ?Sized>(a: &Option<Arc<T>>, b: &Option<Arc<T>>) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => Arc::ptr_eq(a, b),
        _ => false,
    }
}

/// A `w:ruby`'s guide text and its placement.
/// ponytail: the guide is drawn in its base text's font; read `w:rt`'s run
/// formatting when a document's guide uses another face.
fn ruby_of(ruby: roxmltree::Node) -> Arc<Ruby> {
    let pr = wml(ruby, "rubyPr");
    let text = wml(ruby, "rt")
        .into_iter()
        .flat_map(|rt| rt.descendants())
        .filter(|n| n.has_tag_name((WML_NS, "t")))
        .filter_map(wml_text)
        .collect();
    Arc::new(Ruby {
        text,
        font_size: pr.and_then(|pr| half_points(pr, "hps")).unwrap_or(5.0),
        raise: pr
            .and_then(|pr| half_points(pr, "hpsRaise"))
            .unwrap_or(10.0),
    })
}

/// Word often splits a single word across multiple `w:r` elements for revision
/// tracking (different rsidR). Without merging, the layout engine treats each
/// run's text independently, allowing line breaks mid-word.
fn merge_compatible_runs(runs: Vec<Run>) -> Vec<Run> {
    if runs.len() <= 1 {
        return runs;
    }
    let mut result: Vec<Run> = Vec::with_capacity(runs.len());
    // The previous source run's, not the merged run's (which keeps its first part's).
    let mut prev_cs_font: Option<String> = None;
    for mut run in runs {
        let cs_font = run.cs_font_name.clone();
        // customMarkFollows: the text after the reference is its mark, so it
        // carries the note (and its tag) itself.
        if let Some(prev) = result.last()
            && prev.custom_note_mark
            && prev.text.is_empty()
            && !run.text.is_empty()
            && run.footnote_id.is_none()
            && run.endnote_id.is_none()
        {
            run.footnote_id = prev.footnote_id;
            run.endnote_id = prev.endnote_id;
            run.custom_note_mark = true;
            result.pop();
        }
        let can_merge = result.last().is_some_and(|prev| {
            !prev.is_tab
                && !run.is_tab
                && !prev.is_line_break
                && !run.is_line_break
                && prev.inline_image.is_none()
                && run.inline_image.is_none()
                && prev.footnote_id.is_none()
                && run.footnote_id.is_none()
                && !prev.is_footnote_ref_mark
                && !run.is_footnote_ref_mark
                && prev.endnote_id.is_none()
                && run.endnote_id.is_none()
                && !prev.is_endnote_ref_mark
                && !run.is_endnote_ref_mark
                && prev.field_code.is_none()
                && run.field_code.is_none()
                && prev.checkbox.is_none()
                && run.checkbox.is_none()
                && prev.math.is_none()
                && run.math.is_none()
                && prev.form_field == run.form_field
                && prev.font_name == run.font_name
                && prev.east_asia_font_name == run.east_asia_font_name
                && prev.ambiguous_apart == run.ambiguous_apart
                // The hint only tells the ambiguous characters apart; merging
                // across it otherwise keeps autoSpaceDE gaps at run boundaries.
                && (prev.east_asia_hint == run.east_asia_hint
                    || !(prev.text.chars().any(super::is_hint_ambiguous)
                        || run.text.chars().any(super::is_hint_ambiguous)))
                && prev.rtl == run.rtl
                && prev.font_size == run.font_size
                && prev.bold == run.bold
                && prev.italic == run.italic
                && prev.underline == run.underline
                && prev.underline_style == run.underline_style
                && prev.strikethrough == run.strikethrough
                && prev.dstrike == run.dstrike
                && prev.char_spacing == run.char_spacing
                && prev.ligatures == run.ligatures
                && prev.number_forms == run.number_forms
                && prev.text_scale == run.text_scale
                && prev.caps == run.caps
                && prev.small_caps == run.small_caps
                && prev.vanish == run.vanish
                && prev.color == run.color
                && prev.underline_color == run.underline_color
                && prev.highlight == run.highlight
                && prev.shading == run.shading
                && prev.border == run.border
                && prev.words_apart == run.words_apart
                && prev.vertical_align == run.vertical_align
                && prev.kern_threshold == run.kern_threshold
                && prev.position == run.position
                && prev.hyperlink_url == run.hyperlink_url
                && prev.text_outline == run.text_outline
                && prev.text_fill == run.text_fill
                && prev.text_shadow == run.text_shadow
                && prev.text_glow == run.text_glow
                && prev.lang == run.lang
                && prev.char_style_id == run.char_style_id
                && prev.comment_ids == run.comment_ids
                && prev.comment_anchor_ids.is_empty()
                && run.comment_anchor_ids.is_empty()
                // One Formula per math zone, never merged into the text around it.
                && same_arc(&prev.formula, &run.formula)
                // One ruby's base runs merge only with each other.
                && same_arc(&prev.ruby, &run.ruby)
                && prev.fit_text == run.fit_text
        });
        if can_merge {
            let prev = result.last_mut().unwrap();
            let base = prev.text.len();
            // Word also keeps runs apart whose complex-script font differs, though
            // Latin text draws alike in both (probe 4, current_focus/fundamentals.md).
            if prev.source_key != run.source_key || prev_cs_font != cs_font {
                prev.source_breaks.push(base);
            }
            prev.source_key = run.source_key;
            prev.source_breaks
                .extend(run.source_breaks.iter().map(|b| base + b));
            prev.text.push_str(&run.text);
        } else {
            result.push(run);
        }
        prev_cs_font = cs_font;
    }
    result
}

/// Letters Word looks the font up for apart from those around them: the
/// Vietnamese ones of Latin Extended Additional. Where the run's East Asian
/// font is another than its Latin one each stays a text of its own to the
/// writer, drawn in the Latin font all the same
/// (vietnamese_surveying_mapping_norms: "Ph|ạ|m vi đi|ề|u" in its runs with
/// the theme's East Asian font, whole lines where `w:eastAsia` names Times
/// New Roman too; 6100 text starts). Curly quotes do not: with them 65
/// fixtures moved away from Word.
fn is_slot_candidate(ch: char) -> bool {
    matches!(ch as u32, 0x1EA0..=0x1EFF)
}

fn break_at_slot_candidates(run: &mut Run) {
    if !run.ambiguous_apart || !run.text.chars().any(is_slot_candidate) {
        return;
    }
    let mut breaks = std::mem::take(&mut run.source_breaks);
    let mut before = false;
    for (at, ch) in run.text.char_indices() {
        let candidate = is_slot_candidate(ch);
        if at > 0 && (candidate || before) {
            breaks.push(at);
        }
        before = candidate;
    }
    breaks.sort_unstable();
    breaks.dedup();
    run.source_breaks = breaks;
}

/// Word hands its writer a run's text `piece` UTF-16 units at a time, and
/// each piece becomes a text matrix: 256 units from compatibilityMode 15
/// (run-borders' one-run paragraphs start one at characters 256, 512, 768
/// and 1024 of the run, wherever the lines break), 512 before it
/// (spanish_constitutional_court_1985: 512, 1024, 1536, 2048). There a
/// document with `w:themeFontLang@eastAsia` splits elsewhere (2 of 27 long
/// runs at a multiple of 512; probe 4 of `current_focus/fundamentals.md` saw
/// them near multiples of 490 document characters), so it gets none (0). The count
/// starts again where Word keeps runs apart (`Run::source_breaks`), and at
/// the first full line below a float, which is not modelled
/// (paragraph-offset-frame-immediate-long).
fn break_into_writer_pieces(run: &mut Run, piece: usize) {
    // Bytes, so never fewer than the units.
    if piece == 0 || run.text.len() <= piece {
        return;
    }
    let mut source = std::mem::take(&mut run.source_breaks)
        .into_iter()
        .peekable();
    let mut units = 0;
    for (at, ch) in run.text.char_indices() {
        let mut starts = units >= piece;
        while source.next_if(|&b| b <= at).is_some() {
            starts = at > 0;
        }
        if starts {
            run.source_breaks.push(at);
            units = 0;
        }
        units += ch.len_utf16();
    }
}

/// A paragraph's alignment, when it sets one: its display math's own, else
/// `w:jc`, else its style's.
pub(super) fn paragraph_alignment(
    para: roxmltree::Node,
    ppr: Option<roxmltree::Node>,
    para_style: Option<&ParagraphStyle>,
) -> Option<crate::model::Alignment> {
    display_math_alignment(para)
        .or_else(|| {
            ppr.and_then(|ppr| wml_attr(ppr, "jc"))
                .map(super::styles::parse_alignment)
        })
        .or_else(|| para_style.and_then(|s| s.alignment))
}

/// The line width a kashida `jc` keeps free, as a share of the section's
/// text width (`styles::kashida_fraction`).
pub(super) fn paragraph_kashida(
    ppr: Option<roxmltree::Node>,
    para_style: Option<&ParagraphStyle>,
) -> f32 {
    ppr.and_then(|ppr| wml_attr(ppr, "jc"))
        .map(super::styles::kashida_fraction)
        .or_else(|| para_style.and_then(|s| s.kashida))
        .unwrap_or(0.0)
}

/// The alignment of a paragraph holding display math (`m:oMathPara`): its
/// own `m:oMathParaPr/m:jc`, centred by default (`centerGroup`), whatever the
/// paragraph's `w:jc` says. A math paragraph has its own justification (ISO
/// 29500 Annex L); Word centres a `w:jc="both"` cell's equation. `None` for
/// paragraphs without one, and for one that also holds text: Word sets that
/// line like the paragraph's other text (`mp33_runsize` row H: "H " then the
/// equation, from the left margin).
fn display_math_alignment(para: roxmltree::Node) -> Option<crate::model::Alignment> {
    use crate::model::Alignment;
    let omp = display_math(para)?;
    let has_text = para
        .children()
        .filter(|n| n.has_tag_name((WML_NS, "r")))
        .flat_map(|r| r.children())
        .any(|t| t.has_tag_name((WML_NS, "t")) && t.text().is_some_and(|s| !s.is_empty()));
    if has_text {
        return None;
    }
    let jc = math_val(omp, "oMathParaPr", "jc");
    Some(match jc {
        Some("left") => Alignment::Left,
        Some("right") => Alignment::Right,
        // center / centerGroup / absent
        _ => Alignment::Center,
    })
}

/// The paragraph's display math (`m:oMathPara`), if it holds any.
pub(super) fn display_math<'a>(para: roxmltree::Node<'a, 'a>) -> Option<roxmltree::Node<'a, 'a>> {
    para.children()
        .find(|n| n.has_tag_name((MATH_NS, "oMathPara")))
}

/// One `m:oMath` as a single run: the zone laid out as a box, its linear text
/// for extraction, its spoken form for the Formula tag.
fn math_zone_run(
    omath: roxmltree::Node,
    defaults: &ParagraphRunDefaults,
    theme: &ThemeFonts,
    revisions: &super::Revisions,
) -> Option<Run> {
    let parser = super::math::MathParser {
        format: &|rpr| defaults.resolve_run_format(rpr, None, None, theme),
        revisions,
    };
    let root = parser.row(omath);
    if root.is_empty() {
        return None;
    }
    let text: String = omath
        .descendants()
        .filter(|n| n.has_tag_name((MATH_NS, "r")))
        .map(|r| math_run_text(r, revisions.markup))
        .collect();
    // The zone takes its first run's size (and the paragraph's otherwise).
    let first_rpr = omath
        .descendants()
        .find(|n| n.has_tag_name((MATH_NS, "r")))
        .and_then(super::math::run_rpr);
    let mut run = (parser.format)(first_rpr).text_run(text, None);
    // A zone of bare runs has no structures to size otherwise.
    let bare = root
        .iter()
        .all(|n| matches!(n, crate::model::MathNode::Run(_)));
    // Structures take their size from their m:ctrlPr, which Word writes
    // like the runs'; without one, the paragraph style's.
    let structure_size = if bare {
        run.font_size
    } else {
        let ctrl_rpr = omath
            .descendants()
            .find(|n| n.has_tag_name((MATH_NS, "ctrlPr")))
            .and_then(super::math::run_rpr);
        (parser.format)(ctrl_rpr).font_size
    };
    let spoken = super::math_speech::speak(omath);
    run.formula = (!spoken.is_empty()).then(|| std::sync::Arc::<str>::from(spoken));
    run.math = Some(std::sync::Arc::new(crate::model::MathZone {
        root,
        display: omath
            .parent()
            .is_some_and(|p| p.has_tag_name((MATH_NS, "oMathPara"))),
        structure_size,
    }));
    Some(run)
}

pub(super) fn parse_runs<R: Read + Seek>(
    para_node: roxmltree::Node,
    ctx: &mut ParseContext<'_, R>,
) -> ParsedRuns {
    let ppr = wml(para_node, "pPr");
    let (_, para_style) = ctx.styles.paragraph_style_of(ppr);
    let defaults = ParagraphRunDefaults::from_style(para_style, ctx);

    let mut run_nodes: Vec<RunNode> = Vec::new();
    let mut active_comments: Vec<u32> = ctx
        .comments
        .open_at
        .get(&para_node.range().start)
        .cloned()
        .unwrap_or_default();
    collect_run_nodes(
        para_node,
        ctx.rels,
        ctx.revisions.markup,
        &mut run_nodes,
        &mut active_comments,
    );
    // Word shows only comments the text references; a range without its
    // w:commentReference gets no tint and no balloon.
    for (_, _, _, ids, _) in &mut run_nodes {
        ids.retain(|id| ctx.comments.shown.contains(id));
    }
    // A referenced comment whose range holds no text (empty, or missing)
    // anchors at its reference: after the run nodes that precede it.
    let mut ref_anchors: Vec<(usize, u32)> = para_node
        .descendants()
        .filter(|n| n.has_tag_name((WML_NS, "commentReference")))
        .filter_map(|n| {
            let id = n.attribute((WML_NS, "id"))?.parse::<u32>().ok()?;
            if !ctx.comments.textless.contains(&id) {
                return None;
            }
            let start = n.range().start;
            Some((
                run_nodes
                    .iter()
                    .filter(|(r, ..)| r.range().start < start)
                    .count(),
                id,
            ))
        })
        .collect();

    let mut runs = Vec::new();
    let mut floating_images: Vec<FloatingImage> = Vec::new();
    let mut textboxes: Vec<Textbox> = Vec::new();
    let mut connectors: Vec<ConnectorShape> = Vec::new();
    let mut drawing_line = DrawingLine::default();
    let mut inline_chart: Option<InlineChart> = None;
    let mut smartart: Vec<SmartArtDiagram> = Vec::new();
    let mut horizontal_rule: Option<HorizontalRule> = None;
    let mut horizontal_rule_at: Option<usize> = None;
    let mut has_page_break_after = false;
    let mut page_break_before_content = false;
    let mut page_break_at: Option<usize> = None;
    let mut column_break_at = false;
    let mut has_column_break = false;
    let mut has_clear_break = false;
    let mut field_stack: Vec<FieldFrame> = std::mem::take(&mut ctx.fields.frames);
    // Field begins and ends so far: Word's writer starts a text matrix at each
    // (`Run::source_key`).
    let mut field_edges = 0u64;
    for frame in &mut field_stack {
        frame.carried = true;
    }
    let mut toc_instr: Option<String> = None;

    for (node_idx, (run_node, hyperlink_url, is_anchor_hyperlink, comment_ids, ruby)) in
        run_nodes.into_iter().enumerate()
    {
        attach_comment_anchors(&mut runs, &mut ref_anchors, node_idx);
        if run_node.has_tag_name((MATH_NS, "oMath")) {
            runs.extend(math_zone_run(run_node, &defaults, ctx.theme, ctx.revisions));
            continue;
        }
        let runs_before = runs.len();
        // A fldSimple inside an open field's instruction is an argument to it;
        // its runs carry the nested field's cached value as instrText.
        let bare_simple = run_node.has_tag_name((WML_NS, "fldSimple"));
        let simple = if bare_simple {
            Some(run_node)
        } else {
            run_node
                .parent()
                .filter(|p| p.has_tag_name((WML_NS, "fldSimple")))
        };
        let simple_instr = simple.and_then(|fs| fs.attribute((WML_NS, "instr")));
        // The fldSimple's first run stands for the field; the rest are its value.
        let simple_first_run = bare_simple
            || simple.is_some_and(|fs| {
                fs.children().find(|n| n.has_tag_name((WML_NS, "r"))) == Some(run_node)
            });
        if simple_first_run
            && let Some(f) = field_stack.last_mut()
            && !f.seen_sep
        {
            f.nest(simple_instr.unwrap_or(""));
        }
        let rpr = wml(run_node, "rPr");

        let char_style_id_str = rpr.and_then(|n| wml_attr(n, "rStyle"));
        // A run styled with the character half of its paragraph's own linked
        // style takes nothing from it: a PDF-converted heading whose
        // character half says b=0 i=0 under a bold italic paragraph half
        // prints bold italic in Word (and wraps a word earlier than ours did).
        let linked = para_style
            .and_then(|s| s.link.as_deref())
            .is_some_and(|l| Some(l) == char_style_id_str);
        let char_style = if is_anchor_hyperlink || linked {
            None
        } else {
            char_style_id_str.and_then(|id| ctx.styles.character_styles.get(id))
        };

        let mut fmt = defaults.resolve_run_format(rpr, char_style, char_style_id_str, ctx.theme);
        let rsid = ["rsidR", "rsidRPr"].iter().fold(0, |acc, a| {
            let v = run_node.attribute((WML_NS, *a));
            acc << 32 | v.and_then(|v| u32::from_str_radix(v, 16).ok()).unwrap_or(0) as u64
        });
        let field = field_edges | simple.map_or(0, |fs| (fs.id().get() as u64) << 32);
        fmt.source_key = (rsid, field);
        // Only a blank result: Word lays out a filled-in one like any text.
        fmt.form_field = fields_visible(&field_stack)
            && field_stack
                .last()
                .is_some_and(|f| f.seen_sep && f.instr.trim_start().starts_with("FORMTEXT"))
            && run_node
                .children()
                .filter(|n| n.has_tag_name((WML_NS, "t")))
                .filter_map(wml_text)
                .all(|t| t.chars().all(char::is_whitespace));

        // Simple fields with a supported instruction use the same layout
        // evaluation as their complex counterparts.
        if fields_visible(&field_stack)
            && !dynamic_result(&field_stack)
            && let Some(instr) = simple_instr
            && let Some(code) = parse_field_code(instr)
        {
            if simple_first_run {
                let url = field_url(&code, instr, &hyperlink_url);
                let cached: String = simple
                    .into_iter()
                    .flat_map(|fs| fs.descendants())
                    .filter(|n| n.has_tag_name((WML_NS, "t")))
                    .filter_map(wml_text)
                    .collect();
                runs.push(Run {
                    field_code: Some(code),
                    ..fmt.text_run(cached, url)
                });
            }
            continue;
        }

        let flush_pending = |pending: &mut String, runs: &mut Vec<Run>| {
            if !pending.is_empty() {
                let run = fmt.text_run(std::mem::take(pending), hyperlink_url.clone());
                runs.extend(split_run_by_script(run, &ctx.styles.defaults));
            }
        };

        let mut pending_text = String::new();
        let bare_break = (run_node.tag_name().name() == "br").then_some(run_node);
        for child in bare_break.into_iter().chain(run_node.children()) {
            let child_ns = child.tag_name().namespace();
            if child.has_tag_name((MC_NS_TOP, "AlternateContent")) {
                let branch = super::xml::mc_selected_branch(child);
                if let Some((branch, true)) = branch {
                    for drawing in branch
                        .children()
                        .filter(|n| n.has_tag_name((WML_NS, "drawing")))
                    {
                        let result = parse_run_drawing(drawing, ctx);
                        handle_drawing_result!(
                            result,
                            fmt,
                            runs,
                            floating_images,
                            textboxes,
                            inline_chart,
                            smartart,
                            connectors,
                            pending_text,
                            drawing_line
                        );
                    }
                } else if let Some((branch, false)) = branch {
                    for pict in branch
                        .descendants()
                        .filter(|n| n.has_tag_name((WML_NS, "pict")))
                    {
                        if let Some(connector) = parse_connector_from_vml(pict) {
                            connectors.push(connector);
                        } else if let Some(tb) = parse_textbox_from_vml(pict, ctx) {
                            push_textbox(&floating_images, &mut textboxes, tb);
                        }
                    }
                }
                continue;
            }
            if child_ns != Some(WML_NS) {
                continue;
            }
            match child.tag_name().name() {
                "fldChar" => match child.attribute((WML_NS, "fldCharType")) {
                    Some("begin") => {
                        field_edges += 1;
                        // A field is visible content unless the innermost open
                        // field is still in its instruction region — in which
                        // case this is a field argument and never displays.
                        let parent_visible = fields_visible(&field_stack);
                        if field_stack.is_empty() {
                            flush_pending(&mut pending_text, &mut runs);
                        }
                        field_stack.push(FieldFrame {
                            visible: parent_visible,
                            checkbox: parse_checkbox(child, fmt.font_size),
                            ..Default::default()
                        });
                    }
                    Some("separate") => {
                        if let Some(f) = field_stack.last_mut() {
                            f.seen_sep = true;
                        }
                    }
                    Some("end") => {
                        field_edges += 1;
                        let Some(mut f) = field_stack.pop() else {
                            continue;
                        };
                        if !f.visible {
                            if let Some(parent) = field_stack.last_mut()
                                && !parent.seen_sep
                            {
                                parent.nest(&f.instr);
                            }
                            continue;
                        }
                        if let Some(cb) = f.checkbox {
                            runs.push(Run {
                                text: FormCheckbox::TEXT.to_string(),
                                checkbox: Some(cb),
                                // The box is a glyph of its own `w:size`: a 12pt
                                // check box lifts a 10pt line to 12pt metrics
                                // (geneva_waste's Non/Oui lines, +1.5pt).
                                font_size: cb.size,
                                hyperlink_url: hyperlink_url.clone(),
                                ..fmt.styled_run()
                            });
                            continue;
                        }
                        if f.macrobutton {
                            let text = f.result.trim();
                            if !text.is_empty() {
                                runs.push(Run {
                                    text: text.to_string(),
                                    hyperlink_url: hyperlink_url.clone(),
                                    ..fmt.styled_run()
                                });
                            }
                            continue;
                        }
                        // A TOC held in one paragraph is a placeholder to
                        // regenerate (`docx::expand_toc_fields`).
                        // A deleted TOC with an empty cached result prints
                        // nothing (an external tracked corpus: Word's markup
                        // view shows the heading and a tip, no entries).
                        if !f.carried && !f.instr_deleted && is_toc_instr(&f.instr) {
                            toc_instr = Some(f.instr.clone());
                        }
                        let fc = if f.evaluable_if() {
                            Some(FieldCode::If(std::mem::take(&mut f.parts)))
                        } else {
                            parse_field_code(&f.instr)
                        };
                        if let Some(code) = fc {
                            let url = field_url(&code, &f.instr, &hyperlink_url);
                            let result_fmt = f.result_format(&fmt);
                            runs.push(Run {
                                field_code: Some(code),
                                ..result_fmt.text_run(f.result, url)
                            });
                        } else if f.result.is_empty()
                            && let Some(text) = parse_eq_overstrike(&f.instr)
                        {
                            // EQ fields cache no result — Word computes them at
                            // layout time. Derive the visible text from the
                            // instruction so a checkbox does not vanish.
                            runs.push(Run {
                                text,
                                hyperlink_url: hyperlink_url.clone(),
                                ..fmt.styled_run()
                            });
                        } else if let Some(advance) = parse_advance(&f.instr) {
                            // The field's own marks size the line: 16pt
                            // marks before 14pt text make a 16pt line
                            // (wa_building_regulations p44).
                            runs.push(Run {
                                advance: Some(advance),
                                bold: fmt.bold,
                                italic: fmt.italic,
                                ..fmt.minimal_run()
                            });
                        }
                    }
                    _ => {}
                },
                "instrText" | "delInstrText" => {
                    // Instruction text belongs to the innermost open field that
                    // has not yet reached its separator.
                    if let Some(f) = field_stack.last_mut()
                        && let Some(t) = child.text()
                    {
                        if f.macrobutton {
                            f.result.push_str(t);
                        } else if !f.seen_sep {
                            f.instr_fmt.get_or_insert_with(|| fmt.clone());
                            f.push_instr(t, simple.is_some());
                            f.instr_deleted |= child.has_tag_name((WML_NS, "delInstrText"));
                            if let Some(display) = macrobutton_display(&f.instr) {
                                // The macro name ends the code: what follows (text
                                // here, a picture in later runs) is the value.
                                f.result = display.to_string();
                                f.seen_sep = true;
                                f.macrobutton = true;
                            }
                        }
                    }
                }
                "t" | "delText" => {
                    let visible = fields_visible(&field_stack);
                    let dyn_result = dynamic_result(&field_stack);
                    if dyn_result {
                        // Cached result of a dynamic field — keep it as the
                        // field run's placeholder text (re-evaluated at render).
                        if let Some(t) = wml_text(child) {
                            let f = field_stack.last_mut().unwrap();
                            if !t.is_empty() {
                                f.result_fmt.get_or_insert_with(|| fmt.clone());
                            }
                            f.result.push_str(t);
                        }
                    } else if visible && let Some(t) = wml_text(child) {
                        // Word lays out a TAB character in the text like a <w:tab/>.
                        // A literal U+00AD is no soft hyphen to Word: it draws
                        // it as a hyphen wherever it falls.
                        for (i, part) in t.split('\t').enumerate() {
                            if i > 0 && !fmt.vanish {
                                flush_pending(&mut pending_text, &mut runs);
                                runs.push(fmt.tab_run());
                            }
                            // Zero-width no-break spaces around a form field's blank
                            // result keep its spaces from trailing a line or starting
                            // one: Word boxes and sizes them like text (form-field
                            // probes 2026-12-18).
                            let glue = fmt.form_field && !part.is_empty();
                            if glue {
                                pending_text.push('\u{FEFF}');
                            }
                            pending_text.extend(part.chars().map(|c| match c {
                                '\n' => ' ',
                                '\u{AD}' => '-',
                                c => c,
                            }));
                            if glue {
                                pending_text.push('\u{FEFF}');
                            }
                        }
                    }
                }
                // A non-breaking hyphen in a field's instruction is code, not text
                // (western_australia_mooring's TOC switch \n "2‑7" drew a stray
                // "-" before the result), and no line ends after it
                // (western_australia_foi_act keeps "non‑disclosure" whole).
                // Word draws the run font's own hyphen ('-' in its text), so a
                // zero-width no-break space after it keeps the line whole
                // rather than U+2011, which goes to a fallback face.
                "noBreakHyphen" => {
                    push_field_text(&mut field_stack, &mut pending_text, "-\u{FEFF}");
                }
                "softHyphen" => {
                    // Word draws one in a w:caps run right after capitals
                    // as a plain hyphen.
                    let after_caps = match pending_text.chars().last() {
                        Some(c) => c.is_alphanumeric(),
                        None => runs.last().is_some_and(|r| {
                            r.caps && !r.vanish && r.text.ends_with(char::is_alphanumeric)
                        }),
                    };
                    let c = if fmt.caps && after_caps {
                        '-'
                    } else {
                        '\u{AD}'
                    };
                    push_field_text(
                        &mut field_stack,
                        &mut pending_text,
                        c.encode_utf8(&mut [0; 4]),
                    );
                }
                "tab" => {
                    let visible = fields_visible(&field_stack);
                    let dyn_result = dynamic_result(&field_stack);
                    // A hidden tab takes no space and doesn't make the line tabbed.
                    if visible && !dyn_result && !fmt.vanish {
                        flush_pending(&mut pending_text, &mut runs);
                        runs.push(fmt.tab_run());
                    }
                }
                "ptab" => {
                    // Positional tab: alignment positions the FOLLOWING text against the
                    // margin box (left/center/right), independent of paragraph tab stops.
                    let visible = fields_visible(&field_stack);
                    let dyn_result = dynamic_result(&field_stack);
                    if visible && !dyn_result {
                        let alignment = match child.attribute((WML_NS, "alignment")) {
                            Some("center") => TabAlignment::Center,
                            Some("right") => TabAlignment::Right,
                            _ => TabAlignment::Left,
                        };
                        flush_pending(&mut pending_text, &mut runs);
                        runs.push(fmt.ptab_run(alignment));
                    }
                }
                // A break in a field's displayed result breaks the line too (a
                // HYPERLINK result "(URIs)<br/>Line break inside hyperlink"
                // prints on two lines); a dynamic field's result is one
                // placeholder string, re-evaluated at render.
                "br" if fields_visible(&field_stack)
                    && !field_stack.last().is_some_and(|f| f.dynamic()) =>
                {
                    match child.attribute((WML_NS, "type")) {
                        Some("page") => {
                            // Floats anchored before the break belong to the page it
                            // ends (flyer templates put every text box in front of it).
                            let floats_before = !floating_images.is_empty()
                                || !textboxes.is_empty()
                                || !connectors.is_empty()
                                || !smartart.is_empty();
                            if runs.is_empty() && pending_text.is_empty() && !floats_before {
                                page_break_before_content = true;
                            } else {
                                flush_pending(&mut pending_text, &mut runs);
                                page_break_at.get_or_insert(runs.len());
                                has_page_break_after = true;
                            }
                        }
                        // Text after a column break moves on, like after a page break
                        Some("column") => {
                            if runs.is_empty() && pending_text.is_empty() {
                                has_column_break = true;
                            } else {
                                flush_pending(&mut pending_text, &mut runs);
                                if page_break_at.is_none() {
                                    page_break_at = Some(runs.len());
                                    column_break_at = true;
                                }
                            }
                        }
                        _ => {
                            if child.attribute((WML_NS, "clear")) == Some("all") {
                                has_clear_break = true;
                            }
                            flush_pending(&mut pending_text, &mut runs);
                            runs.push(Run {
                                is_line_break: true,
                                ..fmt.minimal_run()
                            });
                        }
                    }
                }
                // A carriage return breaks the line like a text-wrapping br (§17.3.3.4).
                "cr" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    runs.push(Run {
                        is_line_break: true,
                        ..fmt.minimal_run()
                    });
                }
                "drawing" if !fields_visible(&field_stack) => {}
                "drawing" => {
                    flush_pending(&mut pending_text, &mut runs);
                    let result = parse_run_drawing(child, ctx);
                    handle_drawing_result!(
                        result,
                        fmt,
                        runs,
                        floating_images,
                        textboxes,
                        inline_chart,
                        smartart,
                        connectors,
                        pending_text,
                        drawing_line
                    );
                }
                "pict" if fields_visible(&field_stack) => {
                    if let Some(result) = super::group::parse_vml_group(child, ctx) {
                        handle_drawing_result!(
                            Some(result),
                            fmt,
                            runs,
                            floating_images,
                            textboxes,
                            inline_chart,
                            smartart,
                            connectors,
                            pending_text,
                            drawing_line
                        );
                    } else if let Some(hr) = parse_vml_horizontal_rule(child) {
                        flush_pending(&mut pending_text, &mut runs);
                        horizontal_rule_at = Some(runs.len());
                        horizontal_rule = Some(hr);
                    } else if is_vml_picture(child) {
                        flush_pending(&mut pending_text, &mut runs);
                        if let Some(mut fi) = parse_object_floating_image(child, ctx) {
                            fi.anchor_at_start = anchor_precedes_text(&runs);
                            fi.anchor_run = runs.len();
                            push_floating(&mut floating_images, &textboxes, fi);
                        } else if let Some(img) = parse_object_inline_image(child, ctx) {
                            drawing_line.push_picture(
                                &fmt,
                                img,
                                &mut runs,
                                &mut textboxes,
                                &mut floating_images,
                                &mut connectors,
                            );
                        }
                    } else if let Some(connector) = parse_connector_from_vml(child) {
                        connectors.push(connector);
                    } else if let Some(tb) = parse_textbox_from_vml(child, ctx) {
                        handle_drawing_result!(
                            Some(RunDrawingResult::TextBox(tb)),
                            fmt,
                            runs,
                            floating_images,
                            textboxes,
                            inline_chart,
                            smartart,
                            connectors,
                            pending_text,
                            drawing_line
                        );
                    }
                }
                "object" if fields_visible(&field_stack) => {
                    flush_pending(&mut pending_text, &mut runs);
                    if let Some(mut fi) = parse_object_floating_image(child, ctx) {
                        fi.anchor_at_start = anchor_precedes_text(&runs);
                        fi.anchor_run = runs.len();
                        push_floating(&mut floating_images, &textboxes, fi);
                    } else if let Some(img) = parse_object_inline_image(child, ctx) {
                        drawing_line.push_picture(
                            &fmt,
                            img,
                            &mut runs,
                            &mut textboxes,
                            &mut floating_images,
                            &mut connectors,
                        );
                    }
                }
                "footnoteReference" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    if let Some(id) = child
                        .attribute((WML_NS, "id"))
                        .and_then(|v| v.parse::<u32>().ok())
                    {
                        runs.push(Run {
                            footnote_id: Some(id),
                            custom_note_mark: custom_note_mark(child),
                            ..fmt.superscript_run()
                        });
                    }
                }
                "footnoteRef" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    runs.push(Run {
                        is_footnote_ref_mark: true,
                        ..fmt.superscript_run()
                    });
                }
                "endnoteReference" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    if let Some(id) = child
                        .attribute((WML_NS, "id"))
                        .and_then(|v| v.parse::<u32>().ok())
                    {
                        runs.push(Run {
                            endnote_id: Some(id),
                            custom_note_mark: custom_note_mark(child),
                            ..fmt.superscript_run()
                        });
                    }
                }
                "endnoteRef" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    runs.push(Run {
                        is_endnote_ref_mark: true,
                        ..fmt.superscript_run()
                    });
                }
                "sym" if field_stack.is_empty() => {
                    flush_pending(&mut pending_text, &mut runs);
                    let sym_font = child.attribute((WML_NS, "font")).unwrap_or(&fmt.font_name);
                    if let Some(ch) = child
                        .attribute((WML_NS, "char"))
                        .and_then(|hex| u32::from_str_radix(hex, 16).ok())
                        .and_then(char::from_u32)
                    {
                        runs.push(Run {
                            text: ch.to_string(),
                            font_name: sym_font.to_string(),
                            font_size: fmt.font_size,
                            bold: fmt.bold,
                            italic: fmt.italic,
                            color: fmt.color,
                            underline: fmt.underline,
                            strikethrough: fmt.strikethrough,
                            char_spacing: fmt.char_spacing,
                            ..Run::default()
                        });
                    }
                }
                _ => {}
            }
        }
        if !pending_text.is_empty() {
            let run = fmt.text_run(pending_text, hyperlink_url.clone());
            runs.extend(split_run_by_script(run, &ctx.styles.defaults));
        }
        if !comment_ids.is_empty() {
            for r in &mut runs[runs_before..] {
                r.comment_ids = comment_ids.clone();
            }
        }
        if ruby.is_some() {
            for r in &mut runs[runs_before..] {
                r.ruby = ruby.clone();
            }
        }
        if ctx.revisions.markup {
            mark_revision(&mut runs[runs_before..], run_node, rpr, ctx.revisions);
        }
    }

    attach_comment_anchors(&mut runs, &mut ref_anchors, usize::MAX);

    let has_page_break_before = ppr
        .and_then(|ppr| wml_bool(ppr, "pageBreakBefore"))
        .unwrap_or(false)
        || page_break_before_content;

    drop_idle_soft_hyphens(&mut runs);
    ensure_nonempty_paragraph(&mut runs, ppr, para_style, ctx, has_page_break_before);

    // Merge each side of a mid-paragraph page break on its own so the split
    // index stays valid; a break with nothing visible after it stays a plain
    // break after the paragraph.
    let rule_tail = horizontal_rule_at
        .filter(|_| page_break_at.is_none())
        .map(|at| runs.split_off(at.min(runs.len())));
    let tail = page_break_at.map(|at| runs.split_off(at.min(runs.len())));
    let mut runs = merge_compatible_runs(runs);
    let horizontal_rule_at = rule_tail.map(|tail| {
        let at = runs.len();
        runs.extend(merge_compatible_runs(tail));
        at
    });
    let page_break_at = tail.and_then(|tail| {
        let at = runs.len();
        let has_content = tail
            .iter()
            .any(|r| !r.text.trim().is_empty() || r.is_tab || r.inline_image.is_some());
        runs.extend(merge_compatible_runs(tail));
        // After a column break the paragraph mark still takes a line at the
        // top of the next column (Word probe: "A<br column/>" lays out like A
        // followed by a paragraph holding only the break).
        (has_content || column_break_at).then_some(at)
    });
    let piece = ctx.styles.defaults.writer_piece;
    for run in &mut runs {
        break_at_slot_candidates(run);
        break_into_writer_pieces(run, piece);
    }
    // After merging: Word splits words over runs that look alike (rsid), and
    // a letter's form depends on its neighbours.
    // ponytail: no joining across runs that differ (a bold letter in a word)
    for run in &mut runs {
        if run.text.chars().any(is_complex_script_char) {
            run.text = super::arabic::shape(&run.text);
        }
    }

    if field_stack.is_empty() || ctx.fields.age >= MAX_FIELD_CODE_PARAGRAPHS {
        field_stack.clear();
        ctx.fields.age = 0;
    } else {
        ctx.fields.age += 1;
    }
    let mark_in_field_code = !fields_visible(&field_stack);
    ctx.fields.frames = field_stack;
    // Word sizes AutoFit columns by deleted text even where it prints none
    // (online export of a redline: a cell's deleted "partenaire\u{a0}\u{a0}\u{a0}
    // Intermédiaire\u{a0}\u{a0}\u{a0} 48" widens its column to 192.5pt; the
    // same document without it keeps the cells' 137.25pt).
    let deleted_text = if ctx.revisions.markup {
        Vec::new()
    } else {
        para_node
            .descendants()
            .filter(|n| {
                n.has_tag_name((WML_NS, "r"))
                    && n.ancestors().take_while(|a| *a != para_node).any(|a| {
                        a.has_tag_name((WML_NS, "del")) || a.has_tag_name((WML_NS, "moveFrom"))
                    })
            })
            .filter_map(|r| {
                let text: String = r
                    .children()
                    .filter(|c| {
                        c.has_tag_name((WML_NS, "delText")) || c.has_tag_name((WML_NS, "t"))
                    })
                    .filter_map(wml_text)
                    .collect();
                if text.is_empty() {
                    return None;
                }
                let rpr = wml(r, "rPr");
                let style_id = rpr.and_then(|n| wml_attr(n, "rStyle"));
                let char_style = style_id.and_then(|id| ctx.styles.character_styles.get(id));
                let fmt = defaults.resolve_run_format(rpr, char_style, style_id, ctx.theme);
                Some(fmt.text_run(text, None))
            })
            .collect()
    };

    ParsedRuns {
        runs,
        deleted_text,
        mark_in_field_code,
        toc_instr,
        has_explicit_page_break_before: page_break_before_content,
        has_page_break_after,
        column_break_at,
        page_break_at,
        has_column_break,
        has_clear_break,
        floating_images,
        textboxes,
        connectors,
        inline_chart,
        smartart,
        horizontal_rule,
        horizontal_rule_at,
    }
}

fn parse_vml_horizontal_rule(pict_node: roxmltree::Node) -> Option<HorizontalRule> {
    let shape = pict_node.children().find(|n| {
        n.tag_name().namespace() == Some(VML_NS) && matches!(n.tag_name().name(), "rect" | "shape")
    })?;

    let is_hr = shape
        .attribute((OFFICE_NS, "hr"))
        .is_some_and(|v| v == "t" || v == "true");
    if !is_hr {
        return None;
    }

    let style_str = shape.attribute("style").unwrap_or("");
    let mut height_pt = 1.5_f32;
    for part in style_str.split(';') {
        if let Some((key, val)) = part.trim().split_once(':')
            && key.trim() == "height"
        {
            height_pt = parse_pt(val).unwrap_or(1.5);
        }
    }

    let fill_color = shape
        .attribute("fillcolor")
        .and_then(|c| {
            let hex = c.strip_prefix('#').unwrap_or(c);
            parse_hex_color(hex)
        })
        .unwrap_or([0xa0, 0xa0, 0xa0]);

    let hrpct = shape
        .attribute((OFFICE_NS, "hrpct"))
        .and_then(|v| v.parse::<f32>().ok())
        .map(|v| v / 10.0);
    let width_pct = hrpct.unwrap_or(100.0);

    let is_standard = shape
        .attribute((OFFICE_NS, "hrstd"))
        .is_some_and(|v| v == "t" || v == "true");

    Some(HorizontalRule {
        height_pt,
        fill_color,
        width_pct,
        is_standard,
    })
}

/// A `w:w` value in percent. Word scales by 1 to 600% and draws anything
/// else at 100%: examples drew 0, 601, 700 and 1000 like 100.
pub(super) fn text_scale(val: &str) -> f32 {
    val.trim_end_matches('%')
        .parse::<f32>()
        .ok()
        .filter(|v| (1.0..=600.0).contains(v))
        .unwrap_or(100.0)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn inline_box(w: f32, h: f32) -> RunDrawingResult {
        RunDrawingResult::TextBox(Textbox {
            width_pt: w,
            height_pt: h,
            on_line: true,
            ..Textbox::default()
        })
    }

    #[test]
    fn a_hidden_runs_breaks_tabs_and_fields_hide_with_it() {
        let fmt = Run {
            vanish: true,
            ..Run::default()
        };
        assert!(fmt.minimal_run().vanish);
        assert!(fmt.tab_run().vanish);
        assert!(fmt.ptab_run(TabAlignment::Left).vanish);
        assert!(fmt.styled_run().vanish);
        assert!(!Run::default().minimal_run().vanish);
    }

    #[test]
    fn vml_shapes_in_the_text_flow_take_their_place_on_the_line() {
        let doc = crate::docx::parse_bytes(
            include_bytes!(
                "../../tests/fixtures/scraped/stubbington_medical_practice_newsletter/input.docx"
            ),
            crate::RevisionView::Final,
        )
        .unwrap();
        let on_line: Vec<Vec<(f32, f32, f32)>> = doc
            .sections
            .iter()
            .flat_map(|s| &s.blocks)
            .filter_map(|b| match b {
                crate::model::Block::Paragraph(p) => Some(p),
                crate::model::Block::Table(_) => None,
            })
            .map(|p| {
                p.textboxes
                    .iter()
                    .filter(|tb| tb.on_line && !tb.in_group)
                    .map(|tb| (tb.h_position.offset_or_zero(), tb.width_pt, tb.height_pt))
                    .collect::<Vec<_>>()
            })
            .filter(|boxes| !boxes.is_empty())
            .collect();
        // Word's PDF: the bank holiday group is 465.5 x 113.8pt at the left
        // margin with the next paragraph below it, and the last paragraph's
        // two boxes start 198.8pt apart with their first lines level.
        assert_eq!(
            on_line[1..],
            [
                vec![(0.0, 465.5, 113.85)],
                vec![(0.0, 198.45, 183.15), (198.45, 323.05, 183.15)],
            ]
        );
        // The dose box follows its paragraph's two pictures (123.54 and
        // 172.46pt wide): Word's PDF has its outline 296.7pt right of the
        // first picture's left edge.
        let [(x, w, h)] = on_line[0][..] else {
            panic!()
        };
        assert!((x - 296.0).abs() < 0.01, "{x}");
        assert_eq!((w, h), (146.25, 66.75));
    }

    #[test]
    fn a_picture_on_the_line_moves_the_next_box_onto_its_baseline() {
        // stubbington_medical_practice_newsletter page 3: Word draws the
        // pictures' and the box's feet on one baseline (0.75pt apart).
        let mut line = DrawingLine::default();
        line.take(123.54, 120.3, &mut [], &mut [], &mut []);
        line.take(172.46, 113.3, &mut [], &mut [], &mut []);
        let mut items = vec![inline_box(146.25, 66.75)];
        place_on_line(&mut items, &mut line, &mut [], &mut [], &mut []);
        let Some(RunDrawingResult::TextBox(tb)) = items.pop() else {
            unreachable!()
        };
        assert!((tb.h_position.offset_or_zero() - 296.0).abs() < 1e-3);
        assert!((tb.v_offset_pt - (120.3 - 66.75)).abs() < 1e-3);
        // A taller picture after it lowers the baseline under the box too.
        let mut placed = [tb];
        line.take(50.0, 150.0, &mut placed, &mut [], &mut []);
        assert!((placed[0].v_offset_pt - (150.0 - 66.75)).abs() < 1e-3);
        assert!((line.x - 492.25).abs() < 1e-3);
    }

    #[test]
    fn inline_boxes_follow_each_other_on_the_baseline() {
        let mut line = DrawingLine::default();
        let mut placed: Vec<Textbox> = Vec::new();
        for (w, h) in [(100.0, 50.0), (80.0, 70.0), (60.0, 30.0)] {
            let mut items = vec![inline_box(w, h)];
            place_on_line(&mut items, &mut line, &mut placed, &mut [], &mut []);
            let Some(RunDrawingResult::TextBox(tb)) = items.pop() else {
                unreachable!()
            };
            placed.push(tb);
        }
        let at: Vec<(f32, f32)> = placed
            .iter()
            .map(|tb| (tb.h_position.offset_or_zero(), tb.v_offset_pt))
            .collect();
        assert_eq!(at, [(0.0, 20.0), (100.0, 0.0), (180.0, 40.0)]);
    }

    #[test]
    fn no_break_hyphen_is_code_in_an_instruction_and_glue_in_text() {
        let doc = crate::docx::parse_document_xml(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MERGEFIELD x \b "2</w:instrText></w:r>"#,
            r#"<w:r><w:noBreakHyphen/><w:instrText xml:space="preserve">7" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:r><w:t>Part 1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"> non</w:t></w:r><w:r><w:noBreakHyphen/><w:t>disclosure</w:t></w:r>"#,
            r#"</w:p><w:sectPr/></w:body></w:document>"#
        ));
        let crate::model::Block::Paragraph(p) = &doc.sections[0].blocks[0] else {
            panic!("expected a paragraph");
        };
        let text: String = p.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(text, "Part 1 non-\u{FEFF}disclosure");
    }

    #[test]
    fn vietnamese_letters_stand_apart_where_the_east_asian_font_differs() {
        let mut run = Run {
            text: "Phạm vi điều".into(),
            ambiguous_apart: true,
            ..Run::default()
        };
        break_at_slot_candidates(&mut run);
        let pieces: Vec<&str> = std::iter::once(0)
            .chain(run.source_breaks.iter().copied())
            .zip(run.source_breaks.iter().copied().chain([run.text.len()]))
            .map(|(a, b)| &run.text[a..b])
            .collect();
        assert_eq!(pieces, ["Ph", "ạ", "m vi đi", "ề", "u"]);
        let mut one_font = Run {
            text: "Phạm".into(),
            ..Run::default()
        };
        break_at_slot_candidates(&mut one_font);
        assert!(one_font.source_breaks.is_empty());
    }

    #[test]
    fn a_framed_run_border_sets_its_words_apart() {
        let doc = crate::docx::parse_document_xml(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
            r#"<w:r><w:rPr><w:bdr w:val="none" w:sz="0" w:space="0" w:color="auto" w:frame="1"/></w:rPr><w:t>a b</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:bdr w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:rPr><w:t>c d</w:t></w:r>"#,
            r#"</w:p><w:sectPr/></w:body></w:document>"#
        ));
        let crate::model::Block::Paragraph(p) = &doc.sections[0].blocks[0] else {
            panic!("expected a paragraph");
        };
        let apart: Vec<(&str, bool)> = p
            .runs
            .iter()
            .map(|r| (r.text.as_str(), r.words_apart))
            .collect();
        assert_eq!(apart, [("a b", true), ("c d", false)]);
    }

    #[test]
    fn a_long_run_breaks_every_256_characters() {
        let piece = |text: String, rsid| Run {
            text,
            source_key: (rsid, 0),
            ..Run::default()
        };
        // 300 + 300 characters in two source runs, the first with a two-unit
        // character at 255: its pieces are 257 units long at most.
        let first = format!("{}\u{1F600}{}", "a".repeat(255), "b".repeat(43));
        let mut runs = merge_compatible_runs(vec![piece(first, 1), piece("c".repeat(300), 2)]);
        assert_eq!(runs.len(), 1);
        break_into_writer_pieces(&mut runs[0], 256);
        assert_eq!(runs[0].source_breaks, [259, 302, 302 + 256]);
        let mut short = piece("a".repeat(256), 1);
        break_into_writer_pieces(&mut short, 256);
        assert!(short.source_breaks.is_empty());
    }

    #[test]
    fn a_fields_result_is_kept_apart_from_the_text_around_it() {
        // "[" + DOCPROPERTY result + "]" in one formatting: one run to lay
        // out, three texts to Word's writer (bush_fires_act_comparison).
        let doc = crate::docx::parse_document_xml(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
            r#"<w:r><w:t>[</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DOCPROPERTY x </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>06 Sep</w:t></w:r><w:r><w:t xml:space="preserve"> 2014</w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>]</w:t></w:r>"#,
            r#"</w:p><w:sectPr/></w:body></w:document>"#
        ));
        let crate::model::Block::Paragraph(p) = &doc.sections[0].blocks[0] else {
            panic!("expected a paragraph");
        };
        let runs: Vec<(&str, &[usize])> = p
            .runs
            .iter()
            .map(|r| (r.text.as_str(), r.source_breaks.as_slice()))
            .collect();
        assert_eq!(runs, [("[06 Sep 2014]", &[1, 12][..])]);
    }

    #[test]
    fn blank_form_field_result_is_glued_content() {
        let field = |result: &str| {
            format!(
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
            )
        };
        let doc = crate::docx::parse_document_xml(&format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">a </w:t></w:r>{}{}</w:p><w:sectPr/></w:body></w:document>"#,
            field("\u{2002}\u{2002}"),
            field("x y"),
        ));
        let crate::model::Block::Paragraph(p) = &doc.sections[0].blocks[0] else {
            panic!("expected a paragraph");
        };
        let runs: Vec<(&str, bool)> = p
            .runs
            .iter()
            .map(|r| (r.text.as_str(), r.form_field))
            .collect();
        assert_eq!(
            runs,
            [
                ("a ", false),
                ("\u{FEFF}\u{2002}\u{2002}\u{FEFF}", true),
                ("x y", false)
            ]
        );
    }

    #[test]
    fn idle_soft_hyphen_keeps_a_field_run() {
        let mut runs = vec![Run {
            text: "\u{AD}".into(),
            field_code: Some(FieldCode::Page(None)),
            ..Run::default()
        }];
        drop_idle_soft_hyphens(&mut runs);
        assert!(runs[0].field_code.is_some());
    }

    #[test]
    fn text_scale_outside_word_range_is_unscaled() {
        for (val, scale) in [
            ("0", 100.0),
            ("1", 1.0),
            ("85", 85.0),
            ("600", 600.0),
            ("601", 100.0),
            ("1000", 100.0),
            ("-5", 100.0),
            ("90%", 90.0),
            ("x", 100.0),
        ] {
            assert_eq!(text_scale(val), scale, "{val}");
        }
    }

    #[test]
    fn text_scale_is_inherited_from_styles() {
        let style = |kind: &str, id: &str, rest: &str| {
            format!(r#"<w:style w:type="{kind}" w:styleId="{id}">{rest}</w:style>"#)
        };
        let scale = |val: u32| format!(r#"<w:rPr><w:w w:val="{val}"/></w:rPr>"#);
        let styles = format!(
            r#"<w:styles xmlns:w="{WML_NS}"><w:docDefaults><w:rPrDefault>{}</w:rPrDefault></w:docDefaults>{}{}{}</w:styles>"#,
            scale(80),
            style("paragraph", "Note", &scale(90)),
            style("paragraph", "Child", r#"<w:basedOn w:val="Note"/>"#),
            style("character", "Wide", &scale(150)),
        );
        let para = |style: &str, rpr: &str| {
            format!(
                r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:rPr>{rpr}</w:rPr><w:t>a</w:t></w:r></w:p>"#
            )
        };
        let document = format!(
            r#"<w:document xmlns:w="{WML_NS}"><w:body>{}{}{}{}</w:body></w:document>"#,
            para("Other", ""),
            para("Child", ""),
            para("Child", r#"<w:rStyle w:val="Wide"/>"#),
            para("Child", r#"<w:rStyle w:val="Wide"/><w:w w:val="100"/>"#),
        );
        let doc = crate::docx::parse_parts(&[
            ("word/document.xml", document.as_str()),
            ("word/styles.xml", styles.as_str()),
        ]);
        let scales: Vec<f32> = doc.sections[0]
            .blocks
            .iter()
            .map(|b| match b {
                crate::model::Block::Paragraph(p) => p.runs[0].text_scale,
                _ => panic!("paragraph"),
            })
            .collect();
        assert_eq!(scales, [80.0, 90.0, 150.0, 100.0]);
    }

    fn run(text: &str, shading: Option<[u8; 3]>, highlight: Option<[u8; 3]>) -> Run {
        Run {
            text: text.to_string(),
            font_name: "Arial".into(),
            font_size: 11.0,
            shading,
            highlight,
            ..Run::default()
        }
    }

    #[test]
    fn complex_script_letters_take_the_cs_font() {
        let split = |cs: Option<&str>, complex_script| {
            let mut r = run("rice الأرز 150 x", None, None);
            r.font_name = "Aptos".into();
            r.cs_font_name = cs.map(Into::into);
            r.complex_script = complex_script;
            split_run_by_script(r, &StyleDefaults::default())
                .into_iter()
                .map(|r| (r.text, r.font_name))
                .collect::<Vec<_>>()
        };
        let seg = |t: &str, f: &str| (t.to_string(), f.to_string());
        // Spaces and digits keep the run's font.
        let expect = |cs| {
            vec![
                seg("rice ", "Aptos"),
                seg("الأرز", cs),
                seg(" 150 x", "Aptos"),
            ]
        };
        assert_eq!(split(None, true), expect("Arial"));
        assert_eq!(split(Some("Tahoma"), true), expect("Tahoma"));
        // Without w:rtl or w:cs the cs font plays no part: the letters take
        // what `fonts::plain_complex_fonts` gives a face that lacks them
        // (here no face at all).
        assert_eq!(split(Some("Tahoma"), false), expect("Times New Roman"));
    }

    #[test]
    fn hinted_quotes_take_the_east_asian_font() {
        let split = |hint: bool, text: &str| {
            let mut r = run(text, None, None);
            r.font_name = "Times New Roman".into();
            r.east_asia_font_name = Some("仿宋_GB2312".into());
            r.east_asia_hint = hint;
            split_run_by_script(r, &StyleDefaults::default())
                .into_iter()
                .map(|r| (r.text, r.font_name))
                .collect::<Vec<_>>()
        };
        let seg = |t: &str, f: &str| (t.to_string(), f.to_string());
        assert_eq!(split(true, "“"), vec![seg("“", "仿宋_GB2312")]);
        assert_eq!(
            split(true, "设立“一票”4%"),
            vec![
                seg("设立“一票”", "仿宋_GB2312"),
                seg("4%", "Times New Roman")
            ]
        );
        let rtl = |text: &str| {
            let mut r = run(text, None, None);
            r.font_name = "Dubai".into();
            r.east_asia_font_name = Some("Calibri".into());
            r.east_asia_hint = true;
            r.complex_script = true;
            split_run_by_script(r, &StyleDefaults::default())
                .into_iter()
                .map(|r| (r.text, r.font_name))
                .collect::<Vec<_>>()
        };
        assert_eq!(rtl("•"), vec![seg("•", "Dubai")]);
        // Unhinted, a quote stays in the Latin font among Chinese text.
        assert_eq!(
            split(false, "设立“一票”"),
            vec![
                seg("设立", "仿宋_GB2312"),
                seg("“", "Times New Roman"),
                seg("一票", "仿宋_GB2312"),
                seg("”", "Times New Roman")
            ]
        );
    }

    #[test]
    fn latin_letters_and_digits_leave_a_latinless_cs_font() {
        // persian_watershed / persian_thesis: a w:rtl run in "B Zar", whose
        // w:sig lists only the Arabic code page, draws "EEG 29" in Calibri.
        let mut r = run("EEG 29 (سلام)", None, None);
        r.font_name = "B Zar".into();
        r.cs_font_name = Some("B Zar".into());
        r.complex_script = true;
        r.latin_font_name = Some("Calibri".into());
        let got: Vec<(String, String)> = split_run_by_script(r, &StyleDefaults::default())
            .into_iter()
            .map(|r| (r.text, r.font_name))
            .collect();
        let seg = |t: &str, f: &str| (t.to_string(), f.to_string());
        assert_eq!(
            got,
            [
                seg("EEG 29 ", "Calibri"),
                seg("(", "B Zar"),
                seg("سلام", "B Zar"),
                seg(")", "B Zar")
            ]
        );
    }

    #[test]
    fn code_page_variants_draw_other_scripts_in_calibri() {
        let split = |font: &str, text: &str| {
            let mut r = run(text, None, None);
            r.font_name = font.into();
            split_run_by_script(r, &StyleDefaults::default())
                .into_iter()
                .map(|r| (r.text, r.font_name))
                .collect::<Vec<_>>()
        };
        let seg = |t: &str, f: &str| (t.to_string(), f.to_string());
        assert_eq!(
            split("Arial CYR", "01 Ожидаемые конечные"),
            vec![
                seg("01 ", "Arial CYR"),
                seg("Ожидаемые конечные", "Calibri")
            ]
        );
        assert_eq!(
            split("Arial CYR", "Hamburg"),
            vec![seg("Hamburg", "Arial CYR")]
        );
        assert_eq!(
            split("Arial Zqx", "Ожидаемые"),
            vec![seg("Ожидаемые", "Arial Zqx")]
        );
    }

    #[test]
    fn merge_compatible_runs_preserves_shading_boundary() {
        // Runs with different shading must NOT merge, or the later run's
        // shading silently disappears into the former's formatting.
        let runs = vec![
            run("before ", None, None),
            run("shaded", Some([255, 244, 163]), None),
            run(" after", None, None),
        ];
        let merged = merge_compatible_runs(runs);
        assert_eq!(merged.len(), 3, "runs differing in shading must not merge");
        assert_eq!(merged[1].shading, Some([255, 244, 163]));
    }

    #[test]
    fn merge_compatible_runs_breaks_where_cs_font_changes() {
        let cs = |text, font: Option<&str>| Run {
            cs_font_name: font.map(Into::into),
            ..run(text, None, None)
        };
        let runs = vec![
            cs("a ", Some("Calibri")),
            cs("b ", Some("Arial")),
            cs("c ", Some("Arial")),
            cs("d", Some("Calibri")),
        ];
        let merged = merge_compatible_runs(runs);
        assert_eq!(merged.len(), 1);
        assert_eq!(merged[0].source_breaks, vec![2, 6]);
    }

    #[test]
    fn collect_run_nodes_unwraps_fldsimple() {
        // w:fldSimple wraps cached display runs (e.g. for FILLIN fields). The
        // run inside must be reachable so its text reaches the output.
        let ns = WML_NS;
        let xml = format!(
            r#"<w:p xmlns:w="{ns}">
              <w:fldSimple w:instr=" FILLIN &quot;x&quot; \d OFFICIAL ">
                <w:r><w:t>OFFICIAL</w:t></w:r>
              </w:fldSimple>
            </w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let rels = HashMap::new();
        let mut out = Vec::new();
        let mut active = Vec::new();
        collect_run_nodes(doc.root_element(), &rels, false, &mut out, &mut active);
        assert_eq!(out.len(), 1, "fldSimple's inner w:r must be collected");
        let t_text = out[0]
            .0
            .children()
            .find(|n| n.has_tag_name((WML_NS, "t")))
            .and_then(|n| n.text());
        assert_eq!(t_text, Some("OFFICIAL"));
    }

    #[test]
    fn collect_run_nodes_keeps_text_of_nested_hyperlinks() {
        let ns = WML_NS;
        let xml = format!(
            r#"<w:p xmlns:w="{ns}" xmlns:r="{REL_NS}">
              <w:hyperlink r:id="a"><w:hyperlink r:id="b"><w:r><w:t>inner</w:t></w:r></w:hyperlink></w:hyperlink>
            </w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let rels = HashMap::from([("a".into(), "outer".into()), ("b".into(), "inner".into())]);
        let mut out = Vec::new();
        collect_run_nodes(doc.root_element(), &rels, false, &mut out, &mut Vec::new());
        assert_eq!(out.len(), 1);
        assert_eq!(out[0].1.as_deref(), Some("inner"));
    }

    #[test]
    fn collect_run_nodes_keeps_moved_text_at_its_destination() {
        let ns = WML_NS;
        let xml = format!(
            r#"<w:p xmlns:w="{ns}">
              <w:moveFrom w:id="1" w:author="a"><w:r><w:t>old</w:t></w:r></w:moveFrom>
              <w:moveTo w:id="2" w:author="a"><w:r><w:t>new</w:t></w:r></w:moveTo>
            </w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut out = Vec::new();
        collect_run_nodes(
            doc.root_element(),
            &HashMap::new(),
            false,
            &mut out,
            &mut Vec::new(),
        );
        let texts: Vec<_> = out
            .iter()
            .filter_map(|(r, ..)| r.descendants().find(|n| n.has_tag_name((WML_NS, "t"))))
            .filter_map(|t| t.text())
            .collect();
        assert_eq!(texts, ["new"]);
    }

    #[test]
    fn markup_keeps_deleted_text_struck_in_the_author_colour() {
        let ns = WML_NS;
        let xml = format!(
            r#"<w:p xmlns:w="{ns}">
              <w:ins w:id="1" w:author="Zoe"><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>new</w:t></w:r></w:ins>
              <w:del w:id="2" w:author="Ann"><w:r><w:delText>old</w:delText></w:r></w:del>
              <w:r><w:t>plain</w:t></w:r>
              <w:moveFrom w:id="3" w:author="Zoe"><w:r><w:t>from</w:t></w:r></w:moveFrom>
              <w:moveTo w:id="4" w:author="Zoe"><w:r><w:t>to</w:t></w:r></w:moveTo>
            </w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let revisions = super::super::Revisions::default();
        let mut out = Vec::new();
        collect_run_nodes(
            doc.root_element(),
            &HashMap::new(),
            true,
            &mut out,
            &mut Vec::new(),
        );
        let mut runs: Vec<Run> = out
            .iter()
            .map(|(r, ..)| Run {
                text: r.text().unwrap_or("").to_string(),
                underline_style: crate::model::UnderlineStyle::Double,
                ..Run::default()
            })
            .collect();
        for (i, (node, ..)) in out.iter().enumerate() {
            mark_revision(&mut runs[i..=i], *node, wml(*node, "rPr"), &revisions);
        }
        assert_eq!(runs.len(), 5);
        assert!(
            runs[0].revised
                && runs[0].underline
                && runs[0].underline_style == crate::model::UnderlineStyle::Single
        );
        assert_eq!(runs[0].color, Some(AUTHOR_COLORS[0]));
        assert!(runs[1].revised && runs[1].strikethrough && !runs[1].underline);
        assert_eq!(runs[1].color, Some(AUTHOR_COLORS[1]));
        assert!(!runs[2].revised && runs[2].color.is_none());
        let green = Some([0x2C, 0x62, 0x34]);
        assert!(runs[3].dstrike && !runs[3].strikethrough && runs[3].color == green);
        assert!(
            runs[4].underline
                && runs[4].underline_style == crate::model::UnderlineStyle::Double
                && runs[4].color == green
        );
    }

    #[test]
    fn merge_compatible_runs_merges_same_shading() {
        // Adjacent runs with identical shading SHOULD merge (the common case
        // of a single shaded word split across multiple w:r by revision
        // tracking).
        let c = Some([200, 250, 204]);
        let runs = vec![run("green ", c, None), run("continues", c, None)];
        let merged = merge_compatible_runs(runs);
        assert_eq!(merged.len(), 1);
        assert_eq!(merged[0].text, "green continues");
        assert_eq!(merged[0].shading, c);
    }

    #[test]
    fn merge_compatible_runs_keeps_rsid_boundaries() {
        let with_rsid = |text: &str, rsid| Run {
            source_key: (rsid, 0),
            ..run(text, None, None)
        };
        let runs = vec![
            with_rsid("one ", 1),
            with_rsid("two ", 1),
            with_rsid("thr", 2),
            with_rsid("ee", 1),
        ];
        let merged = merge_compatible_runs(runs);
        assert_eq!(merged.len(), 1);
        assert_eq!(merged[0].source_breaks, vec![8, 11]);
    }

    #[test]
    fn imprint_casts_up_left_and_emboss_down_right() {
        let imprint = legacy_text_shadow(false, false, true, 28.0).unwrap();
        assert_eq!((imprint.offset_x, imprint.offset_y), (-1.0, 1.0));
        assert!(imprint.relief);
        let emboss = legacy_text_shadow(false, true, false, 28.0).unwrap();
        assert_eq!((emboss.offset_x, emboss.offset_y), (1.0, -1.0));
        assert!(emboss.relief);
        // Word's shadow offsets at 10/20/28/40pt.
        for (size, d) in [(10.0, 0.5), (20.0, 0.75), (28.0, 1.25), (40.0, 1.75)] {
            let shadow = legacy_text_shadow(true, false, false, size).unwrap();
            assert_eq!(
                (shadow.offset_x, shadow.offset_y, shadow.relief),
                (d, -d, false)
            );
        }
    }
}

#[cfg(test)]
mod leading_anchor_tests {
    use super::*;

    #[test]
    fn leading_anchor_ignores_blank_text_but_not_flow_content() {
        assert!(anchor_precedes_text(&[]));
        assert!(anchor_precedes_text(&[Run {
            text: "  ".into(),
            ..Run::default()
        }]));
        assert!(!anchor_precedes_text(&[Run {
            text: "Text".into(),
            ..Run::default()
        }]));
        assert!(!anchor_precedes_text(&[Run {
            is_line_break: true,
            ..Run::default()
        }]));
        assert!(!anchor_precedes_text(&[Run {
            is_tab: true,
            ..Run::default()
        }]));
    }
}
