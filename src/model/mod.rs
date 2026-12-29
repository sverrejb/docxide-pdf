mod chart;
mod drawing;
mod math;
mod table;

use std::collections::HashMap;

pub use chart::*;
pub use drawing::*;
pub use math::*;
pub use table::*;

/// `w:suff`: what follows a list label before the text.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum LabelSuffix {
    #[default]
    Tab,
    Space,
    Nothing,
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum Alignment {
    #[default]
    Left,
    Center,
    Right,
    Justify,
    /// `w:jc val="distribute"` — "Distribute All Characters Equally"
    /// (§17.18.44). Like Justify, but the last line is stretched too and the
    /// slack is spread between characters rather than only between words.
    Distribute,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum TabAlignment {
    Left,
    Center,
    Right,
    Decimal,
}

#[derive(Clone, Debug)]
pub struct TabStop {
    pub position: f32,
    pub alignment: TabAlignment,
    pub leader: Option<char>,
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum VertAlign {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

pub struct HeaderFooter {
    pub blocks: Vec<Block>,
}

pub struct Footnote {
    pub paragraphs: Vec<Paragraph>,
}

#[derive(Clone, Debug)]
pub struct Comment {
    pub initials: String,
    pub text: String,
    /// 1-based ordinal in document encounter order. Word renumbers densely
    /// for display ("[R1]", "[R2]", …) regardless of the raw `w:id`.
    pub display_index: u32,
    /// A revision's balloon ("Deleted Cells"): this label, no "Commented" prefix.
    pub label: Option<&'static str>,
}

#[derive(Clone, Copy, Debug)]
pub enum LineSpacing {
    Auto(f32),    // multiplier (e.g. 1.0 = single, 1.15 = default)
    Exact(f32),   // fixed height in points
    AtLeast(f32), // minimum height in points
}

impl Default for LineSpacing {
    fn default() -> Self {
        LineSpacing::Auto(1.0)
    }
}

impl LineSpacing {
    /// Whether a body line takes whole docGrid cells. An exact height
    /// keeps its own, and so does "at least 0pt", the usual way out of a
    /// grid's doubled lines (Word online probe, 12pt Yu Mincho on an 18pt
    /// grid: auto and at least 1 twip to 25pt step 36pt, at least 0
    /// steps its natural 20pt).
    pub fn snaps_to_grid(&self) -> bool {
        match self {
            LineSpacing::Exact(_) => false,
            LineSpacing::AtLeast(min) => *min > 0.0,
            LineSpacing::Auto(_) => true,
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum DocGridType {
    #[default]
    Default,
    Lines,
    LinesAndChars,
    SnapToChars,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum SectionBreakType {
    NextPage,
    Continuous,
    OddPage,
    EvenPage,
}

pub struct ColumnDef {
    pub width: f32,
    pub space: f32,
}

pub struct ColumnsConfig {
    pub columns: Vec<ColumnDef>,
    pub sep: bool,
}

pub struct SectionProperties {
    pub page_width: f32,
    pub page_height: f32,
    pub margin_top: f32,
    pub margin_bottom: f32,
    /// The margin was written negative: the header (footer) never pushes the
    /// body away from it.
    pub margin_top_fixed: bool,
    pub margin_bottom_fixed: bool,
    pub margin_left: f32,
    pub margin_right: f32,
    pub header_margin: f32,
    pub footer_margin: f32,
    pub header_default: Option<HeaderFooter>,
    pub header_first: Option<HeaderFooter>,
    pub header_even: Option<HeaderFooter>,
    pub footer_default: Option<HeaderFooter>,
    pub footer_first: Option<HeaderFooter>,
    pub footer_even: Option<HeaderFooter>,
    pub different_first_page: bool,
    pub line_pitch: f32,
    pub grid_type: DocGridType,
    pub break_type: SectionBreakType,
    pub columns: Option<ColumnsConfig>,
    pub page_num_start: Option<u32>,
    pub page_num_format: Option<String>,
    pub page_borders: Option<PageBorders>,
    /// §17.6.23 `w:vAlign` — vertical alignment of body text between the top and
    /// bottom margins on each page of the section.
    pub vertical_align: PageVerticalAlign,
    /// §17.6.8 `w:lnNumType` — margin line numbering for this section.
    pub line_numbering: Option<LineNumbering>,
    /// §17.11.11/.5 `w:sectPr/w:footnotePr|w:endnotePr` `w:numFmt @val` — section-wide
    /// footnote/endnote mark numbering format. None → built-in default (footnote
    /// decimal, endnote lowerRoman). Word reads the format here, NOT from the
    /// doc-wide settings.xml bag.
    pub footnote_num_fmt: Option<String>,
    pub endnote_num_fmt: Option<String>,
    /// How far an even page's text sits from an odd page's, in points, where
    /// the gutter changes sides (`pdf::gutter_shift`): minus the gutter for a
    /// left gutter, plus it for `w:rtlGutter`, 0 without a side gutter. The
    /// margins themselves hold the odd page's gutter.
    pub gutter_even_shift: f32,
}

impl SectionProperties {
    /// Width of the text area between the side margins.
    pub fn text_width(&self) -> f32 {
        self.page_width - self.margin_left - self.margin_right
    }

    /// The docGrid line pitch when the grid snaps lines, else None.
    pub fn line_grid_pitch(&self) -> Option<f32> {
        (matches!(
            self.grid_type,
            DocGridType::Lines | DocGridType::LinesAndChars | DocGridType::SnapToChars
        ) && self.line_pitch > 0.0)
            .then_some(self.line_pitch)
    }
}

/// §17.6.8 `w:lnNumType` — line numbers shown in the margin (legal/contract docs).
#[derive(Clone)]
pub struct LineNumbering {
    /// `@countBy` — show a number on every Nth line (default 1 = every line).
    pub count_by: u32,
    /// The first line's number: `@start` + 1, Word's `@start` being the count
    /// before the first line (probe: omitted shows 1, start="3" shows 4).
    pub start: i32,
    /// `@distance` (points) from the text margin to the numbers; `None` = Word's
    /// auto default of 0.25".
    pub distance: Option<f32>,
    /// How the numbers are drawn: the "line number" character style over the
    /// document defaults.
    pub font_name: String,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub color: Option<[u8; 3]>,
    /// `@restart` — when the count goes back to `start`.
    pub restart: LineNumberRestart,
}

/// §17.18.47 ST_LineNumberRestart. Word writes nothing for `newPage`, so an
/// absent attribute means every page starts over.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LineNumberRestart {
    NewPage,
    NewSection,
    Continuous,
}

/// §17.6.23 ST_VerticalJc — how the section's body content is positioned
/// vertically within the text region of each page.
/// `w:textAlignment`; baseline and auto lay out alike (Word online probes).
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum TextAlignment {
    #[default]
    Auto,
    Top,
    Center,
    Bottom,
}

impl TextAlignment {
    pub fn parse(val: &str) -> Self {
        match val {
            "top" => Self::Top,
            "center" => Self::Center,
            "bottom" => Self::Bottom,
            _ => Self::Auto,
        }
    }
}

#[derive(Clone, Copy, Default, PartialEq)]
pub enum PageVerticalAlign {
    #[default]
    Top,
    Center,
    /// `both` (vertical justify) — falls back to Top; true inter-paragraph
    /// distribution is not implemented (unexercised in the corpus).
    Both,
    Bottom,
}

#[derive(Clone, Copy, Default, PartialEq)]
pub enum PageBorderDisplay {
    #[default]
    AllPages,
    FirstPage,
    NotFirstPage,
}

#[derive(Clone, Default)]
pub struct PageBorders {
    pub top: Option<ParagraphBorder>,
    pub bottom: Option<ParagraphBorder>,
    pub left: Option<ParagraphBorder>,
    pub right: Option<ParagraphBorder>,
    /// `@offsetFrom="page"` → each edge's `space` is the distance from the page
    /// edge to the border; `"text"` (the default) → distance outward from the
    /// text margins (§17.6.10 / ST_PageBorderOffset §17.18.63).
    pub offset_from_page: bool,
    pub display: PageBorderDisplay,
}

pub struct Section {
    pub properties: SectionProperties,
    pub blocks: Vec<Block>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum FontFamily {
    Auto,
    Roman,
    Swiss,
    Modern,
    Script,
    Decorative,
}

#[derive(Clone, Debug)]
pub struct FontTableEntry {
    pub alt_name: Option<String>,
    pub family: FontFamily,
    /// Windows charset byte (`w:charset`, hex in the XML): 0x80 Shift-JIS, 0x81 Hangul,
    /// 0x86 GB2312, 0x88 Big5. Word keys missing-font substitution on it.
    pub charset: Option<u8>,
    /// False when `w:sig` lists code pages (`csb0`) without Latin-1: Word then
    /// draws Latin letters and digits of a complex-script run in this font in
    /// the run's Latin font (`Run::latin_font_name`).
    pub latin_code_page: bool,
    /// `w:sig` usb2 bit 8 (Unicode range bit 72, Thaana): a missing font that
    /// declares it draws in MV Boli, Latin text too (Word online probe
    /// 2026-12-18: the bit alone does it, MV Boli's panose alone does not).
    pub thaana: bool,
}

pub type FontTable = HashMap<String, FontTableEntry>;

pub struct Document {
    pub sections: Vec<Section>,
    pub line_spacing: LineSpacing,
    /// Fonts embedded in the DOCX (deobfuscated TTF/OTF bytes).
    /// Key: (lowercase_font_name, bold, italic)
    pub embedded_fonts: HashMap<(String, bool, bool), std::sync::Arc<Vec<u8>>>,
    pub footnotes: HashMap<u32, Footnote>,
    /// footnotes.xml's separator paragraph: Word lays it out above a page's
    /// notes like any paragraph and draws the rule as its strikethrough.
    pub footnote_separator: Option<Paragraph>,
    pub endnotes: HashMap<u32, Footnote>,
    /// endnotes.xml's separator paragraph, laid out the same way above the
    /// endnotes.
    pub endnote_separator: Option<Paragraph>,
    pub comments: HashMap<u32, Comment>,
    /// The balloon pane's text: the label's face (drawn bold), the comment
    /// text's face, and the size of both before the page zoom.
    pub comment_label_font: String,
    pub comment_body_font: String,
    pub comment_font_size: f32,
    /// The markup view prints Word's balloon pane even without comments: a
    /// deleted table cell (`w:cellDel`) gets a "Deleted Cells" balloon.
    pub revision_pane: bool,
    pub font_table: FontTable,
    /// numbering.xml's `w:numPicBullet` pictures in file order; None for one
    /// no paragraph uses.
    pub picture_bullets: Vec<Option<EmbeddedImage>>,
    pub even_and_odd_headers: bool,
    /// The body has a "Cover Pages" content control (`w:docPartGallery`), which
    /// NUMPAGES may leave out.
    pub has_cover_page: bool,
    /// `w:mirrorMargins`: like evenAndOddHeaders, makes odd/even section breaks
    /// insert filler pages even when the section restarts its numbering.
    pub mirror_margins: bool,
    pub default_tab_stop: f32,
    /// Maps style IDs to display names (for STYLEREF resolution)
    pub style_id_to_name: HashMap<String, String>,
    /// Theme minor (body) font: the default chart label font, and what Word
    /// substitutes for a missing font with no declared family.
    pub theme_minor_font: String,
    pub title: Option<String>,
    pub author: Option<String>,
    pub subject: Option<String>,
    pub keywords: Option<String>,
    pub default_lang: Option<String>,
    /// Word's `compressPunctuation` character-spacing control (see
    /// `docx::settings`); drives full-width punctuation squeezing in line breaking.
    pub compress_punctuation: bool,
    /// Word's `compatibilityMode` (see `docx::settings`).
    pub compat_mode: u32,
    /// See `docx::settings::DocumentSettings::cjk_space_breaks`.
    pub cjk_space_breaks: bool,
    /// Word's `enableOpenTypeFeatures` (see `docx::settings`).
    pub open_type_features: bool,
    /// The document's East Asian language is Chinese, Japanese or Korean and
    /// its default East Asian font a CJK face: Word then lets a line-ending
    /// Latin mark overflow a justified line by half (`SPACE_SQUEEZE`). With
    /// Times New Roman as the East Asian font (slovak_misdemeanor_amendment,
    /// Word probe 2026-10-28) nothing changes.
    pub east_asian_lang: bool,
    /// Word's `doNotExpandShiftReturn` (see `docx::settings`).
    pub do_not_expand_shift_return: bool,
    /// Word's `ulTrailSpace` (see `docx::settings`).
    pub ul_trail_space: bool,
    /// Word's `wpJustification` (see `docx::settings`).
    pub wp_justification: bool,
    /// `w:doNotUseHTMLParagraphAutoSpacing`: a paragraph's space before adds
    /// to the previous one's space after instead of overlapping it.
    pub additive_paragraph_spacing: bool,
    /// Word's `adjustLineHeightInTable` (see `docx::settings`).
    pub adjust_line_height_in_table: bool,
    /// `w:compat/w:balanceSingleByteDoubleByteWidth` in a document with a CJK
    /// default East Asian font: a space is half an em wide unless it is a lone
    /// one between two non-East-Asian characters (see `docx::settings`).
    pub balance_sbdb_width: bool,
    /// docDefaults' East Asian font is a CJK face. Word's East Asian line
    /// layout (balanced spaces, the 2010 layout's squeeze) needs it.
    pub cjk_default_font: bool,
    /// Document-level Office Math properties (`m:mathPr`).
    pub math: MathSettings,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum HorizontalPosition {
    Offset(f32),
    AlignCenter,
    AlignLeft,
    AlignRight,
    /// `inside` / `outside`: left / right on odd pages, the other way round on
    /// even ones (`on_page`).
    AlignInside,
    AlignOutside,
    /// A shape in an aligned group: the group, `group_w` wide, placed by
    /// `align`, and the shape `x` in from the group's left edge.
    InGroup {
        align: GroupAlign,
        group_w: f32,
        x: f32,
    },
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum GroupAlign {
    Left,
    Center,
    Right,
}

impl Default for HorizontalPosition {
    fn default() -> Self {
        Self::Offset(0.0)
    }
}

impl HorizontalPosition {
    /// The explicit offset; 0 for the alignment variants.
    pub fn offset_or_zero(self) -> f32 {
        match self {
            Self::Offset(o) => o,
            _ => 0.0,
        }
    }

    /// The left or right alignment `inside` and `outside` stand for on page
    /// `sheet`: the document's first page number counted on page by page,
    /// not the number the page shows (`pdf::page_builder::first_page_number`).
    pub fn on_page(self, sheet: usize) -> Self {
        let odd = sheet % 2 == 1;
        match self {
            Self::AlignInside if odd => Self::AlignLeft,
            Self::AlignInside => Self::AlignRight,
            Self::AlignOutside if odd => Self::AlignRight,
            Self::AlignOutside => Self::AlignLeft,
            other => other,
        }
    }

    /// Left edge of an object `obj` wide placed in the area `area_w` wide
    /// that starts at `origin`; `inside` and `outside` as on an odd page.
    pub fn place(self, origin: f32, area_w: f32, obj: Span) -> f32 {
        match self {
            HorizontalPosition::AlignCenter => origin + (area_w - obj.outer()) / 2.0 + obj.before,
            HorizontalPosition::AlignRight | HorizontalPosition::AlignOutside => {
                origin + area_w - obj.size - obj.after
            }
            HorizontalPosition::AlignLeft | HorizontalPosition::AlignInside => origin + obj.before,
            HorizontalPosition::Offset(o) => origin + o,
            HorizontalPosition::InGroup { align, group_w, x } => {
                let group = match align {
                    GroupAlign::Left => HorizontalPosition::AlignLeft,
                    GroupAlign::Center => HorizontalPosition::AlignCenter,
                    GroupAlign::Right => HorizontalPosition::AlignRight,
                };
                group.place(origin, area_w, group_w.into()) + x
            }
        }
    }
}

/// An anchored object's size along one axis and how far its effects reach
/// before and after it (`wp:effectExtent`). Word aligns the box with its
/// effects, while an offset places the box itself (fixture textbox-wrap-beside:
/// a right-aligned box with r=0.8pt ends 0.8pt short of the margin, a centred
/// one with l=0.55pt, r=0.8pt sits 0.125pt left of centre; indigenous_innovation's
/// right-aligned boxes with r=1.15pt and 2.05pt end that far in, its offset box
/// does not move; victorian_universal_design_policy's page-bottom footer box
/// with b=0.95pt ends 0.95pt above the page edge).
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Span {
    pub size: f32,
    pub before: f32,
    pub after: f32,
}

impl Span {
    pub fn outer(self) -> f32 {
        self.before + self.size + self.after
    }
}

impl From<f32> for Span {
    fn from(size: f32) -> Self {
        Span {
            size,
            ..Default::default()
        }
    }
}

/// `wp:effectExtent` in points: how far a drawing's effects (shadow, glow,
/// outline) reach past each side of its box.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct EffectExtent {
    pub left: f32,
    pub top: f32,
    pub right: f32,
    pub bottom: f32,
}

impl EffectExtent {
    pub fn horizontal(self, width: f32) -> Span {
        Span {
            size: width,
            before: self.left,
            after: self.right,
        }
    }

    pub fn vertical(self, height: f32) -> Span {
        Span {
            size: height,
            before: self.top,
            after: self.bottom,
        }
    }
}

/// Whether an object turned `rotation_deg` lies across its frame: Word swaps
/// width and height from the nearest quarter turn (45° on).
pub fn quarter_turn(rotation_deg: f32) -> bool {
    (rotation_deg.rem_euclid(180.0) / 90.0).round() as i32 % 2 == 1
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum VerticalPosition {
    Offset(f32),
    AlignTop,
    AlignCenter,
    AlignBottom,
    /// A shape in an aligned group: the group, `group_h` tall, placed by
    /// `align`, and the shape `y` down from the group's top edge.
    InGroup {
        align: GroupVAlign,
        group_h: f32,
        y: f32,
    },
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum GroupVAlign {
    Top,
    Center,
    Bottom,
}

impl Default for VerticalPosition {
    fn default() -> Self {
        Self::Offset(0.0)
    }
}

impl VerticalPosition {
    /// The explicit offset; 0 for the alignment variants.
    pub fn offset_or_zero(self) -> f32 {
        match self {
            Self::Offset(o) => o,
            _ => 0.0,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Default)]
pub enum HRelativeFrom {
    Page,
    /// The page, for an object aligned left or right on it before
    /// compatibilityMode 15: Word then puts it beside the text, in the side
    /// margin (`area`).
    LegacyPage,
    Margin,
    #[default]
    Column,
    /// The area between the page's left edge and the left margin.
    LeftMargin,
    /// The area between the right margin and the page's right edge.
    RightMargin,
    /// The left margin area on odd pages, the right one on even pages.
    InsideMargin,
    /// The right margin area on odd pages, the left one on even pages.
    OutsideMargin,
}

impl HRelativeFrom {
    /// Left edge and width of the area positions count from on page `sheet`
    /// (counted as for `HorizontalPosition::on_page`); `col_x` and `col_w`
    /// are the anchor's column, `text_width` the width between the margins,
    /// `aligned` the object (or its group) an alignment places.
    pub fn area(
        self,
        sp: &SectionProperties,
        col_x: f32,
        col_w: f32,
        text_width: f32,
        sheet: usize,
        aligned: Span,
    ) -> (f32, f32) {
        let left = (0.0, sp.margin_left);
        let right = (sp.page_width - sp.margin_right, sp.margin_right);
        let odd = sheet % 2 == 1;
        match self {
            Self::Page => (0.0, sp.page_width),
            // Word probes in modes 12, 14 and without the setting (612pt
            // page, margins 72 and 108pt): a left-aligned object ends at the
            // left margin (40 and 60pt wide: x 32 and 12), a right-aligned
            // one starts at the right margin (40 and 80pt wide: x 504, also
            // with a 6pt effect extent). One too wide for its margin stays on
            // the page, effects included (80 to 604pt: x 0, with a 6pt effect
            // x 6, or ending at 612). Text boxes, shapes, groups, pictures
            // and lines alike, whatever their wrapping; group-align-vertical's
            // 80pt objects beside 90pt margins sit at x 10 and 522.
            Self::LegacyPage => {
                let left = (sp.margin_left - aligned.size - aligned.before).max(0.0);
                let right = (sp.page_width - sp.margin_right + aligned.size + aligned.after)
                    .min(sp.page_width);
                (left, right - left)
            }
            Self::Column => (col_x, col_w),
            Self::Margin => (sp.margin_left, text_width),
            Self::LeftMargin => left,
            Self::RightMargin => right,
            Self::InsideMargin if odd => left,
            Self::InsideMargin => right,
            Self::OutsideMargin if odd => right,
            Self::OutsideMargin => left,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Default)]
pub enum VRelativeFrom {
    Page,
    Margin,
    /// The area between the page's top edge and the top margin.
    TopMargin,
    /// The area between the bottom margin and the page's bottom edge.
    BottomMargin,
    #[default]
    Paragraph,
}

#[derive(Clone, Copy, Debug, PartialEq, Default)]
pub enum WrapType {
    #[default]
    None,
    Square,
    Tight,
    Through,
    TopAndBottom,
}

impl WrapType {
    /// Text flows beside the object (square, tight or through wrapping).
    pub fn wraps_beside(self) -> bool {
        matches!(self, WrapType::Square | WrapType::Tight | WrapType::Through)
    }

    /// Tight and through wrapping follow the wrap polygon, not the box.
    pub fn wraps_by_polygon(self) -> bool {
        matches!(self, WrapType::Tight | WrapType::Through)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Default)]
pub enum WrapText {
    #[default]
    BothSides,
    Left,
    Right,
    Largest,
}

/// Consecutive paragraphs with equal properties share one frame; Word keeps
/// two frames apart even when only their hSpace differs.
#[derive(Clone, Debug, PartialEq)]
pub struct FrameProperties {
    pub h_relative_from: HRelativeFrom,
    pub h_position: HorizontalPosition,
    pub v_relative_from: VRelativeFrom,
    /// `w:y`, or `w:yAlign` within the vAnchor area.
    pub v_position: VerticalPosition,
    /// Frame width `w:w` in points (0 = auto/unspecified).
    pub width: f32,
    /// Frame height `w:h` in points (0 = auto/unspecified).
    pub height: f32,
    /// `w:hRule="exact"`: fixed exclusion height even when text overflows.
    pub height_exact: bool,
    /// `w:wrap` none/notBeside: body text may not flow beside the frame, so
    /// in-flow text starts below its bottom edge.
    pub text_below: bool,
    /// `w:hSpace` / `w:vSpace` in points.
    pub h_space: f32,
    pub v_space: f32,
    /// `w:dropCap` drop/margin: the frame sits beside the first `lines` lines
    /// of the next paragraph, inside or outside the text margin.
    pub drop_cap: Option<DropCap>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct DropCap {
    pub lines: u32,
    pub in_margin: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct ParagraphBorder {
    pub width_pt: f32,
    pub space_pt: f32,
    pub color: [u8; 3],
    pub style: BorderStyle,
}

impl ParagraphBorder {
    /// How much of the page the border's lines span across their direction:
    /// all of its `BorderStyle::stripes`, or 2.5 lines for a
    /// wave (3.75pt tiles at sz 12 in Word's export of
    /// `paragraph-border-styles`).
    pub fn extent(&self) -> f32 {
        if self.style == BorderStyle::Wave {
            return 2.5 * self.width_pt;
        }
        self.style.stripes(self.width_pt).iter().sum()
    }
}

#[derive(Clone, Default)]
pub struct ParagraphBorders {
    pub top: Option<ParagraphBorder>,
    pub bottom: Option<ParagraphBorder>,
    pub left: Option<ParagraphBorder>,
    pub right: Option<ParagraphBorder>,
    pub between: Option<ParagraphBorder>,
}

/// A numbered or bulleted paragraph's place in its list.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct ListItem {
    /// `w:ilvl`.
    pub level: u8,
    /// Abstract list id: numIds sharing a definition are one list.
    pub list_id: u32,
    /// How the level's labels look (the tagged L's `/ListNumbering`).
    pub numbering: pdf_writer::types::ListNumbering,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct LabelRevision {
    pub deleted: bool,
    /// A move: the label's lines are doubled like the moved text's.
    pub moved: bool,
}

/// A picture bullet (`w:lvlPicBulletId`), drawn in place of the label's glyph.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct LabelPicture {
    /// Index into `Document::picture_bullets`.
    pub bullet: usize,
    /// The size its `w:numPicBullet` shape stores, as multiples of the
    /// picture's natural height (`pdf::list_label::label_picture`).
    pub width: f32,
    pub height: f32,
}

#[derive(Default)]
pub struct Paragraph {
    pub runs: Vec<Run>,
    /// Final view: the text of the paragraph's tracked deletions, never
    /// printed; AutoFit still sizes table columns by it.
    pub deleted_text: Vec<Run>,
    /// The paragraph mark is a tracked deletion (`w:pPr/w:rPr/w:del`): the
    /// final view joins this paragraph to the next.
    pub mark_deleted: bool,
    /// Markup view: the mark is a tracked insertion or deletion, or the
    /// paragraph formatting changed; the change bar covers the paragraph
    /// even when it has no runs.
    pub mark_revised: bool,
    pub style_id: Option<String>,
    pub space_before: f32,
    pub space_after: f32,
    /// The before/after came from HTML auto spacing, which a table cell drops
    /// at its top and bottom edge.
    pub space_before_auto: bool,
    pub space_after_auto: bool,
    pub content_height: f32,
    pub alignment: Alignment,
    pub indent_left: f32,
    pub indent_right: f32,
    pub indent_hanging: f32,
    pub indent_first_line: f32,
    /// The first-line and hanging indents counted in characters
    /// (`firstLineChars`, `hangingChars`) of a first run Word scales
    /// horizontally or fits, with the character width the parser gave them:
    /// the layout re-measures them once the fonts are known
    /// (`pdf::fonts::rescale_chars_indents`).
    pub scaled_chars_indent: Option<(f32, f32, f32)>,
    pub list_label: String,
    /// The label's numbers with the delimiters between them, literal text
    /// dropped ("第 1 章" → "1", "%1.%2." → "1.2"): STYLEREF's `\t` switch.
    pub list_number: String,
    pub list_label_font: Option<String>,
    /// The font the label's East Asian characters are drawn in.
    pub list_label_east_asia_font: Option<String>,
    pub list_label_font_size: Option<f32>,
    /// The size a superscript or subscript label sizes its line at, when it
    /// is drawn smaller (`list_label_font_size`).
    pub list_label_line_font_size: Option<f32>,
    /// How far a superscript or subscript label sits above the baseline.
    pub list_label_rise: f32,
    pub list_label_bold: bool,
    pub list_label_italic: bool,
    pub list_label_color: Option<[u8; 3]>,
    /// The paragraph mark's highlight, which reaches the label and its tab.
    pub list_label_highlight: Option<[u8; 3]>,
    /// Markup view: the item is a tracked deletion or insertion; the label
    /// is struck or underlined in its colour.
    pub list_label_revision: Option<LabelRevision>,
    /// Markup view: a live item whose original and final numbers differ
    /// shows both; this many leading chars are the original, struck, the
    /// rest underlined, in Word's numbering-change colour.
    pub list_label_renumbered: Option<usize>,
    /// `w:lvlJc`: the label is left-, centre- or right-aligned on its position.
    pub list_label_jc: Alignment,
    pub list_label_suff: LabelSuffix,
    pub list_label_picture: Option<LabelPicture>,
    /// For L/LI tagging.
    pub list_item: Option<ListItem>,
    /// A `TOC` field begins here. Word tags "toc N" paragraphs as TOC/TOCI
    /// only inside such a field; hand-styled ones stay paragraphs.
    pub starts_toc_field: bool,
    /// A TOC field that begins and ends in this paragraph: its instruction.
    /// Such a one-paragraph cache is a placeholder that
    /// `docx::expand_toc_fields` regenerates; a Word-written TOC spans
    /// several paragraphs and is drawn as cached.
    pub toc_field: Option<String>,
    /// Numbering level tab stop (pts from paragraph left edge)
    pub num_level_tab_stop: Option<f32>,
    /// `doNotUseIndentAsNumberingTabStop`: the hanging indent is no tab stop
    /// for the label's tab (geneva_waste's "-" items: text at the 709-twip
    /// default stop, 14pt before the indent).
    pub no_indent_num_tab: bool,
    pub contextual_spacing: bool,
    pub keep_next: bool,
    pub keep_lines: bool,
    /// `w:suppressLineNumbers`: no margin numbers, and its lines are not counted.
    pub suppress_line_numbers: bool,
    /// `w:wordWrap w:val="0"`: a word breaks wherever the line ends.
    pub break_words: bool,
    /// Its Chinese or Japanese text may end a line in a hanging Latin mark
    /// (`docx::paragraph::latin_marks_hang`).
    pub latin_marks_hang: bool,
    pub widow_control: bool,
    pub line_spacing: Option<LineSpacing>,
    pub image: Option<EmbeddedImage>,
    pub borders: ParagraphBorders,
    pub shading: Option<[u8; 3]>,
    pub page_break_before: bool,
    /// True when `page_break_before` originated from an explicit
    /// `<w:br w:type="page"/>` at the start of the paragraph (as opposed to
    /// the `<w:pageBreakBefore/>` style property). An explicit break must
    /// advance the page even if we're already at the top of one — Word
    /// emits a blank page in that case; the style property is idempotent.
    pub page_break_before_explicit: bool,
    pub page_break_after: bool,
    /// Run index where a page break inside the paragraph splits it; the
    /// body parser turns the rest into a continuation paragraph.
    pub page_break_at: Option<usize>,
    pub column_break_before: bool,
    /// A column break with nothing after it: the next paragraph starts in the
    /// next column (or page, in a one-column section).
    pub column_break_after: bool,
    /// §17.3.3.1 `w:br w:type="textWrapping" w:clear="all"` — content after
    /// this paragraph restarts below any floating objects.
    pub clears_floats: bool,
    pub tab_stops: Vec<TabStop>,
    pub floating_images: Vec<FloatingImage>,
    pub textboxes: Vec<Textbox>,
    pub connectors: Vec<ConnectorShape>,
    pub inline_chart: Option<InlineChart>,
    pub smartart: Vec<SmartArtDiagram>,
    /// Diagrams drawn at their anchor over the text (`SmartArtDiagram::anchor`).
    pub floating_smartart: Vec<SmartArtDiagram>,
    pub horizontal_rule: Option<HorizontalRule>,
    /// Run index of a `horizontal_rule` among text; the body parser puts
    /// the rule on a paragraph of its own (`split_at_horizontal_rule`).
    pub horizontal_rule_at: Option<usize>,
    /// The paragraph mark sits inside a field's code (hidden): the next
    /// paragraph's runs were merged into this one at parse time.
    pub field_code_mark: bool,
    pub is_section_break: bool,
    pub bookmarks: Vec<String>,
    pub outline_level: Option<u8>,
    pub paragraph_mark_vanish: bool,
    pub paragraph_mark_font_size: Option<f32>,
    pub paragraph_mark_font_name: Option<String>,
    /// The mark's `w:position` in points (negative = lowered).
    pub paragraph_mark_position: f32,
    /// `w:textAlignment`: how glyphs of different heights sit in their line.
    pub text_alignment: TextAlignment,
    pub snap_to_grid: bool,
    /// Points a kashida `jc` keeps free when lines are broken (not when they
    /// are justified).
    pub kashida_reserve: f32,
    pub auto_space_de: bool,
    pub auto_space_dn: bool,
    pub frame_props: Option<FrameProperties>,
    /// `w:bidi`: a right-to-left paragraph.
    pub bidi: bool,
}

impl Paragraph {
    /// Whether the label gets an Lbl: a picture bullet is an artifact
    /// (`pdf::tagging::Tags::begin_para`).
    pub fn has_tagged_label(&self) -> bool {
        !self.list_label.is_empty() && self.list_label_picture.is_none()
    }

    /// The indent on the paragraph's start side: the left one, or the right
    /// one in a right-to-left paragraph, whose indents are stored mirrored
    /// (firstLine and hanging stay start-side amounts).
    pub fn start_indent(&self) -> f32 {
        if self.bidi {
            self.indent_right
        } else {
            self.indent_left
        }
    }

    /// What a STYLEREF to this paragraph shows per form, `text` being the
    /// styled text it carries.
    pub fn styleref_values<'a>(&'a self, text: &'a str) -> [(StyleRefForm, &'a str); 3] {
        let (label, number) = if self.list_label.is_empty() {
            ("0", "0")
        } else {
            (self.list_label.as_str(), self.list_number.as_str())
        };
        [
            (StyleRefForm::Text, text),
            (StyleRefForm::Label, label),
            (StyleRefForm::Number, number),
        ]
    }
}

/// A `w:u` style as Word online draws it (probes 2026-11-13/14, kits named in
/// roadmap.md): the plain styles use the single line's offset and thickness,
/// thick and the Heavy styles one thicker line nearer the baseline, and the
/// dash lengths are fixed in points at every size.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum UnderlineStyle {
    #[default]
    Single,
    Double,
    Thick,
    Dotted,
    Dash,
    DashLong,
    DotDash,
    DotDotDash,
    DottedHeavy,
    DashHeavy,
    DashLongHeavy,
    DotDashHeavy,
    DotDotDashHeavy,
    Wave,
    WavyHeavy,
    WavyDouble,
    /// Words only, not the spaces between them.
    Words,
}

impl UnderlineStyle {
    pub fn parse(val: &str) -> Self {
        match val {
            "double" => Self::Double,
            "thick" => Self::Thick,
            "dotted" => Self::Dotted,
            "dash" => Self::Dash,
            "dashLong" => Self::DashLong,
            "dotDash" => Self::DotDash,
            "dotDotDash" => Self::DotDotDash,
            "dottedHeavy" => Self::DottedHeavy,
            "dashedHeavy" => Self::DashHeavy,
            "dashLongHeavy" => Self::DashLongHeavy,
            "dashDotHeavy" => Self::DotDashHeavy,
            "dashDotDotHeavy" => Self::DotDotDashHeavy,
            "wave" => Self::Wave,
            "wavyHeavy" => Self::WavyHeavy,
            "wavyDouble" => Self::WavyDouble,
            "words" => Self::Words,
            _ => Self::Single,
        }
    }

    /// Drawn with the thick line's geometry.
    pub fn heavy(self) -> bool {
        matches!(
            self,
            Self::Thick
                | Self::DottedHeavy
                | Self::DashHeavy
                | Self::DashLongHeavy
                | Self::DotDashHeavy
                | Self::DotDotDashHeavy
        )
    }

    /// Alternating on/off lengths in points, starting with a dash at the
    /// underline's left end; a Heavy style keeps its plain style's lengths.
    pub fn dashes(self) -> Option<&'static [f32]> {
        Some(match self {
            Self::Dotted | Self::DottedHeavy => &[1.5, 1.5],
            Self::Dash | Self::DashHeavy => &[4.0, 2.0],
            Self::DashLong | Self::DashLongHeavy => &[8.0, 4.0],
            Self::DotDash | Self::DotDashHeavy => &[3.0, 1.0, 1.0, 1.0],
            Self::DotDotDash | Self::DotDotDashHeavy => &[2.25, 0.75, 0.75, 0.75, 0.75, 0.75],
            _ => return None,
        })
    }

    /// A wavy style's stroke width and whether it is doubled.
    pub fn wave(self) -> Option<(f32, bool)> {
        match self {
            Self::Wave => Some((0.25, false)),
            Self::WavyHeavy => Some((1.0, false)),
            Self::WavyDouble => Some((0.25, true)),
            _ => None,
        }
    }
}

pub struct HorizontalRule {
    pub height_pt: f32,
    pub fill_color: [u8; 3],
    pub width_pct: f32,
    /// When true (o:hrstd), render as thin line; height_pt is spacing only
    pub is_standard: bool,
}

/// The figures a run draws (`w14:numSpacing`, `w14:numForm`): the OpenType
/// features `pnum`/`tnum` and `lnum`/`onum`, `None` for the font's own.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct NumberForms {
    pub spacing: Option<[u8; 4]>,
    pub form: Option<[u8; 4]>,
}

impl NumberForms {
    pub fn features(self) -> impl Iterator<Item = [u8; 4]> {
        self.spacing.into_iter().chain(self.form)
    }

    pub fn is_default(self) -> bool {
        self == Self::default()
    }
}

#[derive(Clone)]
pub struct Run {
    pub text: String,
    /// Byte offsets in `text` where a merged source run with another `source_key`
    /// began. Word keeps such runs apart and its PDF writer restarts its glyph
    /// positions at each (`pdf::glyph_grid`), so drawing needs them after the merge.
    /// Also around a letter kept apart (`ambiguous_apart`) and where a writer
    /// piece begins (`docx::runs::break_into_writer_pieces`).
    pub source_breaks: Vec<usize>,
    /// What keeps text apart in Word's writer without showing: the `w:rsidR`
    /// and `w:rsidRPr` of the source run (of its last part once merged), and
    /// the field it is in.
    pub source_key: (u64, u64),
    pub font_size: f32,
    pub font_name: String,
    pub east_asia_font_name: Option<String>,
    /// `w:rFonts@hint="eastAsia"`: curly quotes, dashes and other ambiguous
    /// characters count as East Asian text (no autoSpaceDE gap, compressible).
    pub east_asia_hint: bool,
    /// The East Asian font `w:rFonts` names is another than the Latin one:
    /// Word's writer keeps each character that could take it apart
    /// (`docx::runs::break_at_slot_candidates`).
    pub ambiguous_apart: bool,
    /// `w:rFonts@cs`: the font for complex-script letters (Arabic, Hebrew, Thai, …).
    pub cs_font_name: Option<String>,
    /// A complex-script run's Latin font, for its Latin letters and digits,
    /// when its cs font declares no Latin code page (`FontTableEntry::latin_code_page`).
    pub latin_font_name: Option<String>,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub underline_style: UnderlineStyle,
    /// The underline's own colour (`w:u w:color`); `None` draws it in `color`.
    pub underline_color: Option<[u8; 3]>,
    pub strikethrough: bool,
    pub dstrike: bool,
    /// Inserted, deleted or reformatted under tracked changes, printed in the
    /// markup view: the line it lands on gets a change bar.
    pub revised: bool,
    pub char_spacing: f32,
    pub text_scale: f32,
    pub caps: bool,
    pub small_caps: bool,
    pub vanish: bool,
    pub color: Option<[u8; 3]>, // None = DOCX "automatic" (typically black)
    /// The colour is an explicit `w:color="auto"`: drawn black like `None`,
    /// it overrides inherited colours, and on a dark background Word turns it
    /// white too (`docx::doc_fields::whiten_auto_text_on_dark`).
    pub auto_color: bool,
    /// Text of a FORMTEXT field's result: Word lays its spaces out as
    /// content, sizing the line and kept (with their border) at its end.
    pub form_field: bool,
    /// An `ADVANCE` field stood here: the run has no text of its own and
    /// moves what follows it on its line.
    pub advance: Option<FieldAdvance>,
    pub highlight: Option<[u8; 3]>,
    /// Background shading from `w:rPr/w:shd`. Distinct from `highlight`
    /// (which is `w:highlight` — predefined named colors). Both can coexist.
    pub shading: Option<[u8; 3]>,
    pub border: Option<ParagraphBorder>,
    /// `w:bdr@frame`: Word's writer starts a text matrix at each word of the
    /// run, whatever the border, even none ("Journal|of|Labor|Economics" in
    /// learning_cultures_dissertation, every justified line of
    /// indonesian_benchmarking_guide). A border without it does not: keyed on
    /// `val` or on any `w:bdr`, two or three fixtures moved away from Word.
    pub words_apart: bool,
    pub is_tab: bool,
    /// `Some(alignment)` marks this tab as a positional tab (`w:ptab`): it is
    /// resolved against the margin box with its own alignment rather than the
    /// paragraph's tab stops. `is_tab` is also true so it splits line segments.
    pub ptab_alignment: Option<TabAlignment>,
    pub is_line_break: bool,
    pub vertical_align: VertAlign,
    pub field_code: Option<FieldCode>,
    pub hyperlink_url: Option<String>,
    pub inline_image: Option<EmbeddedImage>,
    pub footnote_id: Option<u32>,
    pub is_footnote_ref_mark: bool,
    pub endnote_id: Option<u32>,
    pub is_endnote_ref_mark: bool,
    /// `w:customMarkFollows`: the note reference shows the text after it
    /// instead of a number, and takes no number from the sequence.
    pub custom_note_mark: bool,
    /// `w:kern` in points; see `Run::kerns_at`.
    pub kern_threshold: Option<f32>,
    /// Standard ligatures (`w14:ligatures`) are drawn: see
    /// `docx::styles::StyleDefaults::ligatures_allowed` for when Word does.
    pub ligatures: bool,
    pub number_forms: NumberForms,
    /// Points the run is raised above the baseline (`w:position`; negative: lowered).
    pub position: f32,
    pub char_style_id: Option<String>,
    pub text_outline: Option<TextOutline>,
    pub text_fill: Option<TextFill>,
    pub text_shadow: Option<TextShadow>,
    pub text_glow: Option<TextGlow>,
    pub lang: Option<String>,
    /// The language of the run's Latin, East Asian and complex-script text, inherited (run,
    /// character style, paragraph style, docDefaults); `lang` is the run's own
    /// value only, which run merging compares.
    pub text_lang: Option<std::sync::Arc<str>>,
    pub text_lang_east_asia: Option<std::sync::Arc<str>>,
    pub text_lang_bidi: Option<std::sync::Arc<str>>,
    /// True when font_size was inherited from defaults, not set by inline rPr or char style.
    pub font_size_from_default: bool,
    /// True when font_name was inherited from defaults, not set by inline rPr or char style.
    pub font_name_from_default: bool,
    /// True when the run's own rPr sets w:b / w:i. Direct formatting is absolute
    /// for toggle properties (§17.7.3), so a table style's bold or italic must not
    /// override it.
    pub bold_is_direct: bool,
    pub italic_is_direct: bool,
    /// Active comment IDs covering this run (empty for the common no-comments case).
    /// Multiple IDs when comment ranges overlap.
    pub comment_ids: Vec<u32>,
    /// Comments whose balloon hangs at the end of this run without a range of
    /// text to tint: Word anchors a comment at its `w:commentReference`, so an
    /// empty or missing range still gets a balloon there.
    pub comment_anchor_ids: Vec<u32>,
    /// `w:rtl`: weak and neutral characters read right to left (bidi
    /// ordering); the run is already formatted with its cs properties.
    pub rtl: bool,
    /// `w:rtl` or `w:cs`: the run is formatted with its complex-script
    /// properties (cs font, szCs, bCs, iCs), its Latin ones unread.
    pub complex_script: bool,
    /// The Office Math zone's spoken form, shared by the zone's runs: the
    /// /Alt of the Formula they are tagged as. None when it says nothing.
    pub formula: Option<std::sync::Arc<str>>,
    /// A legacy FORMCHECKBOX field, drawn as a square in place of `text`.
    pub checkbox: Option<FormCheckbox>,
    /// An Office Math zone laid out as one box; `text` holds its linear form.
    pub math: Option<std::sync::Arc<MathZone>>,
    /// `w:ruby`: this run is (part of) the base text the guide text sits above.
    pub ruby: Option<std::sync::Arc<Ruby>>,
    /// `w:fitText` (or the cell's `w:tcFitText`): the text is spread or
    /// squeezed to this width.
    pub fit_text: Option<FitText>,
    /// `w:snapToGrid`: a `linesAndChars` grid's extra pitch applies.
    pub snap_to_grid: bool,
}

/// A fitText region: the runs sharing an `id` fill `width` points together,
/// or the line's width (`w:tcFitText`: the cell's) when None.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct FitText {
    pub width: Option<f32>,
    pub id: i64,
}

/// Phonetic guide text (`w:rt`) set above its base text.
#[derive(Debug, PartialEq)]
pub struct Ruby {
    pub text: String,
    /// `w:hps`, in points.
    pub font_size: f32,
    /// `w:hpsRaise`: the guide's baseline above the base text's, in points.
    pub raise: f32,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct FormCheckbox {
    /// `w:size` in points, or the run's size for `w:sizeAuto`.
    pub size: f32,
    pub checked: bool,
}

impl FormCheckbox {
    /// The check box's run text: a ballot box that only carries it through
    /// line layout, which sizes it; the renderer draws a square instead.
    pub const TEXT: &'static str = "\u{2610}";
}

impl Run {
    /// `w:kern`: pair kerning applies at this size and above, and a value of 0
    /// switches it off — Word writes 0 for an unticked "Kerning for fonts", so
    /// a Normal style's 0 overrides docDefaults' 1pt (slovak_pedagogical).
    pub fn kerns_at(&self, font_size: f32) -> bool {
        self.kern_threshold
            .is_some_and(|t| t > 0.0 && font_size >= t)
    }

    /// The run's inline picture, unless the run is hidden.
    pub fn shown_image(&self) -> Option<&EmbeddedImage> {
        self.inline_image.as_ref().filter(|_| !self.vanish)
    }

    /// An underlined inline picture, hidden or not: it is laid out as a run.
    pub fn underlined_picture(&self) -> bool {
        self.underline && self.inline_image.is_some()
    }
}

/// Takes the first shown picture out of `runs` to lay it out as the
/// paragraph's block image, with the height it takes.
pub fn take_shown_image(runs: &mut [Run]) -> (Option<EmbeddedImage>, f32) {
    let img = runs
        .iter_mut()
        .find(|r| r.shown_image().is_some())
        .and_then(|r| r.inline_image.take());
    let h = img
        .as_ref()
        .map_or(0.0, |i| i.display_height + i.layout_extra_height);
    (img, h)
}

#[derive(Clone, Debug, PartialEq)]
pub struct TextOutline {
    pub width_pt: f32,
    pub color: [u8; 3],
    /// `w14:round`: the outline's corners are drawn round.
    pub round_join: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub enum TextFill {
    Solid([u8; 3]),
    Gradient {
        stops: Vec<([u8; 3], f32)>,
        angle_deg: f32,
        /// Each stop's opacity (`w14:alpha` is its transparency); None when
        /// every stop is opaque.
        opacity: Option<Vec<f32>>,
    },
    NoFill,
}

#[derive(Clone, Debug, PartialEq)]
pub struct TextShadow {
    pub color: [u8; 3],
    /// PDF points, y up.
    pub offset_x: f32,
    pub offset_y: f32,
    /// Opacity (`w14:alpha` is the transparency).
    pub alpha: f32,
    pub blur_pt: f32,
    /// `sx`/`sy`, scaled about the `anchor` point of the text.
    pub scale: (f32, f32),
    /// `algn` as fractions of the text's box from its left and its top.
    pub anchor: (f32, f32),
    /// Legacy emboss/imprint: Word leaves the gray copy on the pen position,
    /// moves the face by -offset and draws a black copy at -2 × offset.
    pub relief: bool,
    /// A VML `v:shadow` copies the filled glyphs alone; a `w14:shadow` their
    /// outline too.
    pub glyphs_only: bool,
}

impl Default for TextShadow {
    /// Opaque, sharp and unscaled, anchored at the bottom centre (`algn`'s
    /// default).
    fn default() -> Self {
        Self {
            color: [0, 0, 0],
            offset_x: 0.0,
            offset_y: 0.0,
            alpha: 1.0,
            blur_pt: 0.0,
            scale: (1.0, 1.0),
            anchor: (0.5, 1.0),
            relief: false,
            glyphs_only: false,
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct TextGlow {
    pub color: [u8; 3],
    pub radius_pt: f32,
}

impl Default for Run {
    fn default() -> Self {
        Self {
            text: String::new(),
            source_breaks: Vec::new(),
            source_key: (0, 0),
            font_size: 0.0,
            font_name: String::new(),
            east_asia_font_name: None,
            east_asia_hint: false,
            ambiguous_apart: false,
            cs_font_name: None,
            latin_font_name: None,
            bold: false,
            italic: false,
            underline: false,
            underline_style: UnderlineStyle::Single,
            underline_color: None,
            strikethrough: false,
            revised: false,
            dstrike: false,
            char_spacing: 0.0,
            text_scale: 100.0,
            caps: false,
            small_caps: false,
            vanish: false,
            color: None,
            auto_color: false,
            form_field: false,
            advance: None,
            highlight: None,
            shading: None,
            border: None,
            words_apart: false,
            is_tab: false,
            ptab_alignment: None,
            is_line_break: false,
            vertical_align: VertAlign::Baseline,
            field_code: None,
            hyperlink_url: None,
            inline_image: None,
            footnote_id: None,
            is_footnote_ref_mark: false,
            endnote_id: None,
            is_endnote_ref_mark: false,
            custom_note_mark: false,
            kern_threshold: None,
            ligatures: false,
            number_forms: NumberForms::default(),
            position: 0.0,
            char_style_id: None,
            text_outline: None,
            text_fill: None,
            text_shadow: None,
            text_glow: None,
            lang: None,
            text_lang: None,
            text_lang_east_asia: None,
            text_lang_bidi: None,
            font_size_from_default: false,
            font_name_from_default: false,
            bold_is_direct: false,
            italic_is_direct: false,
            comment_ids: Vec::new(),
            comment_anchor_ids: Vec::new(),
            rtl: false,
            complex_script: false,
            formula: None,
            checkbox: None,
            math: None,
            ruby: None,
            fit_text: None,
            snap_to_grid: true,
        }
    }
}

/// What a STYLEREF field shows of the paragraph it finds.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum StyleRefForm {
    Text,
    /// `\n`: the list label ("第 1 章"; 0 without one, as running heads
    /// test `IF {STYLEREF X \n} = 0`).
    Label,
    /// `\n \t`: the label's numbers with the delimiters between them ("1").
    Number,
}

/// The key a STYLEREF value is stored under: Word matches style names
/// case-insensitively ("CharSchno" for CharSchNo).
pub fn styleref_key(name: &str, form: StyleRefForm) -> String {
    let key = name.to_lowercase();
    match form {
        StyleRefForm::Text => key,
        StyleRefForm::Label => key + "\\n",
        StyleRefForm::Number => key + "\\n\\t",
    }
}

/// What an `ADVANCE` field does to the text after it on its line.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct FieldAdvance {
    /// Points to the right (`\r` less `\l`).
    pub dx: f32,
    /// Points down (`\d` less `\u`).
    pub dy: f32,
    /// `\x`: points from the left edge of the column, frame or text box.
    pub x: Option<f32>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum FieldCode {
    /// The `\*` number-format switch as a numFmt name (`ROMAN` = upperRoman);
    /// None keeps the section's page number format.
    Page(Option<&'static str>),
    NumPages(Option<&'static str>),
    /// Pages in the section the field is on.
    SectionPages(Option<&'static str>),
    StyleRef {
        name: String,
        form: StyleRefForm,
    },
    /// `SEQ name [\* fmt] [\c | \r n | \s n] [\h]`: one counter per name,
    /// numbered in document order at parse time (`docx::resolve_seq_fields`).
    Seq {
        name: String,
        format: Option<&'static str>,
        step: SeqStep,
        /// `\h`: hide the result.
        hidden: bool,
    },
    PageRef(String),
    /// An `IF` over nested fields, evaluated per page: legislation running
    /// heads read `IF {STYLEREF X \n} = 0 "{STYLEREF X}" "Part {STYLEREF X \n}"`,
    /// so the cached result is one page's value.
    If(Vec<IfPart>),
}

impl FieldCode {
    /// PAGE, NUMPAGES or SECTIONPAGES: a page number or count.
    pub fn is_page_count(&self) -> bool {
        matches!(
            self,
            FieldCode::Page(_) | FieldCode::NumPages(_) | FieldCode::SectionPages(_)
        )
    }
}

/// What a SEQ field does to its counter.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum SeqStep {
    Next,
    /// `\c`: the latest number again.
    Repeat,
    /// `\r n`.
    Restart(u32),
    /// `\s n`: back to 1 after a built-in "heading 1"…"heading n" paragraph
    /// that follows the sequence's previous field.
    Heading(u8),
}

#[derive(Clone, Debug, PartialEq)]
pub enum IfPart {
    Text(String),
    Field(FieldCode),
}

pub enum Block {
    Paragraph(Paragraph),
    Table(Table),
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn quarter_turned_picture_aligns_by_its_turned_box() {
        // japanese_summer_memories_lesson_report's photo: 183.6×260pt turned 90°.
        let (x, y) = drawing::aligned_spans(EffectExtent::default(), 183.6, 260.0, 90.0);
        // Left-aligned at the 36pt margin: the frame sits 38.2pt in, so the
        // turned box (260pt wide) starts at the margin.
        assert!((HorizontalPosition::AlignLeft.place(36.0, 523.25, x) - 74.2).abs() < 0.01);
        assert!((y.outer() - 183.6).abs() < 0.01 && (x.outer() - 260.0).abs() < 0.01);
        assert_eq!(HorizontalPosition::Offset(0.0).place(36.0, 523.25, x), 36.0);
        let (x, _) = drawing::aligned_spans(EffectExtent::default(), 183.6, 260.0, 30.0);
        assert_eq!(x.before, 0.0);
    }
}
