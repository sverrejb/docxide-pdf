use super::{Block, HorizontalPosition, Paragraph};

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum VMerge {
    None,
    Restart,
    Continue,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum CellVAlign {
    Top,
    Center,
    Bottom,
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum TextDirection {
    #[default]
    LrTb,
    TbRl,
    BtLr,
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum BorderStyle {
    #[default]
    Single,
    Dotted,
    Dashed,
    DashSmallGap,
    DashDot,
    DashDotDot,
    Double,
    Wave,
    /// Thick line at the band's top or left, thin line at its bottom or
    /// right (`thinThick*Gap`).
    ThinThick(BorderGap),
    /// Thin line at the band's top or left, thick line at its bottom or
    /// right (`thickThin*Gap`).
    ThickThin(BorderGap),
    ThinThickThin(BorderGap),
}

/// The `SmallGap` / `MediumGap` / `LargeGap` of a thin-and-thick border.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum BorderGap {
    Small,
    Medium,
    Large,
}

/// How paragraph, run and page borders draw (`pdf::color::stroke_border`);
/// cell borders keep their own conventions in `pdf::table::draw_border`.
/// From Word's online export of `paragraph-border-styles` (sz 12, butt caps).
impl BorderStyle {
    /// The band of a border `w` points wide (`w:sz` / 8) as the thicknesses
    /// of line, gap, line, gap, line from its top or left edge, 0 where the
    /// style has none. A double border is three equal stripes. The thin and
    /// thick styles keep their thick line on the same side of the band on
    /// all four sides of a box, so the online converter's thinThick has it
    /// outside at the top and left and inside at the bottom and right. Their
    /// stripes, from Word's online export of page, paragraph and table
    /// borders at sz 6, 12, 18, 24 and 48 (probe 2026-12-27): SmallGap a
    /// `w` line with a 0.75pt gap and a 0.75pt line; MediumGap `w` with a
    /// gap and a line of half of it in whole device pixels (0.25pt at sz 6,
    /// 1pt at sz 18); LargeGap a 1.5pt and a 0.75pt line `w` apart.
    /// thinThickThin repeats the thin line and the gap on both sides. Dashed
    /// styles are one line; the wave is a path.
    // ponytail: below sz 4 the MediumGap half would be no pixel; unmeasured, one pixel
    pub fn stripes(self, w: f32) -> [f32; 5] {
        use BorderGap::{Large, Medium, Small};
        const THIN: f32 = 0.75;
        const THICK: f32 = 1.5;
        let half = (w * 2.0).floor().max(1.0) / 4.0;
        match self {
            BorderStyle::Double => [w, w, w, 0.0, 0.0],
            BorderStyle::ThinThick(Small) => [w, THIN, THIN, 0.0, 0.0],
            BorderStyle::ThinThick(Medium) => [w, half, half, 0.0, 0.0],
            BorderStyle::ThinThick(Large) => [THICK, w, THIN, 0.0, 0.0],
            BorderStyle::ThickThin(gap) => {
                let [thick, gap, thin, ..] = BorderStyle::ThinThick(gap).stripes(w);
                [thin, gap, thick, 0.0, 0.0]
            }
            BorderStyle::ThinThickThin(Small) => [THIN, THIN, w, THIN, THIN],
            BorderStyle::ThinThickThin(Medium) => [half, half, w, half, half],
            BorderStyle::ThinThickThin(Large) => [THIN, w, THICK, w, THIN],
            _ => [w, 0.0, 0.0, 0.0, 0.0],
        }
    }

    /// The dash array in line widths; empty for a solid line. ponytail:
    /// dashSmallGap and dotDotDash unmeasured.
    pub fn dashes(self) -> &'static [f32] {
        match self {
            BorderStyle::Dotted => &[1.0, 1.0],
            BorderStyle::Dashed => &[3.0, 1.0],
            BorderStyle::DashSmallGap => &[2.0, 1.0],
            BorderStyle::DashDot => &[3.0, 1.0, 1.0, 1.0],
            BorderStyle::DashDotDot => &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0],
            _ => &[],
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct CellBorder {
    pub present: bool,
    pub color: Option<[u8; 3]>,
    pub width: f32,
    pub style: BorderStyle,
    pub is_override: bool,
}

impl Default for CellBorder {
    fn default() -> Self {
        Self {
            present: false,
            color: None,
            width: 0.5,
            style: BorderStyle::Single,
            is_override: false,
        }
    }
}

impl CellBorder {
    pub fn visible(color: Option<[u8; 3]>, width: f32, style: BorderStyle) -> Self {
        Self {
            present: true,
            color,
            width,
            style,
            is_override: false,
        }
    }

    /// Thickness of the band the border paints: all its lines and the gaps
    /// between them (Word online probes dbl6/dbl12/tt12: double 3×, thickThin
    /// 2× the width, as `BorderStyle::stripes`; the 2026-12-27 probe's
    /// one-cell tables keep a 24.75pt row between bands of 2.25 to 12pt).
    pub fn band(&self) -> f32 {
        if !self.present {
            return 0.0;
        }
        let w = match self.style {
            BorderStyle::Double => self.width.max(0.25),
            _ => self.width,
        };
        self.style.stripes(w).iter().sum()
    }
}

#[derive(Clone, Copy, Debug, Default)]
pub struct CellBorders {
    pub top: CellBorder,
    pub bottom: CellBorder,
    pub left: CellBorder,
    pub right: CellBorder,
    /// The cell's own top before the edge it shares with the row above was
    /// resolved into `top` (None when unchanged): a row continued on a new
    /// page draws this one at the page top.
    pub own_top: Option<CellBorder>,
    /// A vertical merge that runs to the table's last row keeps its first
    /// cell's own bottom here while `bottom` takes the table's to draw (None
    /// otherwise): the row it starts in is sized by its own.
    pub own_bottom: Option<CellBorder>,
    /// What the cell draws where its table breaks across pages: the table's
    /// top border (or the cell's own top) on a row that starts a page, its
    /// bottom border on a row that ends one, each band wholly inside the row
    /// (Word online probe: 1.5pt outer and 0.5pt inside borders close page 1
    /// and open page 2 with 1.5pt rules; no outer borders, no rules there).
    pub page_top: CellBorder,
    pub page_bottom: CellBorder,
}

#[derive(Clone, Copy, Debug)]
pub struct CellMargins {
    pub top: f32,
    pub left: f32,
    pub bottom: f32,
    pub right: f32,
}

impl Default for CellMargins {
    fn default() -> Self {
        Self {
            top: 0.0,
            left: 5.4,
            bottom: 0.0,
            right: 5.4,
        }
    }
}

pub struct TablePosition {
    pub allow_overlap: bool,
    pub h_position: HorizontalPosition,
    pub h_anchor: &'static str, // "page", "margin", or "column"
    pub v_offset_pt: f32,
    pub v_anchor: &'static str, // "page", "margin", or "text"
    pub top_from_text: f32,     // min distance above table (pts)
    pub bottom_from_text: f32,  // min distance below table (pts)
    pub left_from_text: f32,    // min distance left of table (pts)
    pub right_from_text: f32,   // min distance right of table (pts)
    /// A `vertAnchor="text"` table's relative `tblpYSpec` (other than
    /// inline): how far Word lifts it, in points (`docx::tables`).
    pub text_relative_lift: Option<f32>,
}

#[derive(Clone, Copy, Debug, PartialEq, Default)]
pub enum TableAlignment {
    #[default]
    Left,
    Center,
    Right,
}

/// The side margin (pt) of a cell whose table has neither a table style nor
/// its own `w:tblCellMar`.
pub const UNSTYLED_SIDE_MARGIN: f32 = 0.5;

pub struct Table {
    pub col_widths: Vec<f32>,
    pub rows: Vec<TableRow>,
    pub table_indent: f32,
    pub table_indent_explicit: bool,
    /// The document has a default table style; the table's own style does not
    /// stand in for it (Word probe 2026-12-25: a "Plain" style alone neither
    /// brings margins nor outdents the table).
    pub has_default_table_style: bool,
    pub cell_margins: CellMargins,
    /// Neither a table style nor its own `w:tblCellMar`: `UNSTYLED_SIDE_MARGIN`.
    pub unstyled_margins: bool,
    pub position: Option<TablePosition>,
    pub alignment: TableAlignment,
    pub fixed_layout: bool,
    pub auto_width: bool,
    /// `w:tblW w:type="pct"`: table width as a fraction of the available
    /// content width (5000ths in the XML; 1.0 = full width).
    pub width_pct: Option<f32>,
    /// `w:tblW w:type="dxa"`: the table's width.
    pub width_pts: Option<f32>,
    /// The table's own `w:tblCellSpacing`, already part of `cell_margins` in
    /// its rows.
    pub cell_spacing: f32,
    /// True when the required `w:tblGrid` was missing and col_widths were
    /// synthesized from row cell widths.
    pub grid_inferred: bool,
    /// No cell names a preferred width (`tcW` absent, auto or 0).
    pub cells_unsized: bool,
    /// Every cell's `tcW` is in twips or auto (none absent or in percent).
    pub cells_twip_sized: bool,
    /// `w:bidiVisual`: the columns run right to left (already mirrored in
    /// `rows` and `col_widths`), and the table starts at the right margin.
    pub bidi_visual: bool,
    /// `tblLook` firstRow / firstColumn for tagging: Word's tagged export
    /// treats them as on when `tblLook` is absent (header row → THead/TH,
    /// first column → TH).
    pub header_first_row: bool,
    pub header_first_col: bool,
}

impl Table {
    pub fn first_cell(&self) -> Option<&TableCell> {
        self.rows.first()?.cells.first()
    }

    pub fn last_cell_of_first_row(&self) -> Option<&TableCell> {
        self.rows.first()?.cells.last()
    }

    /// Every paragraph in the table, nested tables included.
    pub fn all_paragraphs(&self) -> impl Iterator<Item = &Paragraph> {
        self.rows
            .iter()
            .flat_map(|r| &r.cells)
            .flat_map(|c| c.all_paragraphs())
    }

    /// How far a table that keeps its outer border bands inside its area may
    /// reach past it (negative), as a nested AutoFit one does in every compat mode
    /// (Word probes 2026-12-21, autofit-nested-unsized-columns and its
    /// compat-14 sibling: 0.5pt and 3pt borders, styled or not).
    pub fn outer_bands_inside(&self) -> f32 {
        -(self.left_band() + self.right_band()) / 2.0
    }

    /// How far an AutoFit table may reach past the text area before Word
    /// squeezes it: before compat 15 by its outdent on the left and its last
    /// cell's right margin on the right (parish_housing's 9854 tw tables on a
    /// 9639 tw page stay whole; Word probes on case100 squeeze its 0-margin
    /// table to the text width, a 108 tw margin lets it 5.4pt past). Word
    /// 2013+ keeps the outer border bands inside the text area instead
    /// (cote_dazur: 0.5pt borders, 9062 tw of table on a 9072 tw page).
    pub fn autofit_overhang(&self, compat_mode: u32) -> f32 {
        if compat_mode >= 15 {
            return self.outer_bands_inside();
        }
        let outdent = if self.has_default_table_style || self.table_indent_explicit {
            self.first_cell_left_margin()
        } else {
            0.0
        };
        outdent + self.float_box_right_margin(compat_mode)
    }

    /// How far a floating table's box reaches past its grid on the right:
    /// before compat 15 by its last cell's right margin (case40/45's
    /// right-aligned floats overhang by it; advocacy_initiative_newsletter's
    /// stories start a 15tw margin further from its picture tables than the
    /// grid plus rightFromText), nothing from Word 2013 on.
    pub fn float_box_right_margin(&self, compat_mode: u32) -> f32 {
        if compat_mode < 15 {
            self.last_cell_right_margin()
        } else {
            0.0
        }
    }

    /// How far a floating table laid out at `widths` reaches right of its
    /// left edge, wrap distance included: grid, box margin and its
    /// `rightFromText`. Whether another float or a line fits beside it
    /// counts from here (case142's second nested table).
    pub fn float_reach(&self, widths: &[f32], compat_mode: u32) -> f32 {
        widths.iter().sum::<f32>()
            + self.float_box_right_margin(compat_mode)
            + self.position.as_ref().map_or(0.0, |p| p.right_from_text)
    }

    /// Where text beside a floating table nested in a cell, laid out at
    /// `widths`, starts from its left edge: grid and `float_wrap_gap`. No
    /// box margin in any compat mode (Word probes 2026-12-10, compat 14 and
    /// 15 alike; advocacy's picture stories land within 0.2pt).
    pub fn float_text_indent(&self, widths: &[f32]) -> f32 {
        widths.iter().sum::<f32>() + self.float_wrap_gap(false)
    }

    /// How far past its right border's centre line Word's online export
    /// starts text beside this floating table: its `rightFromText` (at least
    /// 0.5pt for a table in the body, as given in a cell), plus 0.75pt past a
    /// borderless edge or half the band past a right border. Word
    /// probes 2026-12-10, compat 14 and 15: 62 body tables (cell margins
    /// 0-10pt, tblW in 1tw steps, rightFromText 0-36pt, borders
    /// none/left/right/all at 4-24 eighths) and 14 nested ones (the nested
    /// minimum rests on one rightFromText=0 table); body-level floats then
    /// snap the line to the 0.25pt grid (`table_text_gap`).
    pub fn float_wrap_gap(&self, in_body: bool) -> f32 {
        let right_from_text = self.position.as_ref().map_or(0.0, |p| p.right_from_text);
        let right_from_text = if in_body {
            right_from_text.max(0.5)
        } else {
            right_from_text
        };
        right_from_text + self.float_past_edge()
    }

    /// How far a floating table's outer edge lies past its right border's
    /// centre line: half the band, or 0.75pt with no border. Word 2013+ sets
    /// that edge at the margin of a right-aligned one
    /// (nested-float-align-m15-right-*).
    pub fn float_past_edge(&self) -> f32 {
        let band = self.right_band();
        if band > 0.0 { band / 2.0 } else { 0.75 }
    }

    pub fn left_band(&self) -> f32 {
        self.first_cell().map_or(0.0, |c| c.borders.left.band())
    }

    pub fn right_band(&self) -> f32 {
        self.last_cell_of_first_row()
            .map_or(0.0, |c| c.borders.right.band())
    }

    /// The left margin of the first row's first cell, its own or the table's:
    /// before compat 15 it puts that cell's text at the indent (Word's import
    /// of croatian_regulations' HTML table: 4.5pt cell margins over a 0.75pt
    /// table default, text at the margin).
    pub fn first_cell_left_margin(&self) -> f32 {
        self.first_cell()
            .and_then(|c| c.cell_margins)
            .map_or(self.cell_margins.left, |m| m.left)
    }

    /// The right margin of the first row's last cell, its own or the table's.
    pub fn last_cell_right_margin(&self) -> f32 {
        self.last_cell_of_first_row()
            .and_then(|c| c.cell_margins)
            .map_or(self.cell_margins.right, |m| m.right)
    }
}

pub struct TableRow {
    pub cells: Vec<TableCell>,
    /// The row's end mark, an empty paragraph in the default paragraph style,
    /// where every cell is vertically merged and hides its mark: Word sizes
    /// such a row by it (`docx::tables::row_end_mark`).
    pub end_mark: Option<Box<crate::model::Paragraph>>,
    /// Grid columns left empty before the first cell (`w:gridBefore`).
    pub grid_before: usize,
    pub height: Option<f32>,
    pub height_exact: bool,
    pub is_header: bool,
    pub cant_split: bool,
}

impl TableRow {
    /// Each cell with the grid column it starts at and the columns it spans.
    pub fn grid_cells(&self) -> impl Iterator<Item = (usize, usize, &TableCell)> {
        self.cells.iter().scan(self.grid_before, |col, cell| {
            let span = cell.grid_span.max(1) as usize;
            let start = *col;
            *col += span;
            Some((start, span, cell))
        })
    }
}

/// A `w:shd` line/cross pattern fill (e.g. `thinDiagStripe`). Rendered as real
/// hatching rather than collapsed into a solid tint, so diagonal-stripe cells
/// (e.g. ground/earth symbols) look "dithered" like Word's output.
#[derive(Clone, Copy, Debug)]
pub enum HatchKind {
    Horz,
    Vert,
    DiagFwd,
    DiagBack,
    CrossHorzVert,
    CrossDiag,
}

#[derive(Clone, Copy, Debug)]
pub struct HatchPattern {
    pub kind: HatchKind,
    pub fg: [u8; 3],
    pub bg: [u8; 3],
}

pub struct TableCell {
    pub width: f32,
    /// `w:tcW w:type="pct"`: the preferred width as a fraction of the table
    /// width (`width` then holds the raw 5000ths, read as twips).
    pub width_pct: Option<f32>,
    /// `tcW` absent, auto or 0.
    pub no_width: bool,
    /// `w:noWrap`: AutoFit keeps the cell as wide as its text or its `tcW`.
    pub no_wrap: bool,
    pub content: Vec<Block>,
    pub borders: CellBorders,
    pub shading: Option<[u8; 3]>,
    /// Line/cross pattern fill. When present, the renderer draws hatching
    /// instead of `shading`'s solid approximation.
    pub hatch: Option<HatchPattern>,
    pub grid_span: u16,
    pub v_merge: VMerge,
    pub v_align: CellVAlign,
    pub text_direction: TextDirection,
    pub cell_margins: Option<CellMargins>,
    pub hide_mark: bool,
    /// Markup view: the cell is a tracked insertion or deletion
    /// (`w:cellIns` / `w:cellDel`), its balloon's label.
    pub revision_label: Option<&'static str>,
}

impl TableCell {
    /// Includes paragraphs inside nested tables.
    pub fn all_paragraphs(&self) -> Vec<&Paragraph> {
        let mut result = Vec::new();
        for block in &self.content {
            match block {
                Block::Paragraph(p) => result.push(p),
                Block::Table(t) => result.extend(t.all_paragraphs()),
            }
        }
        result
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn border_band_spans_every_line_and_gap() {
        let band = |style, width| CellBorder::visible(None, width, style).band();
        assert_eq!(band(BorderStyle::Single, 1.0), 1.0);
        assert_eq!(band(BorderStyle::Double, 0.75), 2.25);
        assert_eq!(band(BorderStyle::ThickThin(BorderGap::Medium), 1.5), 3.0);
        assert_eq!(CellBorder::default().band(), 0.0);
    }

    #[test]
    fn thin_and_thick_stripes_follow_gap_and_size() {
        use BorderGap::{Large, Medium, Small};
        let stripes = |style: BorderStyle, sz: f32| style.stripes(sz / 8.0);
        // persian_classroom_anxiety_questionnaire and
        // persian_health_training_curriculum (page borders, sz 24).
        assert_eq!(
            stripes(BorderStyle::ThinThick(Small), 24.0),
            [3.0, 0.75, 0.75, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThickThin(Medium), 24.0),
            [1.5, 1.5, 3.0, 0.0, 0.0]
        );
        // Probe 2026-12-27.
        assert_eq!(
            stripes(BorderStyle::ThinThick(Small), 48.0),
            [6.0, 0.75, 0.75, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThinThick(Medium), 6.0),
            [0.75, 0.25, 0.25, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThickThin(Medium), 18.0),
            [1.0, 1.0, 2.25, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThinThick(Large), 6.0),
            [1.5, 0.75, 0.75, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThickThin(Large), 48.0),
            [0.75, 6.0, 1.5, 0.0, 0.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThinThickThin(Small), 18.0),
            [0.75, 0.75, 2.25, 0.75, 0.75]
        );
        assert_eq!(
            stripes(BorderStyle::ThinThickThin(Medium), 18.0),
            [1.0, 1.0, 2.25, 1.0, 1.0]
        );
        assert_eq!(
            stripes(BorderStyle::ThinThickThin(Large), 24.0),
            [0.75, 3.0, 1.5, 3.0, 0.75]
        );
        assert_eq!(stripes(BorderStyle::Double, 4.0), [0.5, 0.5, 0.5, 0.0, 0.0]);
    }
}
