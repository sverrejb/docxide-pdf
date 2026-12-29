//! Drawing laid-out lines: glyphs, decorations, line numbers and change bars.

use std::collections::HashMap;
use std::sync::Arc;

use super::canvas::{Content, TjItem};
use super::helpers::text_align_offset;
use pdf_writer::types::TextRenderingMode;
use pdf_writer::{Buf, Name, Primitive, Rect, Str};

use crate::fast_hash::FastMap;
use crate::fonts::{FontEntry, encode_as_gids, to_winansi_bytes};
use crate::model::{
    Alignment, FormCheckbox, ParagraphBorder, TabAlignment, TextFill, UnderlineStyle,
};

use super::color::{fill_color_or_black, stroke_color_or_black};
use super::layout::{MixedJustify, TextLine, WordChunk, char_justify_gaps, spaces_before_each};
use super::line_sizing::{
    LineGrid, baseline_drop, drawn_text_x, glyph_fallbacks, inline_line_advance, line_text_box,
    rtl_device_x, run_line_metrics, text_box, writer_text_x,
};
use super::link_tagger::{LinkAnnotation, LinkTagger};

/// A decoration rectangle (underline, strikethrough, shading): x, y, width,
/// height, colour, and how the rectangle is drawn.
type Decoration = (f32, f32, f32, f32, Option<[u8; 3]>, DecoKind);

#[derive(Clone, Copy, Debug, PartialEq)]
enum DecoKind {
    Solid,
    /// `UnderlineStyle::dashes` cut out of the rectangle.
    Dashed(&'static [f32]),
    /// A zigzag across the rectangle's height, stroked `width` wide, its
    /// half-waves on a 1pt grid from `anchor` (the column's left edge).
    Wave {
        width: f32,
        anchor: f32,
    },
}

impl DecoKind {
    fn of(style: UnderlineStyle, anchor: f32) -> Self {
        match (style.dashes(), style.wave()) {
            (Some(dashes), _) => Self::Dashed(dashes),
            (_, Some((width, _))) => Self::Wave { width, anchor },
            _ => Self::Solid,
        }
    }
}

/// The lines (bottom, thickness) of an underline at `font_size` under the
/// baseline `y`. Word draws a single underline from the font's post table, its
/// offset below the baseline and its thickness each on a 0.25pt grid (online
/// export probe: Calibri, Times New Roman, Arial, Aptos at 10/12/22pt). A
/// double underline is two lines half as thick, see `double_underline`; thick
/// and Heavy lines see `thick_underline`. A wavy style gets the band its
/// zigzag spans, two for wavyDouble (`wave_bands`).
pub(super) fn underline_lines(
    entry: Option<&FontEntry>,
    font_size: f32,
    style: UnderlineStyle,
    link: bool,
    y: f32,
) -> Vec<(f32, f32)> {
    let double = style == UnderlineStyle::Double;
    if let Some(e) = entry
        && let Some((offset, th)) = post_underline(e, font_size)
    {
        if style.wave().is_some() {
            return wave_bands(e, font_size, style)
                .into_iter()
                .map(|(top, h)| (y - top - h, h))
                .collect();
        }
        if style.heavy() {
            let (top, th) = thick_underline(e, font_size).unwrap_or((offset, th));
            return vec![(y - top - th, th)];
        }
        if !double {
            return vec![(y - offset - th, th)];
        }
        let descent = e
            .underline
            .map_or(f32::MAX, |(_, _, d)| quarter_pt(d * font_size));
        return double_underline(offset, th, descent)
            .into_iter()
            .map(|(top, th)| (y - top - th, th))
            .collect();
    }
    let thick = (font_size * 0.05).max(0.5) * if style.heavy() { 2.0 } else { 1.0 };
    let ul_y = if link {
        y - font_size * 0.08
    } else {
        y - font_size * 0.12
    };
    let top = ul_y - thick;
    let mut lines = vec![(top, thick)];
    if double {
        lines.push((top - thick - (thick * 1.5).max(1.0), thick));
    }
    lines
}

fn push_decoration(
    decorations: &mut Vec<Decoration>,
    x: f32,
    y: f32,
    width: f32,
    height: f32,
    color: Option<[u8; 3]>,
) {
    push_dashed_decoration(decorations, (x, y, width, height, color, DecoKind::Solid));
}

/// `push_decoration` for a line drawn dashed or wavy (`DecoKind`); only spans
/// drawn the same way join, so a pattern restarts where the style changes.
fn push_dashed_decoration(decorations: &mut Vec<Decoration>, deco: Decoration) {
    let (x, y, width, height, color, kind) = deco;
    // Look back past the other line of a double underline (or a strike on the
    // same run), which interleave with this one chunk by chunk.
    // Only a touching span joins: an underlined word after a gap of plain text
    // or tabs gets its own line.
    let merged = decorations
        .iter_mut()
        .rev()
        .take(3)
        .find(|(dx, dy, dw, dh, dc, dd)| {
            (*dy - y).abs() < 0.01
                && (*dh - height).abs() < 0.01
                && *dc == color
                && *dd == kind
                && (x - (*dx + *dw)).abs() < 0.5
        });
    if let Some(prev) = merged {
        prev.2 = (x + width) - prev.0;
    } else {
        decorations.push(deco);
    }
}

/// The on segments (x, width) of a `dashes` pattern from `x` over `width`:
/// Word starts with a dash at the left end and cuts the last one at the right.
fn dash_segments(x: f32, width: f32, dashes: &[f32]) -> Vec<(f32, f32)> {
    let mut out = Vec::new();
    let mut at = x;
    for (i, len) in dashes.iter().cycle().enumerate() {
        if at >= x + width - 0.001 {
            break;
        }
        if i % 2 == 0 {
            out.push((at, len.min(x + width - at)));
        }
        at += len;
    }
    out
}

/// Word sets a legacy check box in a square cell as wide and tall as one line
/// of the run's font at the box's size, down to that line's descent, and
/// strokes the box 1pt inside its top and left edges, 1.5pt inside the others
/// (Word probes: Arial, Calibri, Courier New). Returns (side, descent).
pub(super) fn checkbox_cell(entry: &FontEntry, cb: FormCheckbox) -> (f32, f32) {
    let (line, ascent) = run_line_metrics(entry, FormCheckbox::TEXT);
    let line = line.unwrap_or(1.15);
    (cb.size * line, cb.size * (line - ascent.unwrap_or(0.9)))
}

fn draw_checkbox(
    content: &mut Content,
    entry: &FontEntry,
    cb: FormCheckbox,
    x: f32,
    baseline: f32,
    color: Option<[u8; 3]>,
) {
    let (cell, descent) = checkbox_cell(entry, cb);
    let side = (cell - 2.5).max(0.5);
    let (left, bottom) = (x + 1.0, baseline - descent + 1.5);
    content.save_state();
    stroke_color_or_black(content, color);
    content.set_line_width(0.75);
    content.rect(left, bottom, side, side);
    content.stroke();
    if cb.checked {
        content.set_line_width(0.5);
        content.move_to(left, bottom);
        content.line_to(left + side, bottom + side);
        content.move_to(left, bottom + side);
        content.line_to(left + side, bottom);
        content.stroke();
    }
    content.restore_state();
}

/// A font's OS/2 strikeout as Word draws it: its top edge above the baseline
/// and its thickness, each on a 0.25pt grid (online export probe, the
/// underline's 12 cases). The footnote separator's rule is one too.
pub(super) fn os2_strike(entry: &FontEntry, font_size: f32) -> Option<(f32, f32)> {
    let (pos, th) = entry.strikeout?;
    Some(on_quarter_point_grid(pos * font_size, th * font_size))
}

/// The strike through text on the baseline `y`: its bottom edge and
/// thickness (see `os2_strike`).
pub(super) fn strike_line(entry: &FontEntry, font_size: f32, y: f32) -> Option<(f32, f32)> {
    os2_strike(entry, font_size).map(|(top, th)| (y + top - th, th))
}

/// A font's post-table underline as Word draws it: its offset below the
/// baseline and its thickness, on the same 0.25pt grid as `os2_strike`.
pub(super) fn post_underline(entry: &FontEntry, font_size: f32) -> Option<(f32, f32)> {
    let (pos, th, descent) = entry.underline?;
    let (offset, thickness) = on_quarter_point_grid(pos * font_size, th * font_size);
    let descent = quarter_pt(descent * font_size);
    Some((offset.min(descent - thickness), thickness))
}

/// Word's thick underline, also the Heavy styles' line (online probe
/// 2026-11-14, Calibri, Arial, Times New Roman and Aptos at 6-40pt): its top
/// at half the single line's offset, rounded up to the 0.25pt grid; its bottom
/// at the single line's unrounded centre, rounded; at least 1.25pt thick, 1.5pt
/// once the single line is 0.75pt. Returns (top offset, thickness).
/// ponytail: 105 of 140 probe lines exact, 27 within 0.25pt; at 6-11pt Word
/// lifts the line towards the baseline (Arial most), which this misses.
fn thick_underline(entry: &FontEntry, font_size: f32) -> Option<(f32, f32)> {
    let (pos, th, _) = entry.underline?;
    let (offset, single) = post_underline(entry, font_size)?;
    let top = ceil_quarter_pt(offset / 2.0);
    let min = if single >= 0.75 { 1.5 } else { 1.25 };
    Some((
        top,
        (quarter_pt(font_size * (pos + th / 2.0)) - top).max(min),
    ))
}

/// The bands (top offset, height) a wavy underline's zigzag spans: from the
/// thick line's top down a third of the single and thick lines' thicknesses
/// together (online probe 2026-11-14, 6-40pt in four fonts: 115 of 140 lines
/// exact, the rest within 0.25pt but where `thick_underline` misses). wavyDouble
/// draws two waves a third as tall at the band's top and bottom.
fn wave_bands(entry: &FontEntry, font_size: f32, style: UnderlineStyle) -> Vec<(f32, f32)> {
    let (Some((top, thick)), Some((_, single))) = (
        thick_underline(entry, font_size),
        post_underline(entry, font_size),
    ) else {
        return Vec::new();
    };
    let amp = quarter_pt((single + thick) / 3.0).max(0.25);
    if style.wave().is_some_and(|(_, double)| double) {
        let small = quarter_pt(amp / 3.0).max(0.25);
        return vec![(top, small), (top + amp - small, small)];
    }
    vec![(top, amp)]
}

fn ceil_quarter_pt(v: f32) -> f32 {
    (v * 4.0 - 1e-4).ceil() / 4.0
}

/// A zigzag over `width` from `x`, alternating between `bottom` and
/// `bottom + height` at every whole point from `anchor` (even points on top),
/// each half-wave an S-curve; the ends are cut where the run starts and stops.
fn wave_path(content: &mut Content, x: f32, width: f32, bottom: f32, height: f32, anchor: f32) {
    let level = |k: f32| {
        if (k as i64).rem_euclid(2) == 0 {
            bottom + height
        } else {
            bottom
        }
    };
    let at = |px: f32| {
        let k = (px - anchor).floor();
        let t = px - anchor - k;
        let (a, b) = (level(k), level(k + 1.0));
        a + (b - a) * t
    };
    let end = x + width;
    let mut px = x;
    let mut py = at(x);
    content.move_to(px, py);
    while px < end - 0.001 {
        let next = ((px - anchor).floor() + 1.0 + anchor).min(end);
        let ny = if next < end {
            level((next - anchor).round())
        } else {
            at(end)
        };
        let mid = (px + next) / 2.0;
        content.cubic_to(mid, py, mid, ny, next, ny);
        px = next;
        py = ny;
    }
}

/// Word's double underline from the single one (offset below the baseline and
/// thickness, both on the 0.25pt grid): two lines half as thick, the upper
/// starting at half the single's offset, the lower ending where the single
/// does, at least 1pt between them, the pair pushed up (upper line no higher
/// than the baseline) to stay inside the font's descent. Returns (offset,
/// thickness) per line. Online export probe, Arial / Calibri / Times New Roman
/// / Courier New at every point size 6–48: all 172 pairs exact.
fn double_underline(offset: f32, thickness: f32, descent: f32) -> [(f32, f32); 2] {
    let th = quarter_pt(thickness / 2.0).max(0.25);
    let mut top = quarter_pt(offset / 2.0);
    let mut bottom = (offset + thickness).max(top + 2.0 * th + 1.0);
    if bottom > descent {
        bottom = descent;
        top = (bottom - 2.0 * th - 1.0).max(0.0);
    }
    [(top, th), (bottom - th, th)]
}

fn on_quarter_point_grid(offset: f32, thickness: f32) -> (f32, f32) {
    (quarter_pt(offset), quarter_pt(thickness).max(0.25))
}

pub(super) fn quarter_pt(v: f32) -> f32 {
    (v * 4.0).round() / 4.0
}

/// How a chunk's glyphs are drawn, chosen once for the face and its shadow
/// and relief copies.
enum GlyphDraw<'a> {
    Placed(&'a FontEntry, &'a [(&'a FontEntry, &'a str, f32, f32)]),
    Extras(Vec<f32>),
    Rtl(&'a FontEntry),
    Fallbacks,
    Kerned(&'a FontEntry),
    Plain,
}

/// Draws `text` with the font's pair kerning as TJ adjustments, the same pairs
/// the word's width was measured with: Word kerns inside words too (Aptos
/// Display "Te" 1.6pt tighter at 20pt, case3), so plain Tj left every glyph
/// after a kerned pair out of place.
fn show_kerned(content: &mut Content, entry: &FontEntry, text: &str, boundary_space: bool) {
    let mut items = Vec::new();
    let mut run = String::new();
    for (ch, adjust) in kern_moves(entry, text) {
        if adjust != 0.0 {
            items.push(TjItem::Text(entry.encode(&run)));
            run.clear();
            items.push(TjItem::Adjust(adjust));
        }
        run.push_str(ch);
    }
    if boundary_space {
        run.push(' ');
    }
    items.push(TjItem::Text(entry.encode(&run)));
    content.show_array(&items);
}

/// Each character of `text` with the TJ adjustment its pair kerning puts
/// before it. TJ subtracts: a negative kern (tighter) is a positive
/// adjustment.
fn kern_moves<'a>(
    entry: &'a FontEntry,
    text: &'a str,
) -> impl Iterator<Item = (&'a str, f32)> + 'a {
    let mut prev: Option<char> = None;
    text.char_indices().map(move |(i, ch)| {
        let kern = prev.map_or(0.0, |p| entry.kern_1000(p, ch));
        prev = Some(ch);
        (&text[i..i + ch.len_utf8()], -kern)
    })
}

/// The TJ adjustment that takes `pen` to a glyph at `x`, and the pen after
/// the glyph: whole thousandths keep the numbers short, and the pen follows
/// the rounded move, so the error never adds up. TJ subtracts: moving right
/// is a negative adjustment.
fn placed_move(pen: &mut f32, x: f32, advance: f32) -> f32 {
    let adjust = (*pen - x).round();
    *pen += advance - adjust;
    adjust
}

/// Draws `glyphs` (text, x, advance) in the order given, each at its own x
/// from the pen's start, with TJ moves between them (`placed_move`). Moves
/// and advances scale alike with Tz, so all of this is in thousandths of the
/// font size. `trailing` is shown last, unplaced.
/// Starts with the pen at `pen` and returns where it ends.
fn show_placed(
    content: &mut Content,
    entry: &FontEntry,
    glyphs: &[(&str, f32, f32)],
    trailing: Option<&str>,
    mut pen: f32,
) -> f32 {
    let mut items = Vec::new();
    for &(text, x, advance) in glyphs {
        let encoded = entry.encode(text);
        if encoded.is_empty() {
            continue;
        }
        let adjust = placed_move(&mut pen, x, advance);
        if adjust != 0.0 {
            items.push(TjItem::Adjust(adjust));
        }
        items.push(TjItem::Text(encoded));
    }
    if let Some(t) = trailing {
        items.push(TjItem::Text(entry.encode(t)));
    }
    if !items.is_empty() {
        content.show_array(&items);
    }
    pen
}

/// The chunks of a line that share one text state, drawn as a single TJ as
/// Word draws a line: a `Td` and a TJ per word cost about a quarter of a
/// dense page's compressed size. Each chunk starts where a `Td` would put
/// it; inside it the glyphs move as they would in a TJ of their own.
#[derive(Default)]
struct TjRun {
    items: Vec<RunItem>,
    /// The text of every `RunItem::Text`, one buffer a paragraph's lines reuse:
    /// a buffer per string was a hot allocation.
    bytes: Vec<u8>,
    /// Where the run starts and its baseline.
    origin: (f32, f32),
    /// The pen after `items`, in thousandths of the font size from the
    /// start, as a viewer moves it: by the widths the font dictionary holds
    /// (`FontEntry::pen_width_1000`).
    pen: f32,
}

impl TjRun {
    /// Whether a chunk on baseline `y` goes on in this run.
    fn continues(&self, y: f32) -> bool {
        !self.items.is_empty() && self.origin.1 == y
    }

    fn start(&mut self, x: f32, y: f32) {
        self.origin = (x, y);
        self.pen = 0.0;
    }

    /// Moves the pen to `x` thousandths from the run's start, within 0.001pt:
    /// the pen follows the rounded move, so the error never adds up. Whole
    /// thousandths (0.006pt at 12pt) are enough to tip a glyph over a
    /// rasteriser's subpixel boundary.
    fn advance_to(&mut self, x: f32, font_size: f32) {
        let step = if font_size > 20.0 { 100.0 } else { 10.0 };
        self.adjust(((self.pen - x) * step).round() / step);
    }

    /// TJ subtracts: moving right is a negative adjustment.
    fn adjust(&mut self, adjust: f32) {
        if adjust == 0.0 {
            return;
        }
        match self.items.last_mut() {
            Some(RunItem::Adjust(open)) => *open += adjust,
            _ => self.items.push(RunItem::Adjust(adjust)),
        }
        self.pen -= adjust;
    }

    /// Shows the text `encode` appends where the pen is; `advance` is how far
    /// it moves the pen. Encoded straight onto the open string: glyphs are
    /// shown one at a time, and a buffer for each was a hot allocation.
    fn show(&mut self, advance: f32, encode: impl FnOnce(&mut Vec<u8>)) {
        let start = self.bytes.len();
        encode(&mut self.bytes);
        let end = self.bytes.len();
        match self.items.last_mut() {
            Some(RunItem::Text(open)) => open.end = end,
            _ => self.items.push(RunItem::Text(start..end)),
        }
        self.pen += advance;
    }

    /// Writes the run. Called before anything else is written to the
    /// content: what follows may change how text is drawn.
    fn flush(&mut self, content: &mut Content) {
        if self.items.is_empty() {
            return;
        }
        content.show_array_with(RunArray(self), || {
            self.items
                .iter()
                .map(|item| match item {
                    RunItem::Text(range) => TjItem::Text(self.bytes[range.clone()].to_vec()),
                    RunItem::Adjust(adjust) => TjItem::Adjust(*adjust),
                })
                .collect()
        });
        self.items.clear();
        self.bytes.clear();
    }
}

/// A `TjRun` item: text is a range of `TjRun::bytes`.
enum RunItem {
    Text(std::ops::Range<usize>),
    Adjust(f32),
}

/// `TjArray` of a `TjRun`, written alike.
struct RunArray<'a>(&'a TjRun);

impl Primitive for RunArray<'_> {
    fn write(self, buf: &mut Buf) {
        buf.extend([b'[']);
        for item in &self.0.items {
            match item {
                RunItem::Text(range) => Str(&self.0.bytes[range.clone()]).write(buf),
                RunItem::Adjust(adjust) => adjust.write(buf),
            }
        }
        buf.extend([b']']);
    }
}

/// `show_placed` with each glyph in its own face (`base`, the face set, or
/// a fallback one): one TJ per face, the pen carried across them.
fn show_placed_faces(
    content: &mut Content,
    base: &FontEntry,
    glyphs: &[(&FontEntry, &str, f32, f32)],
    font_size: f32,
    trailing: Option<&str>,
) {
    let mut pen = 0.0;
    for run in glyphs.chunk_by(|a, b| std::ptr::eq(a.0, b.0)) {
        let face = run[0].0;
        let other = !std::ptr::eq(face, base);
        if other {
            content.set_font(Name(face.pdf_name.as_bytes()), font_size);
        }
        let seg: Vec<(&str, f32, f32)> = run.iter().map(|&(_, t, x, a)| (t, x, a)).collect();
        pen = show_placed(content, face, &seg, None, pen);
        if other {
            content.set_font(Name(base.pdf_name.as_bytes()), font_size);
        }
    }
    if let Some(t) = trailing {
        content.show(Str(&base.encode(t)));
    }
}

/// One buffer per line instead of one allocation per word. An unplaced
/// chunk's range is empty: `grid_eligible` refuses empty text.
#[derive(Default)]
struct LineGridPositions {
    ranges: Vec<std::ops::Range<usize>>,
    positions: Vec<f32>,
}

impl LineGridPositions {
    fn get(&self, index: usize) -> Option<&[f32]> {
        let range = self.ranges.get(index)?.clone();
        Some(&self.positions[range]).filter(|xs| !xs.is_empty())
    }
}

/// Each chunk's glyph x positions as Word's online export draws them
/// (`glyph_grid`), for the chunks the rule is known for. Chunks set edge to
/// edge or plain spaces apart share one grid, the line's exact positions,
/// however justification stretches or squeezes those spaces.
/// `line_start` is the line's exact start and where Word lays it out: a
/// sequence starting there moves by the whole pixels between the two. Others
/// start after a tab, whose stop counts from `column_left`.
fn device_grid(
    line: &TextLine,
    entries: &FastMap<&str, &FontEntry>,
    chunk_abs_x: &dyn Fn(usize, &WordChunk) -> f32,
    char_extras: &dyn Fn(usize, &WordChunk) -> Option<Vec<f32>>,
    line_start: (f32, f32),
    column_left: f32,
    page_width: f32,
) -> LineGridPositions {
    use super::glyph_grid::{GridGlyph, drawn_positions};
    let flush = |line: &TextLine,
                 x0: f32,
                 seq: &mut Vec<GridGlyph>,
                 members: &mut Vec<(usize, usize)>,
                 out: &mut LineGridPositions| {
        let Some(&(first, _)) = members.first() else {
            return;
        };
        let start = if (x0 - line_start.0).abs() < 1e-3 {
            line_start.1
        } else {
            // Word rounds a tab stop from the column's edge, then takes off the
            // text set before it: all of it at a right stop, half at a centre
            // one (leading-tab-*: 1725 - 439 px and 1004 - 439 / 2 px).
            let first = &line.chunks[first];
            let before = first
                .aligned_tab
                .map_or(0.0, |(stop, _)| stop - first.x_offset);
            let before_px = match first.aligned_tab {
                Some((_, TabAlignment::Center)) => (quarter_pt(before * 2.0) * 2.0).floor() / 4.0,
                _ => quarter_pt(before),
            };
            quarter_pt(column_left) + quarter_pt(x0 + before - column_left) - before_px
        };
        let base = out.positions.len();
        out.positions
            .extend(drawn_positions(x0, start, page_width, seq));
        for &(ci, first) in members.iter() {
            let start = base + first;
            out.ranges[ci] = start..start + line.chunks[ci].text.chars().count();
        }
        seq.clear();
        members.clear();
    };
    let mut out = LineGridPositions {
        ranges: vec![0..0; line.chunks.len()],
        positions: Vec::new(),
    };
    let mut seq: Vec<GridGlyph> = Vec::new();
    // The current chunk's glyph advances (`grid_eligible`).
    let mut advances: Vec<(f32, f32)> = Vec::new();
    // (chunk, its first glyph in `seq`)
    let mut members: Vec<(usize, usize)> = Vec::new();
    let mut x0 = 0.0;
    // The previous chunk when it is in `seq`, where it ends, and its font.
    let mut prev: Option<(usize, f32, &FontEntry)> = None;
    // Underlined spaces since `prev`: text-less chunks, the same glyphs to Word.
    let mut bridged = 0;
    // The last glyph that is not a space.
    let mut before = ' ';
    // Glyphs, spaces too, since the last text matrix began.
    let mut in_matrix = 0;
    for (i, chunk) in line.chunks.iter().enumerate() {
        if chunk.word_space_bridge
            && let Some(e) = entries.get(chunk.pdf_font.as_str())
        {
            let one = e.space_width(chunk.font_size) + chunk.char_spacing;
            bridged += (chunk.width / one).round().max(1.0) as usize;
            continue;
        }
        let Some(entry) = entries
            .get(chunk.pdf_font.as_str())
            .copied()
            .filter(|e| grid_eligible(chunk, e, &mut advances))
        else {
            flush(line, x0, &mut seq, &mut members, &mut out);
            prev = None;
            continue;
        };
        let x = chunk_abs_x(i, chunk);
        let size = chunk.font_size;
        // The spaces before this chunk (count, width, and the part of it Word
        // rounds apart: letter spacing and justification stretch), when they
        // are plain ones. The stretch is what the chunks moved apart since
        // layout, the same for every space between them.
        // A note's reference mark is set at its exact place, whatever the text
        // before it lost to the grid (case18, slovak_fuel_pricing_report).
        let joined = prev
            .filter(|_| chunk.note().is_none())
            .and_then(|(p, end, pe)| {
                let pc = &line.chunks[p];
                let natural = chunk.x_offset - pc.x_offset - pc.width;
                let gap = x - end;
                if gap.abs() < 0.01 {
                    return Some((0, 0.0, 0.0));
                }
                let n = if bridged > 0 {
                    bridged
                } else {
                    chunk.preceding_spaces
                };
                let sw = natural / n as f32;
                let stretch = (gap - natural) / n as f32;
                let plain = [entry.space_width(size), pe.space_width(pc.font_size)];
                let spacing = [0.0, chunk.char_spacing, pc.char_spacing];
                let spaces = plain
                    .into_iter()
                    .flat_map(|w| spacing.map(|cs| (w, cs)))
                    .find(|&(w, cs)| (w + cs - sw).abs() < 0.01)
                    .map(|(_, cs)| (n, sw + stretch, cs + stretch));
                // The gap Word leaves between Latin and East Asian text belongs
                // to the glyph before it.
                let ea = crate::docx::is_east_asian_char;
                let scripts_meet = pc.text.ends_with(ea) || chunk.text.starts_with(ea);
                if spaces.is_none() && scripts_meet && gap.abs() < size {
                    let last = seq.last_mut()?;
                    last.advance += gap;
                    last.apart += gap;
                    return Some((0, 0.0, 0.0));
                }
                spaces
            });
        bridged = 0;
        let new_run = match (joined, prev) {
            (Some((n, sw, stretch)), Some((p, _, pe))) => {
                let pc = &line.chunks[p];
                let shaped = line.shaped_kerning && pc.kern && pe.kern_pairs.is_some();
                let pen_width = pe.pen_width_1000(' ') * pc.text_scale / 100.0;
                in_matrix += n;
                seq.extend((0..n).map(|_| GridGlyph {
                    advance: sw,
                    apart: stretch,
                    pen_width,
                    shaped,
                    hinted: None,
                    font_size: pc.font_size,
                    run_start: false,
                }));
                restyled(pc, chunk)
            }
            _ => {
                flush(line, x0, &mut seq, &mut members, &mut out);
                x0 = x;
                true
            }
        };
        members.push((i, seq.len()));
        let shaped = line.shaped_kerning && chunk.kern && entry.kern_pairs.is_some();
        let glyphs = chunk.text.chars().zip(&advances).enumerate();
        let extras = char_extras(i, chunk);
        let widened: f32 = extras.iter().flatten().sum();
        let hinted = if !shaped && chunk.text_scale == 100.0 {
            entry.hinted_at(size)
        } else {
            &[]
        };
        let mut missing = false;
        seq.extend(glyphs.map(|(j, (ch, &(advance, kern)))| {
            let extra = extras.as_ref().map_or(0.0, |e| e[j]);
            let was_missing = std::mem::replace(&mut missing, entry.missing_chars.contains(&ch));
            let spaced = j == 0 && !matches!(joined, Some((0, ..)));
            let beside_dash = (is_dash(ch) || is_dash(before)) && (ch != before || spaced);
            let after_nbsp = before == NBSP && ch != NBSP;
            before = ch;
            let run_start = (j == 0 && new_run)
                || (j > 0 && missing != was_missing)
                || beside_dash
                || after_nbsp
                || in_matrix >= MATRIX_GLYPHS
                || chunk.source_starts.contains(&j);
            in_matrix = if run_start { 1 } else { in_matrix + 1 };
            GridGlyph {
                advance: advance + extra,
                apart: extra + chunk.char_spacing + if shaped { 0.0 } else { kern },
                pen_width: entry.pen_width_1000(ch) * chunk.text_scale / 100.0,
                shaped,
                hinted: hinted
                    .iter()
                    .find(|(c, _)| *c == ch && !missing)
                    .map(|(_, px)| *px),
                font_size: size,
                run_start,
            }
        }));
        prev = Some((i, x + chunk.width + widened, entry));
    }
    flush(line, x0, &mut seq, &mut members, &mut out);
    out
}

/// A chunk's glyphs as they sit on a right-to-left paragraph's line, left to
/// right: a right-to-left chunk's clusters (a letter and its marks) from the
/// last. None where the device rule is not known (as `grid_eligible`) or the
/// glyphs do not add up to the chunk's width.
fn visual_glyphs(
    line: &TextLine,
    chunk: &WordChunk,
    entry: &FontEntry,
) -> Option<Vec<super::glyph_grid::GridGlyph>> {
    use super::glyph_grid::GridGlyph;
    let size = chunk.font_size;
    let plain = plain_text_chunk(chunk)
        && chunk.text_scale == 100.0
        && !chunk.text.chars().any(|c| entry.missing_chars.contains(&c));
    if !plain {
        return None;
    }
    let glyph = |advance, apart, pen_width, shaped, hinted| GridGlyph {
        advance,
        apart,
        pen_width,
        shaped,
        hinted,
        font_size: size,
        run_start: false,
    };
    let glyphs: Vec<_> = if chunk.rtl_glyphs {
        // Word's widths of Hebrew and Arabic letters round as the plain
        // path's do: 67 of the references' right-to-left glyphs 0.45-0.47 px
        // over a pixel, 22% a pixel wider; 102 at 0.47-0.49, 88%.
        let tc = chunk.char_spacing * 1000.0 / size.max(0.01);
        let mut chars = 0;
        let mut glyphs: Vec<GridGlyph> = Vec::new();
        for (s, w) in glyph_clusters(entry, &chunk.text, tc, true) {
            // A source run ends at its last letter, its left end: the
            // writer's text matrix for it starts there.
            if let Some(last) = glyphs.last_mut() {
                last.run_start = chunk.source_starts.contains(&chars);
            }
            let pen: f32 = s.chars().map(|c| entry.pen_width_1000(c)).sum();
            let count = s.chars().count();
            chars += count;
            let apart = chunk.char_spacing * count as f32;
            glyphs.push(glyph(w * size / 1000.0, apart, pen, false, None));
        }
        glyphs.reverse();
        glyphs
    } else {
        let shaped = line.shaped_kerning && chunk.kern && entry.kern_pairs.is_some();
        let hinted = if shaped { &[] } else { entry.hinted_at(size) };
        chunk
            .text
            .chars()
            .zip(glyph_advances(chunk, entry))
            .enumerate()
            .map(|(j, (ch, (advance, kern)))| {
                let apart = chunk.char_spacing + if shaped { 0.0 } else { kern };
                let hinted = hinted.iter().find(|(c, _)| *c == ch).map(|(_, px)| *px);
                GridGlyph {
                    run_start: j > 0 && chunk.source_starts.contains(&j),
                    ..glyph(advance, apart, entry.pen_width_1000(ch), shaped, hinted)
                }
            })
            .collect()
    };
    let exact: f32 = glyphs.iter().map(|g| g.advance).sum();
    ((exact - chunk.width).abs() < 0.01).then_some(glyphs)
}

/// `device_grid` for a line of a right-to-left paragraph: each chunk's glyph
/// x positions from left to right (`glyph_grid::drawn_positions_rtl`). Chunks
/// set edge to edge or plain spaces apart share a grid counted from the right
/// end of the last, which `device_x` lays out; where the direction or the
/// font changes Word's writer starts a text matrix (rtl-tab-stops, case220:
/// one for each stretch of Hebrew or Arabic words, the digits and Latin
/// words between them their own).
fn rtl_device_grid(
    line: &TextLine,
    entries: &FastMap<&str, &FontEntry>,
    chunk_abs_x: &dyn Fn(usize, &WordChunk) -> f32,
    device_x: &dyn Fn(f32) -> f32,
    page_width: f32,
) -> LineGridPositions {
    use super::glyph_grid::{GridGlyph, drawn_positions_rtl};
    let mut out = LineGridPositions {
        ranges: vec![0..0; line.chunks.len()],
        positions: Vec::new(),
    };
    // Tab stops mirror the stretches between them: not in the chunks' order.
    let mut order: Vec<(f32, usize)> = line
        .chunks
        .iter()
        .enumerate()
        .map(|(i, chunk)| (chunk_abs_x(i, chunk), i))
        .collect();
    order.sort_by(|a, b| a.0.total_cmp(&b.0));
    let mut seq: Vec<GridGlyph> = Vec::new();
    // (chunk, its glyphs in `seq`)
    let mut members: Vec<(usize, std::ops::Range<usize>)> = Vec::new();
    let mut flush =
        |seq: &mut Vec<GridGlyph>, members: &mut Vec<(usize, std::ops::Range<usize>)>, end: f32| {
            let base = out.positions.len();
            out.positions
                .extend(drawn_positions_rtl(device_x(end), page_width, seq));
            // A run with a mark its font positions is written glyph by glyph,
            // each at a device place (TD moves in quarter points, no TJ), and
            // those are not the plain advances': MV Boli letters 24.29 px wide
            // step 23, 24 and 25 (dhivehi_performance_review_form; so is
            // persian_classroom_anxiety_questionnaire's one line with a
            // tanween). Its words keep the places `rtl_device_x` gives them.
            let marked = |glyphs: &std::ops::Range<usize>, chunk: &WordChunk| {
                chunk.rtl_glyphs && glyphs.len() < chunk.text.chars().count()
            };
            let mut runs: Vec<(usize, bool)> = Vec::new();
            for (chunk, glyphs) in members.iter() {
                let marked = marked(glyphs, &line.chunks[*chunk]);
                match runs.last_mut() {
                    Some(run) if !seq[glyphs.start].run_start => run.1 |= marked,
                    _ => runs.push((glyphs.start, marked)),
                }
            }
            for (chunk, glyphs) in members.drain(..) {
                let run = runs.iter().rev().find(|run| run.0 <= glyphs.start);
                if run.is_none_or(|run| !run.1) {
                    out.ranges[chunk] = base + glyphs.start..base + glyphs.end;
                }
            }
            seq.clear();
        };
    // The chunk to the left when it is in `seq`, where it ends, and its font.
    let mut prev: Option<(usize, f32, &FontEntry)> = None;
    for (x, i) in order {
        let chunk = &line.chunks[i];
        let found = entries
            .get(chunk.pdf_font.as_str())
            .and_then(|&e| Some((e, visual_glyphs(line, chunk, e)?)));
        let Some((entry, mut glyphs)) = found else {
            if let Some((_, end, _)) = prev.take() {
                flush(&mut seq, &mut members, end);
            }
            continue;
        };
        // The plain spaces between the two chunks, in either's font: how
        // many, and one of them with its share of what justification added.
        let joined = prev.and_then(|(p, end, pe)| {
            let pc = &line.chunks[p];
            let gap = x - end;
            if gap.abs() < 0.01 {
                return Some((pc, 0, None));
            }
            let natural = chunk.x_offset - pc.x_offset - pc.width;
            [(entry, chunk), (pe, pc)].into_iter().find_map(|(e, c)| {
                let one = e.space_width(c.font_size) + c.char_spacing;
                let n = (natural / one).round();
                let stretch = (gap - natural) / n;
                let space = GridGlyph {
                    advance: one + stretch,
                    apart: c.char_spacing + stretch,
                    pen_width: e.pen_width_1000(' '),
                    shaped: false,
                    hinted: None,
                    font_size: c.font_size,
                    run_start: false,
                };
                (n >= 1.0 && (natural - n * one).abs() < 0.01).then_some((
                    pc,
                    n as usize,
                    Some(space),
                ))
            })
        });
        match joined {
            Some((pc, n, space)) => {
                seq.extend(space.into_iter().flat_map(|s| std::iter::repeat_n(s, n)));
                // A run that starts with the chunk on the left ends there too.
                let starts = if pc.rtl_glyphs { pc } else { chunk };
                glyphs[0].run_start = starts.source_starts.contains(&0)
                    || pc.rtl_glyphs != chunk.rtl_glyphs
                    || restyled(pc, chunk);
            }
            None => {
                if let Some((_, end, _)) = prev {
                    flush(&mut seq, &mut members, end);
                }
            }
        }
        members.push((i, seq.len()..seq.len() + glyphs.len()));
        seq.extend(glyphs);
        prev = Some((i, x + chunk.width, entry));
    }
    if let Some((_, end, _)) = prev {
        flush(&mut seq, &mut members, end);
    }
    out
}

/// Word writes a hyphen or dash, or several of the same one, as a text matrix
/// of its own, and starts another after it, past any space (15500 of them in
/// the fixtures' references, two exceptions).
fn is_dash(ch: char) -> bool {
    matches!(ch, '-' | '\u{2013}' | '\u{2014}')
}

/// Word draws no glyph for a no-break space and starts a text matrix after it.
const NBSP: char = '\u{a0}';

/// The glyphs, spaces included, Word's writer puts in one text matrix: the
/// next one begins another, and a space that would be it is left out
/// (run-borders and renewable_dispatch_committee_agenda, whose 8pt lines of
/// 135 to 146 glyphs break after 125 some 80 times and never later).
const MATRIX_GLYPHS: usize = 125;

/// Each leader chunk's glyph x positions (`glyph_grid::leader_positions`).
/// Both ends of the tab are where Word's device pen stands (example:
/// 552 leaders, none off by a slot; a stop 5.4pt from a 71.5pt margin ends
/// at 308 px and holds one 22 px underscore).
fn leader_grid(
    line: &TextLine,
    entries: &FastMap<&str, &FontEntry>,
    chunk_abs_x: &dyn Fn(usize, &WordChunk) -> f32,
    device_x: &dyn Fn(f32) -> f32,
    page_width: f32,
) -> Vec<Option<Vec<f32>>> {
    if line.chunks.iter().all(|c| c.leader.is_none()) {
        return Vec::new();
    }
    line.chunks
        .iter()
        .enumerate()
        .map(|(i, chunk)| {
            let ch = chunk.leader?;
            let entry = entries.get(chunk.pdf_font.as_str())?;
            let x = chunk_abs_x(i, chunk);
            let px = |v: f32| (device_x(v) * 4.0) as i64;
            Some(super::glyph_grid::leader_positions(
                entry.char_width_1000(ch) * chunk.font_size / 1000.0,
                px(x),
                px(x + chunk.width),
                page_width,
            ))
        })
        .collect()
}

/// Plain text whose drawn width is its glyphs' exact advances, which it
/// leaves in `advances` (`glyph_advances`).
fn grid_eligible(chunk: &WordChunk, entry: &FontEntry, advances: &mut Vec<(f32, f32)>) -> bool {
    advances.clear();
    advances.extend(glyph_advances(chunk, entry));
    let exact: f32 = advances.iter().map(|&(a, _)| a).sum();
    plain_text_chunk(chunk) && !chunk.rtl && (exact - chunk.width).abs() < 0.01
}

/// Text alone: nothing drawn beside or instead of the chunk's glyphs.
fn plain_text_chunk(chunk: &WordChunk) -> bool {
    !chunk.text.is_empty()
        && chunk.leader.is_none()
        && chunk.math.is_none()
        && chunk.text_shadow.is_none()
        && chunk.checkbox.is_none()
        && chunk.inline_image_name.is_none()
}

/// Whether `b` is drawn in another font, size, colour or rise than `a`, so
/// that its text needs a text matrix of its own.
fn restyled(a: &WordChunk, b: &WordChunk) -> bool {
    a.pdf_font != b.pdf_font
        || a.font_size != b.font_size
        || a.color != b.color
        || a.y_offset != b.y_offset
}

/// Each glyph's exact advance in points, letter spacing included, and the
/// kerning in it: a kerned pair's adjustment on its first glyph. A scaled
/// chunk's glyphs advance as layout measured them (`FontEntry::scaled_advances`).
fn glyph_advances<'a>(
    chunk: &'a WordChunk,
    entry: &'a FontEntry,
) -> impl Iterator<Item = (f32, f32)> + 'a {
    entry
        .scaled_advances(&chunk.text, chunk.font_size, chunk.kern, chunk.text_scale)
        .map(|(advance, kerning)| (advance + chunk.char_spacing, kerning))
}

/// `text` split into characters, each with its advance in thousandths;
/// `marks_attach` keeps combining marks with the letter before them.
fn glyph_clusters<'a>(
    entry: &FontEntry,
    text: &'a str,
    extra: f32,
    marks_attach: bool,
) -> Vec<(&'a str, f32)> {
    let mut out: Vec<(&'a str, f32)> = Vec::new();
    let mut start = 0;
    for (i, ch) in text.char_indices() {
        let w = entry.char_width_1000(ch) + extra;
        let end = i + ch.len_utf8();
        match out.last_mut() {
            Some((s, aw)) if marks_attach && super::bidi::class(ch) == super::bidi::Class::NSM => {
                *s = &text[start..end];
                *aw += w;
            }
            _ => {
                start = i;
                out.push((&text[i..end], w));
            }
        }
    }
    out
}

/// A right-to-left chunk's glyphs left to right as they sit on the page, the
/// pen starting at the chunk's left edge, as Word writes them: MuPDF reads a
/// line in content order and applies the bidi algorithm to it as visual text,
/// so logical order with leftward moves came out reversed ("صنلا" for "النص").
/// The boundary space goes first, left of the chunk, where Word puts it. A
/// letter's combining marks follow it with no move: they hang back over it
/// from its end, as in left-to-right text. `face_of` is the face that draws a
/// character: a rescue font where `entry` lacks it.
/// `xs` are the places of its clusters on the page, left to right, where the
/// device grid has them (`rtl_device_grid`).
fn show_rtl<'a>(
    content: &mut Content,
    entry: &'a FontEntry,
    face_of: &dyn Fn(char) -> &'a FontEntry,
    text: &str,
    font_size: f32,
    char_spacing: f32,
    boundary_space: bool,
    xs: Option<&[f32]>,
) {
    let tc = char_spacing * 1000.0 / font_size.max(0.01);
    let clusters = glyph_clusters(entry, text, tc, true);
    let xs = xs.filter(|xs| xs.len() == clusters.len());
    let mut left = clusters.len();
    let mut right: f32 = clusters.iter().map(|&(_, w)| w).sum();
    // Marks the face anchors to their letter go on after the line's glyphs.
    let mut anchored: Vec<(&FontEntry, &str, (f32, f32))> = Vec::new();
    let mut placed: Vec<(&FontEntry, &str, f32, f32)> = clusters
        .into_iter()
        .map(|(s, w)| {
            right -= w;
            left -= 1;
            let right = xs.map_or(right, |xs| (xs[left] - xs[0]) * 1000.0 / font_size);
            let mut chars = s.char_indices();
            let Some((_, base)) = chars.next() else {
                return (entry, s, right, w);
            };
            let face = face_of(base);
            let marks: Option<Vec<_>> = chars
                .map(|(i, mark)| {
                    let &(dx, dy) = face.mark_anchors.get(&(base, mark))?;
                    Some((face, &s[i..i + mark.len_utf8()], (right + dx, dy)))
                })
                .collect();
            match marks {
                // Every mark anchored: the letter alone, its marks after.
                Some(marks) if !marks.is_empty() => {
                    anchored.extend(marks);
                    (face, &s[..base.len_utf8()], right, w)
                }
                _ => (face, s, right, w),
            }
        })
        .collect();
    placed.reverse();
    if boundary_space {
        let w = entry.char_width_1000(' ') + tc;
        placed.insert(0, (entry, " ", -w, w));
    }
    show_placed_faces(content, entry, &placed, font_size, None);
    // Td moves from the chunk's start, not the pen, so each mark goes there
    // and back.
    if anchored.is_empty() {
        return;
    }
    for (face, mark, (x, y)) in anchored {
        let at = (x * font_size / 1000.0, y * font_size / 1000.0);
        content.set_font(Name(face.pdf_name.as_bytes()), font_size);
        content.next_line(at.0, at.1);
        content.show(Str(&face.encode(mark)));
        content.next_line(-at.0, -at.1);
    }
    content.set_font(Name(entry.pdf_name.as_bytes()), font_size);
}

/// `text`'s glyphs left to right (see `show_rtl`), each at the place its
/// right-to-left layout (bidi, paragraph level 1) gives it, the pen starting
/// at the left end: a list label that reads "3." draws ".3".
pub(super) fn show_visual(content: &mut Content, entry: &FontEntry, text: &str) {
    let glyphs = glyph_clusters(entry, text, 0.0, false);
    let cls: Vec<_> = text.chars().map(super::bidi::class).collect();
    let (levels, cluster) = super::bidi::resolve(&cls, &vec![1; cls.len()], 1);
    let mut x = vec![0.0f32; glyphs.len()];
    let mut left = 0.0;
    for i in super::bidi::visual_order(&levels, &cluster) {
        x[i] = left;
        left += glyphs[i].1;
    }
    let mut placed: Vec<(&str, f32, f32)> =
        glyphs.iter().zip(x).map(|(&(s, w), x)| (s, x, w)).collect();
    placed.sort_by(|a, b| a.1.total_cmp(&b.1));
    show_placed(content, entry, &placed, None, 0.0);
}

pub(super) fn encode_text_for_pdf(
    text: &str,
    pdf_font: &str,
    pdf_name_to_entry: &FastMap<&str, &FontEntry>,
) -> Vec<u8> {
    match pdf_name_to_entry.get(pdf_font) {
        Some(e) => e.encode(text),
        None => to_winansi_bytes(text),
    }
}

/// §17.6.8 line numbering for a body paragraph's rendered lines. The counter
/// lives on the PageBuilder, which resets it per page or section as
/// `lnNumType restart` asks.
pub(super) struct LineNumberArg<'a> {
    /// Body lines counted so far = 0-based index of the next line to number.
    pub counter: &'a mut u32,
    pub start: i32,
    pub count_by: u32,
    /// Page-coordinate x of the right edge the (right-aligned) numbers end at.
    pub right_x: f32,
    /// The registered face (PDF name) and size of the numbers; None falls
    /// back to the line's own font.
    pub font: Option<(String, f32)>,
    pub color: Option<[u8; 3]>,
    /// Where the paragraph's lines start with no float beside them.
    pub text_left: f32,
}

impl LineNumberArg<'_> {
    /// Count one line and draw its number, if shown, at baseline `y`,
    /// `x_shift` right of the usual place, in the numbers' font or else
    /// `line_font`.
    pub(super) fn number(
        &mut self,
        content: &mut Content,
        x_shift: f32,
        y: f32,
        page_width: f32,
        line_font: impl FnOnce() -> Option<(String, f32)>,
        pdf_name_to_entry: &FastMap<&str, &FontEntry>,
        link_tags: Option<&mut LinkTagger<'_>>,
    ) {
        let idx = *self.counter;
        *self.counter = idx + 1;
        let value = self.start + idx as i32;
        let show = value >= 1 && (self.count_by <= 1 || value % self.count_by as i32 == 0);
        let Some((font, fs)) = show.then(|| self.font.clone().or_else(line_font)).flatten() else {
            return;
        };
        let s = value.to_string();
        let w = pdf_name_to_entry
            .get(font.as_str())
            .map(|e| e.word_width(&s, fs, false))
            .unwrap_or(fs * 0.5 * s.chars().count() as f32);
        let bytes = encode_text_for_pdf(&s, &font, pdf_name_to_entry);
        let x = drawn_text_x(self.right_x + x_shift - w, page_width);
        let draw = |content: &mut Content| {
            content.save_state();
            content.set_char_spacing(0.0);
            content.set_horizontal_scaling(100.0);
            fill_color_or_black(content, self.color);
            content.begin_text();
            content.set_font(Name(font.as_bytes()), fs);
            content.next_line(x, y);
            content.show(Str(&bytes));
            content.end_text();
            content.restore_state();
        };
        // Margin numbering isn't the paragraph's text: a screen
        // reader would read "2Numbered line".
        match link_tags {
            Some(lt) => lt.artifact(content, draw),
            None => draw(content),
        }
    }
}

/// Each chunk's first chunk of shared gradient fill: neighbouring chunks with
/// the same gradient share one shading, as Word fills a run over its whole
/// extent on the line (text-gradient probe 2026-12-11).
fn gradient_groups(chunks: &[WordChunk]) -> Vec<usize> {
    let mut group: Vec<usize> = (0..chunks.len()).collect();
    for i in 1..chunks.len() {
        if matches!(chunks[i].text_fill, Some(TextFill::Gradient { .. }))
            && chunks[i].text_fill == chunks[i - 1].text_fill
        {
            group[i] = group[i - 1];
        }
    }
    group
}

/// How far right per unit of height Word leans the glyphs of a face that has
/// no italic.
pub(super) const SYNTHETIC_ITALIC_SHEAR: f32 = 87.0 / 256.0;

/// Fake a bold face by stroking the glyph outlines along with the fill.
fn begin_synthetic_bold(content: &mut Content, chunk: &WordChunk) {
    content.set_line_width(chunk.font_size * 0.02);
    stroke_color_or_black(content, chunk.color);
    content.set_text_rendering_mode(TextRenderingMode::FillStroke);
}

/// Markup view: the change bars of revised lines, drawn by the page pass in
/// `render_pass` (margin side, mirror-aware).
#[derive(Default)]
pub(super) struct ChangeBars {
    bars: Vec<(f32, f32)>,
    /// (above, below): what the paragraph's first revised line adds above
    /// its box and its last below (Word for Mac probe p16: the paragraph's
    /// own share of the gap above it, max(0, before - previous after), and
    /// its space after).
    extension: (f32, f32),
}

impl ChangeBars {
    /// Set before a paragraph's lines render, cleared after.
    pub(super) fn set_extension(&mut self, above: f32, below: f32) {
        self.extension = (above, below);
    }

    /// A revised line box that drew no chunk (an empty paragraph with a revised
    /// mark: Word's bar runs unbroken over a decree's empty inserted paragraphs).
    pub(super) fn record(&mut self, bottom: f32, top: f32) {
        let (above, below) = self.extension;
        self.bars.push((bottom - below, top + above));
    }

    pub(super) fn mark(&self) -> usize {
        self.bars.len()
    }

    /// Word bars a revised table row over the row's whole box, borders included
    /// (probe p06: one bar 638.88-680.16 over three revised rows where the cells'
    /// line boxes left 0.48pt gaps at the borders): the bars recorded since
    /// `from` become one.
    pub(super) fn collapse_from(&mut self, from: usize, bottom: f32, top: f32) {
        if self.bars.len() > from {
            self.bars.truncate(from);
            self.bars.push((bottom, top));
        }
    }

    /// (bottom, top) of every revised line drawn since the last call.
    pub(super) fn take(&mut self) -> Vec<(f32, f32)> {
        std::mem::take(&mut self.bars)
    }
}

/// The optional parts of `render_paragraph_lines`; most callers set one or two.
#[derive(Default)]
pub(super) struct RenderOpts<'a> {
    /// Index of `lines[0]` in the whole paragraph (a slice split across pages).
    pub first_line_index: usize,
    pub line_geometry: Option<&'a [(f32, f32)]>,
    pub comment_anchors: Option<&'a mut Vec<(u32, f32, f32, f32)>>,
    pub line_numbering: Option<LineNumberArg<'a>>,
    pub link_tags: Option<LinkTagger<'a>>,
    /// (x, y, w, h) the inline pictures are clipped to.
    pub picture_clip: Option<(f32, f32, f32, f32)>,
    /// (x, y, w, h) of the paragraph box: Word clips an inline picture's
    /// effects (a reflection below it, a shadow) to it in body, header and
    /// footer paragraphs, see `effects_band`. Table cells pass the cell's
    /// box instead; text boxes pass none, their own clip is the box.
    pub effects_band: Option<(f32, f32, f32, f32)>,
    pub line_grid: Option<LineGrid>,
    /// The height of an exact-spaced paragraph's lines: highlight and run
    /// shading fill that box, its baseline 0.8 of it down.
    pub exact_line: Option<f32>,
    /// The page's width, over which Word's writer stretches the text starts;
    /// 0 for text drawn in a turned frame, whose x is not the page's.
    pub page_width: f32,
    /// The paragraph's right indent, where the caller knows it: Word rounds
    /// it apart from the column edge to lay out a right-to-left line's end.
    pub indent_right: f32,
}

/// Render pre-built lines applying the paragraph alignment.
/// `first_baseline_y` is line 0's text baseline as if it held no picture; a
/// picture line drops its own baseline here (see `inline_image_line_extra`).
/// `total_line_count` is the full paragraph line count (for justify: last line stays left-aligned).
pub(super) fn render_paragraph_lines(
    content: &mut Content,
    lines: &[TextLine],
    alignment: &Alignment,
    margin_left: f32,
    // The part of `margin_left` that is the paragraph's left indent.
    indent_left: f32,
    text_width: f32,
    first_baseline_y: f32,
    line_pitch: f32,
    // Paragraph (ascent, descent) in points; only picture lines use them (see
    // `inline_line_advance`).
    text_metrics: (f32, f32),
    total_line_count: usize,
    links: &mut Vec<LinkAnnotation>,
    first_line_hanging: f32,
    seen_fonts: &HashMap<String, FontEntry>,
    gradient_specs: &mut Vec<super::GradientSpec>,
    change_bars: &mut ChangeBars,
    opts: RenderOpts<'_>,
) {
    // Wavy underlines keep their phase from the column's left edge.
    let wave_anchor = margin_left - indent_left;
    let RenderOpts {
        first_line_index,
        line_geometry,
        mut comment_anchors,
        mut line_numbering,
        mut link_tags,
        picture_clip,
        effects_band,
        line_grid,
        exact_line,
        page_width,
        indent_right,
    } = opts;
    let mut current_color: Option<[u8; 3]> = None;
    let mut pattern_fill_active = false;
    let mut cur_font_name = String::new();
    let mut cur_font_size: f32 = -1.0;
    let mut cur_char_spacing: f32 = 0.0;
    let mut cur_text_scale: f32 = 100.0;
    let mut cur_synthetic_bold = false;
    let mut has_text_outline = false;

    let pdf_name_to_entry = super::fonts::by_pdf_name(seen_fonts);
    let fallback_faces = glyph_fallbacks(seen_fonts);

    // Per-line baseline offsets below `first_baseline_y`: each line's top is the
    // sum of the previous lines' advances, and a picture line drops its baseline
    // by the picture's surplus over the ascent; a line sized by its own smaller
    // face raises its baseline by `ascent_shift`. Normal lines reduce to `line_pitch`.
    let mut line_y_offsets: Vec<f32> = Vec::with_capacity(lines.len());
    let mut line_top = 0.0f32;
    for line in lines {
        line_y_offsets.push(line_top + baseline_drop(line, text_metrics.0));
        line_top += inline_line_advance(line, line_pitch, text_metrics);
    }

    let last_line_idx = total_line_count.saturating_sub(1);
    // The first-line indent goes to the first line with content, past any
    // `float_skip` lines.
    let first_content_idx = lines.iter().take_while(|l| l.float_skip).count();
    // The TJ buffers, reused line after line; `flush` empties them.
    let mut run = TjRun::default();
    // One chunk's placed glyphs, reused the same way.
    let mut glyphs = Vec::new();
    for (line_num, line) in lines.iter().enumerate() {
        let raw_y = first_baseline_y - line_y_offsets[line_num];
        let y = line_grid.map_or(raw_y, |g| {
            g.drawn_baseline(
                raw_y,
                Some(line),
                line_num == 0,
                first_line_index + line_num == last_line_idx,
            )
        });
        let global_line_idx = first_line_index + line_num;
        // Markup view: a revised line's change bar spans its line box, the
        // ascent above the baseline and the rest of the advance below (Word
        // for Mac probes 2026-11-05, single, 1.15, double and exact spacing).
        if line.chunks.iter().any(|c| c.revised) {
            let (above, below) = change_bars.extension;
            // A picture standing above the ascent raises the line box (p10:
            // the bar starts at the deleted picture's top).
            let visual_top = y + line
                .chunks
                .iter()
                .map(|c| c.inline_image_height + c.y_offset)
                .fold(text_metrics.0, f32::max);
            let top = visual_top + if global_line_idx == 0 { above } else { 0.0 };
            let advance = inline_line_advance(line, line_pitch, text_metrics)
                + if global_line_idx + 1 == total_line_count {
                    below
                } else {
                    0.0
                };
            change_bars.bars.push((visual_top - advance, top));
        }

        let (base_margin, base_width) = line_geometry
            .and_then(|g| g.get(global_line_idx))
            .copied()
            .unwrap_or((margin_left, text_width));
        let shift = if global_line_idx == first_content_idx
            && first_line_hanging.abs() > 0.001
            && !line.rtl_paragraph
        {
            first_line_hanging
        } else {
            0.0
        };
        let (eff_margin, eff_width) =
            if global_line_idx == first_content_idx && first_line_hanging.abs() > 0.001 {
                (base_margin - shift, base_width + first_line_hanging)
            } else {
                (base_margin, base_width)
            };
        // Word lays a line out from its frame or margin, left indent and
        // first-line indent each rounded to device pixels on their own
        // (paragraph-offset-frame-*: 261 − 284 + 312 px, not 289.6 → 290);
        // left and hanging indent are one distance.
        let px = quarter_pt;
        let column_left = base_margin - indent_left;
        let laid_out_margin =
            px(column_left) + px(indent_left - shift.max(0.0)) + px((-shift).max(0.0));

        // §17.6.8 margin line number: every counted body line advances the
        // page's counter; numbers are right-aligned in the page margin at the
        // line's own baseline, in that line's font/size (matching Word).
        if let Some(ln) = line_numbering.as_mut() {
            // Word keeps the distance from a line pushed right by a float
            // (torture_test's drop cap: the numbers land on the cap).
            let float_shift = match &line.right_region {
                Some(rr) if rr.first_chunk_idx == 0 => (rr.region_x - base_margin).max(0.0),
                // A strip right of a float can be the line's only region.
                _ => line_geometry
                    .and_then(|g| g.get(global_line_idx))
                    .map_or(0.0, |&(x, _)| (x - ln.text_left).max(0.0)),
            };
            let line_font = || {
                line.chunks
                    .iter()
                    .find(|c| c.inline_image_name.is_none() && !c.text.is_empty())
                    .map(|c| (c.pdf_font.clone(), c.font_size))
            };
            ln.number(
                content,
                float_shift,
                y,
                page_width,
                line_font,
                &pdf_name_to_entry,
                link_tags.as_mut(),
            );
        }

        let left_content_width = line.left_content_width();

        let left_chunk_count = line
            .right_region
            .as_ref()
            .map(|rr| rr.first_chunk_idx)
            .unwrap_or(line.chunks.len());
        let gaps_before = spaces_before_each(&line.chunks[..left_chunk_count]);
        let jf = line.justify_from.min(left_chunk_count);
        let tab_gaps = gaps_before.get(jf).copied().unwrap_or(0);
        let mut gaps_before: Vec<usize> = gaps_before
            .iter()
            .enumerate()
            .map(|(i, &g)| if i < jf { 0 } else { g - tab_gaps })
            .collect();
        let left_gaps = gaps_before.last().copied().unwrap_or(0);
        // In a right-to-left paragraph the text before the last tab sits right
        // of the justified text (`bidi::reorder_tabbed_lines`), so it moves
        // with the right end of that text (rtl-tab-stops probe).
        if line.rtl_paragraph {
            gaps_before[..jf].fill(left_gaps);
        }

        // CJK justification: distribute space between every character, not just chunks.
        // Word treats CJK inter-character gaps the same as word gaps for justify.
        // Like the word gaps, only the text after the last tab spreads; a
        // leader keeps its pitch (Word example, distributed lines with tabs).
        let spread_chars = |chunks: &[WordChunk]| -> usize {
            chunks
                .iter()
                .filter(|c| c.leader.is_none())
                .map(|c| c.text.chars().count())
                .sum()
        };
        let left_char_count = spread_chars(&line.chunks[jf..left_chunk_count]);
        let has_cjk_content = !line.space_justify
            && line.chunks[..left_chunk_count]
                .iter()
                .any(|c| c.text.chars().any(crate::docx::is_east_asian_char));

        // Soft line breaks (w:br) should still be justified — only the
        // paragraph's true last line suppresses justification. `distribute`
        // stretches every line, last one included (§17.18.44).
        // A line wider than the measure only exists where the breaker kept a
        // word by squeezing spaces (`SPACE_SQUEEZE`); Word paints those spaces
        // narrower even on the paragraph's last line (mongolian_human_rights).
        let squeezed = line.squeezed && left_gaps > 0;
        // A squeezed line fills the measure whatever its alignment (the 2010
        // layout squeezes left-aligned lines too).
        let can_justify = match *alignment {
            Alignment::Justify => {
                (global_line_idx != last_line_idx || squeezed || line.hangs_mark)
                    && !line.natural_width
            }
            Alignment::Distribute => true,
            _ => (squeezed || line.hangs_mark) && !line.natural_width,
        };

        let mixed = (can_justify
            && has_cjk_content
            && matches!(*alignment, Alignment::Justify)
            && !(squeezed && line.squeeze_chars))
            .then(|| {
                MixedJustify::new(
                    &line.chunks[..left_chunk_count],
                    &gaps_before,
                    eff_width - left_content_width,
                    line.space_share,
                )
            });
        let char_justify_gaps = if mixed.is_some() {
            None
        } else if squeezed && line.squeeze_chars {
            Some(left_char_count.saturating_sub(1).max(1))
        } else if line.rtl_paragraph && matches!(*alignment, Alignment::Distribute) {
            // Word example: a distributed right-to-left paragraph spreads only
            // its spaces, on every line, Latin and Hebrew alike.
            None
        } else {
            char_justify_gaps(*alignment, can_justify, has_cjk_content, left_char_count)
        };
        let is_char_justified = char_justify_gaps.is_some();
        let is_justified = mixed.is_some() || is_char_justified || (can_justify && left_gaps > 0);

        // A line wider than the measure (a picture too wide for it) starts at
        // the left edge and overflows to the right, whatever the alignment.
        let slack = if line.rtl_paragraph {
            eff_width - left_content_width
        } else {
            (eff_width - left_content_width).max(0.0)
        };
        let line_start_x = match alignment {
            Alignment::Center => eff_margin + slack / 2.0,
            Alignment::Right => eff_margin + slack,
            // A distributed line with nothing to spread after its last tab
            // (one character, a tab at the end) is centred, tabs and all, in
            // right-to-left paragraphs too.
            Alignment::Distribute if !is_justified => eff_margin + slack / 2.0,
            // Word probe: a justified right-to-left paragraph's last line
            // ends at the right margin.
            Alignment::Justify if line.rtl_paragraph && !is_justified => eff_margin + slack,
            Alignment::Left | Alignment::Justify | Alignment::Distribute => eff_margin,
        };

        // Char-level distribution via Tc (char spacing): see char_justify_gaps
        // for how many gaps the slack divides across.
        let justify_tc = match char_justify_gaps {
            Some(gaps) => (eff_width - left_content_width) / gaps as f32,
            None => 0.0,
        };

        let extra_per_gap = if is_justified && !is_char_justified && mixed.is_none() {
            let per_gap = (eff_width - left_content_width) / left_gaps.max(1) as f32;
            if squeezed { per_gap } else { per_gap.max(0.0) }
        } else {
            0.0
        };

        // Right-region start x and justify gap (if dual-region line)
        let (right_start_x, right_extra_per_gap) = if let Some(ref rr) = line.right_region {
            let right_chunks = line.chunks.len() - rr.first_chunk_idx;
            let rx = match alignment {
                Alignment::Center => rr.region_x + (rr.region_width - rr.content_width) / 2.0,
                Alignment::Right => rr.region_x + rr.region_width - rr.content_width,
                Alignment::Left | Alignment::Justify | Alignment::Distribute => rr.region_x,
            };
            let rgap = if is_justified && right_chunks > 1 {
                ((rr.region_width - rr.content_width) / (right_chunks - 1) as f32).max(0.0)
            } else {
                0.0
            };
            (rx, rgap)
        } else {
            (0.0, 0.0)
        };

        // Helper: compute absolute x for a chunk, accounting for dual regions
        // (past the last chunk: the line's end spaces)
        let x_at = |chunk_idx: usize, x_offset: f32| -> f32 {
            if let Some(ref rr) = line.right_region
                && chunk_idx >= rr.first_chunk_idx
            {
                let local_idx = chunk_idx - rr.first_chunk_idx;
                return right_start_x + x_offset + local_idx as f32 * right_extra_per_gap;
            }
            if let Some(m) = &mixed {
                line_start_x + x_offset + m.offset_before(chunk_idx)
            } else if is_char_justified {
                // Tc adds extra space after each character; shift chunk start
                // by the cumulative Tc of all chars in preceding chunks.
                let before = &line.chunks[jf.min(chunk_idx)..chunk_idx.min(line.chunks.len())];
                line_start_x + x_offset + spread_chars(before) as f32 * justify_tc
            } else {
                let gaps = gaps_before.get(chunk_idx).map_or(left_gaps, |&g| g);
                line_start_x + x_offset + gaps as f32 * extra_per_gap
            }
        };
        let chunk_abs_x = |chunk_idx: usize, chunk: &WordChunk| x_at(chunk_idx, chunk.x_offset);

        let line_right = match &line.right_region {
            Some(rr) => rr.region_x + rr.region_width,
            None => eff_margin + eff_width,
        };

        let beside_float = line
            .right_region
            .as_ref()
            .is_some_and(|rr| rr.first_chunk_idx == 0);
        // The line's exact start and where Word lays it out.
        let line_start = match alignment {
            _ if beside_float => (right_start_x, right_start_x),
            Alignment::Left | Alignment::Justify | Alignment::Distribute
                if line_start_x == eff_margin =>
            {
                (line_start_x, laid_out_margin)
            }
            Alignment::Center | Alignment::Right => (
                line_start_x,
                laid_out_margin + text_align_offset(*alignment, eff_width, left_content_width),
            ),
            _ => (line_start_x, line_start_x),
        };
        // Where Word's device pen stands at `x`: the line's device start plus
        // the rounded exact distance from the line start.
        let device_x = |x: f32| px(line_start.1) + px(x - line_start.0);
        // A right-to-left paragraph's line: its exact right end and where Word
        // lays that out (`rtl_device_x`). The slack of a centred or
        // left-aligned line is whole pixels as in `text_align_offset`, seen
        // from the right: case220's 822.8 px line in an 1872 px measure
        // starts on pixel 1339 right-aligned, 815 centred (524 px of slack on
        // its right, not 525) and 290 left-aligned.
        // The column edge and the right indent are rounded apart, as the left
        // ones are (tab-leader-fill: an edge 1003.6 px in, 2154.4 less an
        // indent of 1150.8, ends its lines on 2154 - 1151 + 1).
        let rtl_end = line.rtl_paragraph.then(|| {
            let edge = eff_margin + eff_width;
            let end = if is_justified {
                edge
            } else {
                line_start_x + left_content_width
            };
            // Beside a float the strip's own end; no probe has its edge.
            if line.right_region.is_some() {
                return (end, px(end));
            }
            // A float's edge, not the indent's, ends a line it narrows.
            let indent = match line_geometry.and_then(|g| g.get(global_line_idx)) {
                Some(_) => 0.0,
                None => indent_right,
            };
            let laid_out = px(edge + indent) - px(indent);
            // Right-aligned, justified or overfull: no slack on the right.
            if end > edge - 0.01 {
                return (end, laid_out + px(end - edge));
            }
            let from_right = match alignment {
                Alignment::Left => Alignment::Right,
                _ => Alignment::Center,
            };
            let slack = text_align_offset(from_right, eff_width, left_content_width);
            (end, laid_out - slack)
        });
        // The strip right of a float ends on its own (textbox-wrap-beside:
        // strips ending 1790.9 and 2154.4 px in end on 1792 and 2155).
        let rtl_right_end = line.right_region.as_ref().and_then(|rr| {
            let end = if is_justified {
                rr.region_x + rr.region_width
            } else {
                right_start_x + rr.content_width
            };
            line.rtl_paragraph
                .then_some((right_start_x, (end, px(end))))
        });
        let text_device_x = |x: f32| match (rtl_end, rtl_right_end) {
            (_, Some((from, end))) if x > from - 0.01 => rtl_device_x(x, end),
            (Some(end), _) => rtl_device_x(x, end),
            _ => device_x(x),
        };
        // Word starts and ends a run's lines and boxes where its text is drawn:
        // on the device grid, stretched like the text.
        let drawn_x = |x: f32| writer_text_x(text_device_x(x), page_width);
        let drawn_span = |x: f32, w: f32| {
            let left = drawn_x(x);
            (left, drawn_x(x + w) - left)
        };

        let mut decorations: Vec<Decoration> = Vec::new();

        // Word fills highlight and run shading over the whole line's
        // single-spaced box, whatever the run's own size: the highest ascent
        // (a list label's on the first line) to the deepest descent, but not
        // the leading a multiple or an at-least minimum adds (case62 at 1.15
        // leaves 2pt between wrapped shading, candidate_reference's 12.5pt
        // at-least lines fill Arial 10's 11.5pt). Single-spaced lines tile, so
        // the box hangs from the unrounded baseline (welsh_palliative: the
        // cyan bullets meet without a seam).
        let label_ascent = match line_grid {
            Some(g) if global_line_idx == 0 && g.label_boost > 0.0 => {
                text_metrics.0 + g.label_boost
            }
            _ => 0.0,
        };
        let background_box = line
            .chunks
            .iter()
            .any(|c| c.shading.is_some() || c.highlight.is_some())
            .then(|| match exact_line {
                // An exact line's whole box, shorter or taller than the text
                // (Word online probe 2026-12-05: 12pt text highlighted on
                // exact 10, 20 and 30pt lines fills 10, 20 and 30pt).
                Some(h) => Some((raw_y - 0.2 * h, h)),
                None => line_text_box(line, &pdf_name_to_entry, &fallback_faces)
                    .map(|(above, below)| (raw_y - below, above.max(label_ascent) + below)),
            })
            .flatten()
            .map(|(bottom, height)| {
                // A bordered run widens the line's backgrounds by its border's
                // band, above and below (run-borders p10: Word's cyan boxes on
                // lines with 1.5pt-bordered Emphasis runs are 17.75pt tall
                // where the text box is 14.65, 1.5pt more each side).
                let band = line
                    .chunks
                    .iter()
                    .filter_map(|c| c.border.as_ref())
                    .map(|b| b.width_pt + b.space_pt)
                    .fold(0.0, f32::max);
                (bottom - band, height + 2.0 * band)
            });

        // Draw run shading first (bottom layer), then run highlights on top.
        // Both use the same rectangle geometry; when a run sets both, highlight
        // visually occludes shading — matching Word.
        let draw_run_backgrounds =
            |content: &mut Content, accessor: fn(&WordChunk) -> Option<[u8; 3]>| {
                let mut bg_start_x = 0.0f32;
                let mut bg_color: Option<[u8; 3]> = None;
                let mut bg_end_x = 0.0f32;
                let mut bg_fs = 0.0f32;

                let flush =
                    |content: &mut Content, color: [u8; 3], sx: f32, ex: f32, fs: f32, y: f32| {
                        let (bg_bottom, bg_height) =
                            background_box.unwrap_or((y - fs * 0.2, fs * 1.15));
                        content.save_state();
                        fill_color_or_black(content, Some(color));
                        let (left, width) = drawn_span(sx, ex - sx);
                        content.rect(left, bg_bottom, width, bg_height);
                        content.fill_nonzero();
                        content.restore_state();
                    };

                for (chunk_idx, chunk) in line.chunks.iter().enumerate() {
                    let x = chunk_abs_x(chunk_idx, chunk);
                    let chunk_color = accessor(chunk);
                    if chunk_color == bg_color && bg_color.is_some() {
                        bg_end_x = x + chunk.width;
                        bg_fs = bg_fs.max(chunk.font_size);
                    } else {
                        if let Some(c) = bg_color {
                            flush(content, c, bg_start_x, bg_end_x, bg_fs, y);
                        }
                        if let Some(c) = chunk_color {
                            bg_start_x = x;
                            bg_end_x = x + chunk.width;
                            bg_fs = chunk.font_size;
                            bg_color = Some(c);
                        } else {
                            bg_color = None;
                        }
                    }
                }
                if let Some(c) = bg_color {
                    flush(content, c, bg_start_x, bg_end_x, bg_fs, y);
                }
            };

        draw_run_backgrounds(content, |c| c.shading);
        draw_run_backgrounds(content, |c| c.highlight);

        // A run border runs along the line's box, half its width inside: the
        // text's single-spaced box grown by the band of the bordered text
        // that sized it (form-field probes 2026-12-18: a 0.5pt box around a
        // 12pt Tahoma field spans its ascent + 0.25 to its descent + 0.25;
        // around spaces that leave a 10pt line its size, 0.25 inside it).
        let border_box = line
            .chunks
            .iter()
            .any(|c| c.border.is_some())
            .then(|| match exact_line {
                Some(h) => Some((raw_y - 0.2 * h, h)),
                None => line_text_box(line, &pdf_name_to_entry, &fallback_faces).map(
                    |(above, below)| {
                        let band = line
                            .chunks
                            .iter()
                            .filter(|c| c.form_field || !c.text.trim().is_empty())
                            .filter_map(|c| c.border.as_ref())
                            .map(|b| b.width_pt + b.space_pt)
                            .fold(0.0, f32::max);
                        (raw_y - below - band, above + below + 2.0 * band)
                    },
                ),
            })
            .flatten();
        let mut border_start_x = 0.0f32;
        let mut border_end_x = 0.0f32;
        let mut border_fs = 0.0f32;
        let mut active_border: Option<ParagraphBorder> = None;
        let flush_border =
            |content: &mut Content, border: &ParagraphBorder, sx: f32, ex: f32, fs: f32, y: f32| {
                let pad = border.space_pt;
                let (left, right) = (drawn_x(sx) - pad, drawn_x(ex) + pad);
                let (bottom, top) = match border_box {
                    Some((bottom, height)) => {
                        let half = border.width_pt / 2.0;
                        (bottom + half, bottom + height - half)
                    }
                    None => (y - fs * 0.2 - pad, y + fs * 0.95 + pad),
                };
                // Each side in its style, the box's inside to its left.
                for (p0, p1, inward) in [
                    ((left, top), (right, top), -1.0),
                    ((left, bottom), (right, bottom), 1.0),
                    ((left, top), (left, bottom), 1.0),
                    ((right, top), (right, bottom), -1.0),
                ] {
                    super::color::stroke_border(content, border, p0, p1, inward);
                }
            };
        for (chunk_idx, chunk) in line.chunks.iter().enumerate() {
            let x = chunk_abs_x(chunk_idx, chunk);
            match (&active_border, &chunk.border) {
                (Some(active), Some(next)) if active == next => {
                    border_end_x = x + chunk.width;
                    border_fs = border_fs.max(chunk.font_size);
                }
                (Some(active), next) => {
                    flush_border(content, active, border_start_x, border_end_x, border_fs, y);
                    active_border = next.clone();
                    if chunk.border.is_some() {
                        border_start_x = x;
                        border_end_x = x + chunk.width;
                        border_fs = chunk.font_size;
                    }
                }
                (None, Some(next)) => {
                    active_border = Some(next.clone());
                    border_start_x = x;
                    border_end_x = x + chunk.width;
                    border_fs = chunk.font_size;
                }
                (None, None) => {}
            }
        }
        if let Some(active) = &active_border {
            flush_border(content, active, border_start_x, border_end_x, border_fs, y);
        }

        for (chunk_idx, chunk) in line.chunks.iter().enumerate() {
            if let Some(cb) = chunk.checkbox
                && let Some(entry) = pdf_name_to_entry.get(chunk.pdf_font.as_str())
            {
                let x = chunk_abs_x(chunk_idx, chunk);
                draw_checkbox(content, entry, cb, x, y + chunk.y_offset, chunk.color);
            }
        }

        if let Some(ref mut anchors) = comment_anchors {
            for (chunk_idx, chunk) in line.chunks.iter().enumerate() {
                if chunk.comment_ids.is_empty() {
                    continue;
                }
                let end_x = chunk_abs_x(chunk_idx, chunk) + chunk.width;
                // Anchor at the TOP of the highlight rectangle so the matching
                // callout's top edge can align with the highlight's top edge
                // (matches Word's pane layout). The pane renderer computes the
                // connector origin (highlight bottom) using the font_size we
                // store alongside, matching `bg_bottom = y - fs * 0.2`.
                let anchor_y = y - chunk.font_size * 0.2 + chunk.font_size * 1.15;
                for &cid in &chunk.comment_ids {
                    if let Some(entry) = anchors.iter_mut().find(|(id, _, _, _)| *id == cid) {
                        entry.1 = end_x;
                        entry.2 = anchor_y;
                        entry.3 = chunk.font_size;
                    } else {
                        anchors.push((cid, end_x, anchor_y, chunk.font_size));
                    }
                }
            }
        }

        // Decoration-only chunks (empty text with underline) also need the text-block
        // pass so their underline geometry is collected into `decorations`.
        let has_text_chunks = line
            .chunks
            .iter()
            .any(|c| c.inline_image_name.is_none() && (!c.text.is_empty() || c.underline));

        // A right-to-left paragraph's lines have a grid of their own
        // (`rtl_device_grid`); split around a float, or spread between their
        // characters, they are placed word by word (`rtl_device_x`), the
        // glyphs at exact advances, until they get a probe.
        // A line wholly beside a float is drawn on the device grid too, from
        // the pixel nearest the float's edge (Word probes: beside drop caps
        // 37.15, 31.80 and 28.35pt wide the lines start 37.25, 31.75 and
        // 28.25pt in). Beside pictures and text boxes Word's start is off
        // the grid by a part of a pixel no probe explains yet.
        // ponytail: a line with text on both sides of a float keeps exact
        // positions; no probe has one.
        let plain_line = line.draw_order.is_empty()
            && !line.rtl_paragraph
            && (line.right_region.is_none() || beside_float);
        // What justification adds after each character of a chunk.
        let spreads_at = |idx: usize, chunk: &WordChunk| idx >= jf && chunk.leader.is_none();
        let char_extras_at = |idx: usize, chunk: &WordChunk| match &mixed {
            Some(m) => m.char_extras(idx, &chunk.text),
            None if is_char_justified && spreads_at(idx, chunk) => {
                Some(vec![justify_tc; chunk.text.chars().count()])
            }
            None => None,
        };
        let grid = if plain_line {
            device_grid(
                line,
                &pdf_name_to_entry,
                &chunk_abs_x,
                &char_extras_at,
                line_start,
                column_left,
                page_width,
            )
        } else if line.rtl_paragraph
            && line.right_region.is_none()
            && !is_char_justified
            && mixed.is_none()
        {
            rtl_device_grid(
                line,
                &pdf_name_to_entry,
                &chunk_abs_x,
                &text_device_x,
                page_width,
            )
        } else {
            LineGridPositions::default()
        };
        let leaders = leader_grid(
            line,
            &pdf_name_to_entry,
            &chunk_abs_x,
            &device_x,
            page_width,
        );
        let gradient_group = gradient_groups(&line.chunks);
        let mut gradient_patterns: Vec<Option<String>> = vec![None; line.chunks.len()];

        if has_text_chunks {
            content.begin_text();
            let mut td_x = 0.0_f32;
            let mut td_y = 0.0_f32;
            let mut cur_shear = 0.0_f32;

            // Logical order, so the content stream (and the tags) read the
            // text as written even where bidi stored the chunks visually.
            for k in 0..line.chunks.len() {
                let chunk_idx = line.draw_order.get(k).copied().unwrap_or(k);
                let chunk = &line.chunks[chunk_idx];
                let leader_xs = leaders.get(chunk_idx).and_then(|l| l.as_deref());
                if chunk.inline_image_name.is_some()
                    || chunk.checkbox.is_some()
                    || leader_xs.is_some_and(|xs| xs.is_empty())
                {
                    continue;
                }
                // A note's reference mark links to the note text (keyboard and
                // screen-reader navigation), like Word's. Kept apart from
                // hyperlink_url, which also moves the underline.
                let note = chunk.note();
                let note_url = note.map(|(endnote, id)| {
                    format!("#{}", super::footnotes::note_anchor(endnote, id))
                });
                let link_url = chunk.hyperlink_url.as_deref().or(note_url.as_deref());
                let primary_entry = pdf_name_to_entry.get(chunk.pdf_font.as_str());
                // The next chunk is positioned from the line start, so the
                // space's advance moves nothing; it only marks the word boundary.
                let boundary_space = chunk.boundary_space(primary_entry.copied());
                if let Some(lt) = link_tags.as_mut()
                    && lt.chunk(
                        content,
                        chunk,
                        primary_entry.copied(),
                        link_url,
                        boundary_space,
                        &mut |c| run.flush(c),
                    )
                {
                    td_x = 0.0;
                    td_y = 0.0;
                }

                let x = chunk_abs_x(chunk_idx, chunk);
                let cy = y + chunk.y_offset;

                // w14:textFill gradient → register an axial-shading pattern spanning
                // the glyph extent and use it as the fill color for this chunk.
                // Solid fill overrides w:color; NoFill falls through to w:color (the
                // outline path zeroes the fill via text rendering mode = Stroke).
                let mut chunk_uses_gradient = false;
                if let Some(TextFill::Gradient {
                    ref stops,
                    angle_deg,
                    ..
                }) = chunk.text_fill
                {
                    run.flush(content);
                    let group = gradient_group[chunk_idx];
                    let pat_name = match &gradient_patterns[group] {
                        Some(name) => name.clone(),
                        None => {
                            // The box is the run's line box: its font's descent up to
                            // its ascent with external leading (Word online probe
                            // 2026-12-11, tests/output/probes/2026-12-11/textgrad:
                            // Calibri Light, Cambria and Arial Bold; Times New Roman
                            // Bold's box reaches ~49pt below a 36pt baseline, unexplained).
                            let (mut left, mut right) = (f32::MAX, f32::MIN);
                            let (mut above, mut below) = (0.0_f32, 0.0_f32);
                            for j in (group..line.chunks.len())
                                .take_while(|&j| gradient_group[j] == group)
                            {
                                let c = &line.chunks[j];
                                let cx = chunk_abs_x(j, c);
                                left = left.min(cx);
                                right = right.max(cx + c.width);
                                let (a, d) = pdf_name_to_entry
                                    .get(c.pdf_font.as_str())
                                    .map_or((c.font_size * 0.8, c.font_size * 0.2), |e| {
                                        text_box(e, &c.text, c.font_size, &fallback_faces)
                                    });
                                above = above.max(a + c.y_offset);
                                below = below.max(d - c.y_offset);
                            }
                            let name = super::GradientSpec::register_text(
                                gradient_specs,
                                stops,
                                None,
                                angle_deg,
                                [left, y - below, (right - left).max(1.0), above + below],
                            );
                            gradient_patterns[group] = Some(name.clone());
                            name
                        }
                    };
                    super::set_fill_pattern(content, &pat_name);
                    pattern_fill_active = true;
                    current_color = None;
                    chunk_uses_gradient = true;
                }

                let effective_color = match chunk.text_fill {
                    Some(TextFill::Solid(c)) => Some(c),
                    _ => chunk.color,
                };
                if !chunk_uses_gradient && (pattern_fill_active || effective_color != current_color)
                {
                    run.flush(content);
                    fill_color_or_black(content, effective_color);
                    current_color = effective_color;
                    pattern_fill_active = false;
                }

                // Text outline takes priority over synthetic bold
                if let Some(ref outline) = chunk.text_outline {
                    if !has_text_outline {
                        run.flush(content);
                        super::wordart::apply_text_outline(
                            content,
                            outline,
                            chunk.text_fill.as_ref(),
                        );
                        has_text_outline = true;
                    }
                } else if has_text_outline {
                    run.flush(content);
                    super::wordart::reset_text_outline(content);
                    has_text_outline = false;
                    if cur_synthetic_bold {
                        begin_synthetic_bold(content, chunk);
                    }
                }

                if !has_text_outline && chunk.synthetic_bold != cur_synthetic_bold {
                    run.flush(content);
                    if chunk.synthetic_bold {
                        begin_synthetic_bold(content, chunk);
                    } else {
                        content.set_text_rendering_mode(TextRenderingMode::Fill);
                    }
                    cur_synthetic_bold = chunk.synthetic_bold;
                }

                let spreads = spreads_at(chunk_idx, chunk);
                let effective_cs = chunk.char_spacing + if spreads { justify_tc } else { 0.0 };
                if effective_cs != cur_char_spacing {
                    run.flush(content);
                    content.set_char_spacing(effective_cs);
                    cur_char_spacing = effective_cs;
                }
                if chunk.text_scale != cur_text_scale {
                    run.flush(content);
                    content.set_horizontal_scaling(chunk.text_scale);
                    cur_text_scale = chunk.text_scale;
                }

                if cur_font_name != chunk.pdf_font || cur_font_size != chunk.font_size {
                    run.flush(content);
                    content.set_font(Name(chunk.pdf_font.as_bytes()), chunk.font_size);
                    cur_font_name.clone_from(&chunk.pdf_font);
                    cur_font_size = chunk.font_size;
                }

                if let Some(mb) = &chunk.math {
                    run.flush(content);
                    // Word starts every glyph of an equation on a device pixel.
                    let drawn = |offset: f32| drawn_text_x(x + offset, page_width);
                    // Each glyph by its subset id at its own place; the font is
                    // set at 1pt and each glyph's size goes in its matrix. The
                    // rules join the line's decorations.
                    if cur_font_size != 1.0 {
                        content.set_font(Name(chunk.pdf_font.as_bytes()), 1.0);
                        cur_font_size = 1.0;
                    }
                    // m:nor text switches to its own font, glyphs back to the
                    // math font.
                    let mut font = chunk.pdf_font.as_str();
                    for item in &mb.items {
                        let (gx, gy, size, color, item_font, bytes) = match item {
                            crate::math::MathItem::Rule {
                                x: rx,
                                y: ry,
                                w,
                                h,
                                color,
                            } => {
                                decorations.push((
                                    drawn(*rx),
                                    cy + ry,
                                    *w,
                                    *h,
                                    color.or(effective_color),
                                    DecoKind::Solid,
                                ));
                                continue;
                            }
                            crate::math::MathItem::Glyph {
                                gid,
                                x,
                                y,
                                size,
                                color,
                                ..
                            } => {
                                let bytes = gid.to_be_bytes().to_vec();
                                (*x, *y, *size, *color, chunk.pdf_font.as_str(), bytes)
                            }
                            crate::math::MathItem::Text {
                                text,
                                font,
                                x,
                                y,
                                size,
                                color,
                            } => {
                                let bytes = encode_text_for_pdf(text, font, &pdf_name_to_entry);
                                (*x, *y, *size, *color, font.as_str(), bytes)
                            }
                        };
                        let color = color.or(effective_color);
                        if color != current_color {
                            fill_color_or_black(content, color);
                            current_color = color;
                        }
                        if item_font != font {
                            content.set_font(Name(item_font.as_bytes()), 1.0);
                            font = item_font;
                        }
                        (td_x, td_y) = (drawn(gx), cy + gy);
                        content.set_text_matrix([size, 0.0, 0.0, size, td_x, td_y]);
                        content.show(Str(&bytes));
                    }
                    if font != chunk.pdf_font {
                        content.set_font(Name(chunk.pdf_font.as_bytes()), 1.0);
                    }
                    if let Some(entry) = primary_entry.filter(|_| boundary_space) {
                        let size = chunk.font_size;
                        (td_x, td_y) = (drawn(mb.width), cy);
                        content.set_text_matrix([size, 0.0, 0.0, size, td_x, td_y]);
                        content.show(Str(&entry.encode(" ")));
                    }
                    // Unscaled again, so the next chunk's relative move is in points.
                    content.set_text_matrix([1.0, 0.0, 0.0, 1.0, td_x, td_y]);
                    cur_shear = 0.0;
                    continue;
                }

                // Legacy w:shadow/emboss/imprint: draw an offset gray copy of the
                // glyphs behind the main text, then fall through to draw the real
                // glyphs on top. ponytail: single offset, no highlight pass, and
                // CJK-fallback chars use the primary font in the shadow copy.
                // Word draws italic in a face that has none (macOS Comic Sans
                // MS, Tahoma) sheared 87/256 about the baseline:
                // greek_history_lecture_press_release, door_air_cooling_unit_spec.
                // A Td under a sheared line matrix would shift x by shear × dy,
                // so every move in or out of a sheared chunk is an absolute Tm.
                let shear = if chunk.synthetic_italic {
                    SYNTHETIC_ITALIC_SHEAR
                } else {
                    0.0
                };
                // Off the device grid, Word's right-to-left words each start a
                // text matrix. Other lines are one, so the stretch where they
                // start moves the whole line: a word inside follows by the
                // glyph advances, and stretching each one overshoots
                // (cjk_fullwidth_opener_breaks).
                let rtl_xs = grid.get(chunk_idx).filter(|_| chunk.rtl_glyphs);
                let text_x = if let Some(xs) = rtl_xs {
                    xs[0]
                } else if line.rtl_paragraph {
                    drawn_x(x)
                } else if chunk.rtl_glyphs {
                    writer_text_x(x, page_width)
                } else {
                    x + drawn_x(line_start.0) - line_start.0
                };
                // Emboss/imprint move the face off the pen position, which
                // keeps the gray copy (see TextShadow::relief).
                let (fx, fy) = match chunk.text_shadow {
                    Some(ref sh) if sh.relief => (text_x - sh.offset_x, cy - sh.offset_y),
                    _ => (text_x, cy),
                };

                let grid_xs =
                    leader_xs.or_else(|| grid.get(chunk_idx).filter(|_| rtl_xs.is_none()));
                // Scaled glyphs at their measured advances: Word's land 0.15pt
                // from these on average in char-scale-widths and 0.20pt in a
                // justified Calibri 85% document, 0.17 and 0.22pt from Tz's nominal
                // ones. Only for lines off the device grid.
                let scaled_xs: Option<Vec<f32>> = primary_entry
                    .filter(|_| grid_xs.is_none() && chunk.text_scale != 100.0 && !chunk.rtl_glyphs)
                    .map(|e| {
                        let mut gx = fx;
                        let extras = char_extras_at(chunk_idx, chunk);
                        glyph_advances(chunk, e)
                            .enumerate()
                            .map(|(i, (advance, _))| {
                                let x = gx;
                                gx += advance + extras.as_ref().map_or(0.0, |ex| ex[i]);
                                x
                            })
                            .collect()
                    });
                let grid_xs = grid_xs.or(scaled_xs.as_deref());
                let start_x = grid_xs.map_or(fx, |g| g[0]);
                // Per-character font fallback: if some chars are missing
                // from the primary font, split into segments and render
                // missing chars with the fallback font that has them.
                let has_missing = primary_entry.is_some_and(|e| !e.missing_chars.is_empty());
                let fallbacks: &[&FontEntry] = if has_missing { &fallback_faces } else { &[] };
                // Which of `fallbacks` draws `c`; None when the primary font has it.
                let fallback_idx = |c: char| {
                    primary_entry.filter(|p| p.missing_chars.contains(&c))?;
                    fallbacks
                        .iter()
                        .position(|f| f.char_to_gid.as_ref().is_some_and(|m| m.contains_key(&c)))
                };
                let face_of = |c: char| {
                    fallback_idx(c)
                        .map(|k| fallbacks[k])
                        .or(primary_entry.copied())
                };
                let leader_char = leader_xs.and(chunk.leader);
                let leader_face = leader_char.and_then(fallback_idx).map(|k| fallbacks[k]);
                // The pen also moves by Tc, the letter spacing.
                let tc = effective_cs * 1000.0 / chunk.font_size;
                let draw = if let Some((xs, &primary)) = grid_xs.zip(primary_entry) {
                    let entry = leader_face.unwrap_or(primary);
                    let glyph = |(i, ch): (usize, char), gx: &f32| {
                        let x =
                            (gx - xs[0]) * 1000.0 / chunk.font_size / (chunk.text_scale / 100.0);
                        let face = leader_face
                            .or_else(|| fallback_idx(ch).map(|k| fallbacks[k]))
                            .unwrap_or(primary);
                        (
                            face,
                            &chunk.text[i..i + ch.len_utf8()],
                            x,
                            face.pen_width_1000(ch) + tc,
                        )
                    };
                    glyphs.clear();
                    match leader_char {
                        Some(c) => glyphs.extend(xs.iter().map(|gx| glyph((0, c), gx))),
                        None => glyphs.extend(
                            chunk
                                .text
                                .char_indices()
                                .zip(xs)
                                .map(|(ic, gx)| glyph(ic, gx)),
                        ),
                    }
                    GlyphDraw::Placed(entry, &glyphs)
                } else if let Some(extras) = mixed
                    .as_ref()
                    .and_then(|m| m.char_extras(chunk_idx, &chunk.text))
                {
                    GlyphDraw::Extras(extras)
                } else if let Some(entry) = primary_entry.filter(|_| chunk.rtl_glyphs) {
                    GlyphDraw::Rtl(entry)
                } else if !fallbacks.is_empty() {
                    GlyphDraw::Fallbacks
                } else if let Some(entry) =
                    primary_entry.filter(|e| chunk.kern && e.kern_pairs.is_some())
                {
                    GlyphDraw::Kerned(entry)
                } else {
                    GlyphDraw::Plain
                };
                if let Some(face) = leader_face {
                    run.flush(content);
                    content.set_font(Name(face.pdf_name.as_bytes()), chunk.font_size);
                    cur_font_name.clone_from(&face.pdf_name);
                }

                if let Some(ref sh) = chunk.text_shadow {
                    run.flush(content);
                    let (sx, sy) = (start_x + sh.offset_x, fy + sh.offset_y);
                    let (ex, ey) = (start_x - sh.offset_x, fy - sh.offset_y);
                    // The copies are drawn as the face is, only moved.
                    let draw_copy = |content: &mut Content, ox: f32, oy: f32| {
                        content.set_text_matrix([1.0, 0.0, shear, 1.0, ox, oy]);
                        let text = &chunk.text;
                        match &draw {
                            GlyphDraw::Placed(e, glyphs) => {
                                show_placed_faces(content, e, glyphs, chunk.font_size, None);
                            }
                            GlyphDraw::Rtl(e) => {
                                let face = |c| face_of(c).unwrap_or(e);
                                show_rtl(
                                    content,
                                    e,
                                    &face,
                                    text,
                                    chunk.font_size,
                                    effective_cs,
                                    false,
                                    None,
                                );
                            }
                            GlyphDraw::Kerned(e) => show_kerned(content, e, text, false),
                            GlyphDraw::Extras(_) | GlyphDraw::Fallbacks | GlyphDraw::Plain => {
                                let bytes =
                                    encode_text_for_pdf(text, &chunk.pdf_font, &pdf_name_to_entry);
                                content.show(Str(&bytes));
                            }
                        }
                    };
                    let draw_shadow = |content: &mut Content| {
                        fill_color_or_black(content, Some(sh.color));
                        draw_copy(content, sx, sy);
                        if sh.relief {
                            fill_color_or_black(content, None);
                            draw_copy(content, ex, ey);
                        }
                        fill_color_or_black(content, current_color);
                    };
                    // The gray copy is an artifact, so the word is read,
                    // searched and copied once.
                    (td_x, td_y, cur_shear) = match link_tags.as_mut() {
                        Some(lt) => {
                            lt.text_artifact(content, draw_shadow);
                            (0.0, 0.0, 0.0)
                        }
                        None => {
                            draw_shadow(content);
                            if sh.relief {
                                (ex, ey, shear)
                            } else {
                                (sx, sy, shear)
                            }
                        }
                    };
                }
                let sheared = shear != 0.0 || cur_shear != 0.0;
                let mut move_to = |content: &mut Content, mx: f32, my: f32| {
                    if sheared {
                        content.set_text_matrix([1.0, 0.0, shear, 1.0, mx, my]);
                        cur_shear = shear;
                    } else {
                        content.next_line(mx - td_x, my - td_y);
                    }
                    td_x = mx;
                    td_y = my;
                };

                // What a run can take: one face the font holds every character
                // of, so the pen is where the widths say, and nothing drawn
                // between the chunks.
                let held = |e: &FontEntry, text: &str| text.chars().all(|c| e.has_char(c));
                let run_entry = match &draw {
                    _ if sheared || chunk.text_shadow.is_some() => None,
                    GlyphDraw::Placed(e, glyphs) => Some(*e)
                        .filter(|e| glyphs.iter().all(|g| std::ptr::eq(g.0, *e) && held(e, g.1))),
                    GlyphDraw::Kerned(e) => Some(*e).filter(|e| held(e, &chunk.text)),
                    GlyphDraw::Plain => primary_entry.copied().filter(|e| held(e, &chunk.text)),
                    _ => None,
                }
                .filter(|e| e.char_to_gid.is_some());
                if let Some(entry) = run_entry {
                    // Nothing to show otherwise: its decorations are drawn below.
                    if !chunk.text.is_empty() || boundary_space {
                        if !run.continues(fy) {
                            run.flush(content);
                            move_to(content, start_x, fy);
                            run.start(start_x, fy);
                        }
                        let unit = chunk.font_size * chunk.text_scale / 100_000.0;
                        run.advance_to((start_x - run.origin.0) / unit, chunk.font_size);
                        let pen = |text: &str| -> f32 {
                            text.chars().map(|c| entry.pen_width_1000(c) + tc).sum()
                        };
                        let show = |run: &mut TjRun, adjust: f32, text: &str, advance: f32| {
                            run.adjust(adjust);
                            run.show(advance, |open| entry.encode_into(text, open));
                        };
                        // Inside the chunk, the moves `show_placed` and
                        // `show_kerned` make.
                        match &draw {
                            GlyphDraw::Placed(_, glyphs) => {
                                let mut at = 0.0;
                                for &(_, text, x, advance) in glyphs.iter() {
                                    show(&mut run, placed_move(&mut at, x, advance), text, advance);
                                }
                            }
                            GlyphDraw::Kerned(_) => {
                                for (ch, adjust) in kern_moves(entry, &chunk.text) {
                                    show(&mut run, adjust, ch, pen(ch));
                                }
                            }
                            _ => show(&mut run, 0.0, &chunk.text, pen(&chunk.text)),
                        }
                        if boundary_space {
                            show(&mut run, 0.0, " ", pen(" "));
                        }
                    }
                } else {
                    run.flush(content);
                    move_to(content, start_x, fy);

                    // A segment of the chunk in its own font, or in the fallback
                    // font when its characters are missing from the primary one.
                    let show_seg = |content: &mut Content, seg: &str, fb: Option<usize>| {
                        let fb = fb.map(|k| fallbacks[k]);
                        match fb.and_then(|f| Some((f, f.char_to_gid.as_ref()?))) {
                            Some((fb, map)) => {
                                content.set_font(Name(fb.pdf_name.as_bytes()), chunk.font_size);
                                content.show(Str(&encode_as_gids(seg, map)));
                                content.set_font(Name(chunk.pdf_font.as_bytes()), chunk.font_size);
                            }
                            _ => {
                                content.show(Str(&encode_text_for_pdf(
                                    seg,
                                    &chunk.pdf_font,
                                    &pdf_name_to_entry,
                                )));
                            }
                        }
                    };
                    match draw {
                        GlyphDraw::Placed(entry, glyphs) => {
                            let trailing = boundary_space.then_some(" ");
                            show_placed_faces(content, entry, glyphs, chunk.font_size, trailing);
                        }
                        GlyphDraw::Extras(extras) => {
                            // Only the East Asian gaps widen: one Tc per segment, the
                            // fallback font where the primary lacks the glyphs.
                            let keyed: Vec<(char, f32, Option<usize>)> = chunk
                                .text
                                .chars()
                                .zip(extras)
                                .map(|(c, x)| (c, x, fallback_idx(c)))
                                .collect();
                            for seg in keyed.chunk_by(|a, b| a.1 == b.1 && a.2 == b.2) {
                                let cs = chunk.char_spacing + seg[0].1;
                                if cs != cur_char_spacing {
                                    content.set_char_spacing(cs);
                                    cur_char_spacing = cs;
                                }
                                let text: String = seg.iter().map(|k| k.0).collect();
                                show_seg(content, &text, seg[0].2);
                            }
                            if boundary_space {
                                if effective_cs != cur_char_spacing {
                                    content.set_char_spacing(effective_cs);
                                    cur_char_spacing = effective_cs;
                                }
                                content.show(Str(&encode_text_for_pdf(
                                    " ",
                                    &chunk.pdf_font,
                                    &pdf_name_to_entry,
                                )));
                            }
                        }
                        GlyphDraw::Rtl(entry) => {
                            // ponytail: no kerning in right-to-left chunks
                            show_rtl(
                                content,
                                entry,
                                &|c| face_of(c).unwrap_or(entry),
                                &chunk.text,
                                chunk.font_size,
                                effective_cs,
                                boundary_space,
                                rtl_xs,
                            );
                        }
                        GlyphDraw::Fallbacks => {
                            let keyed: Vec<(char, Option<usize>)> =
                                chunk.text.chars().map(|c| (c, fallback_idx(c))).collect();
                            // An empty chunk (an underlined tab gap) still shows its
                            // empty string, as the plain path does.
                            if keyed.is_empty() {
                                show_seg(content, "", None);
                            }
                            for seg in keyed.chunk_by(|a, b| a.1 == b.1) {
                                let text: String = seg.iter().map(|k| k.0).collect();
                                show_seg(content, &text, seg[0].1);
                            }
                            if boundary_space {
                                content.show(Str(&encode_text_for_pdf(
                                    " ",
                                    &chunk.pdf_font,
                                    &pdf_name_to_entry,
                                )));
                            }
                        }
                        GlyphDraw::Kerned(entry) => {
                            show_kerned(content, entry, &chunk.text, boundary_space);
                        }
                        GlyphDraw::Plain => {
                            let mut text_bytes = encode_text_for_pdf(
                                &chunk.text,
                                &chunk.pdf_font,
                                &pdf_name_to_entry,
                            );
                            if boundary_space {
                                text_bytes.extend(encode_text_for_pdf(
                                    " ",
                                    &chunk.pdf_font,
                                    &pdf_name_to_entry,
                                ));
                            }
                            content.show(Str(&text_bytes));
                        }
                    }
                }

                let thick = (chunk.font_size * 0.05).max(0.5);
                // An underlined space spans its whole justified gap: Word's
                // line runs unbroken under underlined-space-compat14-*.
                let deco_w = if chunk.word_space_bridge {
                    line.chunks.get(chunk_idx + 1).map_or(chunk.width, |next| {
                        (chunk_abs_x(chunk_idx + 1, next) - x).max(chunk.width)
                    })
                } else {
                    chunk.width
                };
                // `words` leaves the spaces between words bare.
                let underline_w = if chunk.underline_style == UnderlineStyle::Words {
                    chunk.width
                } else {
                    deco_w
                };
                if chunk.underline && underline_w > 0.0 {
                    let (left, width) = drawn_span(x, underline_w);
                    let entry = pdf_name_to_entry.get(chunk.pdf_font.as_str()).copied();
                    let link = chunk.hyperlink_url.is_some();
                    let style = chunk.underline_style;
                    for (top, th) in underline_lines(entry, chunk.font_size, style, link, y) {
                        push_dashed_decoration(
                            &mut decorations,
                            (
                                left,
                                top,
                                width,
                                th,
                                chunk.underline_color.or(chunk.color),
                                DecoKind::of(style, wave_anchor),
                            ),
                        );
                    }
                }
                if chunk.strikethrough || chunk.dstrike {
                    let (st_y, st_thick) = pdf_name_to_entry
                        .get(chunk.pdf_font.as_str())
                        .and_then(|e| strike_line(e, chunk.font_size, y))
                        .unwrap_or((y + chunk.font_size * 0.3, thick));
                    // One line across the spaces of a struck run, like Word's.
                    // A double strike is two such lines one thickness apart,
                    // centred on the single strike (17 corpus redlines, TNR,
                    // Arial, Calibri, Aptos, Gill Sans at 9.6–12pt).
                    let offsets: &[f32] = if chunk.dstrike { &[-1.0, 1.0] } else { &[0.0] };
                    let (left, width) = drawn_span(x, deco_w);
                    for k in offsets {
                        push_decoration(
                            &mut decorations,
                            left,
                            st_y + k * st_thick,
                            width,
                            st_thick,
                            chunk.color,
                        );
                    }
                }

                if let Some(url) = link_url {
                    let bottom = y - chunk.font_size * 0.2;
                    let top = y + chunk.font_size * 0.8;
                    let node = link_tags
                        .as_ref()
                        .and_then(|lt| lt.link.as_ref().map(|&(_, n)| n));
                    let merged = links
                        .last_mut()
                        .filter(|prev| prev.url == url && (prev.rect.y1 - bottom).abs() < 1.0);
                    let link = match merged {
                        Some(prev) => {
                            prev.rect.x2 = drawn_x(x + chunk.width);
                            prev
                        }
                        None => {
                            // A bare "1" says little as the link's description.
                            let text = match note.filter(|_| chunk.hyperlink_url.is_none()) {
                                Some((true, _)) => "Endnote ",
                                Some((false, _)) => "Footnote ",
                                None => "",
                            };
                            links.push(LinkAnnotation {
                                rect: Rect::new(drawn_x(x), bottom, drawn_x(x + chunk.width), top),
                                url: url.to_string(),
                                node,
                                text: text.to_string(),
                            });
                            links.last_mut().unwrap()
                        }
                    };
                    match primary_entry {
                        Some(e) => link.text.push_str(&e.unligated(&chunk.text)),
                        None => link.text.push_str(&chunk.text),
                    }
                    if chunk.space_after {
                        link.text.push(' ');
                    }
                }
            }
            run.flush(content);
            if cur_synthetic_bold {
                content.set_text_rendering_mode(TextRenderingMode::Fill);
                cur_synthetic_bold = false;
            }
            // Text rendering mode persists across BT/ET, so a paragraph that
            // ends in an outlined chunk must reset to Fill before ET — otherwise
            // subsequent paragraphs inherit the stroke and look outlined too.
            if has_text_outline {
                super::wordart::reset_text_outline(content);
                has_text_outline = false;
            }
            if cur_char_spacing != 0.0 {
                content.set_char_spacing(0.0);
                cur_char_spacing = 0.0;
            }
            if cur_text_scale != 100.0 {
                content.set_horizontal_scaling(100.0);
                cur_text_scale = 100.0;
            }
            content.end_text();
            // Pattern fill from a gradient chunk leaves the fill colorspace
            // set to Pattern; switch back to DeviceRGB before drawing
            // decorations or proceeding to the next line.
            if pattern_fill_active {
                fill_color_or_black(content, None);
                current_color = Some([0, 0, 0]);
                pattern_fill_active = false;
            }
        }

        // A right-to-left line's end spaces sit left of its start.
        for sp in &line.end_spaces {
            let start = if sp.x_offset < 0.0 {
                line_start_x + sp.x_offset
            } else {
                x_at(line.chunks.len(), sp.x_offset)
            };
            let left = start.max(eff_margin);
            let w = (start + sp.width).min(line_right) - left;
            if w > 0.0 {
                let (left, w) = drawn_span(left, w);
                let entry = pdf_name_to_entry.get(sp.pdf_font.as_str()).copied();
                for (top, th) in underline_lines(entry, sp.font_size, sp.style, false, y) {
                    push_dashed_decoration(
                        &mut decorations,
                        (
                            left,
                            top,
                            w,
                            th,
                            sp.color,
                            DecoKind::of(sp.style, wave_anchor),
                        ),
                    );
                }
            }
        }

        // Draw inline images outside text block. Every inline picture sits on the
        // baseline (see inline_image_line_extra), whatever its height, as laid
        // out: Word draws pictures off the text's grid and unstretched (Word for
        // Mac probes: 1-45pt pictures down an A4 page).
        for (chunk_idx, chunk) in line.chunks.iter().enumerate() {
            if let Some(ref img_name) = chunk.inline_image_name {
                if let Some(lt) = link_tags.as_mut() {
                    lt.begin_picture(
                        content,
                        chunk.inline_image_alt.as_deref(),
                        chunk.inline_image_decorative,
                    );
                }
                let box_x = chunk_abs_x(chunk_idx, chunk);
                let (effect_top, effect_bottom) = chunk.inline_image_effect;
                let box_bottom = raw_y + chunk.y_offset + effect_bottom;
                let box_h = chunk.inline_image_height - effect_top - effect_bottom;

                // The chunk box holds the frame turned to the nearest quarter; draw the
                // picture at its natural size centred on that frame, inside the effect
                // extent, and turned about its own centre like Word.
                let (w, h) = chunk.inline_image_size;
                let x = box_x
                    + (chunk.width - w - chunk.inline_image_trim) / 2.0
                    + chunk.inline_image_effect_left;
                let img_bottom = box_bottom + (box_h - h) / 2.0;
                let thick = (chunk.font_size * 0.05).max(0.5);
                let entry = pdf_name_to_entry.get(chunk.pdf_font.as_str());
                if chunk.strikethrough {
                    let mid = box_bottom + box_h / 2.0;
                    push_decoration(
                        &mut decorations,
                        box_x,
                        mid - 0.72,
                        chunk.width,
                        1.44,
                        chunk.color,
                    );
                    let (st_y, st_thick) = entry
                        .and_then(|e| strike_line(e, chunk.font_size, y))
                        .unwrap_or((y + chunk.font_size * 0.3, thick));
                    push_decoration(
                        &mut decorations,
                        box_x,
                        st_y,
                        chunk.width,
                        st_thick,
                        chunk.color,
                    );
                }
                if chunk.underline {
                    for (bottom, th) in underline_lines(
                        entry.copied(),
                        chunk.font_size,
                        UnderlineStyle::Single,
                        false,
                        y,
                    ) {
                        push_decoration(
                            &mut decorations,
                            box_x,
                            bottom,
                            chunk.width,
                            th,
                            chunk.color,
                        );
                    }
                }
                let banded = push_clip(content, effects_band);
                let clipped = push_clip(content, picture_clip);
                let turned = chunk.inline_image_rotation_deg.abs() > 0.01;
                if turned {
                    content.save_state();
                    super::positioning::push_center_rotation(
                        content,
                        x,
                        img_bottom,
                        w,
                        h,
                        chunk.inline_image_rotation_deg,
                    );
                }

                // Pre-image effects: shadow, glow (rendered before image so they appear behind)
                super::color::draw_image_halo(
                    content,
                    chunk.inline_image_shadow.as_ref(),
                    chunk.inline_image_glow.as_ref(),
                    (x, img_bottom, w, h),
                    chunk.inline_image_effect_xobjs.as_ref(),
                );

                super::shape_path::render_image_with_clip(
                    content,
                    img_name,
                    x,
                    img_bottom,
                    w,
                    h,
                    chunk.inline_image_clip.as_ref(),
                );

                if let Some(outline) = chunk.inline_image_outline {
                    super::shape_path::stroke_image_border(
                        content,
                        x,
                        img_bottom,
                        w,
                        h,
                        outline,
                        chunk.inline_image_clip.as_ref(),
                    );
                }
                super::color::draw_image_afterglow(
                    content,
                    chunk.inline_image_inner_shadow.as_ref(),
                    chunk.inline_image_reflection.as_ref(),
                    (x, img_bottom, w, h),
                    chunk.inline_image_effect_xobjs.as_ref(),
                );
                if turned {
                    content.restore_state();
                }
                if clipped {
                    content.restore_state();
                }
                if banded {
                    content.restore_state();
                }
                if let Some(lt) = link_tags.as_mut() {
                    lt.resume(content);
                }
            }
        }

        for &(dx, dy, dw, dh, dcolor, kind) in &decorations {
            if dcolor != current_color {
                fill_color_or_black(content, dcolor);
                current_color = dcolor;
            }
            match kind {
                DecoKind::Dashed(dashes) => {
                    for (sx, sw) in dash_segments(dx, dw, dashes) {
                        content.rect(sx, dy, sw, dh).fill_nonzero();
                    }
                }
                DecoKind::Wave { width, anchor } => {
                    content.save_state();
                    stroke_color_or_black(content, dcolor);
                    content.set_line_width(width);
                    wave_path(content, dx, dw, dy, dh, anchor);
                    content.stroke();
                    content.restore_state();
                }
                DecoKind::Solid => {
                    content.rect(dx, dy, dw, dh).fill_nonzero();
                }
            }
        }

        let same_ruby = |a: &WordChunk, b: &WordChunk| matches!((&a.ruby, &b.ruby), (Some(x), Some(y)) if Arc::ptr_eq(x, y));
        let mut ci = 0;
        for group in line.chunks.chunk_by(same_ruby) {
            let (first, last) = (&group[0], &group[group.len() - 1]);
            if let Some(ruby) = &first.ruby {
                let x0 = chunk_abs_x(ci, first);
                let span = chunk_abs_x(ci + group.len() - 1, last) + last.width - x0;
                draw_ruby_guide(
                    content,
                    ruby,
                    pdf_name_to_entry.get(first.pdf_font.as_str()).copied(),
                    (x0, span),
                    y + first.y_offset,
                    first.color,
                );
            }
            ci += group.len();
        }
    }
    if current_color.is_some() {
        content.set_fill_gray(0.0);
    }
    if let Some(lt) = link_tags {
        lt.finish(content);
    }
}

/// A ruby's guide text `raise` above its base's baseline, spread over the base's
/// `span` (Word's distributeSpace: equal gaps, half a gap at each end).
fn draw_ruby_guide(
    content: &mut Content,
    ruby: &crate::model::Ruby,
    entry: Option<&FontEntry>,
    (x0, span): (f32, f32),
    baseline: f32,
    color: Option<[u8; 3]>,
) {
    let Some(entry) = entry else { return };
    let n = ruby.text.chars().count().max(1) as f32;
    let gap = ((span - entry.word_width(&ruby.text, ruby.font_size, false)) / n).max(0.0);
    content.save_state();
    fill_color_or_black(content, color);
    content.set_char_spacing(gap);
    super::charts::show_text(
        content,
        &entry.pdf_name,
        ruby.font_size,
        x0 + gap / 2.0,
        baseline + ruby.raise,
        &ruby.text,
        Some(entry),
    );
    content.restore_state();
}

/// Clip to `rect` (x, y, w, h) in a saved state; returns whether one was saved.
pub(super) fn push_clip(content: &mut Content, rect: Option<(f32, f32, f32, f32)>) -> bool {
    let Some((x, y, w, h)) = rect else {
        return false;
    };
    content.save_state();
    content.rect(x, y, w, h);
    content.clip_nonzero();
    content.end_path();
    true
}

/// The paragraph box as a full-width clip (x, y, w, h): Word draws an inline
/// picture with its effects inside the box of its paragraph, from the top of
/// its space before to the foot of its own space after (the next paragraph's
/// space before is outside), so a reflection below a picture alone on its
/// line shows only as far as that spacing reaches. Online probes 2026-12-21,
/// compat 14 and 15 alike. A paragraph split over pages clips each page's
/// part, and header and footer paragraphs clip the same way; in a table cell
/// the clip is the cell's box and in a text box the box itself, so effects
/// pass over the paragraphs below there (inline-picture-effects-clip-contexts,
/// 2026-12-22).
pub(super) fn effects_band(page_width: f32, top: f32, bottom: f32) -> (f32, f32, f32, f32) {
    (0.0, bottom, page_width, (top - bottom).max(0.0))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn neighbouring_chunks_with_one_gradient_share_its_shading() {
        let gradient = |c: u8| {
            Some(TextFill::Gradient {
                stops: vec![([c, 0, 0], 0.0), ([0, 0, c], 1.0)],
                angle_deg: 90.0,
                opacity: None,
            })
        };
        let chunks: Vec<WordChunk> = [
            gradient(9),
            gradient(9),
            gradient(9),
            None,
            gradient(9),
            gradient(5),
        ]
        .into_iter()
        .map(|fill| WordChunk {
            text_fill: fill,
            ..WordChunk::blank("F1".into(), 12.0, 0.0, 10.0)
        })
        .collect();
        assert_eq!(gradient_groups(&chunks), [0, 0, 0, 3, 4, 5]);
    }

    fn picture(extent: f32) -> crate::model::EmbeddedImage {
        crate::model::EmbeddedImage {
            id: 0,
            is_ole_preview: false,
            alt: None,
            decorative: false,
            data: Arc::new(Vec::new()),
            format: crate::model::ImageFormat::Png,
            pixel_width: 1,
            pixel_height: 1,
            display_width: 80.0,
            display_height: 50.0,
            trimmed_width: 0.0,
            effect_left: 0.0,
            jpeg_components: 3,
            layout_extra_height: 2.0 * extent,
            layout_extra_top: extent,
            rotation_deg: 0.0,
            outline: None,
            shadow: None,
            soft_edge: None,
            glow: None,
            inner_shadow: None,
            reflection: None,
            clip_geometry: None,
            src_rect: None,
            lum: None,
            recolor: None,
            clr_change: None,
            alpha: None,
        }
    }

    /// The operators and height of `images` as runs, one a line, the first
    /// line's top at y 0.
    fn draw_pictures(images: &[crate::model::EmbeddedImage]) -> (String, f32) {
        let run = crate::model::Run::default();
        let lines: Vec<TextLine> = images
            .iter()
            .map(|image| TextLine {
                chunks: vec![WordChunk::image(
                    "Im1",
                    &run,
                    0.0,
                    image,
                    None,
                    String::new(),
                )],
                ..TextLine::default()
            })
            .collect();
        (
            draw_lines(&lines, 0.0),
            super::super::layout::lines_height(&lines, 12.65, ARIAL_11),
        )
    }

    /// 11pt Arial: the first baseline 10pt below the line top.
    const ARIAL_11: (f32, f32) = (10.0, 0.0);

    /// The operators of `lines` at `left` on a Letter page.
    fn draw_lines(lines: &[TextLine], left: f32) -> String {
        let mut content = Content::new();
        render_paragraph_lines(
            &mut content,
            lines,
            &Alignment::Left,
            left,
            0.0,
            400.0,
            -10.0,
            12.65,
            ARIAL_11,
            lines.len(),
            &mut Vec::new(),
            0.0,
            &HashMap::new(),
            &mut Vec::new(),
            &mut ChangeBars::default(),
            RenderOpts {
                page_width: 612.0,
                ..RenderOpts::default()
            },
        );
        String::from_utf8(content.finish().to_vec()).unwrap()
    }

    /// picture-connector-outline-compound's rows: Word draws the 50pt pictures
    /// 1.5 and 4pt below their line tops, and gives the lines 53 and 58pt.
    #[test]
    fn inline_picture_sits_inside_its_effect_extent() {
        let (ops, height) = draw_pictures(&[picture(1.5), picture(4.0)]);
        assert_eq!(height, 111.0);
        assert!(ops.contains("80 0 0 50 0 -51.5 cm"), "{ops}");
        assert!(ops.contains("80 0 0 50 0 -107 cm"), "{ops}");
    }

    /// Where a run picture's centre is drawn, below and right of its line's
    /// top left corner, and the line's height. `effect` is (l, t, r, b).
    fn turned_picture(size: (f32, f32), deg: f32, effect: [f32; 4]) -> (f32, f32, f32) {
        let [l, t, r, b] = effect;
        let (ops, height) = draw_pictures(&[crate::model::EmbeddedImage {
            display_width: size.0,
            display_height: size.1,
            trimmed_width: l + r,
            effect_left: l,
            layout_extra_top: t,
            layout_extra_height: t + b,
            rotation_deg: deg,
            ..picture(0.0)
        }]);
        let mut matrices = ops.lines().filter_map(|l| l.strip_suffix(" cm")).map(|l| {
            let n: Vec<f32> = l.split(' ').map(|v| v.parse().unwrap()).collect();
            n
        });
        let (turn, place) = (matrices.next().unwrap(), matrices.next().unwrap());
        let (x, y) = (place[4] + place[0] / 2.0, place[5] + place[3] / 2.0);
        (
            turn[0] * x + turn[2] * y + turn[4],
            -(turn[1] * x + turn[3] * y + turn[5]),
            height,
        )
    }

    /// Word's export of a corpus document with two turned inline pictures at
    /// the 72pt margins: centres at (243.72, 253.20) and, 1.07pt of line
    /// spacing below the 244.5pt end of the line above, (274.50, 390.31); the
    /// row under the first starts at 436.06.
    #[test]
    fn a_turned_pictures_effect_extent_counts_once() {
        let close = |a: (f32, f32, f32), b: (f32, f32, f32)| {
            assert!(
                (a.0 - b.0).abs() < 0.1 && (a.1 - b.1).abs() < 0.1 && (a.2 - b.2).abs() < 0.1,
                "{a:?} {b:?}"
            );
        };
        // Past 45° the frame lies across: 146.45 wide and 352.5 high.
        close(
            turned_picture((352.5, 146.45), 48.906, [98.525, 4.975, 98.525, 5.525]),
            (171.72, 181.20, 363.0),
        );
        close(
            turned_picture((363.0, 193.5), 163.361, [21.0, 48.0, 19.5, 48.0]),
            (202.50, 144.75, 289.5),
        );
    }

    /// Calibri's post table; Word online probe values (`thick_underline`).
    fn calibri() -> FontEntry {
        FontEntry {
            underline: Some((232.0 / 2048.0, 134.0 / 2048.0, 550.0 / 2048.0)),
            ..FontEntry::stub()
        }
    }

    #[test]
    fn thick_and_wave_underlines_follow_word() {
        let e = calibri();
        // (top offset, thickness): 11pt 0.75/1.5, 22pt 1.25/2.0, 30pt 1.75/2.75.
        assert_eq!(thick_underline(&e, 11.0), Some((0.75, 1.5)));
        assert_eq!(thick_underline(&e, 22.0), Some((1.25, 2.0)));
        assert_eq!(thick_underline(&e, 30.0), Some((1.75, 2.75)));
        // Wave bands: 11pt 0.75 tall from 0.75 down, 30pt 1.5 from 1.75.
        assert_eq!(wave_bands(&e, 11.0, UnderlineStyle::Wave), [(0.75, 0.75)]);
        assert_eq!(wave_bands(&e, 30.0, UnderlineStyle::Wave), [(1.75, 1.5)]);
        assert_eq!(
            wave_bands(&e, 30.0, UnderlineStyle::WavyDouble),
            [(1.75, 0.5), (2.75, 0.5)]
        );
    }

    #[test]
    fn dash_patterns_start_on_and_cut_the_last_dash() {
        // Word online, dotted under 4.25pt: dots at 0 and 3, the second cut.
        let dotted = UnderlineStyle::Dotted.dashes().unwrap();
        assert_eq!(
            dash_segments(10.0, 4.25, dotted),
            [(10.0, 1.5), (13.0, 1.25)]
        );
        // dotDash: a 3pt dash, a 1pt gap, a 1pt dot, a 1pt gap.
        let dot_dash = UnderlineStyle::DotDash.dashes().unwrap();
        assert_eq!(
            dash_segments(0.0, 7.0, dot_dash),
            [(0.0, 3.0), (4.0, 1.0), (6.0, 1.0)]
        );
        let heavy = UnderlineStyle::parse("dashLongHeavy");
        assert!(heavy.heavy() && heavy.dashes() == UnderlineStyle::DashLong.dashes());
        assert_eq!(
            UnderlineStyle::parse("wavyDouble").wave(),
            Some((0.25, true))
        );
    }

    /// The drawn x of each chunk's glyphs, from a 72pt margin on a Letter page,
    /// with `stretch` on every space.
    fn grid_starts(chunks: Vec<WordChunk>, stretch: f32) -> Vec<Vec<f32>> {
        let entry = FontEntry::stub();
        let entries = FastMap::from_iter([("F1", &entry)]);
        let line = TextLine {
            chunks,
            ..TextLine::default()
        };
        let gaps = spaces_before_each(&line.chunks);
        let x = |i: usize, c: &WordChunk| 72.0 + c.x_offset + gaps[i] as f32 * stretch;
        let grid = device_grid(&line, &entries, &x, &|_, _| None, (72.0, 72.0), 72.0, 612.0);
        (0..line.chunks.len())
            .map(|i| grid.get(i).unwrap_or_default().to_vec())
            .collect()
    }

    fn word(text: &str, x_offset: f32) -> WordChunk {
        let entry = FontEntry::stub();
        let mut chunk = WordChunk {
            text: text.into(),
            ..WordChunk::blank("F1".into(), 10.0, x_offset, 0.0)
        };
        chunk.width = glyph_advances(&chunk, &entry).map(|(a, _)| a).sum();
        chunk
    }

    #[test]
    fn a_right_to_left_lines_grid_counts_from_its_right_end() {
        // A right-to-left word, a space and a left-to-right one, 25pt of 20 px
        // glyphs ending at a 540pt margin on a Letter page: the last glyph
        // ends on pixel 2161, the left-to-right word starts a text matrix,
        // and the right-to-left word's letters come last one first.
        let entry = FontEntry::stub();
        let entries = FastMap::from_iter([("F1", &entry)]);
        let mut rtl = word("ab", 0.0);
        rtl.rtl_glyphs = true;
        let line = TextLine {
            // Not in their order on the line, as after a mirrored tab stop.
            chunks: vec![word("cd", 15.0), rtl],
            rtl_paragraph: true,
            ..TextLine::default()
        };
        let x = |_: usize, c: &WordChunk| 515.0 + c.x_offset;
        let device_x = |x: f32| rtl_device_x(x, (540.0, 540.0));
        let grid = rtl_device_grid(&line, &entries, &x, &device_x, 612.0);
        let close = |xs: &[f32], at: [f32; 2]| {
            assert!(
                xs.iter().zip(at).all(|(x, at)| (x - at).abs() < 1e-3),
                "{xs:?}"
            );
        };
        close(grid.get(1).unwrap(), [515.45, 520.45]);
        close(grid.get(0).unwrap(), [530.475, 535.475]);
        // A mark in the right-to-left run takes its words off the grid; the
        // left-to-right word, a text matrix of its own, stays on it.
        let mut marked = word("a\u{64b}b", 0.0);
        marked.rtl_glyphs = true;
        let x = |_: usize, c: &WordChunk| 540.0 - 15.0 - marked.width + c.x_offset;
        let line = TextLine {
            chunks: vec![word("cd", marked.width + 5.0), marked.clone()],
            rtl_paragraph: true,
            ..TextLine::default()
        };
        let grid = rtl_device_grid(&line, &entries, &x, &device_x, 612.0);
        assert!(grid.get(1).is_none());
        close(grid.get(0).unwrap(), [530.475, 535.475]);
    }

    #[test]
    fn underlined_and_repeated_spaces_stay_on_the_lines_grid() {
        let space = FontEntry::stub().space_width(10.0);
        let a = word("ab", 0.0);
        let end = a.width;
        for stretch in [0.0, 1.3, -0.4] {
            let plain = grid_starts(vec![a.clone(), word("cd", end + space)], stretch);
            let bridge = WordChunk {
                word_space_bridge: true,
                ..WordChunk::blank("F1".into(), 10.0, end, space)
            };
            let underlined = grid_starts(vec![a.clone(), bridge, word("cd", end + space)], stretch);
            assert_eq!(plain[1], underlined[2], "{stretch}");
        }
        // Two typed spaces, each stretched: rounded one by one, not as a pair.
        let mut second = word("cd", end + 2.0 * space);
        second.preceding_spaces = 2;
        let two = grid_starts(vec![a.clone(), second], 1.3);
        let px = |v: f32| (v * 4.0).round();
        let word_px = px(two[0][1] - 72.025) + px(a.width / 2.0);
        assert_eq!(
            px(two[1][0] - 72.025),
            word_px + 2.0 * (px(space) + px(1.3))
        );
    }

    #[test]
    fn a_note_mark_starts_at_its_exact_place() {
        // Ten 5.03pt letters: 200 px on the grid, 201.2 exactly.
        let before = WordChunk {
            char_spacing: 0.03,
            width: 50.3,
            ..word("abcdefghij", 0.0)
        };
        let mark = |note| WordChunk {
            footnote_id: note,
            ..word("1", 50.3)
        };
        let start = |note| grid_starts(vec![before.clone(), mark(note)], 0.0)[1][0];
        assert!(start(None) < start(Some(1)));
        assert_eq!(start(Some(1)), writer_text_x(quarter_pt(122.3), 612.0));
    }

    #[test]
    fn east_asian_text_keeps_the_grid_past_a_latin_gap() {
        // The 2.5pt Word leaves between the scripts widens the glyph before
        // it: the chunk after goes on in whole pixels from there.
        let latin = word("ab", 0.0);
        let end = latin.width;
        let xs = grid_starts(vec![latin, word("国国", end + 2.5)], 0.0);
        let step = xs[1][0] - xs[0][1] - (xs[0][1] - xs[0][0]);
        assert!((step - 2.5).abs() < 0.13, "{xs:?}");
        // As wide a gap between Latin words is no such gap: a new start.
        let xs = grid_starts(vec![word("ab", 0.0), word("cd", end + 2.6)], 0.0);
        assert_eq!(xs[1][0], writer_text_x(quarter_pt(72.0 + end + 2.6), 612.0));
    }

    /// `x` is where a text matrix starts on a Letter page.
    fn on_grid(x: f32) -> bool {
        let device = quarter_pt(x * 611.75 / 612.0);
        (writer_text_x(device, 612.0) - x).abs() < 1e-3
    }

    #[test]
    fn a_dash_is_a_text_matrix_of_its_own() {
        let far = 400.0;
        let xs = &grid_starts(vec![word("a", 0.0), word("ab--cd", far)], 0.0)[1];
        // The first dash and the letter after the last start on the grid; the
        // second dash follows the first.
        assert!(on_grid(xs[0]) && on_grid(xs[2]) && on_grid(xs[4]), "{xs:?}");
        assert!(is_dash('\u{2013}') && !is_dash('\u{2011}'));
    }

    #[test]
    fn a_text_matrix_holds_125_glyphs() {
        // 124 letters, a space and 9 letters: the space is the 125th glyph.
        let long = word(&"i".repeat(124), 0.0);
        let space = FontEntry::stub().space_width(10.0);
        let next = word("iiiiiiiii", long.width + space);
        let xs = &grid_starts(vec![long, next], 0.0)[1];
        assert!(on_grid(xs[0]), "{xs:?}");
        // One long word: its 126th letter starts over, stretched from its
        // own place and not from the line's start.
        let xs = &grid_starts(vec![word(&"i".repeat(130), 0.0)], 0.0)[0];
        assert!(on_grid(xs[125]), "{xs:?}");
        assert!(xs[125] - xs[124] > xs[124] - xs[123] + 0.1, "{xs:?}");
    }

    #[test]
    fn text_after_a_no_break_space_starts_a_text_matrix() {
        let glued = &grid_starts(vec![word("a", 0.0), word("abcdefgh\u{a0}ij", 400.0)], 0.0)[1];
        let plain = &grid_starts(vec![word("a", 0.0), word("abcdefgh.ij", 400.0)], 0.0)[1];
        assert!(on_grid(glued[9]), "{glued:?}");
        assert!(!on_grid(plain[9]), "{plain:?}");
    }

    #[test]
    fn equation_glyphs_start_on_device_pixels() {
        let glyph = |x: f32| crate::math::MathItem::Glyph {
            gid: 1,
            ch: 'a',
            x,
            y: 0.0,
            size: 12.0,
            color: None,
        };
        let mut zone = crate::math::MathBox::default();
        zone.items = vec![glyph(0.0), glyph(8.98)];
        let line = TextLine {
            chunks: vec![WordChunk {
                text: "ab".into(),
                math: Some(Arc::new(zone)),
                ..WordChunk::blank("F1".into(), 12.0, 0.0, 15.0)
            }],
            ..TextLine::default()
        };
        let ops = draw_lines(&[line], 100.1);
        // 100.1 -> 400 px, 109.08 -> 436 px, then the writer's stretch.
        assert!(ops.contains("100.05 -10 Tm"), "{ops}");
        assert!(ops.contains("109.05 -10 Tm"), "{ops}");
    }

    #[test]
    fn tab_stops_round_from_the_column_edge() {
        // leading-tab-*: a 109.75pt text at a 431.25pt right stop starts
        // 288 + 1725 - 439 px in, at a 250.9pt centre stop 288 + 1004 - 219.
        for (stop, before, alignment, px) in [
            (431.25, 109.7, TabAlignment::Right, 1574.0),
            (250.9, 109.7 / 2.0, TabAlignment::Center, 1073.0),
        ] {
            let chunk = WordChunk {
                aligned_tab: Some((stop, alignment)),
                ..word("ab", stop - before)
            };
            let xs = grid_starts(vec![chunk], 0.0);
            assert_eq!(xs[0][0], writer_text_x(px / 4.0, 612.0));
        }
    }

    #[test]
    fn tj_run_moves_each_chunk_to_its_start_and_joins_text() {
        let mut run = TjRun::default();
        run.start(72.0, 700.0);
        run.advance_to(0.0, 12.0);
        run.show(900.0, |b| b.extend(b"ab"));
        run.show(250.0, |b| b.extend(b" "));
        // The next word starts 1500.44 thousandths in: 350.4 right of the pen.
        run.advance_to(1500.44, 12.0);
        run.show(500.0, |b| b.extend(b"c"));
        assert!((run.pen - 2000.4).abs() < 1e-3);
        assert!(run.continues(700.0) && !run.continues(690.0));
        let mut content = Content::new();
        run.flush(&mut content);
        assert_eq!(content.finish().as_slice(), b"[(ab )-350.4(c)] TJ");
        assert!(run.items.is_empty());
    }
}
