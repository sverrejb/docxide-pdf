//! Line boxes: heights, ascents and baselines from a line's runs, document grid snapping.

use std::collections::HashMap;

use crate::fast_hash::FastMap;
use crate::fonts::{FontEntry, font_key_buf};
use crate::model::{LineSpacing, Paragraph, Run, TextAlignment};

use super::layout::{TextLine, WordChunk, effective_font_size, is_break_space, math_box};
use super::line_render::quarter_pt;

/// The faces registered for glyphs the document's own fonts lack
/// (`fonts::GLYPH_FALLBACK`), in the font map's order.
pub(super) fn glyph_fallbacks(fonts: &HashMap<String, FontEntry>) -> Vec<&FontEntry> {
    fonts
        .iter()
        .filter(|(key, _)| key.starts_with(super::fonts::GLYPH_FALLBACK))
        .map(|(_, e)| e)
        .collect()
}

/// Word sizes each line by the runs on that line, not the paragraph's tallest
/// run: russian_sports_ranking_decree's 20pt "ГЛАВА" followed by `w:br` lines
/// of 14pt steps 17.25 then 16.0 in Word, not 23.0 twice. Lines that come out
/// at the paragraph pitch keep it; whitespace and picture chunks do not size a
/// line, and text-less lines (breaks) keep their own handling.
pub(super) fn size_lines_by_own_runs(
    lines: &mut [TextLine],
    fonts: &HashMap<String, FontEntry>,
    line_spacing: LineSpacing,
    para_pitch: f32,
    para_ascent: f32,
    ascent_scale: f32,
    alignment: TextAlignment,
) {
    let top_aligned = alignment == TextAlignment::Top;
    let by_pdf_name = super::fonts::by_pdf_name(fonts);
    let fallbacks = glyph_fallbacks(fonts);
    for line in lines.iter_mut() {
        if !line.leading_space_wrap && !line.leading_tab_wrap {
            align_line(
                line,
                &by_pdf_name,
                alignment,
                line_spacing,
                (para_pitch, para_ascent),
                None,
            );
        }
        if top_aligned {
            for c in line
                .chunks
                .iter_mut()
                .filter(|c| c.math.is_none() && c.inline_image_name.is_none() && c.raise != 0.0)
            {
                let drop = by_pdf_name
                    .get(c.pdf_font.as_str())
                    .map_or((-c.raise).max(0.0), |e| {
                        top_aligned_drop(e, c.line_font_size, c.raise)
                    });
                c.y_offset -= c.raise + (quarter_pt(drop) - 0.25).max(0.0);
                c.raise = -drop;
            }
        }
        if line.leading_space_wrap || line.leading_tab_wrap {
            if let Some(fs) = line.break_font_size {
                line.pitch = Some(super::resolve_line_h(line_spacing, fs, line.break_lhr));
            }
            continue;
        }
        if line.chunks.iter().any(|c| c.inline_image_name.is_some()) {
            continue;
        }
        // The line spans the highest top and the lowest bottom of its runs,
        // which can come from different runs: case8's 16pt pixel font has
        // almost no descent, so the 12pt Arial beside it sets the bottom.
        // Math faces never size a line (their operator metrics are huge).
        let (mut ascent, mut below, mut sized) = (0.0f32, 0.0f32, false);
        let mut unraised_below = 0.0f32;
        let mut single = 0.0f32;
        for mb in line.chunks.iter().filter_map(|c| c.math.as_ref()) {
            ascent = ascent.max(mb.line_ascent);
            below = below.max(mb.line_descent);
            unraised_below = unraised_below.max(mb.line_descent);
            single = single.max(mb.line_ascent + mb.line_descent);
            sized = true;
        }
        for c in line.chunks.iter().filter(|c| {
            c.math.is_none() && (c.form_field || c.advance.is_some() || !c.text.trim().is_empty())
        }) {
            let Some(entry) = by_pdf_name.get(c.pdf_font.as_str()) else {
                continue;
            };
            let (lhr, ar) = chunk_line_ratios(c, entry, &fallbacks);
            // Word makes room for a run border's box around the glyphs
            // (run-borders: 12pt Calibri in a 1.44pt border steps
            // (14.65 + 2 × 1.44) × 1.079 = 18.96).
            let pad = c.border.as_ref().map_or(0.0, |b| b.width_pt + b.space_pt);
            // A raised or lowered run keeps the line's box: lithuanian_excise's
            // subscript "CO2" lines step like the lines around them.
            // Small caps' 80% letters and raised/lowered runs keep the run's
            // own size: italian_project_proposal's small-caps cell lines step
            // 14.64 like full-size ones.
            // Position shifts both edges. A wholly raised line can lose its
            // descent before growing taller; an unshifted run alongside it
            // retains that descent. Do not stretch both sides independently.
            let ruby_top = c.ruby.as_ref().map_or(0.0, |r| r.raise + r.font_size * ar);
            ascent = ascent.max(ruby_top);
            single = single.max(
                c.line_font_size * lhr + 2.0 * pad + (ruby_top - c.line_font_size * ar).max(0.0),
            );
            if top_aligned {
                ascent = ascent.max(c.line_font_size * ar + pad);
                below = below.max(c.line_font_size * (lhr - ar).max(0.0) + pad - c.raise);
            } else {
                ascent = ascent.max((c.line_font_size * ar + pad + c.raise).max(0.0));
                below =
                    below.max((c.line_font_size * (lhr - ar).max(0.0) + pad - c.raise).max(0.0));
                unraised_below = unraised_below.max(c.line_font_size * (lhr - ar).max(0.0) + pad);
            }
            sized = true;
        }
        if !sized {
            continue;
        }
        let (above_extra, below_extra) = math_line_stretch(line, ascent, below, line_spacing);
        // A multiple adds (or takes) its leading once, as much as the tallest
        // run's own single line would get: the highest ascent and the deepest
        // descent can come from different runs (Word for Mac probes: 12pt
        // Verdana beside 12pt Courier New steps 15.67 at single, 14.21 at 0.9,
        // 17.86 at 1.15 and 30.25 at 2 lines; 15.67 + (m − 1) × 14.58).
        let natural = match line_spacing {
            LineSpacing::Auto(m) => ascent + below + (m - 1.0) * single,
            _ => super::helpers::resolve_line_h(line_spacing, 1.0, Some(ascent + below)),
        };
        let pitch = natural + above_extra + below_extra;
        // A line an at-least minimum sets stands on its foot: raised or
        // lowered text moves its baseline by the descent it changes, so a
        // wholly raised line's glyphs stay put and a raised run beside plain
        // text rises (Word examples, 10pt Arial under 40pt, ±1pt).
        let min_sets_line = matches!(line_spacing, LineSpacing::AtLeast(_))
            && !top_aligned
            && (pitch - para_pitch).abs() <= 0.01
            && ascent + below + above_extra + below_extra < pitch - 0.01;
        if min_sets_line {
            if (unraised_below - below).abs() > 0.01 {
                line.pitch = Some(pitch);
                line.ascent_shift = unraised_below - below;
            }
        } else if (pitch - para_pitch).abs() > 0.01
            || (line.chunks.iter().any(|c| c.raise != 0.0) && (ascent - para_ascent).abs() > 0.01)
        {
            line.pitch = Some(pitch);
            line.ascent_shift = (ascent - para_ascent) * ascent_scale + above_extra;
            line.text_box = matches!(line_spacing, LineSpacing::Auto(m) if m > 1.0)
                .then_some(ascent + below + above_extra + below_extra);
        }
    }
}

/// A text chunk's (line_h_ratio, ascender_ratio) as it sizes its line.
fn chunk_line_ratios(c: &WordChunk, entry: &FontEntry, fallbacks: &[&FontEntry]) -> (f32, f32) {
    let own = own_line_ratios(entry, &c.text);
    // A form check box's ☐ is a placeholder: it is drawn as a square.
    if c.checkbox.is_some() {
        own
    } else {
        with_fallback_faces(own, entry, &c.text, fallbacks)
    }
}

fn own_line_ratios(entry: &FontEntry, text: &str) -> (f32, f32) {
    let (lhr, ar) = run_line_metrics(entry, text);
    (lhr.unwrap_or(1.2), ar.unwrap_or(0.75))
}

/// The single-spaced box (ascent, descent) `fs`-point text with these
/// (line_h_ratio, ascender_ratio) fills around its baseline.
fn ratio_box(fs: f32, (lhr, ar): (f32, f32)) -> (f32, f32) {
    (fs * ar, fs * (lhr - ar).max(0.0))
}

/// `fs`-point `text` in `entry` as its single-spaced box (ascent, descent),
/// grown by the fallback faces drawing characters `entry` lacks.
pub(super) fn text_box(
    entry: &FontEntry,
    text: &str,
    fs: f32,
    fallbacks: &[&FontEntry],
) -> (f32, f32) {
    let ratios = with_fallback_faces(own_line_ratios(entry, text), entry, text, fallbacks);
    ratio_box(fs, ratios)
}

/// A line's single-spaced box as (ascent, descent) around its baseline: the
/// highest ascent and the deepest descent of its text runs, before a multiple
/// or an at-least minimum adds leading (see `size_lines_by_own_runs`). None
/// for a line without text.
pub(super) fn line_text_box(
    line: &TextLine,
    by_pdf_name: &FastMap<&str, &FontEntry>,
    fallbacks: &[&FontEntry],
) -> Option<(f32, f32)> {
    line.chunks
        .iter()
        .filter(|c| c.math.is_none() && (c.form_field || !c.text.trim().is_empty()))
        .filter_map(|c| {
            let entry = by_pdf_name.get(c.pdf_font.as_str())?;
            let (above, below) =
                ratio_box(c.line_font_size, chunk_line_ratios(c, entry, fallbacks));
            Some(((above + c.raise).max(0.0), (below - c.raise).max(0.0)))
        })
        .reduce(|(a, d), (a2, d2)| (a.max(a2), d.max(d2)))
}

/// `align_line` for every line of an exact-spaced or grid-snapped paragraph,
/// which `size_lines_by_own_runs` leaves alone. `grid` is the line grid's
/// pitch and the paragraph's first-baseline offset on it.
pub(super) fn align_lines(
    lines: &mut [TextLine],
    fonts: &HashMap<String, FontEntry>,
    alignment: TextAlignment,
    line_spacing: LineSpacing,
    (para_pitch, para_ascent): (f32, f32),
    grid: Option<(f32, f32)>,
) {
    let by_pdf_name = super::fonts::by_pdf_name(fonts);
    for line in lines {
        align_line(
            line,
            &by_pdf_name,
            alignment,
            line_spacing,
            (para_pitch, para_ascent),
            grid,
        );
    }
}

/// Where `w:textAlignment` puts a chunk: how far its baseline (a picture's
/// bottom) sits below the line it aligns on, and how far it reaches above
/// and below that line.
#[derive(Clone, Copy)]
struct Placed {
    down: f32,
    above: f32,
    below: f32,
}

/// A text chunk's metrics for `w:textAlignment`: (ascent with the line gap,
/// descent, line height, gap above the glyphs, gap below them). An East
/// Asian face's gaps are half its 1.3× leading each; a Latin face has none
/// below.
fn align_metrics(c: &WordChunk, by_pdf_name: &FastMap<&str, &FontEntry>) -> Option<[f32; 5]> {
    if c.math.is_some() || c.inline_image_name.is_some() {
        return None;
    }
    let e = by_pdf_name.get(c.pdf_font.as_str())?;
    let (lhr, ar) = run_line_metrics(e, &c.text);
    let (lhr, ar) = (lhr?, ar?);
    let fs = c.line_font_size;
    let (gap, gap_below) = if east_asian_leading(e, &c.text) {
        (lhr * 0.3 / 2.6, lhr * 0.3 / 2.6)
    } else {
        (e.leading_ratio.unwrap_or(0.0), 0.0)
    };
    Some([
        fs * ar,
        fs * (lhr - ar).max(0.0),
        fs * lhr,
        fs * gap,
        fs * gap_below,
    ])
}

/// Word lines up a line's runs and pictures on one line per
/// `w:textAlignment` (Word online probes, issue #164 and its follow-up:
/// 12-60pt pictures beside 12-40pt Times New Roman, Arial, Calibri, Courier
/// New and SimSun, mixed text sizes, single, double, 1.5, exact 15-60pt and
/// at-least 40pt spacing, with and without a 312-twip line grid; all within
/// 0.3pt):
/// - top: glyph tops (the ascent below the line gap) and picture tops; the
///   largest gap stays above;
/// - bottom: half a run's descent below its baseline, and picture bottoms;
/// - center: middles. The tallest sets it (a picture's own; a text run's
///   glyph box, its line gap left out) and the others centre on it, text by
///   its line box (glyph box and the gap above it);
/// - baseline: baselines and picture bottoms.
///
/// A picture line spans the furthest reach above and below that line, which
/// sits where the baseline would under exact spacing (0.8 × the height). A
/// multiple adds the text's extra leading below; an at-least minimum adds
/// its slack above, under bottom alignment below. On a line grid the line
/// takes the whole cells it needs (`grid_cells`) with its content
/// centred in them, whatever the alignment. Lines without a picture keep
/// their box; only the shorter runs move.
fn align_line(
    line: &mut TextLine,
    by_pdf_name: &FastMap<&str, &FontEntry>,
    alignment: TextAlignment,
    line_spacing: LineSpacing,
    (para_pitch, para_ascent): (f32, f32),
    grid: Option<(f32, f32)>,
) {
    // ponytail: a math zone keeps its baseline; probe one beside a picture first.
    if (alignment == TextAlignment::Auto && grid.is_none())
        || line.chunks.iter().any(|c| c.math.is_some())
    {
        return;
    }
    let picture_h = line_max_image_h(line);
    let exact = matches!(line_spacing, LineSpacing::Exact(_));
    let glyphs = || {
        line.chunks
            .iter()
            .filter(|c| !c.text.trim().is_empty())
            .filter_map(|c| align_metrics(c, by_pdf_name))
    };
    // A text run's glyph-box middle above its baseline.
    let glyph_mid =
        |[asc, _, lh, gap, gap_below]: [f32; 5]| asc - lh / 2.0 - (gap - gap_below) / 2.0;
    let tallest = glyphs().max_by(|a, b| a[2].total_cmp(&b[2]));
    let tallest_half = tallest.map_or(0.0, |m| m[2] / 2.0);
    let text_led = tallest_half > picture_h / 2.0;
    let placed = |m: [f32; 5]| {
        let [asc, desc, lh, gap, _] = m;
        match alignment {
            TextAlignment::Top => Placed {
                down: asc - gap,
                above: gap,
                below: asc - gap + desc,
            },
            TextAlignment::Bottom => Placed {
                down: -desc / 2.0,
                above: asc + desc / 2.0,
                below: desc / 2.0,
            },
            TextAlignment::Center => {
                // Runs as tall as the tallest share its baseline (Times New
                // Roman, Arial and SimSun 12pt, bold beside regular); a taller
                // face moves the others (Verdana 12pt lifts Times New Roman 0.5pt).
                let leads = text_led && tallest_half - lh / 2.0 <= 0.025;
                Placed {
                    down: match tallest {
                        Some(t) if leads => glyph_mid(t),
                        _ => asc - lh / 2.0,
                    },
                    above: lh / 2.0,
                    below: lh / 2.0,
                }
            }
            TextAlignment::Auto => Placed {
                down: 0.0,
                above: asc,
                below: desc,
            },
        }
    };
    let picture = |h: f32| match alignment {
        TextAlignment::Top => Placed {
            down: h,
            above: 0.0,
            below: h,
        },
        TextAlignment::Center => Placed {
            down: h / 2.0,
            above: h / 2.0,
            below: h / 2.0,
        },
        _ => Placed {
            down: 0.0,
            above: h,
            below: 0.0,
        },
    };
    let laid_out = picture_h > 0.0
        && match alignment {
            TextAlignment::Top | TextAlignment::Bottom => true,
            TextAlignment::Center => !text_led || exact,
            TextAlignment::Auto => glyphs().all(|m| m[0] < picture_h),
        };
    if !laid_out {
        // Text keeps its line: the shorter runs move onto the line the tallest
        // sets, as do pictures beside text-led centred lines.
        // The run that sets the line: the tallest under center, else the
        // highest ascent.
        let key = if alignment == TextAlignment::Center {
            2
        } else {
            0
        };
        let lead = glyphs().max_by(|a, b| a[key].total_cmp(&b[key]));
        let Some(lead) = lead
            .filter(|_| alignment != TextAlignment::Auto)
            .map(placed)
        else {
            return;
        };
        for c in line.chunks.iter_mut() {
            if c.inline_image_name.is_some() {
                c.y_offset += lead.down - picture(c.inline_image_height).down;
            } else if let Some(m) = align_metrics(c, by_pdf_name) {
                c.y_offset += lead.down - placed(m).down;
            }
        }
        if picture_h > 0.0 {
            // The picture stays inside the text's box.
            line.ref_line = Some(para_ascent + line.ascent_shift);
        }
        return;
    }
    let (above, below) = glyphs()
        .map(placed)
        .chain(std::iter::once(picture(picture_h)))
        .fold((0.0f32, 0.0f32), |(a, b), p| {
            (a.max(p.above), b.max(p.below))
        });
    let natural = above + below;
    let (advance, at) = match (grid, line_spacing) {
        (Some((pitch, _)), ls) => {
            let cells = grid_cells(natural, pitch);
            let advance = match ls {
                LineSpacing::Auto(m) => cells.max(m * pitch),
                _ => cells,
            };
            (advance, (advance - natural) / 2.0 + above)
        }
        (None, LineSpacing::Auto(m)) => (natural + para_pitch * (1.0 - 1.0 / m), above),
        // The exact line's baseline already sits at 0.8 × its height.
        (None, LineSpacing::Exact(h)) => (h, para_ascent),
        (None, LineSpacing::AtLeast(h)) => {
            let slack = (h - natural).max(0.0);
            let above_slack = if alignment == TextAlignment::Bottom {
                0.0
            } else {
                slack
            };
            (natural + slack, above + above_slack)
        }
    };
    for c in line.chunks.iter_mut() {
        if c.inline_image_name.is_some() {
            c.y_offset -= picture(c.inline_image_height).down;
        } else if let Some(m) = align_metrics(c, by_pdf_name) {
            c.y_offset -= placed(m).down;
        }
    }
    line.pitch = Some(advance);
    // A grid paragraph's first baseline sits `first_baseline` down, not
    // `para_ascent` (`baseline_drop`).
    line.ref_line = Some(at + grid.map_or(0.0, |(_, first_baseline)| para_ascent - first_baseline));
    line.ascent_shift = 0.0;
}

/// A run's (line_h_ratio, ascender_ratio) grown to the box of every fallback
/// face drawing one of its characters: Word sizes the line by the highest
/// ascent and the deepest descent of all faces on it. A 14pt Arial line
/// holding ☑ (Segoe UI Symbol) steps 21.5pt at 1.15, not 18.5.
fn with_fallback_faces(
    (lhr, ar): (f32, f32),
    entry: &FontEntry,
    text: &str,
    fallbacks: &[&FontEntry],
) -> (f32, f32) {
    if entry.missing_chars.is_empty() {
        return (lhr, ar);
    }
    let (asc, desc) = text
        .chars()
        .filter(|c| entry.missing_chars.contains(c))
        .filter_map(|c| {
            let f = fallbacks
                .iter()
                .find(|f| f.char_to_gid.as_ref().is_some_and(|m| m.contains_key(&c)))?;
            // A rescued East Asian character brings its face's East Asian box
            // (corpus 150b0fad13: Chinese under Calibri steps by Microsoft
            // JhengHei's 1.3 × hhea line, online and Mac alike).
            if crate::docx::is_east_asian_char(c) {
                Some((f.ascender_ratio?, f.line_h_ratio?))
            } else {
                Some((f.plain_ascender_ratio?, f.plain_line_h_ratio?))
            }
        })
        .fold((ar, lhr - ar), |(a, d), (fa, fl)| {
            (a.max(fa), d.max(fl - fa))
        });
    (asc + desc, asc)
}

/// How far a run moved by `raise` sits, and stretches a
/// `w:textAlignment="top"` line, below. Word hangs the glyphs from the line
/// top there, so the external leading and one font unit sit under them and
/// absorb a drop first; a raised run stays put (Word for Mac probes: Arial,
/// Calibri and Times New Roman 11pt at position -8 to +2 draw 2pt lowered
/// Arial 1.64pt down, raised text where unraised text is). Probes (2026-10-22, online export) of Calibri, Arial
/// and Times New Roman at 11 and 24pt lowered 0.5-7pt: growth = drop −
/// leading, ≥ 0; Word for Mac probes 2026-11-06: one unit less again.
pub(super) fn top_aligned_drop(entry: &FontEntry, size: f32, raise: f32) -> f32 {
    (-raise - size * entry.drop_slack_ratio.unwrap_or(0.0)).max(0.0)
}

/// How far a line's math boxes reach past its text box (`ascent` above,
/// `below` under the baseline, before line spacing), added to the line
/// unscaled: ink above the ascent less the font's MathLeading, and ink below
/// the descent, stretch it (OpenType MATH `MathLeading`). Word probes at 12
/// and 24pt in Calibri and Arial, single and 1.5 spacing: an inline a/b line
/// grows 1.75-2.0pt above and 2.5-3.5pt below whatever the multiple.
fn math_line_stretch(line: &TextLine, ascent: f32, below: f32, ls: LineSpacing) -> (f32, f32) {
    if matches!(ls, LineSpacing::Exact(_)) {
        return (0.0, 0.0);
    }
    line.chunks
        .iter()
        .filter_map(|c| c.math.as_ref())
        .fold((0.0f32, 0.0f32), |(a, b), mb| {
            (
                a.max(mb.ascent + mb.leading - ascent),
                b.max(mb.descent - below),
            )
        })
}

/// True when a paragraph has no visible text (may still have phantom font-info runs).
pub(super) fn is_text_empty(runs: &[Run]) -> bool {
    runs.iter().all(|r| {
        r.vanish || (r.text.is_empty() && !r.is_tab && !r.is_line_break && r.inline_image.is_none())
    })
}

/// How far the line's tallest inline picture stands above the baseline: its
/// height, more or less the run's `w:position`.
pub(super) fn line_max_image_h(line: &TextLine) -> f32 {
    line_image_extents(line).0
}

/// `line_max_image_h` and how far the line's lowered pictures hang below
/// the baseline.
fn line_image_extents(line: &TextLine) -> (f32, f32) {
    line.chunks
        .iter()
        .filter(|c| c.inline_image_name.is_some())
        .fold((0.0f32, 0.0f32), |(above, below), c| {
            (
                above.max(c.inline_image_height + c.raise),
                below.max(-c.raise),
            )
        })
}

/// The tallest inline picture among `runs` above its baseline, wrap
/// distances included.
pub(super) fn runs_max_image_h(runs: &[Run]) -> f32 {
    runs.iter()
        .filter_map(|r| Some((r, r.shown_image()?)))
        .map(|(r, img)| img.display_height + img.layout_extra_height + r.position)
        .fold(0.0f32, f32::max)
}

/// A paragraph's text line box, for drawing its baselines on Word's grid.
#[derive(Clone, Copy)]
pub(super) struct LineGrid {
    /// PDF y of the page top, where the grid starts.
    pub page_height: f32,
    /// Line top to first baseline.
    pub ascent: f32,
    /// The text box: one line of the paragraph's font before line spacing
    /// adds leading to it (the whole line for exact and shrunk spacing).
    pub natural: f32,
    pub line_pitch: f32,
    pub text_ascent: f32,
    /// At-least spacing puts its leading above the text, multiples below.
    pub leading_above: bool,
    /// Lines snapped to the document grid: only the writer's stretch.
    pub snapped: bool,
    /// How far the section's vertical alignment moves the page body down.
    pub shift: f32,
    pub label_boost: f32,
    pub space_after: f32,
}

impl LineGrid {
    /// `text_h` is one line of the paragraph's font at single spacing.
    pub(super) fn new(
        page_height: f32,
        ascent: f32,
        ls: LineSpacing,
        line_h: f32,
        text_h: f32,
        text_ascent: f32,
        space_after: f32,
    ) -> Self {
        let natural = match ls {
            LineSpacing::Exact(_) => line_h,
            LineSpacing::Auto(m) if m < 1.0 => line_h,
            _ => text_h.min(line_h),
        };
        LineGrid {
            page_height,
            ascent,
            natural,
            line_pitch: line_h,
            text_ascent,
            leading_above: matches!(ls, LineSpacing::AtLeast(_)),
            snapped: false,
            shift: 0.0,
            label_boost: 0.0,
            space_after,
        }
    }

    /// The PDF y a line laid out with its baseline at `y` is drawn at. A
    /// picture taller than the text ascent rounds the baseline itself, a
    /// smaller one leaves the line to the text (Word for Mac probes: 1-45pt
    /// pictures in Arial 11 and Times New Roman 12 lines). Vertical alignment
    /// moves the line before Word rounds and stretches it; `y` and the result
    /// are before that move.
    pub(super) fn drawn_baseline(
        self,
        y: f32,
        line: Option<&TextLine>,
        first: bool,
        last: bool,
    ) -> f32 {
        let below_top = self.page_height + self.shift - y;
        let baseline = match line {
            _ if self.snapped => below_top,
            Some(l) if inline_image_line_extra(l, self.text_ascent) > 0.0 => {
                to_grid(below_top as f64) as f32
            }
            _ => {
                let boost = if first { self.label_boost } else { 0.0 };
                let ascent =
                    self.ascent - self.label_boost + boost + line.map_or(0.0, |l| l.ascent_shift);
                let advance = line.and_then(|l| l.pitch).unwrap_or(self.line_pitch);
                let natural = if let Some(text_box) = line.and_then(|l| l.text_box) {
                    text_box
                } else if !self.leading_above && self.line_pitch > 0.0 {
                    self.natural * advance / self.line_pitch
                } else if advance > self.line_pitch {
                    advance
                } else {
                    self.natural
                };
                let top = below_top - ascent;
                let after = if last && !self.leading_above && advance - natural <= 0.001 {
                    self.space_after.max(0.0)
                } else {
                    0.0
                };
                grid_baseline(
                    top,
                    ascent,
                    natural + boost,
                    advance + boost + after,
                    self.leading_above,
                )
            }
        };
        self.page_height + self.shift - writer_stretched(baseline, self.page_height)
    }
}

pub(super) fn baseline_drop(line: &TextLine, ascent: f32) -> f32 {
    match line.ref_line {
        Some(middle) => middle - ascent,
        None => line.ascent_shift + inline_image_line_extra(line, ascent),
    }
}

/// Where the first line's baseline is drawn, which its list label shares.
pub(super) fn first_drawn_baseline(
    first_baseline_y: f32,
    lines: &[TextLine],
    text_ascent: f32,
    grid: Option<LineGrid>,
    last: bool,
) -> f32 {
    let first = lines.first();
    let y = first_baseline_y - first.map_or(0.0, |l| baseline_drop(l, text_ascent));
    grid.map_or(y, |g| g.drawn_baseline(y, first, true, last))
}

fn to_grid(v: f64) -> f64 {
    (v * 4.0 + 0.5).floor() / 4.0
}

/// Where Word draws a baseline, in points below the page top. Word keeps
/// line tops exact but draws on a 288 dpi grid (0.25pt) from the page top:
/// the line's box runs from its rounded top to its rounded bottom (`advance`
/// below the top), the rounded leading comes off it and the text box gets
/// the rest. A text box rounded up keeps the rounded descent above its foot,
/// one rounded down loses half the difference above the baseline. A line box
/// a cell longer than its rounding keeps the baseline at its top, one a cell
/// shorter at its bottom. Leading below the text (multiples above single)
/// only ever lowers the baseline from its rounded ascent: the text box may
/// spill into it (Word for Mac probes, fixture line-grid: Arial, Times New
/// Roman, Calibri and Verdana 6-24pt at single, 0.9 to 2 lines, at-least and
/// exact spacing, top margins in twip steps).
fn grid_baseline(top: f32, ascent: f32, natural: f32, advance: f32, leading_above: bool) -> f32 {
    let r = to_grid;
    let (top, a, nat, adv) = (top as f64, ascent as f64, natural as f64, advance as f64);
    let lead = (adv - nat).max(0.0);
    let text_box = r(adv) - r(lead);
    if !leading_above && lead > 0.001 {
        return (r(top) + r(a + (text_box - nat).max(0.0))) as f32;
    }
    let a = if leading_above { a - lead } else { a };
    let o = r(lead)
        + if text_box >= nat {
            r(text_box - (nat - a))
        } else {
            r(a - (nat - text_box) / 2.0)
        };
    (r(top) + o).min(r(top + adv) - (r(adv) - o)) as f32
}

/// Where Word draws a rule whose `band` is centred on PDF `y`: the band's
/// top edge on the 0.25pt grid from `page_top`, then stretched like a
/// baseline, so a 0.75pt band's centre sits between grid lines
/// (alpharetta_school_governance_council's 0.5pt and paragraph-border-indents'
/// 0.75pt table and paragraph rules within 0.02pt). A zero band snaps the point.
pub(super) fn rule_on_grid(y: f32, page_top: f32, band: f32) -> f32 {
    let top_edge = to_grid((page_top - y - band / 2.0) as f64) as f32;
    page_top - writer_stretched(top_edge + band / 2.0, page_top)
}

/// Where Word draws a vertical rule of width `band` on the column boundary
/// `x` of a table laid out from `origin` (its page column, text box or host
/// cell), or the end of a horizontal one (`band` 0), stretched over the page
/// width (case193's column rules at 172.08 and 272.13 for grid lines at 172
/// and 272 on A4). Word puts the origin and the boundary's offset from it on
/// the 0.25pt grid apart and centres the band on that grid line, an odd
/// band's extra cell to the left; a horizontal rule ends on the line:
/// lithuanian_income_tax_committee's 0.75pt rule 5.4pt left of a 57.6pt
/// margin covers 51.5-52.25, not 51.75-52.5 as from rounding 52.2.
pub(super) fn rule_x_on_grid(
    x: f32,
    super::TableOrigin { x: origin, rtl }: super::TableOrigin,
    page_width: f32,
    band: f32,
) -> f32 {
    let cells = |v: f32| v as f64 * 4.0;
    // 1e-3 keeps float noise in a half cell or a whole band from rounding the wrong way.
    let on_grid = |v: f32| (cells(v) + 0.5 + 1e-3).floor();
    let edge = on_grid(origin) + on_grid(x - origin);
    let half = cells(band) / 2.0;
    // A right-to-left table has an odd band's extra cell on the right.
    let half_band = if rtl {
        (half + 1e-3).floor()
    } else {
        (half - 1e-3).ceil()
    };
    let left_edge = ((edge - half_band) / 4.0) as f32;
    writer_stretched(left_edge, page_width) + band / 2.0
}

/// How far below the page top Word's PDF writer puts a baseline or rule the
/// layout drew `y` below it: it stretches the page by one grid cell (0.25pt)
/// over its height, the page first rounded to the grid (A4's 841.9pt box is
/// 842), so a line 700pt down an A4 page lands 0.21pt lower (Word for Mac
/// probes, fixture line-grid: 1pt lines down pages 500-1000pt tall). Pictures
/// keep their place (case181's header pictures). It stretches x the same way
/// over the page width, from the left edge (probes at eight page widths,
/// 300-1584pt: lines and table rules within 0.03pt).
fn writer_stretched(y: f32, page_height: f32) -> f32 {
    let page = quarter_pt(page_height);
    if page <= 0.25 {
        return y;
    }
    y * page / (page - 0.25)
}

/// The PDF y of the device-grid line the writer stretched to `y`: where a
/// picture drawn on that baseline sits, since pictures keep their place.
pub(super) fn unstretched_y(y: f32, page_height: f32) -> f32 {
    let page = quarter_pt(page_height);
    if page <= 0.25 {
        return y;
    }
    page_height - quarter_pt((page_height - y) * (page - 0.25) / page)
}

/// Where the writer starts text whose device place is `x` points from the page's
/// left edge: stretched like a baseline, then set on steps of a tenth of a
/// device pixel (0.025pt), the next one from 0.44 of a step on. Over the
/// fixture references that places 97-98% of the text starts of A4, Letter and
/// the other widths alike (plain rounding: 90-97%); the rest are one step off,
/// within 2pt of where the step changes.
pub(super) fn writer_text_x(x: f32, page_width: f32) -> f32 {
    const STEP: f32 = 0.025;
    let stretch = writer_stretched(x, page_width) - x;
    x + (stretch / STEP + 0.56).floor() * STEP
}

/// Where a list label or line number laid out at `x` is drawn: on the device
/// grid, then as `writer_text_x`.
pub(super) fn drawn_text_x(x: f32, page_width: f32) -> f32 {
    writer_text_x(quarter_pt(x), page_width)
}

/// Where Word's device pen stands at `x` on a line of a right-to-left
/// (`w:bidi`) paragraph whose exact right end `end` it lays out at
/// `laid_out`. Word sets such a line from its right end in whole device
/// pixels and draws its text one pixel right of that place: in rtl-tab-stops,
/// rtl-tab-reorder and case220 (right margin on pixel 2160) every run at the
/// margin ends on pixel 2161 and one at a tab stop on 2016 ends on 2017, left-
/// to-right runs of those lines too; persian_thesis_defense_notice's margin
/// at 2093.2 px ends them on 2094, arabic_morocco_consumer_price_index's at
/// 2097.6 on 2099. Tab leaders and the lines of other paragraphs, Arabic or
/// not (arabic_rice_benefits_article), stay where they are laid out.
pub(super) fn rtl_device_x(x: f32, (end, laid_out): (f32, f32)) -> f32 {
    laid_out + 0.25 - quarter_pt(end - x)
}

/// How far an inline picture lowers its line's baseline. Word sits the picture on
/// the baseline, so a picture taller than the paragraph's text ascent pushes the
/// baseline down by the difference. `ascent` is the paragraph's baseline offset
/// (tallest run's ascent), the same figure the caller places the first baseline
/// with, so the picture top lands exactly on the line top.
pub(super) fn inline_image_line_extra(line: &TextLine, ascent: f32) -> f32 {
    (line_max_image_h(line) - ascent).max(0.0)
}

/// Height of one laid-out line: the paragraph pitch, or for a picture line the
/// picture plus the text descent. Word gives the picture line no line gap and no
/// spacing-multiplier leading (italian_evaluation_minutes p7: a 36pt signature in
/// 10pt Arial makes a 38.2pt line; english_town_council p1: 149pt logo with a 48pt
/// run makes 159pt, annotation #230).
pub(super) fn inline_line_advance(line: &TextLine, line_pitch: f32, metrics: (f32, f32)) -> f32 {
    line_own_advance(line, line_pitch, metrics) + line.gap_after
}

/// `inline_line_advance` without the line's `gap_after`.
pub(super) fn line_own_advance(
    line: &TextLine,
    line_pitch: f32,
    (ascent, descent): (f32, f32),
) -> f32 {
    let line_pitch = line.pitch.unwrap_or(line_pitch);
    // A lowered picture's foot is the line's descent when it hangs below
    // the text's (wa_building_regulations p27: the line after a picture
    // lowered 10pt in 10pt Times New Roman starts 10pt under its baseline).
    let (img_h, drop) = line_image_extents(line);
    let own = if (img_h > ascent || drop > descent) && line.ref_line.is_none() {
        line_pitch.max(img_h.max(ascent) + descent.max(drop))
    } else {
        line_pitch
    };
    own + line.advance_drop
}

/// Height of a laid-out paragraph: the sum of its line advances, one pitch when
/// it has no lines.
pub(super) fn lines_height(lines: &[TextLine], line_pitch: f32, metrics: (f32, f32)) -> f32 {
    if lines.is_empty() {
        line_pitch
    } else {
        lines
            .iter()
            .map(|l| inline_line_advance(l, line_pitch, metrics))
            .sum()
    }
}

/// winDescent as a fraction of the font size: the line-height ratio less the
/// ascender ratio (identity used throughout), 0.25 when the font is unknown.
pub(super) fn descender_ratio(lhr: Option<f32>, ar: Option<f32>) -> f32 {
    lhr.zip(ar).map_or(0.25, |(l, a)| (l - a).max(0.0))
}

/// Compute the effective font_size, line_h_ratio, and ascender_ratio for a set of runs
/// by picking the run that produces the tallest visual ascent (font_size * ascender_ratio).
/// A tab never raises its line (mandated_reporter: 12pt tabs between 11pt
/// footer text leave Word's footer baseline at the 11pt line), but sizes a
/// line of nothing else. A hidden run sizes nothing beside a shown one.
pub(super) fn tallest_run_metrics(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
) -> (f32, Option<f32>, Option<f32>) {
    let shown = || runs.iter().filter(|r| !r.vanish);
    tallest_by_ascent(shown().filter(|r| !r.is_tab), seen_fonts)
        .or_else(|| tallest_by_ascent(shown(), seen_fonts))
        .or_else(|| tallest_by_ascent(runs.iter(), seen_fonts))
        .unwrap_or((runs.first().map_or(12.0, |r| r.font_size), None, None))
}

/// (font_size, line_h_ratio, ascender_ratio) of the paragraph mark, None
/// when it has no size of its own.
pub(super) fn mark_metrics(
    para: &Paragraph,
    seen_fonts: &HashMap<String, FontEntry>,
) -> Option<(f32, Option<f32>, Option<f32>)> {
    let (fs, (lhr, ar)) = super::mark_font(para, para.paragraph_mark_font_size?, seen_fonts);
    Some((fs, lhr, ar))
}

/// `tallest_run_metrics` for a body paragraph, where a run of only spaces or
/// tabs sizes nothing; with nothing left the caller falls back to the mark.
pub(super) fn tallest_glyph_run_metrics(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
) -> (f32, Option<f32>, Option<f32>) {
    tallest_by_ascent(runs.iter().filter(|r| sizes_line(r)), seen_fonts).unwrap_or((
        runs.first().map_or(12.0, |r| r.font_size),
        None,
        None,
    ))
}

/// Distance from the top of an exact or at-least line box to its baseline, or
/// None for an ordinary line. An exact line puts its baseline 80% down the box
/// whatever the font (Word probes: Calibri, Times New Roman, Arial and Cambria
/// at 8-24pt; online export 2026-10-30, issue #139: KaiTi, SimSun, SimHei and
/// Microsoft YaHei at 12-24pt in 14-40pt boxes). An at-least box whose minimum
/// wins (online export: czech_census's 10pt lines under atLeast 12.05 start
/// 0.55pt lower) bottom-aligns at the glyphs' descent: line_h_ratio −
/// ascender_ratio, less the East Asian leading Word puts below normal lines.
pub(super) fn boxed_line_ascent(
    ls: LineSpacing,
    line_h: f32,
    font_size: f32,
    lhr: Option<f32>,
    ar: Option<f32>,
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
) -> Option<f32> {
    let min = match ls {
        LineSpacing::Exact(_) => return Some(line_h * 0.8),
        LineSpacing::AtLeast(min) => min,
        LineSpacing::Auto(_) => return None,
    };
    let (lhr, ar) = (lhr?, ar?);
    (lhr > ar && min > font_size * lhr).then(|| {
        let half_lead = tallest_glyph_run_half_leading(runs, seen_fonts);
        line_h - font_size * (lhr - ar - half_lead)
    })
}

/// Half the East Asian 1.3× leading, per em, of the tallest glyph run: the part
/// an exact or at-least box keeps below the glyphs (0 for other fonts).
pub(super) fn tallest_glyph_run_half_leading(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
) -> f32 {
    let mut best = (0.0f32, 0.0f32);
    let mut key_buf = String::new();
    for run in runs.iter().filter(|r| sizes_line(r) && !r.is_line_break) {
        let Some(entry) = seen_fonts.get(font_key_buf(run, &mut key_buf)) else {
            continue;
        };
        let (lhr, ar) = run_line_metrics(entry, &run.text);
        let ascent = run.font_size * ar.unwrap_or(0.75);
        if ascent > best.0 {
            let cjk_box = entry.east_asian && ar == entry.ascender_ratio;
            best = (
                ascent,
                if cjk_box {
                    lhr.unwrap_or(0.0) * 0.3 / 2.6
                } else {
                    0.0
                },
            );
        }
    }
    best.1
}

/// (font_size, line_h_ratio, ascender_ratio) of the run with the tallest ascent
/// (font_size × ascender ratio); None when no run has one.
fn tallest_by_ascent<'a>(
    runs: impl Iterator<Item = &'a Run>,
    seen_fonts: &HashMap<String, FontEntry>,
) -> Option<(f32, Option<f32>, Option<f32>)> {
    let mut best: Option<(f32, Option<f32>, Option<f32>)> = None;
    let mut best_ascent = 0.0f32;
    let mut key_buf = String::new();
    for run in runs {
        // Line-break runs only affect the empty line they create, not
        // the paragraph's overall line height.
        if run.is_line_break {
            continue;
        }
        let entry = seen_fonts.get(font_key_buf(run, &mut key_buf));
        let (lhr, ascender_ratio) = if let Some((_, mb)) = math_box(run, seen_fonts) {
            // A laid-out zone counts as text in the math font's hhea box
            // (`MathBox::line_ascent`); its taller ink is `math_line_stretch`'s.
            let fs = run.font_size.max(f32::EPSILON);
            (
                Some((mb.line_ascent + mb.line_descent) / fs),
                Some(mb.line_ascent / fs),
            )
        } else {
            entry.map_or((None, None), |e| run_line_metrics(e, &run.text))
        };
        let ascent = run.font_size * ascender_ratio.unwrap_or(0.75);
        if ascent > best_ascent {
            best_ascent = ascent;
            best = Some((run.font_size, lhr, ascender_ratio));
        }
    }
    best
}

/// Height below the picture on a picture line, for `inline_line_advance`: the
/// descent of the tallest run with visible glyphs, plus the extra leading that
/// multiple line spacing adds to the tallest non-picture run's font (Word puts
/// that leading above the *next* line; we carry it here). Beside one the picture
/// run's font size never counts. Word measured: 36pt signature beside 10pt Arial,
/// single spacing → +2.2 (italian_evaluation_minutes p7); 149pt logo after a
/// 14pt tab at 1.15 → +2.6 (english_town_council p1); 177pt picture after a run
/// of spaces at 1.5 → +7.6 (family_kinship p4); four 48pt chord diagrams alone
/// → +0 (old_blue_truck p1). A zero width space draws nothing and adds no
/// descent (textbox-oversized-inline-image: 50pt picture after U+200B at
/// 1.13 lines steps the same 51.6 as the picture alone).
pub(super) fn picture_line_bottom(
    runs: &[Run],
    para: &Paragraph,
    seen_fonts: &HashMap<String, FontEntry>,
    ls: LineSpacing,
    compat_mode: u32,
) -> f32 {
    let shown = || runs.iter().filter(|r| !r.vanish);
    let text_runs = || shown().filter(|r| r.inline_image.is_none());
    // With no text run the picture's own run sets the leading, font and
    // size, whatever the mark's (Word online probe 2026-12-27, compat 15,
    // 40pt pictures alone in header and body paragraphs, next line's top
    // below the picture: 12pt Times New Roman mark with a 12pt Calibri run
    // 7.3 at 1.5 lines and 29.4 at 3, with a 24pt Calibri run 14.6; 24pt
    // Times New Roman mark with a 12pt Calibri run 7.3; 12pt Calibri mark
    // with a 12pt Times New Roman run 7.0; nothing at single spacing).
    // Before compat 15 the leading is the mark's, after the last picture
    // line only (picture-mark-leading-mark22-line360-text0: 14pt picture
    // runs under an 11pt mark add half the 11pt line).
    let picture_runs = || shown().filter(|r| r.inline_image.is_some());
    let leading = tallest_by_ascent(text_runs(), seen_fonts)
        .or_else(|| {
            (compat_mode >= 15)
                .then(|| tallest_by_ascent(picture_runs(), seen_fonts))
                .flatten()
        })
        .or_else(|| mark_metrics(para, seen_fonts))
        .map_or(0.0, |(fs, lhr, _)| {
            super::helpers::picture_leading(ls, fs, lhr)
        });
    let glyph_runs = text_runs().filter(|r| {
        r.text
            .chars()
            .any(|c| !c.is_whitespace() && !crate::fonts::is_non_drawing_format_char(c))
    });
    // An underlined picture keeps its run font's descent: the underline goes there.
    let underlined_pictures = shown().filter(|r| r.underlined_picture());
    let descent = tallest_by_ascent(glyph_runs.chain(underlined_pictures), seen_fonts)
        .map_or(0.0, |(fs, lhr, ar)| fs * descender_ratio(lhr, ar));
    descent.max(inserted_picture_descent(runs, seen_fonts)) + leading
}

/// Markup view: an inserted picture is underlined, and Word keeps its run's
/// descent below the picture as under underlined text (Word for Mac probe
/// p22d: 50pt pictures alone in 12pt Times New Roman paragraphs push the next
/// baseline 2.6pt further than plain ones at single, 1.5 and triple spacing;
/// deleted pictures, p22e, add nothing). The run is textless: a lone picture's
/// run keeps its flags after the picture moves to `Paragraph::image`.
pub(super) fn inserted_picture_descent(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
) -> f32 {
    let inserted = runs.iter().filter(|r| {
        r.revised && r.underline && !r.vanish && (r.inline_image.is_some() || r.text.is_empty())
    });
    tallest_by_ascent(inserted, seen_fonts)
        .map_or(0.0, |(fs, lhr, ar)| fs * descender_ratio(lhr, ar))
}

/// The line a picture `picture_h` tall makes: the picture plus the text
/// descent, never less than the pitch `line_h`, which a line without one
/// keeps (the laid-out form is `inline_line_advance`).
pub(super) fn line_h_with_picture(
    picture_h: f32,
    runs: &[Run],
    para: &Paragraph,
    seen_fonts: &HashMap<String, FontEntry>,
    ls: LineSpacing,
    line_h: f32,
    compat_mode: u32,
) -> f32 {
    if picture_h > 0.0 {
        line_h.max(picture_h + picture_line_bottom(runs, para, seen_fonts, ls, compat_mode))
    } else {
        line_h
    }
}

/// A run's (line_h_ratio, ascender_ratio). A run of nothing but spaces in an
/// East Asian font gets the plain metrics rather than Word's 1.3× leading, so
/// it cannot raise a Latin line (see `fonts::embed::compute_line_metrics`).
/// Empty text — a tab, a paragraph mark, the blank line after a break — keeps
/// the font's real metrics: those lines are sized by the East Asian font itself.
pub(super) fn run_line_metrics(entry: &FontEntry, text: &str) -> (Option<f32>, Option<f32>) {
    if east_asian_leading(entry, text) {
        (entry.line_h_ratio, entry.ascender_ratio)
    } else {
        (entry.plain_line_h_ratio, entry.plain_ascender_ratio)
    }
}

/// Whether a run of `text` in `entry` gets Word's East Asian 1.3× leading.
pub(super) fn east_asian_leading(entry: &FontEntry, text: &str) -> bool {
    entry.east_asian && (text.is_empty() || !text.chars().all(is_break_space))
}

/// A run whose glyphs can size its line: shown, not a tab, and empty (a
/// paragraph mark) or holding more than whitespace. A hidden run sizes
/// nothing (Word example, fixture underlined-picture-places: a paragraph of
/// only a hidden 16pt picture run is a line of its 10pt mark).
fn sizes_line(r: &Run) -> bool {
    !r.vanish && !r.is_tab && (r.text.is_empty() || !r.text.trim().is_empty())
}

/// Grid-snapped line height: Word counts docGrid cells with each font's
/// `grid_line_ratio` (sTypo for Latin fonts, the 1.3× height for East Asian
/// ones). Falls back to `line_h` when no run provides one.
pub(super) fn grid_snapped_line_h(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
    effective_ls: crate::model::LineSpacing,
    line_h: f32,
    pitch: f32,
) -> f32 {
    let mut grid_h = 0.0f32;
    let mut key_buf = String::new();
    for run in runs {
        if run.is_line_break {
            continue;
        }
        if let Some(e) = seen_fonts.get(font_key_buf(run, &mut key_buf))
            && let Some(t) = e.grid_line_ratio
        {
            grid_h = grid_h.max(effective_font_size(run, e) * t);
        }
    }
    // A line-spacing multiple is a floor of m unsnapped pitches under the cells
    // the glyphs need: 1.5 lines of one 18pt cell is 27pt (case79), while text
    // needing two 15.6pt cells stays 31.2pt at 1.25, 1.5 or 2 lines (Word probes).
    match effective_ls {
        crate::model::LineSpacing::Auto(m) if grid_h > 0.0 => {
            grid_cells(grid_h, pitch).max(m * pitch)
        }
        _ => grid_cells(line_h, pitch),
    }
}

/// Whole docGrid cells for a line `h` tall, at least one. Word takes another
/// cell for text 0.2pt over (14pt MS Mincho, 1.3 × 14 = 18.2pt, takes two
/// 18pt cells), a picture line 0.01pt over (online probes: 31.04pt takes
/// two 15.6pt cells, 31.21pt three).
pub(super) fn grid_cells(h: f32, pitch: f32) -> f32 {
    ((h - 0.001) / pitch).ceil().max(1.0) * pitch
}

/// Word counts a grid-snapped paragraph's cells line by line, from the runs on
/// each line: an English paper in a Chinese template (Times New Roman 12 under
/// a 312-twip grid, DengXian for its one CJK word) takes two cells for the
/// line holding that word and one cell for every other, where the paragraph's
/// tallest run (`grid_snapped_line_h`) would make them all two (a corpus
/// document: Word's lines step 15.6pt, ours 31.2). A line whose cells differ
/// from the paragraph's gets its own `pitch` and sits in its own cell
/// (`grid_baseline_offset` of its runs, relative to the paragraph's).
/// ponytail: body paragraphs under a line-spacing multiple only; tables,
/// headers and footers keep one box per paragraph.
pub(super) fn size_grid_lines(
    lines: &mut [TextLine],
    fonts: &HashMap<String, FontEntry>,
    effective_ls: crate::model::LineSpacing,
    para_cells: f32,
    pitch: f32,
    para_baseline: f32,
) {
    let crate::model::LineSpacing::Auto(m) = effective_ls else {
        return;
    };
    let by_pdf_name = super::fonts::by_pdf_name(fonts);
    for line in lines.iter_mut() {
        if line.chunks.iter().any(|c| c.inline_image_name.is_some()) {
            continue;
        }
        let (mut grid_h, mut shift) = (0.0f32, None::<f32>);
        for c in line
            .chunks
            .iter()
            .filter(|c| c.math.is_none() && (c.form_field || !c.text.trim().is_empty()))
        {
            let Some(e) = by_pdf_name.get(c.pdf_font.as_str()) else {
                continue;
            };
            if let Some(t) = e.grid_line_ratio {
                grid_h = grid_h.max(c.line_font_size * t);
            }
            if let Some(s) = e.grid_baseline_shift {
                let s = s * c.line_font_size;
                shift = Some(shift.map_or(s, |v: f32| v.max(s)));
            }
        }
        if grid_h <= 0.0 {
            continue;
        }
        let own = grid_cells(grid_h, pitch).max(m * pitch);
        if (own - para_cells).abs() > 0.01 {
            line.pitch = Some(own);
            line.ascent_shift = own / 2.0 + shift.unwrap_or(0.0) - para_baseline;
        }
    }
}

/// Baseline offset of a grid-snapped line `cell_h` tall: the cell's centre plus
/// the largest run's `grid_baseline_shift`.
pub(super) fn grid_baseline_offset(
    runs: &[Run],
    seen_fonts: &HashMap<String, FontEntry>,
    cell_h: f32,
) -> Option<f32> {
    let mut key_buf = String::new();
    runs.iter()
        .filter(|r| r.inline_image.is_none() && !r.vanish && !r.is_line_break && sizes_line(r))
        .filter_map(|r| {
            let e = seen_fonts.get(font_key_buf(r, &mut key_buf))?;
            Some(e.grid_baseline_shift? * effective_font_size(r, e))
        })
        .reduce(f32::max)
        .map(|shift| cell_h / 2.0 + shift)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn right_to_left_text_sits_a_pixel_right_counted_from_the_line_end() {
        // rtl-tab-stops, Letter with the right margin at 540pt: Word starts the
        // "1" (Arial 12, 6.672pt) of a line's "1." at 533.72 and the "."
        // (3.336pt) left of it at 530.47, pixels 2134 and 2121.
        let at = |x: f32| writer_text_x(rtl_device_x(x, (540.0, 540.0)), 612.0);
        assert!((at(540.0 - 6.672) - 533.725).abs() < 1e-3);
        assert!((at(540.0 - 10.008) - 530.475).abs() < 1e-3);
        // persian_thesis_defense_notice, A4 with the margin at 523.3pt: a
        // line's last two Courier New 13 letters (15.6pt) start on pixel 2032
        // and end on 2094.
        let margin = (523.3, quarter_pt(523.3));
        assert_eq!(rtl_device_x(523.3 - 15.6, margin), 508.0);
        assert_eq!(rtl_device_x(523.3, margin), 523.5);
        // case220's centred line, 205.7pt in a 468pt measure that ends at
        // 540pt: the odd pixel of slack goes to its left, so it ends on 1637.
        let end = 540.0 - (468.0 - 205.7) / 2.0;
        let laid_out = 540.0
            - crate::pdf::helpers::text_align_offset(crate::model::Alignment::Center, 468.0, 205.7);
        assert_eq!(rtl_device_x(end, (end, laid_out)), 409.25);
    }

    fn ltr(x: f32) -> super::super::TableOrigin {
        super::super::TableOrigin { x, rtl: false }
    }

    #[test]
    fn column_rules_snap_origin_and_offset_apart() {
        // Word's band centres: a 0.75pt rule 5.4pt left of a 57.6pt margin
        // (lithuanian_income_tax_committee, page 841.7 wide) and a 0.5pt one
        // 0.25pt right of a text box's 47.2pt text edge (text-box-table-header).
        assert!((rule_x_on_grid(52.2, ltr(57.6), 841.7, 0.75) - 51.9).abs() < 0.02);
        assert!((rule_x_on_grid(47.45, ltr(47.2), 612.0, 0.5) - 47.52).abs() < 0.02);
    }

    #[test]
    fn column_rules_of_an_aligned_table_count_from_its_own_edge() {
        // japanese_land_development_sign_form: a table centred 68.375pt in,
        // beside a 28.35pt margin, its second column line 27.05pt on. Word's
        // 0.5pt band is centred on 95.55, a pixel right of where the margin's
        // grid puts it.
        assert!((rule_x_on_grid(95.425, ltr(68.375), 595.3, 0.5) - 95.55).abs() < 0.02);
        assert!((rule_x_on_grid(95.425, ltr(28.35), 595.3, 0.5) - 95.3).abs() < 0.02);
        // A right-to-left table's odd band has its extra pixel on the right:
        // a 0.75pt rule on pixel line 910 of a Letter page covers 909-912
        // there and 908-911 in a left-to-right one (Word probe rtl_bands).
        let rtl = super::super::TableOrigin {
            x: 227.5,
            rtl: true,
        };
        assert!((rule_x_on_grid(227.5, rtl, 612.0, 0.75) - 227.72).abs() < 0.01);
        assert!((rule_x_on_grid(227.5, ltr(227.5), 612.0, 0.75) - 227.47).abs() < 0.01);
        // An edge half way between pixels goes right, float noise or not
        // (japanese_hr_consultation_application: 29.875pt is pixel 120).
        let tie = 85.05 - 55.175;
        assert!((rule_x_on_grid(tie, ltr(tie), 595.3, 0.0) - 30.01).abs() < 0.01);
    }

    #[test]
    fn column_rules_of_a_right_to_left_table_count_from_the_right() {
        let from = |x: f32| super::super::TableOrigin { x, rtl: true };
        // saudi_valuers_board_candidacy_form (A4): a centred table whose grid
        // runs from 60.45 to 534.35pt. Word's 0.5pt rules are centred on
        // 60.275 and 534.48, pixels 241 and 2137; from the left edge, 241.8 px
        // in, they would be on 242 and 2138.
        assert!((rule_x_on_grid(60.45, from(534.35), 595.3, 0.5) - 60.275).abs() < 0.01);
        assert!((rule_x_on_grid(534.35, from(534.35), 595.3, 0.5) - 534.475).abs() < 0.01);
        assert!((rule_x_on_grid(60.45, from(60.45), 595.3, 0.5) - 60.525).abs() < 0.01);
        // autofit-cell-widths-spans (A4): a table at a right margin 538.6pt
        // in, its grid lines 0.5 and 50.5pt left of it. Word's rules are
        // centred on 538.23 and 488.2, pixels 2152 and 1952.
        assert!((rule_x_on_grid(538.1, from(538.6), 595.3, 0.5) - 538.23).abs() < 0.01);
        assert!((rule_x_on_grid(488.1, from(538.6), 595.3, 0.5) - 488.2).abs() < 0.01);
    }

    #[test]
    fn line_text_box_spans_the_tallest_runs() {
        let entry = |name: &str, lhr: f32, ar: f32| FontEntry {
            pdf_name: name.into(),
            plain_line_h_ratio: Some(lhr),
            plain_ascender_ratio: Some(ar),
            ..FontEntry::stub()
        };
        let (arial, deep) = (entry("F1", 1.15, 0.938), entry("F2", 1.0, 0.5));
        let by_pdf_name: FastMap<&str, &FontEntry> =
            [("F1", &arial), ("F2", &deep)].into_iter().collect();
        let chunk = |font: &str, size: f32, text: &str| WordChunk {
            text: text.into(),
            ..WordChunk::blank(font.into(), size, 0.0, 10.0)
        };
        let line = TextLine {
            chunks: vec![
                chunk("F1", 10.0, "small"),
                chunk("F1", 18.0, "   "),
                chunk("F1", 18.0, "BIG"),
                chunk("F2", 12.0, "deep"),
            ],
            ..TextLine::default()
        };
        // The ascent of the 18pt run, the descent of the deeper 12pt face; the
        // whitespace-only chunk sizes nothing.
        let (above, below) = line_text_box(&line, &by_pdf_name, &[]).unwrap();
        assert!((above - 18.0 * 0.938).abs() < 1e-4);
        assert!((below - 6.0).abs() < 1e-4);
        let blank = TextLine {
            chunks: vec![chunk("F1", 18.0, " ")],
            ..TextLine::default()
        };
        assert_eq!(line_text_box(&blank, &by_pdf_name, &[]), None);
    }

    #[test]
    fn fallback_faces_grow_the_line_box() {
        // Arial (0.938 / 0.212) and Segoe UI Symbol's hhea box (1.079 / 0.251).
        let arial = FontEntry {
            missing_chars: ['☑', '中'].into_iter().collect(),
            ..FontEntry::stub()
        };
        let segoe = FontEntry {
            plain_ascender_ratio: Some(1.079),
            plain_line_h_ratio: Some(1.33),
            char_to_gid: Some([('☑', 1), ('中', 2)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let own = (1.15, 0.938);
        let (lhr, ar) = with_fallback_faces(own, &arial, "A☑B", &[&segoe]);
        assert!((ar - 1.079).abs() < 1e-4 && (lhr - 1.33).abs() < 1e-4);
        // Characters the font has leave the line alone.
        assert_eq!(with_fallback_faces(own, &arial, "AB", &[&segoe]), own);
        // A rescued East Asian character brings the face's East Asian box.
        let jhenghei = FontEntry {
            ascender_ratio: Some(1.3),
            line_h_ratio: Some(1.73),
            char_to_gid: Some([('中', 2)].into_iter().collect()),
            ..FontEntry::stub()
        };
        let (lhr, ar) = with_fallback_faces(own, &arial, "A中B", &[&jhenghei]);
        assert!((ar - 1.3).abs() < 1e-4 && (lhr - 1.73).abs() < 1e-4);
    }

    #[test]
    fn inserted_picture_keeps_its_runs_descent() {
        // Times New Roman's plain box: 1.149 line, 0.891 ascent → 0.258 descent.
        let tnr = FontEntry {
            plain_line_h_ratio: Some(1.149),
            plain_ascender_ratio: Some(0.891),
            ..FontEntry::stub()
        };
        let run = |revised: bool, underline: bool| Run {
            font_name: "Times New Roman".to_string(),
            font_size: 12.0,
            revised,
            underline,
            ..Run::default()
        };
        let fonts: HashMap<String, FontEntry> = [(crate::fonts::font_key(&run(true, true)), tnr)]
            .into_iter()
            .collect();
        let inserted = [run(true, true)];
        assert!((inserted_picture_descent(&inserted, &fonts) - 12.0 * 0.258).abs() < 0.01);
        // A deleted (struck) picture and a plain one add nothing.
        assert_eq!(inserted_picture_descent(&[run(true, false)], &fonts), 0.0);
        assert_eq!(inserted_picture_descent(&[run(false, false)], &fonts), 0.0);
    }

    #[test]
    fn top_aligned_drop_spends_external_leading_first() {
        // Times New Roman's leading is 87/2048 em; Calibri has none. Both
        // keep one more font unit.
        let tnr = FontEntry {
            drop_slack_ratio: Some(88.0 / 2048.0),
            ..FontEntry::stub()
        };
        let calibri = FontEntry {
            drop_slack_ratio: Some(1.0 / 2048.0),
            ..FontEntry::stub()
        };
        assert!(top_aligned_drop(&tnr, 11.0, -0.5) < 0.05);
        assert!((top_aligned_drop(&tnr, 24.0, -7.0) - 5.97).abs() < 0.01);
        assert!((top_aligned_drop(&calibri, 11.0, -0.5) - 0.4946).abs() < 0.001);
        assert_eq!(top_aligned_drop(&calibri, 11.0, 7.0), 0.0);
    }

    /// wa_building_regulations p27: a 27pt picture lowered 10pt (w:position
    /// -20) in 10pt Times New Roman. Word's baseline is 17pt under the line
    /// top and the next line's 19.28pt further: 10pt of picture below the
    /// baseline, then that line's own ascent.
    #[test]
    fn lowered_picture_hangs_below_the_baseline() {
        let line = |position: f32| {
            let mut picture = WordChunk::blank("F1".to_string(), 10.0, 0.0, 15.0);
            picture.inline_image_name = Some("Im1".to_string());
            picture.inline_image_height = 27.0;
            picture.raise = position;
            let mut text = WordChunk::blank("F1".to_string(), 10.0, 15.0, 30.0);
            text.text = "of the".to_string();
            // A raised text run is no picture: it never counts as one.
            text.raise = 40.0;
            TextLine {
                chunks: vec![picture, text],
                ..TextLine::default()
            }
        };
        let (ascent, descent) = (9.25, 2.25);
        assert_eq!(line_max_image_h(&line(0.0)), 27.0);
        assert_eq!(line_own_advance(&line(0.0), 11.5, (ascent, descent)), 29.25);
        let lowered = line(-10.0);
        assert_eq!(line_max_image_h(&lowered), 17.0);
        assert_eq!(inline_image_line_extra(&lowered, ascent), 7.75);
        assert_eq!(line_own_advance(&lowered, 11.5, (ascent, descent)), 27.0);
        // Lowered until it no longer tops the text, its foot still deepens
        // the line.
        let low = line(-20.0);
        assert_eq!(line_own_advance(&low, 11.5, (ascent, descent)), 29.25);
    }

    /// Word online probes (issue #164 follow-up): a 31.65pt picture beside
    /// 12pt Times New Roman hangs from the glyph tops under top alignment,
    /// sits half the descent below the baseline under bottom alignment, and
    /// takes three whole 15.6pt grid cells, centred, under center alignment.
    #[test]
    fn picture_lines_align_on_their_textalignment_line() {
        let tnr = FontEntry {
            plain_line_h_ratio: Some(2355.0 / 2048.0),
            plain_ascender_ratio: Some(1912.0 / 2048.0),
            leading_ratio: Some(87.0 / 2048.0),
            ..FontEntry::stub()
        };
        let by_pdf_name: FastMap<&str, &FontEntry> = [("F1", &tnr)].into_iter().collect();
        let line = || {
            let mut text = WordChunk::blank("F1".to_string(), 12.0, 0.0, 10.0);
            text.text = "p1".to_string();
            let mut picture = WordChunk::blank("F1".to_string(), 12.0, 20.0, 40.0);
            picture.inline_image_name = Some("Im1".to_string());
            picture.inline_image_height = 31.65;
            TextLine {
                chunks: vec![text, picture],
                ..TextLine::default()
            }
        };
        let laid = |alignment, grid| {
            let mut l = line();
            let ls = LineSpacing::Auto(1.0);
            align_line(&mut l, &by_pdf_name, alignment, ls, (13.8, 11.2), grid);
            (
                l.pitch.unwrap(),
                l.ref_line.unwrap(),
                l.chunks[0].y_offset,
                l.chunks[1].y_offset,
            )
        };
        let close = |a: (f32, f32, f32, f32), b: (f32, f32, f32, f32)| {
            [(a.0, b.0), (a.1, b.1), (a.2, b.2), (a.3, b.3)]
                .iter()
                .all(|(x, y)| (x - y).abs() < 0.01)
        };
        // Top: the 0.51pt gap above, glyph tops (10.69pt ascent) on the line.
        let top = laid(TextAlignment::Top, None);
        assert!(close(top, (32.16, 0.51, -10.69, -31.65)), "{top:?}");
        // Bottom: half the 2.6pt descent below the line.
        let bottom = laid(TextAlignment::Bottom, None);
        assert!(close(bottom, (32.95, 31.65, 1.30, 0.0)), "{bottom:?}");
        // Center on the grid: three cells, the middle at 23.4pt; the ref line
        // is measured as if the first baseline sat at 11.2pt, not 12.36pt.
        let grid = laid(TextAlignment::Center, Some((15.6, 12.36)));
        assert!(close(grid, (46.8, 23.4 - 1.16, -4.31, -15.825)), "{grid:?}");
        assert!((grid_cells(31.21, 15.6) - 46.8).abs() < 0.01);
        assert!((grid_cells(31.2, 15.6) - 31.2).abs() < 0.01);
        assert!((grid_cells(14.0 * 1.3, 18.0) - 36.0).abs() < 0.01);
        assert!((grid_cells(12.0 * 1.5, 18.0) - 18.0).abs() < 0.01);
    }

    /// Word's rules in paragraph-border-indents (Letter) and
    /// alpharetta_school_governance_council: layout centre below the page top
    /// → drawn centre.
    /// Text-box lines laid out where our boxes put them, drawn on the page
    /// grid: Word's baselines are 0.25pt cells below the top of the A4 page
    /// (841.9pt, 842 on the grid), stretched by 842 / 841.75.
    #[test]
    fn text_box_lines_draw_on_the_page_grid() {
        let on_grid = |cell: f32| cell * 842.0 / 841.75;
        let drawn_below_top =
            |grid: LineGrid, y: f32| 841.9 - grid.drawn_baseline(y, None, true, true);
        // victorian_universal_design_policy footer: Arial Black 10pt in a
        // bottom-anchored box, at least 14pt.
        let footer = LineGrid::new(
            841.9,
            11.0059,
            LineSpacing::AtLeast(14.0),
            14.1016,
            14.1016,
            11.0059,
            0.0,
        );
        assert!((drawn_below_top(footer, 16.7699) - on_grid(825.0)).abs() < 0.002);
        assert!((drawn_below_top(footer, 18.3458) - on_grid(823.5)).abs() < 0.002);
        // atleast-picture-line p2: Arial 10pt at single spacing in a floating box.
        let single = LineGrid::new(
            841.9,
            9.3799,
            LineSpacing::Auto(1.0),
            11.499,
            11.499,
            9.3799,
            0.0,
        );
        assert!((drawn_below_top(single, 642.2701) - on_grid(199.75)).abs() < 0.002);
        assert!((drawn_below_top(single, 590.7711) - on_grid(251.25)).abs() < 0.002);
        // A shadow pass draws 2pt lower with the grid shifted by the same 2pt:
        // its text keeps the cell the plain pass rounds to.
        let shadow = LineGrid {
            shift: -2.0,
            ..single
        };
        let plain = single.drawn_baseline(642.2701, None, true, true);
        assert!((shadow.drawn_baseline(640.2701, None, true, true) - (plain - 2.0)).abs() < 0.001);
    }

    #[test]
    fn rules_snap_their_top_edge_then_stretch() {
        let drawn = |below: f32, band: f32| 792.0 - rule_on_grid(792.0 - below, 792.0, band);
        assert!((drawn(84.87, 0.75) - 84.90).abs() < 0.01);
        assert!((drawn(388.01, 0.75) - 388.25).abs() < 0.01);
        assert!((drawn(174.88, 0.5) - 175.05).abs() < 0.01);
    }
}
