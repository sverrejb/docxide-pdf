//! Where Word's online export draws the glyphs of a line (probe 1 of
//! `current_focus/fundamentals.md`, kit `tests/output/fundamentals/glyph_grid`).
//!
//! Layout keeps the exact font advances; only drawing moves. Word places each
//! glyph on a 288 dpi device grid (1 px = 0.25pt) following the exact advances
//! accumulated over the line, then its PDF writer moves the pen back to that
//! grid only once the glyph widths have strayed 3 thousandths of an em from
//! it, and forgets the rest of a unit it rounds off, restarting at each run's
//! text matrix. Together they leave a run's last words up to ~0.5pt off
//! their exact places.

use std::ops::Range;

use super::line_sizing::writer_text_x;

/// One glyph of a sequence of glyphs set edge to edge on a line.
#[derive(Clone, Copy)]
pub(super) struct GridGlyph {
    /// Exact advance in points, `apart` included.
    pub advance: f32,
    /// Points Word rounds on their own before adding them to the glyph's
    /// device advance: a justified space's share of the line's slack, letter
    /// spacing, a kerning pair's adjustment on the plain path (probes 2, 4, 5).
    pub apart: f32,
    /// The width the PDF's font dictionary gives the glyph, in thousandths of
    /// the font size: what the writer's pen moves by.
    pub pen_width: f32,
    /// From kerned text set with `enableOpenTypeFeatures`, which Word lays
    /// out through its shaping path: that one rounds the whole advance,
    /// kerning included, half-up (probe 4).
    pub shaped: bool,
    /// The device width in pixels its hinting gives it (`FontEntry::hinted_at`).
    pub hinted: Option<u8>,
    pub font_size: f32,
    /// Word's writer starts a new text matrix here (a new run).
    pub run_start: bool,
}

const PX_PER_PT: f64 = 4.0;
/// A device chunk restarts the pixel position at the rounded exact one; the
/// probe pins the length at 1024 px (1000 or 1040 quadruple the misses).
const CHUNK_PX: f64 = 1023.5;

/// A glyph's own device advance rounds up from 0.46 px, not 0.5: over the
/// fixture references 236/512 px goes up and 235/512 down in every face and
/// size (bar the glyphs of `FontEntry::hinted_at`), which halves the wrong
/// advances.
const ROUND_UP_FROM: f64 = 0.46;

/// A glyph's device advance (px): its own width rounded up from 0.46 px plus
/// `apart` rounded half-up on its own (Arial 10 justified space: 11.11 +
/// 11.47 px draws 22 px, not 23; probe 2).
fn device_advance(g: &GridGlyph) -> i64 {
    let own = own_px((g.advance - g.apart) as f64 * PX_PER_PT, g.shaped);
    let apart = (g.apart as f64 * PX_PER_PT).round() as i64;
    g.hinted.map_or(own, i64::from) + apart
}

fn own_px(px: f64, shaped: bool) -> i64 {
    let up_from = if shaped { 0.5 } else { ROUND_UP_FROM };
    px.floor() as i64 + i64::from(px.fract() >= up_from)
}

/// Device advances (px) of all glyphs but the last, the first one's exact
/// origin being `x0` (points): each glyph keeps its device advance unless the
/// glyph after next would then land 2 px or more from its rounded exact
/// place, measured from the chunk start; then it moves 1 px toward it. That
/// place is the next glyph's end, so one glyph of lookahead is enough.
fn device_steps(x0: f32, glyphs: &[GridGlyph]) -> impl Iterator<Item = i64> + '_ {
    let mut origin = x0 as f64 * PX_PER_PT;
    let mut pos = origin.round() as i64;
    let mut start = pos;
    let mut next = origin + glyphs.first().map_or(0.0, |g| g.advance as f64 * PX_PER_PT);
    let mut base = glyphs.first().map_or(0, device_advance);
    glyphs.iter().skip(1).map(move |glyph| {
        let end = next + glyph.advance as f64 * PX_PER_PT;
        let following = device_advance(glyph);
        let step = if end - origin > CHUNK_PX {
            origin = next;
            start = next.round() as i64;
            start - pos
        } else {
            let placed = (pos - start) + base + following;
            let wanted = (end - origin).round() as i64;
            if placed - wanted >= 2 {
                base - 1
            } else if wanted - placed >= 2 {
                base + 1
            } else {
                base
            }
        };
        base = following;
        next = end;
        pos += step;
        step
    })
}

/// The drawn x (points) of each glyph of a sequence whose exact origin is `x0`
/// and whose device origin is `start`, on a page `page_width` wide. The
/// writer's stretch over the page (`writer_text_x`) moves the text matrices
/// only: the glyphs after one follow it by the TJ arithmetic.
pub(super) fn drawn_positions(
    x0: f32,
    start: f32,
    page_width: f32,
    glyphs: &[GridGlyph],
) -> impl Iterator<Item = f32> + '_ {
    // The step that leads to each glyph; none leads to the first.
    let steps = std::iter::once(0).chain(device_steps(x0, glyphs));
    let mut device = (start as f64 * PX_PER_PT).round() as i64;
    let places = steps.map(move |step| {
        device += step;
        device
    });
    written(places, page_width, glyphs)
}

/// `drawn_positions` for glyphs of a right-to-left paragraph's line, given
/// as they sit on it from left to right, the sequence's right end laid out
/// at `right` (`rtl_device_x`). Word's device pen sets such a line from its
/// right end leftwards, with the same device advances, while its writer
/// still writes each run from its left end. In rtl-tab-stops' justified
/// lines the pixels added to keep up with the exact places come in the
/// left half and never in the last words on the right, and the writer's
/// moves are the left-to-right ones: after Arial 12 final mem (599 on 29 px)
/// -4, lamed (463 on 22) 5, vav (247 on 12) -2.
pub(super) fn drawn_positions_rtl(right: f32, page_width: f32, glyphs: &[GridGlyph]) -> Vec<f32> {
    let Some(leftmost) = glyphs.first() else {
        return Vec::new();
    };
    let right = (right as f64 * PX_PER_PT).round() as i64;
    let mirrored: Vec<GridGlyph> = glyphs.iter().rev().copied().collect();
    // Each glyph's left edge, the rightmost glyph first: where the next one
    // to its left ends.
    let mut from_right = 0;
    let mut places: Vec<i64> = device_steps(0.0, &mirrored)
        .map(|step| {
            from_right += step;
            right - from_right
        })
        .collect();
    places.push(right - from_right - device_advance(leftmost));
    places.reverse();
    written(places.into_iter(), page_width, glyphs).collect()
}

/// Where the writer draws glyphs whose device places (px) are `places`.
fn written<'a>(
    places: impl Iterator<Item = i64> + 'a,
    page_width: f32,
    glyphs: &'a [GridGlyph],
) -> impl Iterator<Item = f32> + 'a {
    let mut before = 0;
    let mut pen = 0.0f64;
    // Ems the font's widths and the device have advanced since the last move.
    let (mut by_widths, mut by_device) = (0.0f32, 0.0f32);
    let steps = glyphs.iter().zip(places).enumerate();
    steps.map(move |(k, (g, device))| {
        let step = device - std::mem::replace(&mut before, device);
        if k == 0 || g.run_start {
            pen = writer_text_x((device as f64 / PX_PER_PT) as f32, page_width) as f64;
            (by_widths, by_device) = (0.0, 0.0);
        } else {
            // The writer's TJ moves are whole units, made once the strayed
            // distance reaches 3 of them, half added and the fraction cut
            // (96% of 224000 moves in the references). Two sums of single precision ems
            // decide a tie at 3 as Word does (98.6% of 17680 in the references):
            // at 10pt W = 278 on 11 px stays, but moves after W = 500 on 20.
            let prev = &glyphs[k - 1];
            let unit = prev.font_size as f64 / 1000.0;
            let w = prev.pen_width as f64;
            by_widths += (w / 1000.0) as f32;
            by_device += (step as f64 / PX_PER_PT) as f32 / prev.font_size;
            let strayed = by_widths - by_device;
            let adj = if strayed.abs() < 0.003 {
                0.0
            } else {
                (by_widths, by_device) = (0.0, 0.0);
                (strayed as f64 * 1000.0 + 0.5).trunc()
            };
            pen += (w - adj) * unit;
        }
        pen as f32
    })
}

/// Where Word draws a tab's leader (examples of `tab-leader-fill`): each
/// glyph advances by its own device width, and the glyphs sit on the page's
/// grid of that pitch counted from x = 0. Every slot that starts at or after
/// the tab's start and ends by the tab's end (both device px) gets one, so
/// the leader is flush with neither end of the gap. Word writes them 32 at a
/// time, each batch from its own stretched start (1146 full batches in the
/// fixtures' references).
pub(super) fn leader_positions(
    advance: f32,
    start_px: i64,
    end_px: i64,
    page_width: f32,
) -> Vec<f32> {
    const BATCH: i64 = 32;
    let (pitch, slots) = leader_slots(advance, start_px, end_px);
    let first = slots.start;
    slots
        .map(|k| {
            let into_batch = (k - first) % BATCH;
            let pt = |slot: i64| ((slot * pitch) as f64 / PX_PER_PT) as f32;
            writer_text_x(pt(k - into_batch), page_width) + pt(into_batch)
        })
        .collect()
}

/// The device pitch of a leader's glyphs and the slots of the page they fill
/// (see `leader_positions`).
pub(super) fn leader_slots(advance: f32, start_px: i64, end_px: i64) -> (i64, Range<i64>) {
    let pitch = own_px(advance as f64 * PX_PER_PT, false);
    if pitch <= 0 {
        return (pitch, 0..0);
    }
    let first = start_px.div_euclid(pitch) + i64::from(start_px.rem_euclid(pitch) != 0);
    (pitch, first..end_px.div_euclid(pitch))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(advances: &[f32], size: f32) -> Vec<GridGlyph> {
        advances
            .iter()
            .map(|&advance| GridGlyph {
                advance,
                apart: 0.0,
                pen_width: (advance * 1000.0 / size).round(),
                shaped: false,
                hinted: None,
                font_size: size,
                run_start: false,
            })
            .collect()
    }

    #[test]
    fn a_right_to_left_line_is_set_from_its_right_end_and_written_from_its_left() {
        // rtl-tab-stops: "שלום עולם" in Arial 12 ending at a tab stop 504pt in,
        // which Word lays out a pixel on (504.25). Its glyphs from the left
        // in Word's PDF: final mem, lamed, vav, ayin, space, final mem, vav,
        // lamed, shin.
        let units = [
            599.0, 463.0, 247.0, 529.0, 278.0, 599.0, 247.0, 463.0, 694.0,
        ];
        let word = [
            455.202, 462.438, 467.934, 470.922, 477.174, 480.426, 487.662, 490.650, 496.146,
        ];
        let g = run(&units.map(|w| w * 0.012), 12.0);
        let drawn = drawn_positions_rtl(504.25, 612.0, &g);
        for (x, at) in drawn.iter().zip(word) {
            assert!((x - at).abs() < 0.03, "{x} for {at}");
        }
        // tab-leader-fill: "AB CD" in Courier New 10 distributed over 720 px
        // that end on pixel 1004 of an A4 page. The space takes the 600 px of
        // slack whole, so "A" starts on pixel 284 (71.025 written) and "D"
        // 696 px on (174.07pt in Word's PDF).
        let mut g = run(&[6.0, 6.0, 156.0, 6.0, 6.0], 10.0);
        g[2].apart = 150.0;
        g[2].pen_width = 600.0;
        let drawn = drawn_positions_rtl(251.0, 595.3, &g);
        assert!((drawn[0] - 71.025).abs() < 1e-3, "{}", drawn[0]);
        assert!((drawn[4] - drawn[0] - 174.07).abs() < 0.1, "{}", drawn[4]);
        assert!(drawn_positions_rtl(251.0, 595.3, &[]).is_empty());
    }

    #[test]
    fn a_tie_at_three_units_depends_on_the_glyphs_before() {
        // Arial 10: a space strays 3 units from its 11 px and stays, unless a
        // digit's exact 20 px came before.
        let widths = |w: &[f32]| {
            let g = run(&w.iter().map(|w| w / 100.0).collect::<Vec<_>>(), 10.0);
            let x: Vec<f32> = drawn_positions(0.0, 0.0, 612.0, &g).collect();
            ((x[w.len() - 1] - x[w.len() - 2]) * 100.0).round()
        };
        assert_eq!(widths(&[278.0, 500.0]), 278.0);
        assert_eq!(widths(&[500.0, 278.0, 500.0]), 275.0);
    }

    #[test]
    fn restarts_after_the_exact_chunk_limit() {
        // The first two advances span exactly 1023.5 pixels. The third
        // crosses that boundary. Start half a pixel off the device grid.
        let glyphs = run(&[128.125, 127.75, 0.125, 255.875, 0.5], 12.0);
        let steps: Vec<_> = device_steps(0.125, &glyphs).collect();
        assert_eq!(steps, [513, 510, 1, 1023]);
        assert_eq!(drawn_positions(0.125, 0.125, 612.0, &[]).next(), None);
        assert!(drawn_positions(0.125, 0.125, 612.0, &glyphs[..1]).eq([0.25]));
    }

    #[test]
    fn steps_stay_within_a_pixel_of_the_exact_positions() {
        // Times New Roman 12pt "e" (443.848 thousandths): 21.3 px each.
        let w = 443.848 * 12.0 / 1000.0;
        let g = run(&[w; 70], 12.0);
        let exact = g[0].advance as f64 * 4.0;
        let steps: Vec<_> = device_steps(72.0, &g).collect();
        let mut pos = 288i64;
        for (k, s) in steps.iter().enumerate() {
            assert!((21..=22).contains(s));
            pos += s;
            assert!((pos as f64 - (288.0 + (k + 1) as f64 * exact)).abs() < 1.5);
        }
    }

    #[test]
    fn a_stretched_space_rounds_its_stretch_apart() {
        // Arial 10 space 11.113 px + 11.47 px of stretch: 11 + 11, not 23.
        let space = GridGlyph {
            advance: (11.113 + 11.47) / 4.0,
            apart: 11.47 / 4.0,
            pen_width: 278.0,
            shaped: false,
            hinted: None,
            font_size: 10.0,
            run_start: false,
        };
        assert_eq!(device_advance(&space), 22);
    }

    #[test]
    fn a_hinted_glyph_draws_its_own_width() {
        // Arial 11 "g": 24.47 px is 24, where "a" of the same width is 25.
        let mut g = run(&[24.47 / 4.0], 11.0).remove(0);
        assert_eq!(device_advance(&g), 25);
        g.hinted = Some(24);
        assert_eq!(device_advance(&g), 24);
    }

    #[test]
    fn shaped_text_rounds_half_up() {
        // Cambria 11 "e": 21.463 px, 22 on the plain path, 21 when kerned.
        let mut e = GridGlyph {
            advance: 21.463 / 4.0,
            apart: 0.0,
            pen_width: 488.0,
            shaped: false,
            hinted: None,
            font_size: 11.0,
            run_start: false,
        };
        assert_eq!(device_advance(&e), 22);
        e.shaped = true;
        assert_eq!(device_advance(&e), 21);
    }

    #[test]
    fn writer_moves_once_three_units_astray() {
        // Arial 14 "_" is 556 units, its 31 px 553.6: Word moves 5 back every
        // second glyph (buffalo_main_street_site_inspection).
        let g = run(&[556.0 * 0.014; 5], 14.0);
        let drawn: Vec<_> = drawn_positions(72.0, 72.0, 612.0, &g[..5]).collect();
        let moves: Vec<_> = drawn
            .windows(2)
            .map(|d| (556.0 - (d[1] - d[0]) / 0.014).round())
            .collect();
        assert_eq!(moves, [0.0, 5.0, 0.0, 5.0]);
        // A move right loses a unit: 9 px at 10pt are 900 units for 894.
        let g = run(&[8.94, 8.94], 10.0);
        let drawn: Vec<_> = drawn_positions(72.0, 72.0, 612.0, &g).collect();
        assert!((drawn[1] - drawn[0] - 8.99).abs() < 1e-3);
    }

    #[test]
    fn a_run_start_returns_to_the_device_grid() {
        let w = 443.848 * 12.0 / 1000.0;
        let mut g = run(&[w; 40], 12.0);
        g[20].run_start = true;
        let drawn: Vec<_> = drawn_positions(72.0, 72.0, 612.0, &g).collect();
        // 20 glyphs on, 425 px (the exact 426.1 less the pixel the steps may
        // lag): 72 + 106.25pt on the grid, stretched by 0.075pt.
        assert!((drawn[20] - 178.325).abs() < 1e-3, "{}", drawn[20]);
        assert!(drawn[19] < drawn[20]);
    }

    #[test]
    fn text_starts_stretch_over_the_page_width() {
        // Where Word's references draw starts at these device places.
        for (width, places) in [
            (
                612.0,
                [
                    (72.0, 72.025),
                    (86.0, 86.025),
                    (91.0, 91.05),
                    (300.0, 300.125),
                    (506.0, 506.2),
                ],
            ),
            (
                595.3,
                [
                    (72.0, 72.025),
                    (84.0, 84.025),
                    (90.0, 90.05),
                    (300.0, 300.125),
                    (506.0, 506.225),
                ],
            ),
        ] {
            for (device, drawn) in places {
                let x = writer_text_x(device, width);
                assert!((x - drawn).abs() < 1e-3, "{device} of {width}: {x}");
            }
        }
        // The whole pixels a line's indents move it come before the stretch.
        let glyph = run(&[5.0], 12.0);
        let x = drawn_positions(300.1, 300.5, 612.0, &glyph).next().unwrap();
        assert!((x - 300.625).abs() < 1e-3, "{x}");
    }

    #[test]
    fn leader_fills_the_page_grid_slots_inside_the_tab() {
        // Arial 10 "_" (5.56pt) draws at a 22 px pitch: a signature line from
        // the margin (283.6 px) to a stop at 214.9pt, 26 glyphs from 71.5pt.
        let xs = leader_positions(5.5615, 284, 860, 612.0);
        assert_eq!(xs.len(), 26);
        assert!((xs[0] - 71.525).abs() < 1e-4);
        assert!((xs[25] - (71.525 + 25.0 * 5.5)).abs() < 1e-3);
        // Arial 10 "." (11.12 px → 11): a slot starting on the tab start counts.
        assert_eq!(leader_positions(2.78, 11 * 30, 11 * 31, 612.0).len(), 1);
        assert!(leader_positions(2.78, 11 * 30 + 1, 11 * 31, 612.0).is_empty());
        // A gap narrower than the glyph holds one when the rounded pitch fits:
        // Arial 10 "_" from a 71.5pt margin to a stop 5.4pt on (308 px).
        assert_eq!(leader_positions(5.5615, 286, 308, 612.0), [71.525]);
        assert!(leader_positions(5.5615, 286, 307, 612.0).is_empty());
        // case10's dots: batches of 32 start at 154.08, 266.10 and 378.15.
        let xs = leader_positions(3.5, 616, 616 + 93 * 14, 612.0);
        for (i, x) in [(0, 154.08), (31, 262.58), (32, 266.1), (64, 378.15)] {
            assert!((xs[i] - x).abs() < 0.006, "{i}: {}", xs[i]);
        }
    }
}
