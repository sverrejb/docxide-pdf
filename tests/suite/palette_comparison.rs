//! Opt-in palette comparison (`DOCXIDE_PALETTE=1` or `run-tests.sh --palette`): Word's
//! colours against ours wherever they sit on the page, so a wrong blue or a missing fill shows
//! even where Jaccard counts both as ink. Not a baseline and not on the comparison site yet.
//!
//! Per document, coloured ink becomes a palette of colours with amounts. The score is the cost of
//! turning our palette into Word's: ink moved to the nearest colour costs its CIELAB ΔE, ink
//! missing on either side costs `MISSING_DE`; 1 is the same colours in the same amounts.
use crate::visual_comparison::prepared_fixtures;
use rayon::prelude::*;
use serde::Serialize;
use std::collections::HashMap;
use std::fmt::Write as _;
use std::fs;
use std::path::{Path, PathBuf};

/// Below this chroma a pixel reads as black, grey or white, which Jaccard already scores.
const CHROMA_MIN: f32 = 8.0;
/// Colours closer than this are one palette entry.
const CLUSTER_DE: f32 = 6.0;
/// Colours further apart than this are simply different; also the cost of missing or extra ink.
const MISSING_DE: f32 = 30.0;
/// Coloured pixels at 150 dpi below which a document is not scored: under it one thicker
/// rule line swings the score (case139–case150 carry about 460).
const MIN_MASS: u64 = 1000;
/// Palette entries reported: at least this share of Word's coloured ink.
const ROW_SHARE: f64 = 0.01;
const REPORT_WORST: usize = 15;
/// Gradients make dozens of entries; the JSON keeps them all.
const REPORT_COLOURS: usize = 8;

#[derive(Clone, Copy, Default)]
struct Bin {
    lab: [f64; 3],
    rgb: [f64; 3],
    mass: u64,
}

impl Bin {
    fn centre(&self) -> [f32; 3] {
        self.lab.map(|v| (v / self.mass as f64) as f32)
    }
    fn add(&mut self, o: &Bin) {
        (0..3).for_each(|k| {
            self.lab[k] += o.lab[k];
            self.rgb[k] += o.rgb[k];
        });
        self.mass += o.mass;
    }
    fn hex(&self) -> String {
        let c = self
            .rgb
            .map(|v| (v / self.mass as f64).round().clamp(0.0, 255.0) as u8);
        format!("#{:02X}{:02X}{:02X}", c[0], c[1], c[2])
    }
}

fn de(a: [f32; 3], b: [f32; 3]) -> f32 {
    ((a[0] - b[0]).powi(2) + (a[1] - b[1]).powi(2) + (a[2] - b[2]).powi(2)).sqrt()
}

/// sRGB (D65) to CIELAB.
fn lab(rgb: [u8; 3]) -> [f32; 3] {
    let lin = rgb.map(|c| {
        let c = c as f32 / 255.0;
        if c > 0.04045 {
            ((c + 0.055) / 1.055).powf(2.4)
        } else {
            c / 12.92
        }
    });
    let xyz = [
        (0.4124 * lin[0] + 0.3576 * lin[1] + 0.1805 * lin[2]) / 0.95047,
        0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2],
        (0.0193 * lin[0] + 0.1192 * lin[1] + 0.9505 * lin[2]) / 1.08883,
    ];
    let f = xyz.map(|t| {
        if t > 0.008856 {
            t.cbrt()
        } else {
            7.787 * t + 16.0 / 116.0
        }
    });
    [
        116.0 * f[1] - 16.0,
        500.0 * (f[0] - f[1]),
        200.0 * (f[1] - f[2]),
    ]
}

/// Adds a page's coloured pixels to `bins` (CIELAB quantised to 3 units). Antialiased edges
/// blend toward white and would invent in-between colours, so a pixel counts only when it is
/// as strong as its strongest 3×3 neighbour; a 1-px line is its own strongest neighbour.
fn add_page(path: &Path, bins: &mut HashMap<[i32; 3], Bin>) -> Result<(), String> {
    let img = image::open(path)
        .map_err(|e| format!("{}: {e}", path.display()))?
        .to_rgb8();
    let (w, h) = (img.width() as usize, img.height() as usize);
    let labs: Vec<[f32; 3]> = img.pixels().map(|p| lab(p.0)).collect();
    let strength: Vec<f32> = labs.iter().map(|&l| de(l, [100.0, 0.0, 0.0])).collect();
    for y in 0..h {
        for x in 0..w {
            let i = y * w + x;
            let [l, a, b] = labs[i];
            if strength[i] <= 8.0 || a.hypot(b) < CHROMA_MIN {
                continue;
            }
            let mut strongest = 0f32;
            for ny in y.saturating_sub(1)..(y + 2).min(h) {
                for nx in x.saturating_sub(1)..(x + 2).min(w) {
                    strongest = strongest.max(strength[ny * w + nx]);
                }
            }
            if strength[i] < 0.9 * strongest {
                continue;
            }
            let key = [l, a, b].map(|v| (v / 3.0).round() as i32);
            let rgb = img.as_raw()[i * 3..i * 3 + 3].iter().map(|&c| c as f64);
            let e = bins.entry(key).or_default();
            e.lab
                .iter_mut()
                .zip([l, a, b])
                .for_each(|(s, v)| *s += v as f64);
            e.rgb.iter_mut().zip(rgb).for_each(|(s, v)| *s += v);
            e.mass += 1;
        }
    }
    Ok(())
}

/// A document's coloured ink in CIELAB bins 3 units wide.
fn fine_bins(pages: &[PathBuf]) -> Result<HashMap<[i32; 3], Bin>, String> {
    let mut bins = HashMap::new();
    for p in pages {
        add_page(p, &mut bins)?;
    }
    Ok(bins)
}

/// Palette entries, heaviest colour first.
fn cluster(bins: impl IntoIterator<Item = Bin>) -> Vec<Bin> {
    let mut bins: Vec<Bin> = bins.into_iter().filter(|b| b.mass > 0).collect();
    bins.sort_by_key(|b| std::cmp::Reverse(b.mass));
    // ponytail: greedy leader clustering by mass; k-means if gradients ever need a finer palette.
    let mut leaders: Vec<Bin> = Vec::new();
    for b in &bins {
        match leaders
            .iter_mut()
            .find(|l| de(l.centre(), b.centre()) < CLUSTER_DE)
        {
            Some(l) => l.add(b),
            None => leaders.push(*b),
        }
    }
    leaders.sort_by_key(|b| std::cmp::Reverse(b.mass));
    leaders
}

/// Mean cost per unit of coloured ink. Ink in the same fine bin on both sides cancels first:
/// clustering the two sides separately places their palette entries differently in a smooth
/// gradient, which cost case12 (pixels within ΔE 0.5 of Word's) 4 units.
fn cost(word: &HashMap<[i32; 3], Bin>, ours: &HashMap<[i32; 3], Bin>) -> f64 {
    let total = word
        .values()
        .map(|b| b.mass)
        .sum::<u64>()
        .max(ours.values().map(|b| b.mass).sum());
    if total == 0 {
        return 0.0;
    }
    let shrink = |b: &Bin, f: u64| {
        let k = (b.mass - f) as f64 / b.mass as f64;
        Bin {
            lab: b.lab.map(|v| v * k),
            rgb: b.rgb.map(|v| v * k),
            mass: b.mass - f,
        }
    };
    let (mut shared, mut word_rest, mut ours_rest) = (0.0, Vec::new(), Vec::new());
    for (key, w) in word {
        match ours.get(key) {
            Some(o) => {
                let f = w.mass.min(o.mass);
                shared += f as f64 * de(w.centre(), o.centre()) as f64;
                word_rest.push(shrink(w, f));
            }
            None => word_rest.push(*w),
        }
    }
    for (key, o) in ours {
        let f = word.get(key).map_or(0, |w| w.mass.min(o.mass));
        ours_rest.push(shrink(o, f));
    }
    let (word_rest, ours_rest) = (cluster(word_rest), cluster(ours_rest));
    let rest_total = word_rest
        .iter()
        .map(|b| b.mass)
        .sum::<u64>()
        .max(ours_rest.iter().map(|b| b.mass).sum());
    (shared + transport(&word_rest, &ours_rest).0 * rest_total as f64) / total as f64
}

/// Mean cost per unit of coloured ink (0..=MISSING_DE) and the flows (word, ours, mass).
/// ponytail: greedy nearest-pair transport approximates the earth mover's distance; an exact
/// LP if the rankings ever look wrong.
fn transport(word: &[Bin], ours: &[Bin]) -> (f64, Vec<(usize, usize, u64)>) {
    let mut wm: Vec<u64> = word.iter().map(|b| b.mass).collect();
    let mut om: Vec<u64> = ours.iter().map(|b| b.mass).collect();
    let total = wm.iter().sum::<u64>().max(om.iter().sum());
    if total == 0 {
        return (0.0, Vec::new());
    }
    let mut pairs: Vec<(f32, usize, usize)> = (0..word.len())
        .flat_map(|i| (0..ours.len()).map(move |j| (i, j)))
        .map(|(i, j)| (de(word[i].centre(), ours[j].centre()).min(MISSING_DE), i, j))
        .collect();
    pairs.sort_by(|a, b| a.0.total_cmp(&b.0));
    let (mut cost, mut flows) = (0.0, Vec::new());
    for (d, i, j) in pairs {
        let f = wm[i].min(om[j]);
        if f == 0 {
            continue;
        }
        cost += f as f64 * d as f64;
        wm[i] -= f;
        om[j] -= f;
        flows.push((i, j, f));
    }
    let unmoved = wm.iter().sum::<u64>() + om.iter().sum::<u64>();
    (
        (cost + unmoved as f64 * MISSING_DE as f64) / total as f64,
        flows,
    )
}

#[derive(Serialize)]
struct Colour {
    word: String,
    word_share: f64,
    ours: Option<String>,
    ours_share: f64,
    delta_e: Option<f32>,
}

#[derive(Serialize)]
struct Row {
    case: String,
    score: f64,
    word_ink: u64,
    our_ink: u64,
    colours: Vec<Colour>,
    ours_only: Vec<(String, f64)>,
}

fn compare(
    case: &str,
    word_bins: &HashMap<[i32; 3], Bin>,
    ours_bins: &HashMap<[i32; 3], Bin>,
) -> Option<Row> {
    let (word, ours) = (
        cluster(word_bins.values().copied()),
        cluster(ours_bins.values().copied()),
    );
    let (word, ours) = (&word[..], &ours[..]);
    let wmass: u64 = word.iter().map(|b| b.mass).sum();
    let omass: u64 = ours.iter().map(|b| b.mass).sum();
    if wmass.max(omass) < MIN_MASS {
        return None;
    }
    let cost = cost(word_bins, ours_bins);
    let (_, flows) = transport(word, ours);
    let share = |m: u64| m as f64 / wmass.max(1) as f64;
    let colours = word
        .iter()
        .enumerate()
        .filter(|(_, b)| share(b.mass) >= ROW_SHARE)
        .map(|(i, b)| {
            let partner = flows
                .iter()
                .filter(|f| f.0 == i)
                .max_by_key(|f| f.2)
                .map(|f| &ours[f.1]);
            let d = partner.map(|p| de(b.centre(), p.centre()));
            let near = partner.filter(|_| d.is_some_and(|d| d < MISSING_DE));
            Colour {
                word: b.hex(),
                word_share: share(b.mass),
                ours: near.map(Bin::hex),
                ours_share: near.map_or(0.0, |p| share(p.mass)),
                delta_e: d.filter(|_| near.is_some()),
            }
        })
        .collect();
    let ours_only = ours
        .iter()
        .filter(|o| share(o.mass) >= ROW_SHARE)
        .filter(|o| {
            word.iter()
                .all(|w| de(w.centre(), o.centre()) >= MISSING_DE)
        })
        .map(|o| (o.hex(), share(o.mass)))
        .collect();
    Some(Row {
        case: case.to_string(),
        score: 1.0 - cost / MISSING_DE as f64,
        word_ink: wmass,
        our_ink: omass,
        colours,
        ours_only,
    })
}

/// Word for Mac's Quartz export (the desktop references) colour-manages what it draws.
fn quartz_reference(case: &str) -> bool {
    fs::read(Path::new("tests/fixtures").join(case).join("reference.pdf"))
        .is_ok_and(|pdf| pdf.windows(13).any(|w| w == b"macOS Version"))
}

fn report(rows: &[Row], skipped_quartz: usize) -> String {
    let pct = |v: f64| format!("{:.0}%", v * 100.0);
    let at = |p: f64| rows[((rows.len() - 1) as f64 * p) as usize].score * 100.0;
    let mut out = String::new();
    let _ = writeln!(
        out,
        "Palette comparison: {} documents with colour ({skipped_quartz} Quartz references left out)",
        rows.len()
    );
    if rows.is_empty() {
        return out;
    }
    let _ = writeln!(
        out,
        "  median {:.1}, 10th percentile {:.1}, below 90: {}\n",
        at(0.5),
        at(0.1),
        rows.iter().filter(|r| r.score < 0.9).count()
    );
    for r in rows.iter().take(REPORT_WORST) {
        let _ = writeln!(
            out,
            "  {}  {:.1}  (coloured ink: Word {}, ours {})",
            r.case,
            r.score * 100.0,
            r.word_ink,
            r.our_ink
        );
        for c in r.colours.iter().take(REPORT_COLOURS) {
            let ours = match (&c.ours, c.delta_e) {
                (Some(h), Some(d)) => format!("{h} {:>4}  ΔE {d:.1}", pct(c.ours_share)),
                _ => "missing".into(),
            };
            let _ = writeln!(out, "      {} {:>4} → {ours}", c.word, pct(c.word_share));
        }
        for (h, s) in &r.ours_only {
            let _ = writeln!(out, "      not in Word → {h} {:>4}", pct(*s));
        }
    }
    out
}

#[test]
fn palette_comparison() {
    if std::env::var_os("DOCXIDE_PALETTE").is_none() {
        println!(
            "palette_comparison skipped — opt in with DOCXIDE_PALETTE=1 or ./tools/run-tests.sh --palette"
        );
        return;
    }
    let fixtures: Vec<_> = prepared_fixtures()
        .iter()
        // Markup references are local exports whose author colours follow the exporting machine.
        .filter(|f| !f.name.ends_with("@markup"))
        .collect();
    let (quartz, fixtures): (Vec<_>, Vec<_>) = fixtures
        .into_iter()
        .partition(|f| quartz_reference(&f.name));
    let mut rows: Vec<Row> = fixtures
        .par_iter()
        .filter_map(|f| {
            let pal = |p| {
                fine_bins(p)
                    .map_err(|e| println!("  [ERROR] {}: {e}", f.name))
                    .ok()
            };
            compare(&f.name, &pal(&f.ref_pages)?, &pal(&f.gen_pages)?)
        })
        .collect();
    rows.sort_by(|a, b| a.score.total_cmp(&b.score));
    let text = report(&rows, quartz.len());
    println!("\n{text}");
    let _ = fs::write("tests/output/palette_report.txt", &text);
    let _ = fs::write(
        "tests/output/palette_scores.json",
        serde_json::to_string_pretty(&rows).unwrap(),
    );
}

#[cfg(test)]
mod tests {
    use super::*;

    fn bin(lab: [f32; 3], mass: u64) -> Bin {
        Bin {
            lab: lab.map(|v| v as f64 * mass as f64),
            rgb: [0.0; 3],
            mass,
        }
    }

    #[test]
    fn identical_gradient_costs_nothing() {
        let ramp: HashMap<[i32; 3], Bin> = (0..40)
            .map(|i| {
                (
                    [20 + i, 10, -10],
                    bin([60.0 + i as f32 * 3.0, 30.0, -30.0], 50 + i as u64 * 7),
                )
            })
            .collect();
        assert!(cost(&ramp, &ramp) < 1e-6);
    }

    #[test]
    fn white_is_lab_white() {
        let [l, a, b] = lab([255, 255, 255]);
        assert!((l - 100.0).abs() < 0.05 && a.abs() < 0.05 && b.abs() < 0.05);
    }

    #[test]
    fn transport_costs() {
        let blue = bin([40.0, 10.0, -50.0], 100);
        let near_blue = bin([42.0, 10.0, -50.0], 100);
        let green = bin([50.0, -50.0, 40.0], 100);
        assert_eq!(transport(&[blue], &[blue]).0, 0.0);
        assert!((transport(&[blue], &[near_blue]).0 - 2.0).abs() < 1e-3);
        assert_eq!(transport(&[blue], &[green]).0, MISSING_DE as f64);
        assert_eq!(transport(&[blue], &[]).0, MISSING_DE as f64);
        // Half the ink missing costs half.
        assert!((transport(&[bin([40.0, 10.0, -50.0], 200)], &[blue]).0 - 15.0).abs() < 1e-3);
    }
}
