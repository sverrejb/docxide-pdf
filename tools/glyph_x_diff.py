#!/usr/bin/env python3
"""Horizontal glyph error against Word: the x of every text start in the
reference (the first glyph of a BT..ET block) and of every glyph, compared
with the same character drawn at the same place in the generated PDF.

    python3 tools/glyph_x_diff.py <output-dir> [--json out.json] [--case substring]...
    python3 tools/glyph_x_diff.py --compare before.json after.json [case...]

<output-dir> is a tests/output tree (<group>/<case>/generated.pdf). Prints the
share of starts within 0.006pt by x range. "on lattice" looks at the reference
alone: starts at n px * W / (W - 1 px) rounded to 0.1 px (1 px = 0.25pt).
Desktop (Quartz) references are left out.
"""
import argparse, collections, json, re, subprocess, sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
HIT = 0.006
SHARDS = 8
BANDS = [0, 75, 150, 300, 450, 1e9]
TAG = re.compile(r'<(page|fill_text|stroke_text|clip_text|ignore_text|span|g) ([^>]*)>')
ATTR = re.compile(r'(\w+)="([^"]*)"')


def trace(pdf):
    """(tag, attributes) of the pages, texts and glyphs mutool draws."""
    xml = subprocess.run(['mutool', 'draw', '-F', 'trace', '-o', '-', str(pdf)],
                         capture_output=True).stdout.decode('utf-8', 'replace')
    return ((kind, dict(ATTR.findall(attrs))) for kind, attrs in TAG.findall(xml))


def is_quartz(pdf):
    info = subprocess.run(['mutool', 'show', str(pdf), 'trailer/Info'], capture_output=True).stdout
    return b'Quartz' in info


def pages(pdf):
    """[(width, [(char, x, y, starts a text block)])] of each page."""
    out = []
    for kind, a in trace(pdf):
        if kind == 'page':
            box = [float(v) for v in a['mediabox'].split()]
            out.append((box[2] - box[0], []))
        elif kind not in ('g', 'span'):
            ctm = [float(v) for v in a['transform'].split()]
            first = kind != 'ignore_text'
            upright = abs(ctm[1]) < 1e-6 and abs(ctm[2]) < 1e-6
        elif kind == 'g' and upright:
            x, y = float(a['x']), float(a['y'])
            ch = a.get('unicode', '')
            out[-1][1].append((ch, ctm[0] * x + ctm[4], ctm[3] * y + ctm[5], first))
            first = False
    return out


def lattice(x, width):
    w = round(width * 4) / 4
    # Word writes five significant digits: 150.575 comes out as 150.58.
    digits = 2 if x >= 100 else 3
    stretch = lambda n: round(round(n * 0.25 * w / (w - 0.25) / 0.025) * 0.025 + 1e-6, digits)
    n = round(x * (w - 0.25) / w * 4)
    return min(abs(stretch(k) - x) for k in (n - 1, n, n + 1))


def case_rows(args):
    name, ref, gen = args
    if is_quartz(ref):
        return name, None
    starts, glyphs = [], []
    for (width, theirs), (_, ours) in zip(pages(ref), pages(gen)):
        index = collections.defaultdict(list)
        for ch, x, y, _ in ours:
            index[ch, round(y)].append((x, y))
        for ch, x, y, first in theirs:
            if not ch.strip():
                continue
            near = [(abs(gx - x), gx - x) for k in (-1, 0, 1) for gx, gy in index[ch, round(y) + k]
                    if abs(gx - x) < 0.8 and abs(gy - y) < 1]
            if near:
                d = min(near)[1]
                glyphs.append(abs(d))
                if first:
                    starts.append((round(x, 3), round(d, 4), lattice(x, width) < 0.002))
    return name, {'starts': starts, 'glyphs': len(glyphs), 'glyph_err': sum(glyphs) / max(1, len(glyphs))}


def summary(r):
    s = r['starts']
    n = max(1, len(s))
    return (sum(abs(d) <= HIT for _, d, _ in s) / n, sum(abs(d) for _, d, _ in s) / n, r['glyph_err'])


def table(rows):
    print(f"{'x range':>12} {'starts':>8} {'<=0.006':>8} {'mean dx':>8} {'mean|dx|':>8} {'on lattice':>10}")
    allv = [s for r in rows.values() for s in r['starts']]
    for lo, hi in [*zip(BANDS, BANDS[1:]), (-1e9, 1e9)]:
        v = [s for s in allv if lo <= s[0] < hi]
        if v:
            n = len(v)
            label = 'all' if lo < 0 else f'{lo:g}-{hi:g}' if hi < 1e9 else f'{lo:g}+'
            print(f"{label:>12} {n:8} {sum(abs(s[1]) <= HIT for s in v) / n:8.1%} {sum(s[1] for s in v) / n:+8.4f}"
                  f" {sum(abs(s[1]) for s in v) / n:8.4f} {sum(s[2] for s in v) / n:10.1%}")
    g = sum(r['glyphs'] for r in rows.values())
    print(f"glyphs {g}, mean|dx| {sum(r['glyphs'] * r['glyph_err'] for r in rows.values()) / max(1, g):.4f}")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('output', nargs='*')
    p.add_argument('--json')
    p.add_argument('--case', action='append', default=[])
    p.add_argument('--compare', action='store_true')
    p.add_argument('--shard', type=int, help=argparse.SUPPRESS)
    a = p.parse_args()
    if a.compare:
        before, after = (json.loads(Path(f).read_text()) for f in a.output[:2])
        for name in a.output[2:] or sorted(before):
            for k in (k for k in before if name in k and k in after):
                b, c = summary(before[k]), summary(after[k])
                print(f'{k:70} hit {b[0]:.0%} -> {c[0]:.0%}  start|dx| {b[1]:.3f} -> {c[1]:.3f}  glyph|dx| {b[2]:.3f} -> {c[2]:.3f}')
        return
    jobs = []
    for gen in sorted(Path(a.output[0]).glob('*/*/generated.pdf')):
        name = f'{gen.parent.parent.name}/{gen.parent.name}'
        ref = ROOT / 'tests/fixtures' / name / 'reference.pdf'
        if ref.exists() and (not a.case or any(c in name for c in a.case)):
            jobs.append((name, str(ref), str(gen)))
    if a.shard:
        json.dump([r for r in map(case_rows, jobs[a.shard - 1::SHARDS]) if r[1]], sys.stdout)
        return
    # One process a shard: the sandbox denies multiprocessing its semaphores.
    argv = [sys.executable, __file__, *sys.argv[1:], '--shard']
    procs = [subprocess.Popen([*argv, str(k + 1)], stdout=subprocess.PIPE) for k in range(SHARDS)]
    rows = dict(sorted(r for p in procs for r in json.loads(p.communicate()[0])))
    print(len(rows), 'cases')
    table(rows)
    if a.json:
        Path(a.json).write_text(json.dumps(rows))


if __name__ == '__main__':
    main()
