#!/usr/bin/env python3
"""Vertical error of baselines against Word: every text baseline of the
reference matched with the same text in the generated PDF, page by page.

    python3 tools/baseline_y_diff.py <output-dir> [--json out.json] [--case substring]...
    python3 tools/baseline_y_diff.py --compare before.json after.json

<output-dir> is a tests/output tree (<group>/<case>/generated.pdf). Prints how
many baselines sit within 0.02pt of Word's, how many are one device pixel
(0.25pt) off, and the same for raised and lowered runs (a short piece of text
1.5 to 9pt above the next baseline) measured against their own line; then the
fixtures with the most one-pixel misses. --compare lists the fixtures whose
count of exact baselines changed. Desktop (Quartz) references are left out.
"""
import argparse, collections, difflib, json, sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import glyph_x_diff as glyphs

ROOT = Path(__file__).resolve().parent.parent
HIT = 0.02


def lines(pdf):
    """[[(y, text start, x)]] of each page's baselines, top to bottom."""
    pages = []
    for _, page in glyphs.pages(pdf):
        rows = collections.defaultdict(list)
        for ch, x, y, _ in page:
            if ch.strip():
                rows[round(y, 2)].append((x, ch))
        pages.append([(y, ''.join(c for _, c in sorted(rows[y]))[:24]) for y in sorted(rows)])
    return pages


def case_rows(job):
    """(name, [(page, Word's y, ours - Word's, text)]) of the baselines both PDFs have."""
    name, ref, gen = job
    try:
        if glyphs.is_quartz(ref):
            return name, None
        word, ours = lines(ref), lines(gen)
    except Exception:
        return name, None
    rows = []
    for page, (w, o) in enumerate(zip(word, ours)):
        match = difflib.SequenceMatcher(None, [t for _, t in w], [t for _, t in o], autojunk=False)
        for a, b, n in match.get_matching_blocks():
            rows += [(page, w[a + i][0], round(o[b + i][0] - w[a + i][0], 3), w[a + i][1][:12]) for i in range(n)]
    return name, rows


def counts(rows):
    """Baselines: all, exact, a pixel off; scripts: all, exact against their line."""
    c = collections.Counter(n=len(rows))
    for i, (page, y, dy, text) in enumerate(rows):
        c['exact'] += abs(dy) < HIT
        c['pixel'] += 0.2 <= abs(dy) < 0.3
        nxt = rows[i + 1] if i + 1 < len(rows) else None
        if nxt and nxt[0] == page and 1.5 <= nxt[1] - y <= 9 and len(text) <= 6:
            c['scripts'] += 1
            c['scripts_exact'] += abs(dy - nxt[2]) < 0.13
    return c


def compare(before, after):
    a, b = (json.load(open(p)) for p in (before, after))
    for name in sorted(set(a) & set(b)):
        if a[name]['exact'] != b[name]['exact']:
            print('%-60s exact %5d -> %5d of %d' % (name[:60], a[name]['exact'], b[name]['exact'], b[name]['n']))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('out', nargs='?')
    ap.add_argument('--json')
    ap.add_argument('--case', action='append', default=[])
    ap.add_argument('--compare', nargs=2)
    args = ap.parse_args()
    if args.compare:
        return compare(*args.compare)
    if not args.out:
        ap.error('an output directory or --compare')
    jobs = []
    for ref in sorted((ROOT / 'tests/fixtures').glob('*/*/reference.pdf')):
        name = '%s/%s' % (ref.parent.parent.name, ref.parent.name)
        gen = Path(args.out) / name / 'generated.pdf'
        if gen.exists() and (not args.case or any(c in name for c in args.case)):
            jobs.append((name, ref, gen))
    with ThreadPoolExecutor(8) as pool:
        per = {name: counts(rows) for name, rows in pool.map(case_rows, jobs) if rows}
    total = sum(per.values(), collections.Counter())
    print('%d fixtures, %d baselines: %d exact (%.1f%%), %d one pixel off' % (
        len(per), total['n'], total['exact'], 100 * total['exact'] / max(1, total['n']), total['pixel']))
    print('raised and lowered runs: %d of %d on Word\'s offset' % (total['scripts_exact'], total['scripts']))
    for name, c in sorted(per.items(), key=lambda t: -t[1]['pixel'])[:25]:
        if c['pixel']:
            print('  %-58s %5d of %5d exact, %4d a pixel off' % (name[:58], c['exact'], c['n'], c['pixel']))
    if args.json:
        json.dump(per, open(args.json, 'w'))


if __name__ == '__main__':
    sys.exit(main())
