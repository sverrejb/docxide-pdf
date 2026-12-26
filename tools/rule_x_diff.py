#!/usr/bin/env python3
"""Horizontal error of vertical rules against Word: every thin vertical rule
of the generated PDF (table and paragraph borders, filled or stroked)
compared with the nearest one Word draws over the same height.

    python3 tools/rule_x_diff.py <output-dir> [--json out.json] [--case substring]...
    python3 tools/rule_x_diff.py --compare before.json after.json

<output-dir> is a tests/output tree (<group>/<case>/generated.pdf). Prints how
many rules sit within 0.03pt of Word's and a histogram of the rest in steps of
0.05pt (0.25pt is one device pixel); --compare lists the fixtures whose count
of exact rules changed. Desktop (Quartz) references are left out.
"""
import argparse, collections, json, re, subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
HIT = 0.03
PATH = re.compile(r'<(fill_path|stroke_path)([^>]*)>(.*?)</\1>', re.S)
POINT = re.compile(r'x="([-\d.e]+)" y="([-\d.e]+)"')


def rules(pdf):
    """[[(x centre, top, bottom)]] of each page's vertical rules."""
    trace = subprocess.run(['mutool', 'draw', '-F', 'trace', '-o', '-', str(pdf)],
                           capture_output=True, text=True).stdout
    pages = []
    for page in trace.split('<page ')[1:]:
        found = []
        for kind, attrs, body in PATH.findall(page):
            m = re.search(r'transform="([^"]*)"', attrs)
            a, b, c, d, e, f = [float(v) for v in m.group(1).split()] if m else (1, 0, 0, 1, 0, 0)
            points = POINT.findall(body)
            if abs(b) > 1e-6 or abs(c) > 1e-6 or not points or len(points) > 6:
                continue
            xs = [a * float(x) + e for x, _ in points]
            ys = [d * float(y) + f for _, y in points]
            width, height = max(xs) - min(xs), max(ys) - min(ys)
            stroked = kind == 'stroke_path' and width < 0.01
            filled = kind == 'fill_path' and width < 3 and height > 3 * width
            if height > 4 and (stroked or filled):
                found.append(((min(xs) + max(xs)) / 2, min(ys), max(ys)))
        pages.append(found)
    return pages


def case_errors(job):
    """(name, [ours - Word's x of each rule Word has a counterpart of])."""
    name, ref, gen = job
    info = subprocess.run(['mutool', 'show', str(ref), 'trailer/Info'], capture_output=True).stdout
    if b'Quartz' in info:
        return name, None
    errors = []
    for theirs, ours in zip(rules(ref), rules(gen)):
        for x, top, bottom in ours:
            near = [(abs(rx - x), x - rx) for rx, rtop, rbottom in theirs
                    if abs(rx - x) < 1.0 and min(rbottom, bottom) - max(rtop, top) > 2]
            if near:
                errors.append(round(min(near)[1], 3))
    return name, errors


def exact(errors):
    return sum(abs(e) < HIT for e in errors)


def compare(before, after):
    a, b = json.load(open(before)), json.load(open(after))
    rows = sorted((exact(b[k]) - exact(a[k]), k) for k in a if k in b and exact(a[k]) != exact(b[k]))
    for change, k in rows:
        print('%+5d  %4d -> %4d of %4d  %s' % (change, exact(a[k]), exact(b[k]), len(b[k]), k))
    print('net %+d' % sum(change for change, _ in rows))


def main():
    p = argparse.ArgumentParser()
    p.add_argument('out', nargs='?')
    p.add_argument('--json')
    p.add_argument('--case', action='append', default=[])
    p.add_argument('--compare', nargs=2)
    args = p.parse_args()
    if args.compare:
        return compare(*args.compare)
    jobs = []
    for ref in sorted((ROOT / 'tests/fixtures').glob('*/*/reference.pdf')):
        name = '/'.join(ref.parts[-3:-1])
        gen = Path(args.out) / name / 'generated.pdf'
        if gen.exists() and (not args.case or any(c in name for c in args.case)):
            jobs.append((name, ref, gen))
    with ThreadPoolExecutor(8) as pool:
        results = {name: errors for name, errors in pool.map(case_errors, jobs) if errors is not None}
    if args.json:
        json.dump(results, open(args.json, 'w'))
    every = [e for errors in results.values() for e in errors]
    print('%d rules, %d within %.2fpt of Word\'s' % (len(every), exact(every), HIT))
    steps = collections.Counter(round(e / 0.05) * 0.05 for e in every if abs(e) >= HIT)
    for step in sorted(steps):
        print('%+.2f %d' % (step, steps[step]))


if __name__ == '__main__':
    sys.exit(main())
