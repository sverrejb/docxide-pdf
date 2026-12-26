# Scrape-and-fix workflow tooling

Goal: make the `/scrape-new-fixtures` round (skill in `.claude/skills/scrape-new-fixtures/`,
local only) cheap to run, then able to run over hundreds of corpus documents without a
person in the loop except for approving score drops. Written 2026-12-04 after the first
round (memory `scrape-round-2026-12-03`: 10 fixtures, 7 causes, 9 rule commits, merged).

This is tooling work: no change to `src/` layout rules. Every tool change keeps its
docstring/usage line current and is checked by running it on this round's fixtures.

## What the first round cost, and where the time went

| Step | Cost | Waste |
|---|---|---|
| Download + name 10 | ~1 min | needed `--skip-convert` and an absolute `--manifest` |
| Word export 10 | ~5 min | 5 of 10 failed first time (start-up race), retried by hand; renamed `input.pdf` → `reference.pdf` by hand |
| First visual suite | ~10 min | cold: no seed matched the base commit |
| Triage | hours | a dozen one-off Python snippets (line dumps, font per span, hmtx widths); `line_diff.py` noise |
| Fix loop | 1–3 h per cause | suites took ~1 h when two agents and the lead ran builds at once |
| Before/after page | ~1 h | rebuilt the base commit from `git archive`; `page-metrics` returned nulls until PNGs were pre-rendered |

Fixing is the real bottleneck; getting documents is not (`../docx-corpus/manifest.txt`
lists 566k, Word export takes ~3 s each).

### Second round (2026-12-04): what still cost time

- `tools/word_export.py` is not executable in a fresh worktree: run it with
  `uv run --offline tools/word_export.py`. All 10 exports passed first time.
- `git checkout`/`git add` in a `worktree.sh` worktree fail silently in the
  sandbox (read-only `.git/worktrees`); a what-if "reverted" that way stayed
  in the tree for one suite (130 spurious changes). Revert by editing back, or
  run git with the sandbox off.
- The per-case stamp tracks src/ and input.docx, not `DOCXIDE_FONTS`: a
  font what-if needs `rm tests/output/<group>/<case>/generated.pdf` first.
- `font_builds.py` needs the sandbox off (uv cache); run it at triage start,
  it would have named the Garamond Bold Italic mismatch at once.

### Third round (2026-12-04b): what still cost time

- One document failed Word's save twice ("doesn't understand the save as
  message" after the watchdog pressed OK): deleted and replaced with one more
  download, as the skill says.
- Shell commands run with `tests/fixtures` as the working directory leave a
  `.claude/.cc-writes` directory there, and the visual suite then panics
  ("conversion failed in: .claude/.cc-writes"). Run everything from the
  worktree root; delete stray `tests/**/.claude` before a suite.
- Subagents share the session scratchpad: one overwrote the lead's commit
  message file. Give each its own subdirectory in the brief.
- New fixtures are untracked until the end, so a subagent worktree branched
  from the round needs them copied in.
- A per-case run that rewrites `generated.stamp` but leaves `generated.pdf`
  untouched means the bytes were identical, not that the case was skipped.

### Fourth round (2026-12-04c, 20 fixtures): what still cost time

- `run-tests.sh --case X` rewrites `tests/output/latest_scores.json` with that
  one case: accept-baselines then sees a single score. Rerun the full suite (a
  few minutes with caches) before accepting, or back the file up first.
- The CLI never overwrites its output: a probe measured against a stale
  ours.pdf for an hour. `rm -f` the output before every conversion.
- A compat-15 probe generator hid that compat 14 moves a row under a repeated
  header the other way. Probe both modes whenever a rule touches tables.
- isla's reference (October export) was stale: today's Word puts the body
  0.25-0.5pt lower. Re-export the references of any fixture that drops before
  blaming the layout (three of four re-exported with identical text positions).
- An unmerged branch stack (`tabbed-autospace`) already held the top lead and
  landed mid-round with its own page-top table rules: four of this round's
  commits became redundant and were dropped in the rebase. Check
  `git branch -a --no-merged origin/main` before building a lead, and fetch
  before the final suite.

### Fifth round (2026-12-10, 10 fixtures): what still cost time

- Two of ten exports failed first time (one timeout, one "save as"); both
  passed on the retry, as the skill says.
- The shell's working directory drifted into `tests/fixtures` again during
  triage and the full suite panicked on `.claude/.cc-writes`; deleting it from
  inside that directory recreated it at once. Delete with
  `find tests -path '*.claude*' -type d -empty -delete` from the worktree root.
- Labelled probes (put text in each empty paragraph) settle pagination
  questions quickly, but the label must carry the mark's rPr, and a Latin
  label in a CJK document measures the wrong font: use a CJK label there.
- A page-alignment helper that sorted lines by bbox top misreported which page
  diverged; `pdftotext` per page is the reliable first check.
- A rule that adds a break opportunity can shift glyphs 0.2pt through the
  device grid (see roadmap, "Glyph grid restarts at a split word"): check
  -0.1 drops with `word_x_diff.py` against the before PDF.

## Part A — fix the round's friction (do first, in this order)

1. **`tools/word_export.py`: retry pass and `--name`.** ~30 min.
   Collect FAILed jobs and run them once more after the main loop (the first-document race,
   memory `word-export-first-doc-race`; all five failures passed on retry, one "timeout"
   took 3.4 s the second time). Add `--name reference.pdf` so the output is
   `src.with_name(name)`; the existing skip-if-exists keeps old references safe. Then drop
   the `mv` loop from skill §3.

2. **`tools/add_new_cases.py`: delete the old Word path.** ~30 min, net deletion.
   Remove `convert_to_pdf`, `dialog_watcher`, `DISMISS_SCRIPT`, the `input()` gate; accept
   and ignore `--skip-convert` (`download-new.sh` passes it). Resolve `MANIFEST` and
   `DOWNLOAD_DIR` from `git rev-parse --git-common-dir`, so a worktree uses the main
   checkout's paths (`DOWNLOAD_DIR` has the same bug, which defeats the already-downloaded
   filter). Print the new case directories at the end. Optional `--export`: call
   `word_export.py --name reference.pdf` on them.

3. **`page-metrics` (`tools/src/bin/page_metrics.rs`): no silent nulls.** ~20 min.
   It reads pre-rendered `page_NNN.png` (150 dpi) and returns `null` scores when a dir is
   missing or empty (`collect_page_pngs(...).unwrap_or_default()`). Call the harness's
   `metrics::screenshot_pdf` (or the stale-check variant) for both PDFs first; exit 1 if a
   side still has no pages. Update the usage line.

4. **`tools/line_diff.py`: key rows on the baseline.** ~30 min.
   It keys on `round(bbox top)`, which moves with glyph heights ("программы" without
   ascenders sat 4pt "lower"), and merges table cells of one row into one line. Use the
   first char's baseline (as `word_x_diff.py`/`pdf_lines.py` do) and split fragments at a
   large x gap, printing cells separately.

5. **`tools/worktree.sh seed()`: seed from a near ancestor.** ~30 min.
   It refuses any run whose `src`/`Cargo.*` differ. An unchanged PDF keeps its mtime
   (`tests/common/mod.rs`, `cached`), so allow `src` and `Cargo.*` to differ (keep the
   `tests/common`, `tests/suite` and fixture checks) and `touch src/lib.rs` after seeding:
   every fixture reconverts (~70 s), only changed PDFs are re-scored.

6. **`tools/ab_view.py`: the before/after page.** ~1.5 h.
   Today it calls `tools/target/debug/vdiff`, which no longer exists. Rewrite it to take
   `<label> <before: cli binary or pdf dir> <after: cli binary or pdf dir> <group/case>...`,
   rasterise with mutool, score with `page-metrics`, pick per case the page with the lowest
   per-page Jaccard (or `--pages`), and write `tests/output/ab/<label>/index.html` + JPEGs
   (Word | before | after, scores table) ready for `publish_files`. The skill's step 4 keeps
   `tests/output/before-scraped/` as the "before" dir. The 2026-12-04 page (artifact "Scrape round
   2026-12-03") is the target look.

7. **`tools/line_fit.py`: one measuring tool.** ~1.5 h, the only new file.
   `line_fit.py <pdf> <page> <text-substring>`: for each matching line, the font per span,
   the summed advances and kern pairs from the font file (fontTools, `# /// script` header),
   the measure from the docx section/cell (or `--measure pt`), and the slack. Replaces the
   one-off snippets used for the strict-fit, ligature and Arial CYR findings. Run with
   `uv run --offline` (uv lock hang with parallel agents).

Done when: a dry run of skill steps 2–4 on 3 new fixtures needs no manual rename, no
retries by hand and no ad-hoc script; `ab_view.py` reproduces the 2026-12-03 page from
`before-scraped/` and the branch head.

## Part B — hundreds of documents (after A)

Split harvesting from fixing; only the harvest needs this Mac (Word, private fonts).

1. **Harvest** (`tools/harvest.py`, unattended): download N, export online, convert and score
   into a corpus directory outside `tests/fixtures` (reuse `corpus_score.py`'s layout and
   scoring, see memory `external-corpus-location`), one TSV row per document: J, SSIM, pages
   ref/ours, missing fonts (`Conversion::missing_fonts`; needs a CLI flag, see A-note),
   first-divergence signature. ~300 documents ≈ 20 min export + conversion; keep the Mac
   awake (`caffeinate -i`), Word not in use.
2. **Triage** (`tools/cause_queue.py`): group rows by signature — missing font (name), page
   count off, first divergent line kind (wrap/height/float/table/missing glyphs) — and
   write a ranked queue (`tests/output/cause_queue.json`: cause, documents, pages, two
   representatives). Ranking: documents × pages, as skill §5.
3. **Fix** (queued): one headless `claude -p` per cause in its own worktree, the way the case
   browser's Fix button runs annotation fixes (`tools/src/bin/case_browser/jobs.rs`: worktree
   setup, `CARGO_TARGET_DIR`, log file). At most 2–3 at once (suite load). Each job promotes
   its 1–2 representatives into `tests/fixtures/scraped/`, commits one rule per commit on
   `fix/cause-<id>`, and never accepts a drop.
4. **Review**: once a day the user approves drops in one batch; the lead cherry-picks the
   branches, runs the full suite once, accepts, pushes.

Throughput to expect: ~10–12 causes per night with 3 jobs. Only representatives become
fixtures (each scraped fixture is ~0.4 MB and adds suite time), so the suite grows by
causes, not by documents.

A-note: `Conversion::missing_fonts` has no CLI output; add `--list-missing-fonts`
(with `env = "DOCXIDE_…"`, per CLAUDE.md) or print it from `analyze-fixtures --fonts`.

## Not in scope

Layout rules found by the harvest (they go to their own focus docs/roadmap), cloud runs (no
Word, no private fonts there), changing the skill's standing rules (derive from Word, one
commit per rule, drops need the user).

## Hunt mode (first run 2026-12-10/12)

- `/scrape-new-fixtures hunt 5`: 4 batches of 12 downloads, 24 Word exports
  for 5 hits (about one hit per five exports) plus 2 over quota; 43 rejects
  queued in `downloads/untracked-queue` with `why.txt`.
- The novelty census found little (rare elements were mostly rsid/protection
  noise); the structure counts (tables, anchors, text boxes, CJK) did the
  ranking.
- Probe economy: one export can carry a whole sweep. Use one section per
  variant (each with its own first-page footer) and 2pt exact body lines to
  read a body limit to 2pt, or 200+ rows stepping the right indent 0.1pt to
  read a squeeze threshold. Two exports settled two rules.
- Second run (2026-12-26, `hunt 10`): 10 hits in 30 exports. The corpus site
  answered HTTP 429 in the third download batch (`add_new_cases.py` now
  stops after five failures in a row). `downloads/` holds every over-fetched
  candidate no round used (each batch of 12 fetches 36): 735 documents. Ranking
  that whole pool with `novelty.py` and keeping the names `src/` never
  mentions (grep each rare element) gave 7 hits in 10 successful exports,
  against 4 in 12 for fresh batches of 12. A pre-conversion with the release
  binary gives the page count, to leave out 80-page documents.
- Six pool documents timed out in Word at 120 s (two again on retry). Cause
  not looked at; they sit in the queue without a reference.
- Two subagents can find the same rule (the list-label tab stop came back
  from both): cherry-pick one and skip the other by subject. A rule measured
  on one pair can break other compat modes: the merged suite, not the
  agent's `--case` runs, is the check.
- Before the push, `git fetch`, rebase, re-run the full suite and re-accept.
  Audit `tests/baselines.json` against origin/main per metric: the dry-run
  display rounds to 0.1, so it hid a −0.04 J drop.
