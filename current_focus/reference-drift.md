# Reference drift — current focus

Handover for checking whether committed `reference.pdf` files still match what
Word's online export produces today. Written 2026-12-08. Nothing in this thread
is automated yet; the work is to build a paced, resumable check and run it.

## 1. Why

- `scraped/isla_language_lesson_plan` dropped 67.3 → 63.8 J on the
  tabbed-autospace branch. Its reference was exported 2026-10-03. A fresh
  online export of the unchanged `input.docx` (2026-12-08) differs from it:
  the header's `o:hr` is a grey 0.5pt two-tone band (was a black 0.75pt
  stroked box) and the body starts 0.25pt lower, exactly where we put it.
  Against the fresh export: branch J 87.2 / S 94.4, main 83.1 / 93.6.
  Probes exported in December could not reproduce the October drawing, which
  cost a night of chasing a "switch" that was Word's build.
- Word's output also drifted once before (`dc0fc19f`, 20 online references
  refreshed, see `git show 009cde6cc:current_focus/online-references.md` §3). The online export runs on
  Microsoft's service, so its build changes without anything changing here.

## 2. Status

- isla's reference was replaced with the 2026-12-08 export (user's decision).
  Its baseline is **not accepted yet**: J/S go up (+19.9 / +2.9) but
  `ua_deficit` goes 0 → 1 (see §4), which needs the user's OK.
- 15 October fixtures were re-exported before the batch was stopped
  (`cases/autofit-indent-*`, `cases/autofit-run-boundaries-*`, the first 15
  alphabetically): all 15 pixel-identical to their references (J = S = 1.0).
  Simple probe documents, so they say little about the scraped ones.
- Nothing else re-exported. The batch was stopped on purpose (§3).

## 3. Constraint: do not flood Word

- **The user stopped a back-to-back re-export of 886 documents: flooding the
  online export gets the account rate limited.** Agree the pace (pause between
  files, cap per day) with the user before any run bigger than a handful.
- Only one process may drive Word (`pgrep -lf word_export` first).
- `word_export.py` skips PDFs that already exist (no `--force`), so a runner
  that calls it per file is resumable; `--keep-word` avoids relaunching Word.
- Earlier rounds used 20 s between files and saw no limit at ~150 exports;
  that is not permission to go faster or bigger.

## 4. Known differences that are not layout

- **Title "in".** Every online export since 2026-12-03 of a document whose
  core.xml `dc:title` is empty carries Title "in" in Info and XMP (33
  fixtures, e.g. czech_kindergarten_catchment_streets, wenzhou_job_application_form;
  the staged file keeps its own name, so the value is not from the path).
  October exports have no title. We write none, so veraPDF rule 7.1-9 (dc:title)
  counts as a `ua_deficit` of 1 for every re-exported reference. The 33 have
  that deficit accepted already. Decide (user) whether it stays accepted or
  the metric ignores a reference title that does not come from the document.
- Tracked-change fixtures: check which revisions view a reference was made
  with before comparing (`--revisions`; see the tracked-changes memory and
  the four local references in CLAUDE.md, which must stay local).

## 5. Inventory (reference CreationDate, 2026-12-08)

| Creator | Month | Fixtures |
|---|---|---|
| Microsoft Word (online) | Feb–Sep 2026 | ~150 |
| Microsoft Word (online) | Oct 2026 | 886 |
| Microsoft Word (online) | Nov 2026 | 173 |
| Microsoft Word (online) | Dec 2026 | 40 (+ isla) |
| Microsoft® Word 2024 / 适用于 Microsoft 365 (desktop) | Oct–Nov | 13 |
| none | various | ~20 |

Desktop references are best effort and stay as they are (CLAUDE.md, memory).
Get the list again with `pdfinfo <ref> | grep -E 'Creator|CreationDate'`.

## 6. Plan

1. **Inventory, no exports.** One row per fixture: reference date and creator,
   document title empty or not, compat mode, and features (VML/`o:hr`,
   DrawingML, charts, East Asian text, fields, tracked changes, tables split
   over pages). Group into export batches (same day).
2. **Sentinels per batch.** Re-export 2–3 fixtures per batch chosen to cover
   different features, plus every fixture with an `o:hr` (the one feature
   known to have changed). Identical → batch clean. Different → find the
   feature, then re-export only that batch's fixtures with it.
3. **Paced runner.** One export at a time, a pause between files and a cap
   per day (values from the user), resumable, every result written to a
   ledger (e.g. `tests/output/ref_drift/ledger.jsonl`): case, old vs new
   reference J/S (`page-metrics` on two references), our J/S against both.
4. **Decide per batch.** Replacing a fixture reference is the user's call:
   show the ledger rows that differ, with our scores against both
   references. Accepting the resulting baselines follows the usual rule
   (improvements yourself, drops with approval).
5. **Make drift visible next time.** Have `word_export.py` record the Word
   version (and export date) beside each reference it writes, so a later
   change of build shows up without a bisect.

## 7. How to compare two references

```bash
mutool draw -F png -r 150 -o old/page_%03d.png old.pdf
mutool draw -F png -r 150 -o new/page_%03d.png new.pdf
tools/target/release/page-metrics --no-a11y --no-text old.pdf new.pdf old new
```
`tools/pdf_lines.py <pdf> <page> [ymin ymax]` (page is positional) shows
where baselines and rules moved.
