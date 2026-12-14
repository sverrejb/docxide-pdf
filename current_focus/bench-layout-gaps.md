# Bench layout gaps (neurotic_docx_bench, issue #188)

Handover for the layout gaps that remain on the 2026-12 benchmark run when
fonts are present. Analysis only: nothing here is fixed. Written 2026-12-14.
Measured with a build of `13305f90a` (0.23.2; the font-discovery commits
landed on `main` after it). The regression bisect in §2 ends at
`009cde6cc` (0.23.1). The bench ran 0.23.0. Font discovery on
the bench host (Word for Mac's DFonts, Office CloudFonts) is a separate
thread and is not covered here.

**References.** Every reference in this corpus is a Word for Mac *local*
export (Quartz, All Markup view, 0.24pt grid), not the online export we
match. A cause seen only here is a hypothesis until an online export of a
probe confirms it (`tools/word_export.py --preset online`). See also
`current_focus/external-corpus-worst20.md` (same corpus, earlier round).

**Scores.** Jaccard ×100 on ink pixels at 150 dpi, mean over pages, scored
with `tools/corpus_score.py`'s `score()` (`--markup`, `DOCXIDE_FONTS=fonts/`).
Our scorer agrees with the bench's own numbers for our 0.23.0 run (median
|Δ| 0.8 over 928 documents). "Target" below is the leading competitor's
per-document Jaccard on the bench. "Gap" is target − ours (default build,
fonts mirror). "Gap after geometry" is target − the local-geometry
experiment of §1.

Document ids are `<group>/<stem prefix>`. Glob them in the corpus as
`<group>/docx/<prefix>*`; for redlines, use `<prefix>*redline_<id>`.

## 1. Read first: export mode outweighs every layout cluster

Word for Mac's local export puts glyphs and baselines on a different grid
than the online export we model:
- Baselines sit on exact 0.24pt multiples (108.48, 124.56, 145.20…). Line
  pitches are quantised to 0.24 (11.52, 17.28/17.52/17.76).
- Glyph x positions follow the exact advances. There is no 288 dpi device
  grid (`src/pdf/glyph_grid.rs`).
- Drawn font sizes are 0.24 multiples (11 → 11.04, 10 → 10.08), though
  advances use the nominal size.

At 150 dpi, a 0.3pt x drift late in a line or a 0.25–0.5pt baseline offset
costs 15–30 Jaccard on a page that is otherwise identical.

**Experiment.** This was a throwaway build, not committed. It made three
edits:
1. `device_grid` (`line_render.rs`) returns no positions, so glyphs use
   exact advances.
2. `quarter_pt` and `to_grid` round to 0.24 instead of 0.25.
3. `writer_stretched` stretches by 0.24.

It is a crude proxy: rounding to 0.24 through `quarter_pt` also moves
indents and rules, and on its own (with the grid kept) it lowered 21 of a
155-document sample. Font-size quantisation was not modelled.

| | n | ours (default) | ours (local geometry) | target |
|---|---|---|---|---|
| all | 928 | 62.58 | 70.08 | 65.58 |
| clean | 400 | 61.7 | 70.5 | 70.7 |
| tracking_without_comments | 409 | 63.6 | 70.5 | 61.8 |
| with_comments_tracking | 95 | 61.9 | 66.0 | 58.9 |
| with_comments_clean | 24 | 61.7 | 72.1 | 70.8 |

- 738 documents gained more than 1 point and 39 lost more than 1.
- On well-matched pages, word x drift fell from ≤0.35pt to ≤0.1pt. Pages
  went from about 70–80 to 90–98 (e.g. `clean/8b28c87945` 69.4 → 97.2,
  `clean/9c264cb6bc` 67.6 → 98.5).
- Against the 45 online exports in `_online/clean`, the same experiment
  loses: default 44.75, local geometry 39.29. The default is better on 25
  documents and worse on none.

So this is the export mode, not a bug in our grid. It closes the clean
group's mean deficit (61.7 → 70.5 against 70.7), though large per-document
gaps remain (below). Whether to offer a
desktop-export geometry (a `ConvertOptions` field, default off, like
hyphenation in the roadmap) is the user's call. It would need its own
probes: local exports of the line-grid and glyph-grid kits. It is not a
case for retuning the online rules. The roadmap's "Benchmark-gap round
(2026-11-08/09)" entry already decided to leave Mac glyph rounding alone.

The rest of this document compares against the local-geometry output, so
what remains is real layout. After it, the positive gap still sums to 5627
over 356 documents (172 above 10 points). The 57 documents analysed below
carry 2831 of that.

## 2. Regressions since 0.23.0 (the version the bench ran)

Same configuration (fonts mirror, `--markup`), 0.23.0 against `009cde6cc`:
the mean is 62.09 → 62.58. 55 documents rose more than 3 points and 25 fell
more than 3, for −293 in total. Bisected:

- **`a317a3dc7e`** ("compressPunctuation under compat 14 squeezes spaces at
  any alignment"), `clean/0e847e911d` 43.6 → 8.2.
  - A centred Courier New 12pt heading, 475.2pt on a 468pt measure. Settings:
    compat 14, `compressPunctuation`, `wpJustification`, en-US with no East
    Asian language.
  - Word wraps "CAREGIVER"; we squeeze the spaces 7.2 → 6.3 and keep one line.
    Every later line is then one line off on all 15 pages.
  - Check with an online probe whether alignment or the missing East Asian
    language decides it (`squeezes_spaces` in `src/pdf/mod.rs`).
- **`3051dc8607`** ("Balanced spaces need a CJK default East Asian font, and
  then every space is balanced"): `tracking_without_comments/ef7218d9e8`
  56.5 → 10.1 and `a4ebc0e89c…redline_6a343424b7` 55.6 → 14.3 (30.1 at HEAD; the other
  `a4ebc0e89c` redline went 29.4 → 25.2).
  - Danish Arial text under `balanceSingleByteDoubleByteWidth`. docDefaults
    has eastAsia MS Mincho, but the Normal style sets `eastAsia="Arial"`.
  - Spaces become 5.0pt where Word draws 2.75. The rule probably needs the
    run's own East Asian font to be CJK, not the default
    (`balance_sbdb`, `src/pdf/layout.rs`).
- Not bisected:
  - `tracking_without_comments/98c8b73841` (−20.5) changed between
    `521fb1b32` and `d6f69a057`.
  - `clean/2eaeebea1d` (−14) changed between `3051dc860` and `009cde6cc`.
  - `clean/010cd893de` (72.8 → 11.0): the body text is now drawn in Times
    New Roman, where 0.23.0 and Word for Mac drew Cambria. The fontTable has
    no Cambria entry ("Times New Roman" and "Times New Roman CYR"), so the
    cause is not established.

Bisect with `git archive <c> | tar -xm`. Without `-m`, the archived files
keep commit-time mtimes, cargo sees them as older than the last build and
reuses a stale binary.

## 3. Layout clusters, ranked by Jaccard at stake

"At stake" is the gap after geometry, summed over the analysed documents.
It is only a lower bound: each cluster probably has siblings among the 299
documents that were not analysed.
Every cluster is a hypothesis from one to three Mac-reference documents,
not yet probed against an online export.

| # | cluster | docs | gap | at stake | confidence | code |
|---|---|---|---|---|---|---|
| L1 | header/footer extent: body offset on every page | 8 | 420 | 418 | high for L1a, mixed otherwise | `src/pdf/header_footer.rs` |
| L5 | page-bottom fit and floats across a page break | 8 | 442 | 417 | medium–high | `src/pdf/table.rs`, `paragraph.rs`, `line_metrics.rs` |
| L7 | markup-view rendering (tracked changes) | 7 | 330 | 323 | medium (Mac markup only) | `src/docx/headers_footers.rs`, `layout.rs`, `list_label.rs` |
| L6 | line breaking: space widths and squeezes | 6 | 306 | 310 | high (two are regressions) | `src/pdf/layout.rs`, `mod.rs` |
| L3 | autofit table column widths | 4 | 157 | 152 | medium | `src/pdf/table_columns.rs`, `src/docx/tables.rs` |
| L2 | hidden paragraphs still take space | 3 | 139 | 138 | high (what-if tested) | `src/docx/paragraph.rs`, `src/pdf/paragraph.rs` |
| L4 | cell paragraphs lack body-paragraph rules | 3 | 140 | 127 | high for L4a | `src/docx/tables.rs` |
| L9 | line-height details | 2 | 104 | 98 | low–medium | `src/pdf/line_metrics.rs`, `line_sizing.rs` |
| L8 | dropped objects (Strict OOXML) | 1 | 33 | 33 | medium–high | `src/docx/textbox.rs`, `media.rs`, `charts.rs` |

### L1. Header/footer extent: the body is offset on every page

A constant vertical offset on every page costs 30–80 Jaccard even when
every line breaks the same way.

- **L1a: space after before a header table** (high). Seen in
  `tracking_without_comments/e4a3a561ca` (−10.1pt) and `clean/b7e67597aa`
  (−4.05pt). Each offset equals that paragraph's `w:after`. A header paragraph
  followed by a non-floating `w:tbl` loses its `w:spacing w:after`:
  the `Block::Table` branch of `measure_header_height` adds the table
  without `prev_space_after` and then resets it. The render path probably
  does the same, but that is unchecked.
- **L1b: header objects that move the header's own text** (medium).
  - `clean/3936a8fe56`: a full-width wrapSquare `wpg` group (585pt on a
    595pt page) anchored in a header paragraph with zero text width. Word
    wraps that paragraph below the group, which pushes the body 12pt down.
  - `clean/e0fe3a82eb`: an inline `wps` straightConnector1 (cy=0, 508pt
    wide) in the first-page header. Word wraps it onto its own line (+13.6pt).
    We drop the shape entirely: neither `parse_textbox_from_wsp` nor
    `inline_picture` takes it (`src/docx/images.rs`).
- **L1c: footer ptab** (medium). In `tracking_without_comments/6b2515b2e1`,
  a left `w:ptab relativeTo=margin` whose target is behind the pen starts
  a new line in Word. The footer grows to three lines and upward into the
  body, so the page-break paragraph moves and Word gets a blank page. We keep
  one line. See `ptab_alignment` in `build_tabbed_line`.
- **L1d: unexplained** (low).
  - `tracking_without_comments/2f76e1dd32` (and its twin `fc29454fff`):
    our body is 24.7pt high under a header table wider than the page
    (`header="0"`, trHeight 800). Our header bottom is about 70–72, Word's
    body starts at about 95.5.
  - `clean/ce4c9d3b3d`: our body is 25.4pt high. Three empty keepNext
    Heading1 paragraphs open the body, and there is an inline-logo header.
  - Overlap: roadmap "Tracked changes" open item (2) is also a header that
    overlaps the body.

### L5. Page-bottom fit, and floats across a page break

One line or one float that fits differently at a page foot shifts every
later page.
- `clean/be269c4536` (we add a blank page 4): a paragraph whose first line
  holds only `w:br type=page` (10pt run, 18pt mark) would end at 773.5, past
  769.9. Word keeps it on page 3; we move it, then break again. Our
  break-only line takes its height from the following 18pt run
  (`line_metrics.rs` break-line sizing, fit check in `paragraph.rs`).
- `clean/d9b54326f3`: a page-anchored floating table (`vertAnchor=page`,
  tblpY 82.55) that overruns the bottom margin by 1.6pt stays on its page in
  Word. We move it and leave a blank page. The existing pagination rule only
  covers `vertAnchor=text` (`table.rs` `render_table`).
- `tracking_without_comments/29379c07bf`: our 0.46pt drift moves an empty
  paragraph to page 2. The page-anchored-table rule (`over_placed_text`,
  `table.rs`) then pushes the table to page 3, so we have 4 pages to Word's 3.
  The amplifier deserves a look even if the drift is Mac-only.
- `clean/1587a40694`: a 3-page floating table (`vertAnchor=page`, tblpY
  114, rows without cantSplit). Word lifts the whole table by exactly the
  overflow of the row that crosses the bottom margin (23.8pt), so that row
  stays whole. We split the row. Seen once.
- `clean/559dcf675c`: a paragraph-relative wrapSquare picture is measured
  from above the paragraph's own `w:before` even when the max-collapse with
  the previous `w:after` absorbed it. We measure from the line top: 6pt
  lower, the float overflows, and the paragraph moves (`own_space_before`,
  `src/pdf/mod.rs`; `float_overflow_h` in `paragraph.rs`).
- `clean/cda773cac7`: the paragraph moves to page 2, but its topAndBottom
  text drop (`covers_first_line`/`text_drop`, `paragraph.rs`) was decided at
  the page-1 position and is not redone. The text prints over the QR code.
  A what-if with `pageBreakBefore` gives Word's 3 pages.
- Drift-triggered, low confidence, probably 0.24pt-grid artefacts:
  `clean/5f867f61cc`, `clean/a7ec7d9594`.

### L7. Markup view (tracked changes)

These are seen only in Word for Mac All Markup references, so probe before
building anything. Roadmap: "Tracked changes and comments".
- Deleted paragraph marks in headers and footers are laid out as extra lines
  in Word. This moves the body 2.1–2.8pt (or 26pt) on every page:
  `tracking_without_comments/5ad6e6d44f` (×3 redlines).
  - Word draws the deleted mark in red, then a second, black, empty
    paragraph with docDefaults spacing.
- A footnote separator note with a deleted mark and a second
  `pPrChange` paragraph keeps both lines, and the note area is 20pt taller:
  `tracking_without_comments/b6f757462e` (`parse_note_separator`,
  `NoteSeparator`).
- Justified lines with inserted (underlined) runs end one space short
  (520.2 against 523.3): `tracking_without_comments/d06f02170c`. The final
  view reaches 523.3, so look at `underline_line_end`/`underlines_space` and
  the justify step in `layout.rs`.
- `with_comments_tracking/2b328caeee`:
  - Deleted numbered paragraphs are labelled "2.1." in ours; Word labels
    them "2.".
  - The gap after a deleted wrapTopAndBottom picture is about 11pt larger in
    ours.
- `tracking_without_comments/87dc2ebfec`:
  - Word draws `pgBorders` that exist only in `sectPrChange`.
  - A header made of `w:line="14" auto` paragraphs is 8.1pt short in ours.
- The old numbering under `pPrChange` is not drawn (5ad6e6d44f).

### L6. Line breaking: space widths and squeezes

- Regressions `a317a3dc7e` and `3051dc8607` (§2): 0e847e911d, a4ebc0e89c and
  ef7218d9e8.
- `clean/e8e3e98133`: U+2002 EN SPACE is measured as U+0020 (3pt where
  Word uses 6pt at 12pt). Replacing it with two spaces aligns page 1. This
  is roadmap Accessibility backlog item 4 ("space fallback lays
  U+2002/2003/2009/202F out at U+0020's width"); it is a layout bug, not
  only a text one.
- `tracking_without_comments/89f9e4fb28`: under `wpJustification`
  (compat 14), Word squeezes a TNR 12 line by 4.1 spaces' worth. Our cap is
  `SQUEEZE_LINE_SPACES` = 2.5, measured on Courier New; its own comment
  flags proportional fonts.
- `clean/2da1da401d`: a Heading1 holds a left wrapThrough logo and
  `"    "⇥⇥⇥"    "`. Word keeps the line beside the float; we wrap it. With
  one tab it stays; with three it wraps. Look at the tab advance against the
  float-narrowed line.
- `clean/fca2e2d2fb` (low): a generated package with no settings.xml and an
  empty styles.xml. Word kerned the Calibri text; we don't kern without
  `w:kern`.

### L3. Autofit table column widths

- `clean/d7fdee1f87` and `clean/7546c69e4c` come from one generator:
  `tblW 0 auto`, autofit, cell spacing 50, `tblGrid` before `tblPr`, and
  `tcW` 3000/6000 in row 1 only.
  - Word shrinks column 1 to about its minimum content plus a share
    (≈90–104pt). We keep 150pt, so the labels don't wrap and row heights
    drift by 26–61pt.
  - Compare memory `word-pct-table-no-grid-rule` (#189). That rule was
    measured on percentage tables, so this is a hypothesis.
- `clean/03aa687c07`: `tcW` (1668/587/11745/1200) disagrees with `tblGrid`
  (1657/587/11369/1587). Word follows the grid; we don't.
- `with_comments_tracking/0edc50c464`: `<w:tblPr/>` and `<w:gridCol/>`
  with no `w:w`, no tblW, no tcW. Word autofits to content; we split the
  width in two.

### L2. Hidden paragraphs still take space

- `clean/4910ce2060` and its redline `b51a7a465b` (+13.7pt, 3 pages
  against 2):
  - An empty paragraph's mark has only `w:rStyle` → a character style with
    `w:vanish`. Word hides it.
  - `build_paragraph` (`src/docx/paragraph.rs`) sets
    `paragraph_mark_vanish` from a direct `w:vanish` only. Adding one fixes
    page 1.
- `clean/52545bbf00` (+96pt, 3 pages against 2): SpecLink note paragraphs
  have every run and the mark vanished. We zero the text height but still
  draw `pBdr`/`shd` and reserve the border padding. Word removes them.

### L4. Cell paragraphs lack body-paragraph rules

- **L4a** `clean/e33a1cf779` (55 pages against 48, high): cell paragraphs
  have no implicit hanging-indent tab stop.
  - Cell paragraphs are built with `resolve_tab_stops` only
    (`src/docx/tables.rs`). Body paragraphs also get
    `add_hanging_tab_stop` and the numbering stop (`src/docx/paragraph.rs`).
- `clean/c934a90fba` (medium):
  - The last empty ListParagraph in each cell (`after 240`,
    `contextualSpacing`) adds 12pt in ours, none in Word.
  - Our end-of-cell rule is limited to the default paragraph style
    (`src/docx/tables.rs`).
  - Probe online first.
- `clean/12d245d664`:
  - Cell text in a style "Default" with no basedOn (and an empty
    `pPrDefault`) is spaced 278/240 in ours, single in Word. The source of
    the 278 is not pinned down (built-in defaults in `styles.rs`?).
  - The TOC loses the caps of a linked character style (`ALLCAPSChar`).

### L9. Line-height details (low confidence)

- `clean/88ca4973bc`: each list item's first line is 0.71pt short (a Symbol
  bullet, Arial 10, compat 12); the drift reaches −6pt by the page foot.
- `tracking_without_comments/2765643928`: the line after an 86pt inline
  picture at `line=360 auto` is about 3pt taller in ours.

### L8. Dropped objects

`with_comments_tracking/ab85c77154` (Strict OOXML):
- `wps` shapes are written under the `wp` prefix and namespace inside a
  wordprocessingShape `graphicData`. We drop them.
- `image1.bin` is a WMF and is not drawn.
- `c:title` with no `c:tx` and `autoTitleDeleted=0` should draw "Chart
  Title".

## 4. Environment and fonts (not layout, listed so nobody chases them)

| # | cause | docs | gap | at stake |
|---|---|---|---|---|
| E3 | font missing, different build, or substituted differently on the reference Mac | 12 | 681 | 655 |
| E4 | Word for Mac sizes lines from the hhea box where we use win (Roboto, Palatino) | 2 | 101 | 100 |
| E2 | desktop auto-hyphenation | 1 | 62 | 61 |

**E3: fonts.**
- Mac-only or missing faces: Helvetica→Arial (`9c47558205`), Segoe UI
  Semibold (`6519f4775c`).
- Faces that need Office's Mac fonts (fill config 70–80 against mirror 4–22):
  `61ce94a90c`, `99de296dd9` and `014f5b166b`.
  - `014f5b166b` is F1 (CJK grid line pitch) in
    `external-corpus-worst20.md`. With Office's Mac fonts it scores 70, so
    the Yu Mincho build explains most of it. Re-check F1 there with those
    fonts before treating it as a grid rule.
- Fonts present here but absent on the reference Mac: DejaVu Sans Mono
  (`d2ca7c70b1`, Word used Verdana) and Noto Sans Symbols (`0c9090c2ef`,
  Word used Times New Roman).
- Builds whose metrics differ: Book Antiqua 2.35 vs 2.36 (`30f195a272`) and
  Arial Narrow Mac 2.38 vs the pinned 2.42 (`4a1a5ed599`).
- Two substitutions might be real rules. Check them against online exports:
  - Myriad Pro → Segoe UI in Word, Calibri in ours (`1fef0faeb8`,
    `42148810f2`).
  - A complex-script run in a missing font with charset B2 ("B Compset") →
    Arial in Word, Calibri in ours (`eed409137e`; theme minor Arab font is
    Arial; `resolve.rs` complex-script fallback).

**E4: hhea vs win.** Word for Mac's line for a face whose win box is much
taller than its hhea box comes from hhea (Roboto: 14.06 against our 14.40
at 12pt; Palatino: 12.1 against 18.2). Memory `external-leading-rule` covers
the online rule. Not code, unless a desktop mode (§1) is wanted.

**E2: hyphenation.** `341e739fd0`: desktop Word honours
`w:autoHyphenation`; online never hyphenates. This is roadmap "Hyphenation"
(issue #39).

Also not code: author colours in markup follow the reference Mac's author
memory (roadmap "Tracked changes").

## 5. Next steps

1. Decide on §1 (desktop-export geometry option, or not).
2. The two regressions in §2. Probe each against an online export before
   narrowing the rule.
3. Cheap, high-confidence fixes: L1a header-table space after, L2 vanish
   through rStyle and vanished paragraphs' borders, L4a hanging tab stop in
   cells, L6 U+2002 width, L5 break-only line height and the page-anchored
   table overrun. Each needs an online probe first; the evidence here is Mac
   only.
4. Widen the sample: take the next 50 by gap after geometry (the 299 not yet
   analysed hold 2796 of the 5627) and add them to the clusters above.

## Appendix: analysed documents

Columns: ours = default build with the fonts mirror; geom = local-geometry
experiment; target = the leading competitor; gap = target − ours; after
geom = target − geom.

| document | cluster | ours | geom | target | gap | after geom | cause |
|---|---|---|---|---|---|---|---|
| tracking_without_comments/e4a3a561ca… | L1 | 10.6 | 10.5 | 90 | 79.4 | 79.5 | header: space after of the paragraph before a header table dropped (10pt) |
| clean/b7e67597aa… | L1 | 10.3 | 10.8 | 71.3 | 61.0 | 60.5 | header: space after before header table dropped (4pt); also U+2011 fallback |
| clean/3936a8fe56… | L1 | 19.9 | 20.2 | 80.6 | 60.7 | 60.4 | header: full-width wrapSquare group pushes the header paragraph (and body) down |
| clean/e0fe3a82eb… | L1 | 24 | 24.3 | 75.5 | 51.5 | 51.2 | header: inline wps straight connector dropped (should wrap to its own line) |
| tracking_without_comments/2f76e1dd32 | L1 | 49.8 | 49.9 | 94.6 | 44.7 | 44.7 | header: body 24.7pt higher under a header table wider than the page (unexplained) |
| tracking_without_comments/fc29454fff… | L1 | 49.8 | 49.9 | 94.4 | 44.6 | 44.5 | same document as 2f76e1dd32 |
| tracking_without_comments/6b2515b2e1…redline_0e9c762eba | L1 | 19.5 | 19.2 | 63.3 | 43.9 | 44.1 | footer: left ptab behind the pen must start a new line; footer grows upward into the body |
| clean/ce4c9d3b3d… | L1 | 18.9 | 19.6 | 53 | 34.2 | 33.4 | body 25.4pt high: empty keepNext Heading1 paragraphs at the top / header extent (unexplained) |
| clean/1587a40694… | L5 | 13.3 | 12.9 | 72.7 | 59.5 | 59.8 | floating table lifted by the overflow of the row crossing the bottom margin |
| clean/d9b54326f3… | L5 | 23.3 | 25.2 | 82.9 | 59.6 | 57.7 | page-anchored floating table kept on its page despite 1.6pt overrun |
| clean/5f867f61cc… | L5 | 16.6 | 17.6 | 75.2 | 58.5 | 57.6 | sub-point drift flips a page-bottom fit (low confidence) |
| clean/be269c4536… | L5 | 31.9 | 33.3 | 90.2 | 58.3 | 56.9 | a line holding only a page break moves to a new page (extra blank page) |
| clean/559dcf675c… | L5 | 37.4 | 40.8 | 90.5 | 53.2 | 49.7 | paragraph-relative float offset ignores the collapsed space before (6pt), float overflow moves the paragraph |
| tracking_without_comments/29379c07bf…redline_dfc890ebe7 | L5 | 21.3 | 26.6 | 75.9 | 54.6 | 49.3 | page-anchored floating table moved one page further (blank page), triggered by 0.46pt drift |
| clean/a7ec7d9594… | L5 | 43.4 | 47 | 92.7 | 49.2 | 45.7 | sub-point drift flips a page-bottom fit (0.24pt grid, low confidence) |
| clean/cda773cac7… | L5 | 47.6 | 56.8 | 97 | 49.3 | 40.2 | topAndBottom text drop not re-evaluated after the paragraph moves to the next page |
| tracking_without_comments/5ad6e6d44f…redline_ede1920163 | L7 | 8 | 7.1 | 63.1 | 55.1 | 56.0 | markup: deleted paragraph marks in header/footer laid out as extra lines (body offset) |
| tracking_without_comments/b6f757462e…redline_3b133e5659 | L7 | 16.6 | 18.7 | 72.4 | 55.8 | 53.7 | markup: footnote separator note with a deleted mark keeps a second empty line |
| tracking_without_comments/5ad6e6d44f…redline_6515f78ba6 | L7 | 13 | 12.8 | 65.9 | 52.9 | 53.1 | markup: deleted paragraph marks in header/footer laid out as extra lines (body offset) |
| tracking_without_comments/5ad6e6d44f…redline_99b69bb632 | L7 | 26.5 | 27 | 71.3 | 44.8 | 44.3 | markup: deleted paragraph marks in header/footer laid out as extra lines (body offset) |
| tracking_without_comments/d06f02170c…redline_97fefb0aa2 | L7 | 25.9 | 30.7 | 71.3 | 45.4 | 40.6 | markup: justified lines with inserted runs one space short |
| with_comments_tracking/2b328caeee…redline_3866f441cc | L7 | 25.9 | 27 | 67.3 | 41.5 | 40.3 | markup: deleted numbered paragraphs labelled "2.1."; gap after deleted topAndBottom picture |
| tracking_without_comments/87dc2ebfec…redline_61283a9049 | L7 | 8.7 | 8.7 | 43.3 | 34.6 | 34.6 | header 8.1pt short (line=14 auto paragraphs); page border only in sectPrChange |
| clean/e8e3e98133… | L6 | 17.9 | 17.8 | 86.3 | 68.5 | 68.5 | U+2002 en space measured as a normal space |
| clean/0e847e911d… | L6 | 8.2 | 9.2 | 75.2 | 67.0 | 66.0 | compat-14 compressPunctuation squeeze applied to a centred Latin line (regression a317a3dc7e) |
| clean/2da1da401d… | L6 | 16.8 | 17.3 | 75.6 | 58.8 | 58.3 | tabs beside a left wrap float wrap one line early |
| clean/fca2e2d2fb… | L6 | 49.6 | 45 | 91.8 | 42.1 | 46.8 | Word kerns a document without settings.xml/styles (low confidence) |
| tracking_without_comments/89f9e4fb28…redline_160338d848 | L6 | 19.8 | 20.2 | 56.7 | 36.9 | 36.5 | wpJustification squeeze cap (2.5 spaces) too small for proportional fonts |
| tracking_without_comments/a4ebc0e89c…redline_6a343424b7 | L6 | 25.2 | 24.7 | 58.3 | 33.1 | 33.6 | balanceSingleByteDoubleByteWidth widens spaces next to hyphens (regression 3051dc8607) |
| clean/7546c69e4c… | L3 | 7.1 | 7.3 | 51.2 | 44.1 | 43.9 | same generator as d7fdee1f87 |
| clean/03aa687c07… | L3 | 45.4 | 44.9 | 83 | 37.5 | 38.1 | autofit: tcW disagrees with tblGrid, Word follows the grid |
| clean/d7fdee1f87… | L3 | 13 | 13.8 | 48.8 | 35.7 | 35.0 | autofit: tcW only in row 1, tblGrid before tblPr, cell spacing; Word shrinks column 1 |
| with_comments_tracking/0edc50c464… | L3 | 25.3 | 30.1 | 65 | 39.6 | 34.9 | gridCol without w:w, no tblW/tcW: Word autofits to content |
| clean/4910ce2060… | L2 | 13.2 | 13.7 | 71.7 | 58.6 | 58.0 | paragraph mark hidden through a character style (rStyle with vanish) |
| tracking_without_comments/b51a7a465b…redline_3b57d40fff | L2 | 23.4 | 23.4 | 68.1 | 44.7 | 44.7 | same construct (redline of 4910ce2060) |
| clean/52545bbf00… | L2 | 6.3 | 6.6 | 42 | 35.6 | 35.4 | fully vanished paragraphs still draw borders and shading and reserve space |
| clean/12d245d664… | L4 | 28.4 | 31.1 | 78.2 | 49.8 | 47.1 | cell text in a style without basedOn laid out at 278/240; TOC character-style caps missing |
| clean/e33a1cf779… | L4 | 24.6 | 28.7 | 71.8 | 47.2 | 43.1 | cell paragraphs lack the implicit hanging-indent tab stop (+7 pages) |
| clean/c934a90fba… | L4 | 45 | 51.4 | 88.3 | 43.4 | 36.9 | contextual spacing at the end of a cell limited to the default style |
| clean/88ca4973bc… | L9 | 27.1 | 30 | 92 | 64.8 | 62.0 | list item first line 0.71pt short (marker ascent, hypothesis) |
| tracking_without_comments/2765643928…redline_a1aeb4c173 | L9 | 29.7 | 33 | 68.7 | 39.0 | 35.7 | line after an inline picture under 1.5 multiple 3pt too tall; Book Antiqua build differs |
| with_comments_tracking/ab85c77154 | L8 | 10.1 | 10.2 | 42.8 | 32.7 | 32.6 | Strict OOXML: wps shapes under the wp prefix dropped; WMF .bin picture; default chart title |
| clean/9c47558205… | E3 | 11.9 | 11.8 | 95.5 | 83.7 | 83.7 | Helvetica (Mac-only) -> Arial |
| clean/61ce94a90c… | E3 | 7.3 | 7.5 | 90.3 | 83.0 | 82.8 | fonts available only with Mac Office fonts |
| clean/4a1a5ed599… | E3 | 32 | 35.7 | 93.4 | 61.4 | 57.7 | Arial Narrow: Mac 2.38 hhea vs pinned 2.42 |
| clean/99de296dd9… | E3 | 21.6 | 21.6 | 77.2 | 55.6 | 55.6 | fonts available only with Mac Office fonts (MS Gothic) |
| clean/6519f4775c… | E3 | 25.7 | 28.8 | 81.5 | 55.8 | 52.7 | Segoe UI Semibold missing |
| clean/014f5b166b… | E3 | 4.4 | 4.3 | 56.5 | 52.2 | 52.2 | Mac Yu Mincho / Office fonts |
| clean/eed409137e… | E3 | 45.5 | 45.3 | 96.7 | 51.3 | 51.4 | B Compset (charset B2) -> Arial in Word, Calibri in ours (complex-script fallback) |
| tracking_without_comments/d2ca7c70b1…redline_c1151a57e5 | E3 | 28.2 | 30.2 | 78.8 | 50.6 | 48.6 | DejaVu Sans Mono absent on the reference Mac (Verdana there) |
| clean/42148810f2… | E3 | 32.2 | 37.5 | 85.9 | 53.7 | 48.4 | Myriad Pro: Word for Mac substitutes Segoe UI, we Calibri |
| clean/1fef0faeb8… | E3 | 49.9 | 49.9 | 94.7 | 44.7 | 44.8 | Myriad Pro: Word for Mac substitutes Segoe UI, we Calibri |
| tracking_without_comments/30f195a272…redline_9240f816df | E3 | 19.2 | 19.2 | 63.2 | 44.0 | 44.0 | Book Antiqua 2.35 (ref) vs 2.36 (mirror) line metrics |
| clean/0c9090c2ef… | E3 | 43.2 | 55.2 | 88.1 | 44.9 | 32.9 | Noto Sans Symbols absent on the reference Mac |
| clean/5203829c7a… | E4 | 9.1 | 8.8 | 68.1 | 59.0 | 59.3 | Roboto: Word for Mac sizes the line from hhea, we from the win box |
| tracking_without_comments/4ade5f9207…redline_ec7d978fc5 | E4 | 21.9 | 23 | 63.8 | 41.9 | 40.8 | Palatino (Mac): hhea vs win box |
| clean/341e739fd0… | E2 | 8.1 | 9.3 | 70.2 | 62.1 | 60.9 | desktop auto-hyphenation (online never hyphenates) |
