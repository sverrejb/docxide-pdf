# CLAUDE.md

docxide-pdf is a Rust library that converts DOCX to PDF and aims to match
Microsoft Word's PDF export (the online export: tagged, Windows fonts and
metrics) as closely as possible. It is tested against real DOCX files with
Word-generated reference PDFs by visual comparison.

## Commands

```bash
cargo build | cargo check | cargo fmt | cargo clippy
./tools/run-tests.sh                              # ALWAYS this, never raw cargo test
./tools/run-tests.sh --test visual_comparison     # one suite (a module of tests/suite/main.rs)
./tools/run-tests.sh --case case5                 # one fixture, full directory name
./tools/run-tests.sh --test accessibility         # PDF/UA-1 + structure parity (brew install verapdf poppler)
./tools/run-tests.sh --palette                    # colour palettes vs Word (opt-in, not a baseline)
./tools/check-wasm-host.sh                        # actual bare-wasm conversion in Node (Rust target required)
./tools/run-tests.sh --verbose                    # full cargo output, debugging only
tools/worktree.sh new|remove|list                 # worktree lifecycle (see "Working alongside other sessions")
cd tools && cargo build                           # analysis tools → tools/target/debug/
```

Analysis tools (`--help` for flags): `analyze-fixtures` (fixture features and
scores: `--failing --fonts --audit --grep`), `docx-inspect` (ZIP entries, pretty
XML, `--grep`), `case-browser` (also `cargo compare`: reference vs generated GUI
with annotations), `accept-baselines` (`--dry-run`, substring filter),
`page-metrics` (release build; the suite's scorer as a CLI).

Python helpers in `tools/` (each has a docstring):
- `engine_compare.py [--open] [--case NAME|glob]... [--html-only] [--shard i/n]`
  — Word | ours | LibreOffice | MiniPdf | rdocx | office2pdf | jubarte | dxpdf |
  WordCraft | Stirling Office Convert | Oxidocs | F-Office side by side → `comparison/index.html`; `deploy_comparison.sh`
  publishes it; CI does both when a GitHub release is published, or on a manual run
  (`.github/workflows/comparison.yml`, workflow_dispatch). It also writes `comparison/data.json` (engines, metrics,
  versions, cases with image paths): the docxide site (docxide-demo repo, fly) owns the comparison
  page and reads that file and the images from Pages, so changing its shape means changing the site
  too. The site adds click-to-annotate on docxide-pdf pages; each note becomes a PR adding
  `annotations/<group>/<case>/*.json` (see its README). index.html is the old standalone page,
  kept until the site reads data.json.
- `word_export.py <docx|dir>... [--preset online|print]` — unattended Word for
  Mac export (default online = tagged, Windows metrics); `--check` preflight;
  needs the sandbox off.
- Accuracy work: `score_snapshot.sh`, `compare_scores.py`, `ab_view.py`,
  `pdf_lines.py` (rules and baselines of a page), `line_diff.py` (where reflow
  starts), `word_x_diff.py` (per-word x drift), `ink_diff.py` (blue ref-only,
  red ours-only), `docx_edit.py` (literal edit of one part for what-ifs),
  `convert_scan.py` (hangs/crashes), `corpus_score.py` / `corpus_compare.py` /
  `corpus_view.py` (external docx+pdf corpora), `score_external.py` (whole
  neurotic_docx_bench corpus, one row per document, worst Jaccard first),
  `glyph_x_diff.py` (glyph x against Word, all fixtures), `rule_x_diff.py`
  (vertical rule x against Word, all fixtures), `baseline_y_diff.py`
  (baseline y against Word, all fixtures), `hinted_widths.py`
  (regenerates `src/fonts/hinted_widths.rs` from the references).

## Planning documents

- `roadmap.md` — open work only, by area. It is long: grep it for your area
  before starting rather than reading it whole; update it when finishing or
  discovering things. Finished work lives in git history.
- `current_focus/` — one handover document per active area (layout accuracy,
  charts, accessibility, fundamentals, …). Read the one for the area you work
  in; keep it current.
- Specs: query `mcp__local-rag__query_documents` (OOXML spec and PDF spec are
  ingested) before guessing WordprocessingML or PDF semantics.

## Architecture

```
src/
  lib.rs       — public API: `convert(&[u8], &ConvertOptions) -> Result<Conversion, Error>`, the only function.
                 A new output becomes a `Conversion` field, never a new function or side channel. A new option
                 is a private field + builder method, plus a CLI flag in main.rs with `env = "DOCXIDE_…"`;
                 defaults = Word's online export. The library never reads the environment.
  main.rs      — CLI (feature `cli`); error.rs — Error enum
  compression.rs — stream compression policy (`ConvertOptions::compression`)
  fast_hash.rs — deterministic maps for hot character/glyph lookups
  model/       — IR: mod.rs (Document, Section, Paragraph, Run, fonts, settings), table.rs, drawing.rs
                 (shape geometry, fills, textboxes), chart.rs, math.rs
  docx/        — parsing: mod.rs (relationships, orchestrator), xml.rs (namespaces, element finders, unit
                 and attribute readers), doc_fields.rs (TOC/SEQ/STYLEREF passes over the body), paragraph.rs,
                 runs.rs, field_code.rs (field instruction parsing), styles.rs (style inheritance), theme.rs
                 (theme fonts and fills), numbering.rs, tables.rs, table_borders.rs (border conflicts, vMerge),
                 sections.rs, headers_footers.rs (also footnotes), settings.rs, images.rs (DrawingML pictures,
                 anchors), media.rs (image decoding, blips), vml_object.rs (legacy w:object pictures),
                 textbox.rs (wps shapes), vml_shape.rs (VML shapes and text boxes), charts.rs, chartex.rs,
                 group.rs (wpc canvases / wpg groups flattened), smartart.rs, wordart.rs, svg.rs, emf.rs,
                 wmf.rs, color.rs, comments.rs, embedded_fonts.rs, alt_chunk.rs (HTML), math.rs,
                 math_speech.rs, arabic.rs (presentation-form shaping)
  pdf/         — layout + output: mod.rs (RenderContext, render_pass), page_builder.rs (PageBuilder,
                 LayoutState, anchors, page numbers), paragraph.rs (render_paragraph_block), bands.rs
                 (bands, pre-flow pagination, frames), prepass.rs (document prepass, bookmarks),
                 line_metrics.rs (mark/break line sizing), layout.rs (line breaking, justification, tabs),
                 line_sizing.rs (line heights, baseline grid), line_render.rs (drawing lines: glyphs,
                 decorations, line numbers), link_tagger.rs (links and inline tags), positioning.rs (float
                 placement, float zones, wrap geometry), glyph_grid.rs (Word's device-grid glyph
                 placement), table_layout.rs (row layouts) + table_columns.rs (column widths) +
                 table_split.rs (row splitting) + table.rs (drawing) + cell_draw.rs (borders, shading,
                 cell primitives), header_footer.rs, hf_fields.rs (PAGE/NUMPAGES/IF results), footnotes.rs,
                 list_label.rs, textbox_render.rs, images.rs (XObjects, effects), shape_path.rs (shape
                 paths, clipped pictures), svg.rs, emf.rs, charts.rs / charts_3d.rs / charts_radar.rs /
                 charts_format.rs / charts_radial.rs / charts_ex.rs / chart_legend.rs, smartart.rs,
                 wordart.rs, bidi.rs, comments.rs (comment pane), fonts.rs (per-document font set),
                 tagging.rs (PDF/UA structure tree), assembly.rs (pages, borders, document objects),
                 objstm.rs (object streams), color.rs, helpers.rs (border geometry), bookmarks.rs
                 (where bookmarked paragraphs were laid out, for `Conversion::bookmarks`)
  fonts/       — mod.rs (FontEntry, metrics, font keys), resolve.rs (resolution, substitution, fallback,
                 registration), discovery.rs (cross-platform search), cache.rs (TSV index cache), embed.rs
                 (subsetting, kern/GPOS, line metrics), encoding.rs (WinAnsi), memory.rs (fonts supplied with
                 `ConvertOptions::font`), missing.rs (`Conversion::missing_fonts`)
  geometry/    — OOXML preset shapes (definitions.rs generated by tools/src/bin/generate_shapes.rs),
                 text warps, guide formulas, path evaluation
tests/
  suite/main.rs       — the one integration-test binary; modules visual_comparison, accessibility,
                        text_boundary, font_validation, image_count, page_geometry, file_size,
                        bookmark_positions,
                        libreoffice_comparison (DOCXIDE_LO_COMPARE=1), palette_comparison
                        (DOCXIDE_PALETTE=1; tests/output/palette_report.txt), speed (#[ignore])
  common/             — shared harness: fixtures, conversion, baselines, per-case score caches,
                        metrics.rs (rasterization, Jaccard/SSIM), a11y.rs, text_boundary.rs
  baselines.json, visual_hashes.json — accepted scores and page hashes (committed)
  fixtures/<group>/<case>/input.docx + reference.pdf; groups cases/ (handcrafted and probe fixtures),
                        fonts/, hyphenation/, scraped/ (real-world); SKIPLIST
  output/<group>/<case>/ — generated.pdf, PNGs, diffs, per-case caches (gitignored)
```

## Testing

- Scores: **Jaccard** on ink pixels (luma < 200; threshold 20.5%) and **SSIM**
  with ±8 px vertical search (threshold 75%), both in
  `tests/suite/visual_comparison.rs`. Accessibility: `ua_deficit` (veraPDF
  PDF/UA-1 rules we fail worse than Word), `a11y_struct` / `a11y_text` (tag
  sequence and block text vs Word's tree), `a11y_missing` (DOCX letters and
  digits absent from our tree; internal only, never in README or site).
- Baselines: `accept-baselines [--dry-run] [case-substring...]` promotes
  `tests/output/latest_scores.json` and page hashes into the two committed
  files after a full visual suite. Accept **improvements** yourself, in the
  same push as the change that earned them; any score **drop** needs the
  user's explicit approval: show the `--dry-run` output and wait. A flag the
  tool does not know is ignored and runs a full accept, so always dry-run
  first.
- Per-case caches under `tests/output/` are reused while newer than their
  inputs: after changing a metric, `rm tests/output/*/*/visual.json
  tests/output/*/*/text_boundary.json`.
- Harness variables: `DOCXIDE_CASE` (exact fixture name), `DOCXIDE_GROUP`,
  `DOCXIDE_IMAGES=1` (side-by-side PNGs), `DOCXIDE_LO_COMPARE`, `DOCXIDE_PALETTE`,
  `DOCXIDE_A11Y_GEN`, `LIBREOFFICE_PATH`; `DOCX_BIN` for engine_compare.py.
- Fixture generation: python-docx; custom numbering via ZIP post-processing,
  numIds 100+. References come from `word_export.py --preset online` (the
  four untagged comment-pane references case63/64, door_air and
  missing_font_substitution stay local on purpose).

## Environment variables (CLI and test harness)

`DOCXIDE_FONTS` (extra font dirs, `:`-separated, highest priority;
`.cargo/config.toml` points it at the gitignored `fonts/` mirror of the
private sverrejb/docxide-pdf-assets repo, so `cargo run`/`cargo test` see it
but a bare binary needs `DOCXIDE_FONTS=$PWD/fonts`), `DOCXIDE_NO_FONT_CACHE`,
`DOCXIDE_DEBUG_WRAP` (draw wrap zones), `DOCXIDE_REVISIONS=markup` (All
Markup view; default is the final text), `DOCXIDE_NO_RESAMPLE` (keep picture
pixels instead of the export's 192 ppi), `DOCXIDE_FAST_COMPRESSION`
(faster conversion, larger PDF). CLI flags: `--fonts`,
`--no-font-cache`, `--debug-wrap`, `--markup`, `--no-resample`,
`--fast-compression`. The test
harness reads `DOCXIDE_FONTS` and `DOCXIDE_NO_FONT_CACHE` only.

## Working alongside other sessions

Several agent sessions often run on this repo at once, so **all work happens
in a worktree**. The main checkout stays on a clean `main`; never
`git checkout`/`switch` there. Before your first edit, check `git status` for
changes that are not yours.

```bash
tools/worktree.sh new <topic> [base]   # .worktrees/<topic>: fonts linked, test caches seeded from a matching run
cd .worktrees/<topic> && ./tools/run-tests.sh
git push origin <topic>:main           # when done; leaves the shared checkout alone
tools/worktree.sh remove <topic>       # once origin/main has it: worktree, branch and target/ go
tools/worktree.sh list                 # merged or not, target/ sizes, directories git lost track of
```

Seeds come from a finished full or visual run at a matching commit. After
landing on main, refresh `.worktrees/pr-base` so the next `new` finds one:
`git -C .worktrees/pr-base checkout -q --detach origin/main` and run
`./tools/run-tests.sh --test visual_comparison` there.

Two suites in one checkout share `tests/output/` and corrupt each other's
reports. `run-tests.sh` handles `src/` edits made during a run (it touches
`src/lib.rs`). Builds, every test suite and commits run in the sandbox. These
need it off: `tools/worktree.sh new|remove`, `git push`, `gh` and
`word_export.py`.

## Word layout notes

- Defaults come from `word/styles.xml` `docDefaults` (modern Word: Aptos 12pt,
  `w:spacing w:after="160" w:line="278"`), never from constants.
- First baseline (PDF y from bottom): `page_height − margin_top − space_before
  − font_size`; aligns cap tops of different faces. `w:docGrid @linePitch`
  (twips) is the baseline pitch for grid-snapped text. Word quantizes
  baselines to 0.25pt online (0.24pt in local exports).
- East Asian line height, CJK substitution, glyph device grid, justification,
  punctuation and float rules are recorded in memory and `current_focus/`;
  derive every rule from Word's PDFs, never fit per-case constants.
- `tests/output/annotations.json` holds click-to-annotate notes from the case
  browser (case, page, Reference/Generated, PDF points x from left / y from
  bottom, `fixed` flag). Read the unfixed ones for the case you work on; the
  browser's **Fix** button runs a headless `claude -p` per note in
  `.worktrees/fix-<id>` (branch `fix/ann-<id>`, log `tests/output/fix-<id>.log`).
