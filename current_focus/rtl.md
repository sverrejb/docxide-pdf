# Right-to-left (Arabic, Persian, Hebrew, Dhivehi) — current focus

Handover for right-to-left layout. Written 2026-12-15, after PR #191 (tabs in
RTL paragraphs) and the RTL corpus round (11 fixtures from
neurotic_docx_bench, merged as bc85f8d7f7). The `## RTL / BiDi` section of
`roadmap.md` lists the same open items in one paragraph; this file has the
evidence and the next steps.

## 1. Fixtures and scores (baselines at bc85f8d7f7)

| Fixture | Script | Pages | J | SSIM | Main gap |
|---|---|---|---|---|---|
| scraped/persian_isfahan_livestock_statistics | fa | 1 | 92.5 | 92.7 | right-margin offset (§3.1) |
| scraped/arabic_english_mixed_bidi | ar | 1 | 82.3 | 87.9 | not triaged |
| cases/ul-trail-space-bidi | he | 1 | 79.2 | 87.1 | not triaged |
| scraped/arabic_rice_benefits_article | ar | 1 | 78.1 | 87.7 | plain-run Arabic font (§3.6) |
| scraped/persian_watershed_course_list | fa | 1 | 70.4 | 85.0 | not triaged after the digit fix |
| scraped/persian_classroom_anxiety_questionnaire | fa | 3 | 70.3 | 71.9 | page border (§3.5) |
| scraped/rfonts_script_tester | ar/ja | 2 | 69.5 | 90.7 | not triaged |
| scraped/arabic_uae_renewable_energy | ar | 6 | 66.1 | 74.3 | reflow (§3.3) |
| cases/case220 | ar | – | 66.0 | 77.8 | not triaged |
| scraped/persian_health_training_curriculum | fa | 1 | 64.5 | 75.3 | page border (§3.5) |
| cases/rtl-tab-stops | he | 1 | 64.4 | 77.4 | right-margin offset only |
| scraped/persian_thesis_defense_notice | fa | 2 | 61.8 | 76.5 | not triaged |
| cases/rtl-tab-reorder | ar/he | 1 | 50.3 | 63.5 | right-margin offset only |
| scraped/arabic_uae_food_security | ar | 9 | 37.4 | 53.9 | reflow (§3.3) |
| scraped/arabic_morocco_consumer_price_index | ar | 3 | 37.4 | 72.0 | missing Traditional Arabic? (§3.4) |
| scraped/dhivehi_performance_review_form | dv | 3 | 17.3 | 42.1 | row 5 run order (§3.2) |
| cases/textbox-wrap-beside | he | – | 96.5 | 98.0 | – |

## 2. Rules in place (all from Word online probes or the fixtures' own PDFs)

- **Tabs:** each stretch between tabs is ordered on its own (UAX #9 L1), and in
  a `w:bidi` paragraph each stretch is mirrored as a block within the line:
  stops are measured from the right margin (§17.3.1.37).
  `bidi::reorder_tabbed_lines`. In a justified line, the text before the last
  tab moves with the right end of the justified text (`line_render`, gaps
  before `justify_from`).
- **Leading spaces** of a right-to-left line stay at its right end
  (`bidi::line_units` measures from 0).
- **Missing fonts, Arabic/Hebrew charsets** (`fonts::family_fallback`): B2
  roman → Sakkal Majalla, modern → Tahoma, other families → Arial; B1 roman →
  Times New Roman, auto/swiss → Arial. An installed altName still wins.
- **Latin-less cs fonts:** Persian "B Zar", "B Nazanin", "B Mitra" list only the
  Arabic code page in `w:sig` (csb0 0x40). Latin letters and digits of a w:rtl
  run in such a font take the chain "Latin font; cs font; stand-in", so the
  first one Word has wins (`Run::latin_font_name`, `split_run_by_script`).
- **Paragraph marks:** a w:rtl mark uses the cs font and szCs; a `w:bidi`
  paragraph's mark without w:rtl keeps the Latin font but takes szCs
  (`runs::paragraph_mark_run`). Empty paragraphs take their synthetic run from
  the same function. Inside table cells the same rule holds.
- **Thaana** characters a face lacks are rescued from MV Boli
  (`fonts::symbol_candidates`).
- **Thaana fonts:** a missing font whose `w:sig` sets usb2 bit 8 (Thaana) draws
  in MV Boli, Latin text too; panose plays no part (Word online probe
  2026-12-18, four fonts). MV Boli is flagged regular with a -16° italic angle,
  so an upright request takes its only face (`FontIndex::find_font_file`).
- **Combining marks** sit on their letter by the face's GPOS mark-to-base
  anchors (`FontEntry::mark_anchors`, `show_rtl`).
- **Cell paragraphs** mirror under `w:bidi` like body ones (alignment,
  indents).
- **Table styles:** a `w:rtl` / `w:cs` cell run inherits the style's cs
  font, szCs, bCs and iCs (region, style, basedOn), between the paragraph
  style and docDefaults; the style's Latin font and size leave it alone
  (open_european_social_science_journal: Arial cells under
  `rFonts ascii="Calibri" cs="Arial"`).
- **Lam-alef** ligates across the marks on the lam (`ملًا`), the marks
  following the ligature.
- **Picture paragraphs:** a `w:bidi` picture paragraph's first-line indent
  comes off the right.
- **tbRl cells** with Arabic or Latin text are turned 90° clockwise as one
  shaped line (`table::top_to_bottom_frame`).

## 3. Open, ranked by expected impact

### 3.1 Right-margin offset (every right-to-left line)
Word's right-to-left lines end 0.3–0.5pt past the right margin; ours end on
it. rtl-tab-stops and rtl-tab-reorder have every word within 0.6pt of Word
and still score J 50–64, so this offset alone costs those two cases about 30
points, and it is on every line of every fixture above. Lines without tabs show
it too. Measure first: Word's last-glyph xMax against the margin for several
fonts and sizes (Arial, Times New Roman, Calibri at 10/12/20pt), and whether
it tracks the glyph's side bearing, the 288 dpi device grid
(`pdf::glyph_grid`) or the font size. One probe export.

### 3.2 Dhivehi: mixed runs in a left-to-right paragraph
dhivehi_performance_review_form now draws in MV Boli as Word does (font in
the assets repo, missing Faruma → MV Boli by its Thaana `w:sig` bit, marks on
GPOS mark-to-base anchors). Row 5 of the first table is a paragraph without
`w:bidi` (`jc="right"`) whose Thaana runs and "؟" Word sets as one
right-to-left stretch; we split it at a run boundary and swap the halves.
Start with the runs' `w:rtl` flags and `bidi::reorder_lines`.

### 3.3 Dubai documents reflow
arabic_uae_food_security (9 pages) and arabic_uae_renewable_energy (6 pages)
lose a few lines per page to different line breaks (the Dubai font is
vendored). Not triaged: start with `tools/line_diff.py` on the first page that
drifts, then `word_x_diff.py` on the first differing line.

### 3.4 Moroccan CPI note
Title position and the empty-paragraph offset are fixed; J is still 37.4.
Word's PDF embeds Traditional Arabic (the Normal style's cs font), which is not in
`fonts/`; check `mutool info -F reference.pdf` against ours, and find the font
(Windows) or note it.

### 3.5 Page borders
persian_health_training_curriculum and persian_classroom_anxiety_questionnaire
have double or art page borders that we draw too thick. Not RTL-specific; read
the documents' `w:pgBorders` first.

### 3.6 Arabic in a plain run
Probe (run-probe P6/P7, 2026-12-15): a run without w:rtl draws all its text,
Arabic included, in its ascii font when that font has the glyphs (Courier
New). We use the cs font. arabic_rice_benefits_article is affected.

### 3.7 Font shaping beyond presentation forms
saudi_valuers_board_candidacy_form (Sakkal Majalla): Word applies the font's
contextual alternates (GSUB) and kerning (GPOS), we map to presentation forms
and use plain advances, so each line is 2–6% wider than Word's with the
right edges equal. Examples from Word's PDF at 10pt: "لجنة" starts with a
4.59pt jeem variant (glyph 1896) where the initial form is 5.71pt; "على" is
3.61 + 3.08 (a lam variant, glyph 1716) against our 4.62 + 2.39; "را" sits
1.56pt closer. Times New Roman lines match Word glyph for glyph
(open_european_social_science_journal), so the gap is per font. Needs a shaper or the font's lookups applied.

### 3.8 Smaller items
- Tabbed lines: a stretch does not look past its tab, or onto the next line,
  for trailing neutrals as untabbed lines do.
- Mirrored brackets: Word maps the mirrored glyph back through a second font
  subset; we use ActualText.
- No Arabic joining across runs that differ in formatting.
- GPOS mark anchors: harakat sit off-centre.

## 4. Coverage gaps
- No real-world Hebrew or Urdu document; Persian and Arabic come from one
  corpus. Sources: the #190 reporter's Apache POI `test-data/integration/
  stress010.docx` and `stress011.docx` (Arabic, lists with tabs), or a
  targeted Common Crawl search.
- neurotic_docx_bench has only 13 clean RTL documents; all are in, except
  `2ece4b6c84` (Persian political/religious text, held back pending the
  user's decision) and a byte-identical copy of arabic_rice_benefits_article.

## 5. How to work here
- Probes: build a minimal docx with Python's zipfile (document.xml plus a
  fontTable.xml when fonts matter), one property per row, a small Arial label
  paragraph before each row, and read Word's fonts per line from
  `mutool draw -F stext` and positions from `tools/pdf_lines.py <pdf> <page>`.
  Word emits a space glyph for every empty paragraph, so empty marks are
  measurable (memory word-empty-paragraph-marks-measurable).
- **Export documents that share a missing font name in separate
  `word_export.py` runs:** Word keeps a missing font's substitute for the whole
  session (memory word-export-session-font-substitution). The thesis reference
  was polluted that way once.
- Word export budget: ask the user before more than a few dozen exports in a
  day (memory word-export-rate-limit).
