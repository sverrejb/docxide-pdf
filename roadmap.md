# Roadmap

Open work only. Finished rounds, their rules and evidence live in git history
(`git log -p roadmap.md`), the commit messages and `current_focus/`.

## Open fixture leads

Notes marked **[desktop]** are rules someone else measured in desktop Word for
Windows (read 2026-12-28). Leads, not facts: the online export can differ, so
run the probe given with each before writing code.

**Hunt round 2026-12-28** (probe in downloads/gutter-probe-2026-12-28 of the main
checkout):
- Gutter on even pages (`pdf::gutter_shift`): the page is moved as drawn, so a
  float anchored to the page edge and a gradient's pattern space move with
  it; layout has no per-page margins. Even
  pages of council_europe_ministers_deputies_cm start at 53.875pt, Word's at
  53.775. Unprobed: `w:mirrorMargins` with a gutter, `w:rtlGutter`,
  `w:gutterAtTop` on even pages; desktop values are with the
  `w:mirrorMargins` note under Line and paragraph layout.
- Text-anchored frames (catholic_school_workbook_victoria, compat 15):
  `w:y` counts from below the previous paragraph's space after, and a border
  box reaches down to `w:h`. Unprobed: space before on the frame paragraph or
  the paragraph after it, shading (probably fills the frame), `hRule="exact"`
  with a border, several paragraphs in one frame, compat 14. Probe: a 12pt-after
  paragraph, a full-width frame (`w:h="1000"`, `w:y="20"`, box border), body
  text; vary those one per page. p24's label "Monologue School" is 1.6pt low.
  **[desktop]** The border box is `w:h` tall for `exact`, `atLeast` and no
  `hRule`, with the text at its top; `auto` ignores `w:h`. The frame sits
  `w:y` below where the next paragraph's first line starts, so that
  paragraph's space before counts, and the two change page together. Add to
  the probe: `hRule` exact / atLeast / auto / absent, and 12pt space before on
  the anchor paragraph.
- `w:hint="eastAsia"` runs draw quotes and marks in the East Asian font
  (wencheng_innovation_enclave_rules). Proven for “ ” and ※ only; the rest of
  `is_hint_ambiguous` (dashes, ellipsis, bullets, Latin-1 symbols) and
  characters outside it (→ ≤ ① ★) are not, and a hint on a paragraph style or
  in docDefaults is not inherited. Probe: Times New Roman + SimSun, one run
  per character, hint eastAsia / default / none, then the hint on a style.
- wencheng (87.6 J) still differs where a line pulls one more character:
  p6 Word pulls 决 with 2.45pt free and six marks (ours wants 1.1% free
  because the line holds a digit), p8 Word wraps 月 with 6.4pt free and two
  marks (ours pulls), p11 Word cuts ）： 3.25pt each in a cell. Its footer page
  number, in a `framePr xAlign="outside"` frame with `w:ind` 480 each side,
  sits 24pt further in than ours on every page.
- Cells of a bordered table style keep Word's built-in paragraph defaults
  when the document has no `pPrDefault` (wencheng: 18.0pt steps for 12pt
  lines, rows of 18n + 8): one fixture, two tables.
- A footer float with room beside it pushes no footer paragraph
  (essential_records_questionnaire, `blocks_footer_lines`). The fixture cannot
  tell "room beside" from "`behindDoc` floats never push", and the 18pt strip
  is the body's. Probe from its footer: `behindDoc="0"`; the picture widened to
  the column; the right strip at 30, 18 and 10pt.
- A split row's lines stay above the band that closes the page
  (`page_end_extra`): measured for 0 and 0.5pt rules; wider and double
  bands rest on the whole-row probe. wa_local_government_regulations p46 is
  still split where Word moves the heading, header row and a row of eight
  empty paragraphs whole to p47. The split path leaves out the footnote room
  the whole-row test counts. Probe: one row of 60 exact one-line paragraphs,
  page height stepped by 0.05pt, bottom borders sz 4, 12, 24 and double sz 6,
  compat 14 and 15.
- VML WordArt (podenzana_municipality_report_form, 90.8 J): the tight wrap
  area is taken from `wrapcoords` (the fixture only shows it reaches more than
  0.25pt below the box; the shadow and outline would fit too); `fitpath` is
  read as the sides and `trim` as top and bottom (one reference has both);
  kerning is gated on `v-text-kern:t` unseen off; `w10:wrap` is read for
  WordArt only, not for VML text boxes and plain shapes; shadow types double,
  perspective and emboss are not drawn; the whole-line step also applies to
  DrawingML tight/through boxes with no room beside (no fixture). Page 1 is
  0.5pt off twice: the inline VML picture (62.4 × 71.4pt) line, and the block
  after the bordered paragraphs. Probe list in the round's memory note.
- VML shapes without `position:absolute` stand on the line
  (stubbington_medical_practice_newsletter, 88.2 J): they are placed at parse
  time, so text on the line does not move them and a line of pictures and
  boxes wider than the column does not wrap; a stroked box sits 0.70pt right
  and 0.75pt above ours (one sample); the document-order tie for equal
  relativeHeight is body paragraphs only, not cells or headers. This online
  reference draws both pictures of an inline VML group, against the earlier
  note that online drops pictures in VML groups (anchored groups unchecked).
- East Asian list numbers (`cjk_counting`): from 100 only the "thousand"
  formats are written out, by the standard reading and without a Word sample;
  `chineseCounting`, `taiwaneseCounting` and `japaneseCounting` fall back to
  decimal there (Word: 一○○), and the Korean, iroha, half-width aiueo, legal
  and zodiac-combined formats are still decimal.
  **[desktop]** `chineseCounting` and `taiwaneseCounting` write digits with ○
  (U+25CB) from 100. Zero inside a number is 〇 in `chineseCountingThousand`
  (we write 零) and 零 in `taiwaneseCountingThousand`; `japaneseCounting`
  writes none, and no 一 before 十, 百 or 千 (110 is 百十, but 10000 is 一万).
  `taiwaneseDigital` zero is ○, `ideographDigital` 〇. Probe: one list per
  format at 10, 99-102, 110, 111, 120, 999-1001, 1010, 9999-10001, 10010,
  20001, read from the exported text.
- fonts/missing_font_substitution (desktop reference) draws its Helvetica
  Neue row in Apple's face; we follow the online export's Sylfaen where only
  Apple's system face has the name (40.1 → 32.3 J, accepted 2026-12-29; see
  Fonts, "The requested font first").
- Queue (`downloads/untracked-queue`, 85 cases;
  `pool-hashes-drawn.txt` there lists pool documents already drawn):
  trachea_seal_dressing_instructions is a hit over quota (a numbered
  Heading 2 in a five-column section hangs about 30pt left of its column;
  85.9 J). bratislava_transport_company_contract (90.9 J): TOC entries whose
  text reaches the right tab wrap leader and number to the next line in Word
  (compat 14). german_it_company_profile (83.2 J): Freestyle Script is not
  in fonts/, and p5's table rows differ. Four cases from 2026-12-26 have no
  reference (Word timed out at 120 s).

**Hunt round 2026-12-26:**
- saudi_valuers_board_candidacy_form (77.6 J, 73.5 SSIM, below the SSIM
  threshold): every Sakkal Majalla line is 2–6% wider than Word's, see
  RTL / BiDi.
- vietnamese_pspice_solar_module_paper (68.8 J): pages 1, 2 and 5 are
  64–72% and were not looked at; the Visio EMF text is 1.6% small (Pictures).
- keepLines paragraphs and float tops before compat 15 (`kept_lines_drop`,
  probes in downloads/float-keep-probe-2026-12-27 and
  french-list-gap-probe-2026-12-27 of the main checkout): only floats from
  earlier paragraphs and the first zone are looked at, and borders are left
  out of the paragraph's extent. Unmodelled: the paragraph's own float (a
  heading whose line and space after cross its own picture's top moves to
  that top while the picture stays, french what-if V8), a second float,
  exact and at-least lines, compat 12.
- EMF thin cosmetic pens (`thin_line_points`): only MoveTo/LineTo outside
  a path sit on GDI's pixels; outlines and stroked paths with such a pen keep
  their coordinates and PDF's default cap and join, and a record takes one
  direction from its first to its last point. slovak_pedagogical's owl logo
  (EMF) moved 22 pixels at 100 dpi with this round's EMF work, J −0.01.
- A nested table anchored to the page (`tblpX`, wider than its cell) starts
  at the host cell's inner edge in Word (toporec, 429.65) and at the text
  start in ours (434.9); mostly hidden by the exact row's clip. Probe:
  `horzAnchor="page"`, `tblpX` 0 / 36pt / 178pt, narrower and wider than
  the host cell.

**Hunt follow-up 2026-12-12 (probes in downloads/hunt-probes-2026-12-10/ of the
main checkout: gap-midpoint, pull-free, pull-scale, hang):**
- tokyo_startup p8–p10 (20–60 J): the scoring table's rows split across pages
  one line off Word's; p5/p6 lines still differ by a character here and there.
- Pull threshold past Latin text: an East Asian word wants 1.1% free
  (`PUNCT_PULL_FREE_EA_WORD`), a Latin word the 1.2% of the #139 probes. Not
  swept by mark count (the "Global" probe has three marks, tokyo_startup p2's
  "…等の" line two): probe a mixed line with one and with six marks if a
  fixture misses by a step.
- Squeezed marks on the device grid (tokushima_judo, wenzhou, chinese_costume,
  tokyo_startup; probed 2026-12-14 from downloads/summer-probe): lines fit
  to the exact cut, but Word draws each mark's cut in whole twips and then
  places the glyphs with `glyph_grid`'s device steps (per-glyph pixel
  advance, 1px catch-ups once 2px off). Cell probe: a 10.5pt "、" cut 3.85 /
  4.15 / 4.35 draws 6.75 / 6.25 / 6.25 wide (kept lines can end 0.1pt past
  the measure; wholehang rows under 0.25 stay full). Simulating
  `device_steps` on our exact advances with twip cuts reproduces tokyo p5
  y≈521 ("人、公立…", 0.88 → 0.90, 9.50pt marks plus 10.74 catch-ups on 国
  and 立) with no misses, and costume p2 y≈555 with one (the bump on 息 lands
  one glyph early: the "（" lead's side). `device_grid` takes
  these lines since 2026-12-25; the twip cuts are what is left. Rounding
  each cut alone and shifting what follows over-cuts on many-mark lines
  (costume −0.2, medical −0.3, tokyo −0.3); don't ship that.
- Line fit residual: at a 2tw left indent Word wraps a word that fits the
  exact measure to the twip (edge probe L2 162.75, plain probe L2 157.50);
  every other row of the 245 fits exactly. Probe kit for line-fit questions:
  downloads/summer-probe/ in the main checkout.
- A Latin "." hangs only straight after an East Asian letter on a justified
  line (`latin_stop_hangs`); after a Latin word or a full-width bracket,
  with earlier compressible marks, and for other Latin marks it is
  unprobed. A line-final middle dot: whether its left side takes a whole
  share or half, and 2.625 against 2.75pt for the hung quarter, are open
  (two tokyo lines). `w:overflowPunct` is not parsed, so no hang rule
  honours `w:val="0"` (tokushima has such paragraphs).
- tokyo_startup p5 "KPI評価" at a justified line's start: Word's autospace
  gap is 5.28pt, ours 2.6 (how mixed justification spreads onto the gap).
  **[desktop]** In compat 15 the slack first widens each Latin/CJK gap from ¼
  to ½ em (5.25pt at 10.5pt, which fits), and only the rest is shared equally;
  compat 14 has no first step. `MixedJustify` gives the first share to spaces
  only. Probe: a justified 10.5pt line with one, two and four gaps and slack
  from 0 to 2 em, with and without spaces, compat 14 and 15.

**Hunt round 2026-12-10 (probes in the worktree's tests/output/hunt-probes/):**
- Compat-14 autoSpaceDE gaps: the 2013+ squeeze (gaps narrow to half to
  keep a line's last character) is gated to compat 15; the 2010 layout
  kept taiwanese_education_fraud_ruling's fourteen gaps. Where compat 14
  narrows them (after the marks, see the worst-10 note) is unprobed.
  **[desktop]** Compat 14 keeps an overflowing Latin word while the line can
  give up half of each full-width mark, taken first, plus half of each gap
  (12pt SimSun: kept at 17.9pt over, broken at 18.2). Probe: that line with
  the word's width stepped 0.1pt, once with marks and once with gaps only.
- Footer text beside a wide footer float: the footer's height is measured
  like Word's (the paragraph pushed below the float), but where Word draws
  a footer paragraph that has text in that case is unprobed (trnava's is
  empty).
- czech_wastewater_discharge_permit p1 title (centred caps Arial 16pt): with
  space kerning its glyphs sit closer to Word's inside the line, but the line
  starts 0.25pt right of Word's 83.03pt (−0.04 J); Word's line must be
  narrower still. Check which pairs Word kerns in caps runs.
- Subagent leftovers from the hunt fixes: karelia floats wrap 0.25pt off,
  the gap beside its floating table, 0.5pt offsets on pages 10–11;
  pediatric_triage outline joins, centre-anchored boxes 0.25pt high,
  horizontal drift, arrow wing taper, VML-fallback arrows, and its tagging
  (TxtBnd 66.7);
  anchor_meadow inline boxes ignore text and pictures on their line and
  never wrap (`place_on_line`, placed in the parser).
- `text_relative_lift` (`docx/tables.rs`): our five lifts, 0 to 1pt, are 4, 8,
  12, 16 and 20 twips rounded down to the 0.25pt online grid (**[desktop]**
  shows the raw twips). No output change; say so in its comment.
- `w:kinsoku w:val="0"` (croatian_grant_guidelines) and
  `w:useAltKinsokuLineBreakRules` (nine fixtures) are not parsed.
  **[desktop]** With kinsoku off, compat 15 neither prohibits line starts nor
  hangs marks, while compat 14 still hangs them; the alternative rules stop
  closing brackets from hanging in compat 14 and below, but not 、 and 。.
  Probe: a line ending exactly before 、 。 ） 」 with each setting, both modes.
- `tblpYSpec` under page or margin anchors (top/center/bottom/inside/outside
  alignment against the page or margin) is not read at all; only the
  text-anchor lift is.

**Palette comparison leads (2026-12-04, rechecked 2026-12-12, `run-tests.sh --palette`; score, then
page; median 98.5 over 401 documents, 22 below 90):**
- Wrong colour:
  - A classic chart's `c:style` and chartStyle part colours are not read.
  - case43 p1: the WordArt run's blurred `w14:shadow` (grey, 60% transparent,
    3pt blur, 2pt at 60°) is not drawn; only sharp ones are (vector copies).
    Word exports it as a grey picture with an SMask (192 dpi, alpha up to
    100/255) drawn over the red text, a grey rim right of and below each
    letter. Header WordArt skips translucent shadows (no page alpha states
    reach `render_hf_textbox`).
  - alpharetta_school_governance_council (75.6) p1: the title is synthetic
    bold Calibri Light with a `w14:textOutline`, and a text outline drops our
    synthetic bold. Word widens the gradient-filled glyph and centres the
    0.75pt outline on the widened edge. Three passes would match: outline
    colour stroked at outline + bold width, the gradient fill (stroked at
    bold − outline width when positive), then the outline colour at
    outline − bold width when that is positive.
  - Text gradients span the run's line box (probe
    tests/output/probes/2026-12-11/textgrad); Times New Roman Bold's box
    reaches ~49pt below a 36pt baseline where its descent is 7.8, unexplained.
- Missing or extra ink:
  - australian_higher_education_guidelines (0.0) p21: Word's faint cream cell
    fill (#FEFEE3) is missing; its table borders are light where ours are black.
    Its reference is a desktop Word 2024 export, not online: re-export first.
  - dreher_student_achievement_awards (88.9) p1, WordArt (probes
    tests/output/probes/2026-12-15/wordart and 2026-12-16/wordart):
    - A shadow's sx/sy also grows an spAutoFit warp box, by about
      (s−1) × (7/6 size + 1) for Times New Roman, whatever its `algn`
      (dreher's offset term is larger, so it doesn't show). Not modelled;
      neither is any growth from blurred shadows (case43's adds none).
    - With lIns/rIns 0 Word's ink stops 2.6pt short of a 126pt box's right
      edge (probe p4); ours fills it.
    - Arch and circle presets (`render_on_path`) still use the frame, not
      the inset rect the envelope presets now fill (case43 ARCH TEXT larger
      than Word's).
  - textbox-oversized-inline-image (81.2) p2: Word smooths the upscaled
    checkerboard picture, ours draws hard pixels.
  - text-box-table-autofit-pictures (89.4): P5's blue picture overflows the
    text box in Word; ours clips it at the box edge.
  - case139–case150: the same grey-blue rules carry ~80% more ink in ours
    (heavier stroke?); under the score's ink cutoff, seen in the prototype.
    Same pattern on shape and cell outlines: tokyo_welfare_infrastructure
    (86.2) p1 rounded box outline +13% ink, maine_criminal_history_record
    (86.4) p2 bordered fill band +16%, same colours.
- Pictures, JPEG vs Flate (probes 2026-12-12, tests/output/probes/2026-12-12/enc):
  `word_prefers_jpeg` misses 5 of 237 fixture PNG placements, all JPEG in
  Word at ratio 0.45–0.56 (brazilian_logistics image1, italian_teacher,
  learning_cultures image6). brazilian image1's top half is JPEG while its
  bottom half is Flate at the same size and ratio, so a second criterion
  exists. Word also decides once per source, on the source's pixels, and
  writes one XObject sized for its largest placement; we resample and decide
  per placement (a grayscl copy of a photo goes Flate here, JPEG in Word).
- Pictures: Word stores cropped pixels where we store more (cote_dazur
  478×161 against our 479×202; massachusetts_community_sanitation p1 116×92
  against 116×495; cyprus_ucits 1423×283 against 1429×294) and some sizes
  differ by one pixel (oahu 197×194 against 198×195).

**Scrape round 2026-12-04c (20 new scraped fixtures, all passing):**
- Below 85 Jaccard: kartaly_council_amendments_2021 68.3,
  tokushima_judo_sports_selection_notice 70.0, khabarovsk_labor_relations_commission
  80.3, wa_local_government_regulations 80.3, saline_flush_iv_cannulation_unit 82.6,
  tokyo_housing_market_questionnaire 83.3, usaf_sub_system_hazards_analysis_example 84.8.
- tokushima: HGSeikaishotaiPRO is not in fonts/ (Word embeds it); its
  distributed lines are not checked against Word yet.
- kartaly: everything after two empty 14pt Arial paragraphs sits 1pt off
  Word; not probed.
- swedish_family_economic_security_bill asks for proportional figures
  (`w14:numSpacing`), now supported, but our Times New Roman 5.01 has no
  pnum lookup; Word's 7.0x does. Needs a genuine TNR 7.02 in fonts/.
- btLr cells in a split row are laid out at the row height but drawn
  upright (`render_partial_row` skips `render_cell_box`). The text-boundary
  metric scores rotated lines low: spanish_secondary 83.3 -> 66.7 although
  its rotated cells extract like Word's.
- A split row's vAlign is probed for the first fragment only; later
  fragments and bottom/centre cells that span the cut are not.
- ActualText of Cyrillic `w:caps` runs reads garbled ("за разМЕРА ЕРА"):
  the uppercase mapping loses track of the run's characters.

**Scrape round 2026-12-04b (10 new scraped fixtures, all passing):**
- A table in a multi-column section (probe hdrprobe/hcol, hcol2): unequal
  column widths keep the first column's table width, and a floating table
  still breaks to the next page.
- strategi's table pasted into a Letter page (probe hdrprobe/hs) gets
  column widths that differ from Word's: our STAS and Prioritas headers
  wrap, Word's don't (pct widths). A centred last row in a 14pt minimum
  height (hdrprobe/hh) draws its text 0.27pt below Word's.
- Split tables (probes in tests/output/probes/2026-12-05/splitprobe): the
  page-start band is not in the fit check (it only moves the row down); a
  cell whose tcBorders top differs from the table's at a page start is
  unprobed.
- Nested tables in a split cell (probes split_i/split_j): an autofit nested
  table with empty second column gets 79.5/216pt columns where Word splits
  210/210.
- italian_special_needs_plan_review (71.6) is set in Calibri Light: Word
  embeds 6.0.24, our fonts/ has 6.0.23 (different glyph ids,
  `font_builds.py`); positions match within 0.4pt. Find the 6.0.24 build.
- italian_school_exit_authorization (89.6): an underline before a tab
  starts one space early in three "word, space, underlined space,
  underlined tab" paragraphs on page 2 (Word starts at 83.53 / 88.30 /
  83.03, ours at the word end 80.03 / 84.78 / 79.78): in
  `build_tabbed_line` an explicit stop takes the trailing spaces and the
  tab decoration starts at `text_end`. `build_tabbed_line` still glues a
  word after a space whose letter spacing flattens it. A standalone
  freeform VML shape without `filled="f"` fills white as in a group
  (unmeasured), and one with `height:0` is still refused.
- compat 14 + compressPunctuation keeps a hyphenated word whole only inside
  one run: `is_continuation` still breaks a hyphen at a run boundary.
- A combining mark with no precomposed glyph (lead_service_line "Pec" +
  U+0317, TNR Italic 9pt) sits where the font's mark anchors put it in
  Word's PDF, 2.259pt right of the c's origin (anchors give 2.197pt, so Word
  seems to round to device pixels); we draw it at the c's end. Composition
  takes one base and one mark inside one run only. Word draws some runs from
  an Identity-H subset where a composed letter reads precomposed
  (air_pollution_permit_form); which runs is not known.
- slovenian_fishing_board_minutes (86.4): every word within 0.6pt of Word;
  no layout cause found.

**Scrape round 2026-12-04 (10 new scraped fixtures, all passing):**
- japanese_summer_memories_lesson_report (70.1): its last cell line
  "・「順序・五感を表す言葉」に…声を" is justified with Word trimming
  ~1.5pt off each of ・, 「 and 」 (序 9.7, ・ 9.8, 」 9.0 at 10.5pt) and a
  line-initial ・ drawn 4.5pt wide, without pulling か; we halve ・ and 」 and
  pull か. Japanese middle-dot and bracket squeeze in justified lines needs
  probes. The photos are DeviceGray in Word's PDF (ours RGB): check whether
  that moves the ink.
- compat 14 "高，（中起来" in a 62.6pt cell: Word pulls 来 with only 2.6pt
  free, we wrap (the ½-em pull threshold). Looks like the Japanese
  closing-then-opening halving (，（) applying to Chinese in compat 14; probe
  ，（ vs ，， vs 。「 in zh-CN and ja-JP. Probe kit:
  wenzhou_job_application_form's cell (`tools/docx_edit.py` on its
  "个人简历（从高中起）" run).
- danish_bathroom_grout_specification (88.7): the header table's rows after
  the first sit 0.25pt high (Word's row 17.77pt, ours 17.51): a residual of
  the 0.25pt grid in header-table cells. wenzhou's page-2 rules are 0.25pt
  high too.
- russian_electronic_property_auction_notice (86.7): a justified line ends
  2.4pt short of the margin in Word ("…Сооружение -"), ours runs to it and
  wraps "здание-" one line earlier. Not triaged further.
- wenzhou_job_application_form: our FangSong 5.0.01 and SimHei 5.0.03 carry
  hhea lineGap 36 and outline differences against Word's 5.0.03/5.0.05
  (`font_builds.py`); genuine builds not found.
- A turned *text box* still aligns by its frame (`drawing::aligned_spans` is
  pictures only), and a turned picture wraps text by its unturned box: probe
  a 90° wrapSquare picture and a 90° text box aligned left/right.

**Scrape round 2026-12-03 (10 new scraped fixtures):**
- En and em spaces between words still advance a plain space (layout's
  break-space path, `word_space_width`); Word gives them the en and em
  dash's width, as `FontEntry::space_advances_1000` already does inside a
  blank form field (en-space probes 2026-12-18: Tahoma "a" + 4 en spaces + "b"
  puts "b" 8pt further right at 24pt).
- slovak_bidder_declaration_annex (89.5), dreher_student_achievement_awards
  (85.9; uses Segoe UI 5.0.62, we have the 5.67 cloud build, vertical metrics
  equal): not triaged.
- "Times New Roman CE" draws as Calibri at any charset and "Times New
  RomanZqx" as Times while "Times New Roman Zqx" falls back (code-page probes,
  `windows_core_family`); unmodelled.

**East Asian layout and float leads (2026-11-16):**
- compat-14 `compressPunctuation` past the marks: once each mark has given
  0.5 em, the autoSpaceDE gap before the pulled Latin word shrinks from
  0.25 em to about 0.16 em (SimSun/YaHei/KaiTi 9–16pt probes); not modelled.
- Body-level compat-14 floating tables wrap text at grid + rightFromText
  (`floating_table_band`), without the last cell's right margin that nested
  floats include; unprobed.

**Regressions accepted with the PRs #154–#158 baselines (2026-11-09):** 827
scores accepted (739 J up, 16 down, 39 new fixtures). The drops of 1pt J or
more, with the cause where known. "Positions better" means the fixture now
hits more of Word's baselines and rules within 0.05pt than before, but the
lines fall differently on the 150 dpi pixel grid.
- hyphen-opening-guillemet-nonbreaking-hyphen 84.6 → 70.8: our Times New
  Roman 5.01 has no U+2011, so the line falls back to Cambria Math and grows;
  Word's TNR has it. Environment font, not a rule.
- symbol-fallback-per-character 79.2 → 77.3: from the third line down we
  sit one grid step (0.25pt) low. Word draws some fallback glyphs with plain
  Cambria, which our chain (Arial → Cambria Math → Segoe UI Symbol) never
  uses, so those lines get another height.
- case146 83.8 → 77.1: positions better (3/7 vs 1/7); the rule at y 187
  is 0.24pt high, a layout error that predates the grid work.

**Engine-gap list (CI comparison 2026-11-09, `git show
origin/gh-pages:report.json`):** 48 fixtures where another engine beats us
by ≥3pp J (120 on 2026-11-07), ours vs the best engine:
- ≥20pp: empty-margin-frame-long-prefix 47.5 (office2pdf 88.9),
  italian_academic_cv_form 52.9 (LibreOffice 85.6), slovak_pedagogical_practice 27.2 (LO 57.5),
  nested-floats-spaced-text-bottom-cell 42.8 (LO 63.2).
- 10–17pp: case145 58.2, case140 56.2,
  line-anchor-overrides 76.6,
  case64 72.0, hyphen-opening-guillemet-nonbreaking-hyphen 70.8,
  period-after-space-filler-period-normal/small-compat15 75.8/79.4,
  czech_village_budget_commentary 62.1,
  romanian_candidate_declaration_form_f2 65.5, centered-list-marker 72.0.
- 4–8pp: case63 52.6, case37 23.2 (skipped, see below), case121/122 65.0,
  seq-fields 78.1, case151 58.3, numeric-suffix-final-five /
  -short-final / -split-final 48–49,
  displaced-anchor-narrow-compat12-overlap0-* 85.0.
- 3pp: vml-group-picture-washout 96.8, case59 93.1.

**Benchmark run 2026-12 (issue #188):** handover with per-document evidence in
`current_focus/bench-layout-gaps.md`; the open items are filed under their areas
below (marked "bench #188"). All evidence is Word for Mac local exports: probe
each rule against an online export before building it.
- **Decision pending: desktop-export geometry.** The bench's references put
  baselines and drawn sizes on 0.24pt and glyphs at exact advances (no 288 dpi
  device grid). A throwaway build doing that scored 70.1 Jaccard on 928 bench
  documents (default 62.6; the best other engine 65.6) but loses on online
  references (39.3 vs 44.8 on `_online/clean`). Only as an opt-in
  `ConvertOptions` mode, with its own local-export probes; the online rules
  stay as they are.
- **Regressions since 0.23.0** (see Line and paragraph layout): `a317a3dc7`
  and `3051dc860` bisected; three more drops not yet traced
  (`tracking_without_comments/98c8b73841` between `521fb1b32` and
  `d6f69a057`; `clean/2eaeebea1d` between `3051dc860` and `009cde6cc`;
  `clean/010cd893de` body now in Times New Roman where Word draws Cambria).
- Next sample: the 299 analysed-not-yet documents hold 2796 of the 5627
  Jaccard points of per-document gap left after the geometry experiment.

**External corpus round (2026-11-16):** the benchmark corpus re-scored in full
(Word for Mac desktop references; tracked groups in the markup view). Before
the round, J / SSIM means: clean (2480) 66.45 / 82.93, tracked (3410) 64.14 /
81.00, comments + tracked (420) 55.53 / 75.51, comments (117) 59.69 / 80.16.
A Word online export of each low scorer separates real gaps from the Mac
platform (10 of the 45 worst clean documents score 57-95 against their online
export). Open, diagnosed:
- "Deleted Cells" balloons in the markup pane (the pane itself opens).
- A comment whose reference is its paragraph's only run loses its anchor: the
  empty paragraph's line carries no chunk (`attach_comment_anchors` runs before
  `ensure_nonempty_paragraph`, and moving it is not enough), so a document
  whose only balloon hangs there prints no pane.
- An anchor its own float moved to the next page keeps its line under the
  float there; Word puts it above (probe `float-band-over-earlier-lines-moves-
  anchor` with anchor text). The float-zone step in `paragraph.rs`, not bands.
- A line before a LATER anchor's band: probes on a page with no box above fit
  it by its single-spaced height (Aptos and Arial), while band-gap-too-small-
  for-space-after (line below one box, above another) needs line + space after.
  Find the variable before touching the prescan's `place`.
- A wrapSquare picture anchored in a header table cell (margin-relative,
  layoutInCell) makes Word's auto-height row 6.7pt taller, to the picture's
  bottom; the case201 variant with wrapSquare does not reproduce it. Its x is
  also measured from the cell edge, Word's from the cell's text area (5.4pt).
- An inline o:hr among text is split off in body paragraphs only (not cells,
  headers); every o:hr sits 2.5pt lower than Word's.
- Autofit table widths count paragraph-final spaces (cells wrap where Word's
  stay on one line); balloons stack under the first instead of hanging at
  their anchors; a comment without initials prints "[?6]" (Word "[6]");
  markup colours per author.
- A 21pt Yu Mincho title with `w:spacing w:val="7"` starts 6.6pt right of
  Word's and steps 21.35 per glyph (Word 21.73).
- Section-level vertical text (`textDirection tbRl`) is not supported.
- East Asian vertical text in a text box (`bodyPr vert="eaVert"`): Word sets
  East Asian characters upright in columns; a box holding any stays
  horizontal (`docx/textbox.rs`), Latin-only ones turn like `vert`. VML's
  `layout-flow:vertical-ideographic` is not read.
- A VML text box (an mc:Fallback) with `mso-position-horizontal:center` and
  `-relative:text` sits at the column's left; Word centres it in the column.
- CJK fallback: Chinese text in a font no system has (楷體-繁 / Kaiti TC)
  prints in Microsoft JhengHei in Word online (some characters Yu Gothic or
  MS Mincho); ours takes SimSun, YaHei or 新細明體. Check whether the Han
  rescue (`HAN_RESCUE_FONTS`, resolve.rs) already covers it.
- Unusable references: a book-fold document printed as 2-up sheets, and one
  redline paired with another redline's PDF.

**Benchmark-gap round (2026-11-08/09):** the external benchmark's published
per-document scores against ours on its clean corpus (2478 documents): ours
66.8 J, theirs 74.4; two thirds of the 60 worst are the references' platform
(Word for Mac fonts and hhea metrics, Mac glyph rounding) and stay as they
are. Its tracking sets (3393 + 410 + 116 documents) have no baseline run of
ours yet. Probe generators, the per-document join (`gap.py`) and the paired
rescore script live in the main checkout's untracked `tests/output/jub/`.
Open, diagnosed:
- Floating tables keep the old 20% wrap threshold: probe `tblwrap_d*` says
  the band including bottomFromText counts for them too (as it now does for
  pictures and text boxes), and case45–47 gain 3–15 points under that rule,
  but case40's line 1.6pt into a right table's margin runs full width in
  Word (−19). Find what separates them before changing tables.
- A table style with a `w:pPr` (even `jc` alone) and no `rPr` makes Word
  draw Normal-styled cell text at a size that is neither Normal's nor
  docDefaults' in any consistent way (probe matrix `probe_tablesize2/3`:
  docDefaults 11 / Normal 12 → 11, 10/12 → 12, 14/12 → 14, 11/14 → 14; a
  table-style rPr sz 10 → 12, sz 14 → 14). Normal's rFonts always apply. A
  Russian landscape table shows Word at 11 where ours is 12.
- An empty "No Spacing" paragraph under a 10pt Verdana heading is 12.2pt in
  Word (a 10pt line) although its mark inherits docDefaults' 11pt; ours 14.0.
  A probe of the same structure gives 11pt, so some other property of that
  document decides.
- A calendar's table rows come out 1.5pt shorter than Word's per row
  (Century Gothic cells, 4–5 lines each); a header table's shaded row 5pt
  taller. Measure against an online export before chasing (Mac metrics).

Leads from the 2026-11-07/08 triage round, still open:
- **o:hr drawing is unresolved** (Word online probe 2026-11-14, kit
  `tests/output/probe_hr/`, `gen.py` → `hr.pdf`):
  in a python-docx document Word draws every `o:hrstd` rule as a grey
  (#a0a0a0) 0.5pt band of two 0.25pt strips with 0.25pt end caps, 398.9pt
  of a 432pt column, centred, whatever its fillcolor (red too) or height
  (4pt too); a rule in a table cell lands 113pt left, off the page; and
  `o:hrnoshade`, `o:hrpct` without hrstd and plain `o:hr` rules draw nothing.
  advocacy's rules are such grey bands, and so is isla's in today's Word (its
  black stroked box came from an older Word build); croatian_grant's rule is
  not located yet.
- candidate_reference_check_form: Word paints shaded cells in strips (its
  tcMar bands), not one rect.
- slovak_pedagogical_practice (27.2, body +2.75pt): two header rules.
  Korinna BT (missing, altName Cambria Math, which Word's PDF embeds) marks
  set the hr paragraph and the empty one after it; replacing Korinna BT
  with Cambria moves Word's body down 1.75pt, yet at 40pt Korinna, Cambria
  and Cambria Math marks all give the same line (probes 2026-11-16).
  The `o:hr` paragraph itself: Word's body
  moves 1.75pt for a 10pt hr and 9.75pt more for 20pt (floor at 1.5pt);
  ours is ~1pt taller than Word's with Cambria marks.
- italian_academic_cv_form: the last row fits by 0.26pt in ours, misses by
  ~0.3pt in Word (0.44pt drift above + row height); no single rule.
- romanian_candidate_declaration_form_f2 (no header part): pages 2–3 sit
  1.0–1.25pt high under a body table's 2.25pt top border at the page top
  (Word's band 36.00–38.25, ours about 35.0–37.3).
- SmartArt shape text sits 0.4–0.7pt below Word's (case60, after its
  shapes, paragraph spacing and effect extents matched); the first-baseline
  model in `render_shape_text` is a guess (ascent / line ratio of the line).
- case139–151: nested-table cell bottom borders start 0.7pt left of the
  text in Word (89.8, ours 90.5; tblCellMar left=0).
- Not worth chasing: sparse probe fixtures whose text is within 0.5pt and
  whose gap is 1–2px (picture-mark-leading-*,
  dutch_council_member_resignation).

**torture_test** (two-page fixture built from features absent from `src/`,
kit with generator in `tests/output/torture_test/`, Word online reference).
Linked text boxes move whole paragraphs between boxes where Word splits
between lines. Open:
- **Charts** (3-D, 2-D layout, Office 2016 chartEx): status, probe kit and
  next steps in `current_focus/3d_charts.md`. Open, in order: the
  perspective box-width rule at 4 rows over 8 categories and Word's
  off-centre aim; standard grouping with several depth rows; 3-D pie
  perspective, best-fit labels and legend gap; surface, stock, pie-of-pie
  and bar-of-pie not drawn. Fixtures `cases/charts_3d` and `cases/charts_ex`
  guard what is drawn.
- A `keepNext` paragraph before a chart paragraph is stranded at the page
  bottom; Word carries it to the next page with the chart.
- Inline SmartArt is a block box at the paragraph start, not a line object,
  and inline wps boxes mixed with text on one line are unprobed.
- The empty line before a page-break run gets no margin number ("19").
- The shape reflection raster mirrors the box's paragraphs but not its
  warped (WordArt) text, tables or list labels, which Word rasterises too.

**Weakest fixtures (2026-10-27 round, scores as of 2026-11-09):**
- **compressPunctuation needs probes**: chinese_costume's left-aligned cell
  keeps "…使用。" on its line with "，" and the final "。" each half an em
  narrower (4.5pt at 9pt), yet wraps "学" rather than squeeze the five marks
  before it; taiwanese_education_fraud_ruling (mostly left-aligned) squeezes
  for ordinary characters. Three rules failed on the suite: hanging the mark
  past the margin, compressing only for a word ending in a mark (taiwanese
  -23), and that only outside justified lines (taiwanese -23). Probe Word
  online with left/justified paragraphs, a plain character versus a closing
  mark at the line end, and a quarter versus half em. This is
  chinese_costume's extra page.
- **tokyo_welfare (57.4)**: `snapToChars` (whole grid cells, 12pt text takes
  two) is not modelled; only the `linesAndChars` pitch is. Under the char
  grid, a compat-14 left-aligned list line wraps 認 with 6pt free where our
  squeeze of （ ） 、 keeps it, yet Word does squeeze the 「す。）」 line
  above (both kept under a plain `lines` grid). Turning the pull off for
  the grid broke the second line; probe what separates them.
- **DejaVu Sans / Open Sans not embedded** (sample500kB before its fonts were
  embedded, 13.1): Word online draws "DejaVu Sans" in Sylfaen and
  "Open Sans" in Segoe UI, by name: charset 00/01, family roman/swiss/auto and
  removing Open Sans' altName Arial change nothing (probes 2026-10-27). Needs
  Sylfaen and Segoe UI in the assets; DejaVu Sans in ~/Library/Fonts wins
  locally anyway. Word's cloud cache has both (FontCache/4/CloudFonts:
  Sylfaen 5.08, Segoe UI 5.67 regular/bold/italic/bold-italic); vendoring them
  alone moves no fixture (A/B 2026-11-08). FOLLOW-UP: decide whether to treat
  fonts Word online lacks (DejaVu, Open Sans) as missing even when installed,
  and find Word's rule for which names fall to Sylfaen (also "Helvetica
  Neue"). `fonts/missing_font_substitution` still has an "Open Sans;Arial" row.
- **air_pollution (86.8)**: dot leaders after text start 3.1pt left of
  Word's, one dot more per leader (p1 y 579 "územie: " 315.0 vs 318.1, y 599
  "čislo: " 219.0 vs 222.1; both end at 516). Word's dots end on the stop
  in whole dot steps; what fixes their first dot against the text is open.
- **japanese_hr (70.6)**: sub-rows are 19.0pt where the merged left cell's
  continuation carries an invisible sz=12 border, 18.25 elsewhere (ours
  18.0); Word puts the wrapNone box's empty anchor paragraph below the table
  (all six 10pt paragraphs follow it); `w:spacing w:val="-10"` in 7pt Meiryo
  draws -1.0pt per character in Word (-1 Tc), ours -0.5;
  `balanceSingleByteDoubleByteWidth` doubles `w:spacing` only for
  all-East-Asian body runs; a paragraph
  bottom border ignores `w:ind w:right="-903"`; the banner title sits 8.8pt
  high.
- **swiss_materials (58.9)**: the VML watermark draws ~24% heavier and ~4pt
  left of Word's; the "Helvetica 55 Roman" bold headings (altName
  Bahnschrift Light) draw regular-weight in Word; page 6's table bottom
  border is solid grey in Word, dotted in ours; page 1's `›` bullet sits
  3pt low.
- **advocacy_initiative_newsletter_2013 (53.8)**: the standard `o:hr`
  draws 1.5pt, Word 0.5; the stories beside the picture tables start at
  178.5, Word 178.6.
- **cote_dazur (78.0)**: body text does not wrap around header floats (Word
  does, per line); only tables are pushed.

**Bugs exposed by the external PRs (2026-10-09):**
- **covid_insomnia p5 right column**: the reference list sits one line low
  ("[10]" at 146.3pt, Word 135.3pt). Its two-column flow also regressed with
  the justified squeeze.
- **Two thresholds for one rule**: `MIN_EMPTY_STRIP` (18.0pt, `pdf/positioning.rs`,
  bracketed only between 0 and ~42pt) and `MIN_NESTED_FLOAT_STRIP` (18.75pt,
  `pdf/table_layout.rs`, measured between 18.70 and 18.75pt) both decide
  whether an empty line fits beside a float. Probe the body case and share
  one constant.
- **PR #44 only before a continuous section**: the section-break line kept
  after a table is measured only when the next section is continuous; before
  a new page Word's behaviour is unprobed.

**WordCraft head-to-head leftovers (2026-10-13):**
- **Floats in a cell** (`CellFloat`, `below_floats`,
  `beside_float_indents` in `pdf/table_layout.rs`). Open: only a
  paragraph's first line moves below a float that leaves no strip, a later
  line wrapping into one keeps its place; the 18.75pt minimum strip looks
  like the body's 18.0 plus the 0.75pt borderless edge, so a float with a
  right border may switch at 18.0 + band/2 (unprobed); the 0.5pt minimum
  shift of a float moved under another rests on case140; a float's top
  band is unmeasured (0); the split-fit test (`table_split.rs` `required`)
  leaves out the float's bottom band; rotated cells keep the old path.
- **Text beside floating tables** (rule: `Table::float_wrap_gap`, Word
  probes 2026-12-10, kit in the main checkout's
  `tests/output/fundamentals/float_wrap_edge`). Open:
  - Word draws a body-level line beside a float half a device pixel left of
    its grid point (281.38 for 281.5); we draw it 0.025pt right of it, a
    constant 0.145pt.
  - Nested floats in a cell (kit `nested14/15`): Word puts the inner table
    0.75–5.5pt left of ours (15tw margins, rightFromText 45: inner text
    72.78 in Word, 78.28 in ours), and with an autofit inner table we set no
    text beside it at all. The cell path has no page x, so its gap is not
    snapped to the grid.
  - Our nested-probe output still differs between compat 14 and 15
    (m108r180: 242.78 against 237.53) where Word's is identical: the
    compat <15 box margin survives outside `left_float_indent`
    (`float_reach`, `autofit_overhang`, right alignment). Only that one
    site takes the new gap; nested-float-no-spacer-inline
    goes through others and stays off.
  - A centred line beside a float (leading-table-clear-trailing-clear) is
    0.125pt off Word either way: centring on the device grid.
  - Text left of a right-hand float is unprobed.
- **Documents without styles.xml**: our built-in defaults
  (`NORMAL_TEMPLATE_DEFAULTS`) match desktop Word, not online (case135's
  cell line: desktop 633.22, us 633.20, online 633.70). A bare body
  paragraph in a docx without styles.xml matches Word online within 0.01pt
  (2026-11-14, `tests/output/probe_sep/f.docx`), so look at
  the cell, not the defaults.

**Older fixture leads:**
- dutch_government: a page-anchored floating table moves the following body
  table down 2.4pt in Word (cause unknown); two 1pt `in-table` paragraphs come
  out 0.7pt short; a borderless one-row table ~2pt short. Its reference came
  from a Word-repaired copy.
- estonian: per-line drift.
- zimbabwe_gold p5 keeps a line whose lead reaches 1.12pt into the footnote
  area (unexplained); page 3 fits one more two-line double-spaced paragraph +
  footnote than Word.
- streamnet p1 agenda table rows +0.43/+0.68pt each (cell line height).
- dental_amalgam: gained +22pp J with a max-descent marker rule but +10pp with
  the measured ascent-only rule; check what its markers are.
- ut_koer: whether compat 14 header floats also skip the full-width push in
  `float_text_push` (unprobed; the per-line wrap skip is done).
- multi_font: needs Copperplate Gothic Light (in Word's cloud catalog; pick it
  in Word's font menu to download; not on this Mac as of 2026-11-08, Word's
  DFonts only ships the Bold); page 1 also runs ~14pt taller than Word's.
- case37 (in SKIPLIST): its reference shows five black boxes where its
  shapes are, and a fresh export does too (2026-11-08): the fixture's
  SmartArt is hand-built, with an empty data model and an empty layoutDef
  beside a full drawing cache. Word rebuilds from data and layout (linking
  the cache via dsp:dataModelExt changes nothing), so it draws its default
  five unstyled blocks. Rebuild the fixture from a real Word SmartArt;
  re-exporting won't help.
- case58 (3D effects) and case65 lack a reference.
- case77's on-page label claims thaiDistribute gets distribute's treatment;
  Word disproved it. Fixing it means regenerating DOCX and reference.

Open queue from the large-corpus and focus-fixture rounds:
`current_focus/layout-accuracy.md` §5.

## Line and paragraph layout

- Tab stop exactly at the pen (2026-12-26): a list label that ends on an
  explicit stop takes it (leadership_employee_performance_study, compat
  12), one 0.008pt past does not (indigenous_innovation). Body tabs still
  need the pen 0.01pt before a stop; unprobed whether text ending exactly
  on a stop takes it too, and whether compat mode plays a part.
- Small-caps spaces: a space beside any letter is small. Between digits
  and punctuation only ". 12" is probed (full); "12 34" and "A, B" are not.
- leadership_employee_performance_study scores J 47 until its display
  equation is the right size (Office Math): ours is 10pt shorter, so the
  table caption Word starts page 4 with fits on page 3 and pages 4–7 shift.

- Bench #188 Danish Arial redlines still below 0.23.0 after the balanced-space
  fix (`62628f334`): `a4ebc0e89c…redline_6a343424b7` 29.6 (0.23.0: 55.6),
  `ef7218d9e8…redline_d7962d3334` 45.8 (56.5). Cause not looked for.
- East Asian layout gate (`cjk_default_font`, 2026-12-15 probes): only the
  compat-14 squeeze, whole hyphenated words and balanced spaces were probed
  against a non-CJK default East Asian font. Unprobed: compat 15's justified
  space squeeze, compressPunctuation's mark squeeze, and `east_asian_lang`,
  which still classifies the default font by name alone (no fontTable
  charset, no Arial Unicode MS).
- Balanced spaces: a lone space carried over from the previous run's end
  keeps its width when the next run starts with another space, so the pair is
  normal + half em where Word draws both at half an em (`build_paragraph_lines`
  only re-widens the carry-over when the new run brings no spaces). In the
  same probe Word's PDF holds no space glyph in "あ a" (kana, space, Latin),
  unlike "a あ" (7.0pt): unmeasured whether it is drawn as a gap or dropped.
- Header/footer extent (bench #188, 8 documents, the largest cluster): (b) a full-width wrapSquare `wpg`
  in a header paragraph pushes that paragraph and the body down
  (`clean/3936a8fe56`), and an inline `wps` straightConnector1 (cy=0) is
  dropped instead of taking its own line (`clean/e0fe3a82eb`,
  `src/docx/images.rs`); (d) unexplained 25pt body offsets under an over-wide header table
  (`2f76e1dd32`) and below empty keepNext headings (`clean/ce4c9d3b3d`).
- Spaces and squeezes (bench #188): the
  `wpJustification` squeeze cap `SQUEEZE_LINE_SPACES` = 2.5 was measured on
  Courier New and is too small for TNR 12 (Word squeezes 4.1,
  `89f9e4fb28`); a Heading1 with spaces and three tabs beside a left
  wrapThrough logo wraps in ours, stays in Word (`clean/2da1da401d`).
- Page-bottom fit (bench #188): a line holding only `w:br type=page` takes
  its height from the following 18pt run, so the paragraph moves and leaves a
  blank page (`clean/be269c4536`; break-line sizing in `line_metrics.rs`,
  fit check in `paragraph.rs`). Low confidence: a list item's first line
  0.71pt short with a Symbol bullet in compat 12 (`clean/88ca4973bc`); the
  line after an 86pt inline picture at `line=360` 3pt too tall
  (`2765643928`).

- No break between "." and "[" with no space between them:
  environmental_law_clinic_china's "China…" + ".[" + "Moreover]" breaks
  between "." and "[" in ours on p31, while Word keeps them together and breaks
  before "China". The quote reflows over p31–32 (J 0.77 and 0.65, about 0.7pp
  for the case). Probe which closing punctuation + opening bracket pairs Word
  glues. The same case's footnote lines on p20 sit 1.2pt high.
- Dash + no-break space across a run boundary: under compat 15 Word keeps
  "members –" glued to a following U+00A0 (`CjkLayout::dash_nbsp_breaks`), but
  `line_words` only sees one run; the run-boundary checks (`breaks_between` in
  the `is_continuation` tests) still break there. Pass the flag through when a
  fixture shows it.
- Glyph grid around new break points: the em dash before U+00A0 and
  `w:noBreakHyphen` ('-' + U+FEFF) change how a line's words split into chunks,
  and the device-grid placement after them moves ~0.2pt. owner_drivers contents
  "Part 2 — Content": 0.1 → 0.3pt from Word; polish_ministry p1 "e-mail" line
  0.31 → 0.07pt (closer), p6 "WYPEŁNIAĆ" line 0.18 → 0.42pt (farther); net
  polish_ministry -0.1 J. Check how chunks set edge to edge share one
  `glyph_grid` sequence before changing it.

- **compressPunctuation** (issue #139, rules in `pdf/layout.rs`
  `PUNCT_SQUEEZE`/`PUNCT_PULL_FREE`): zh-TW "。：；！？" are not treated as
  centred (no reference shows them compressed); a line-final centred mark
  cut through `punct_cut_last` in compat 14 still loses its cut on the
  right only. chinese_costume (compat 14): Word halves literal spaces
  (4.5 → 2.25, "MPEG4 Part3") while each mark gives 2.25, we take 3.45 off
  one space and 3.3 off the mark. taiwanese_education "…9600 元，": Word
  leaves the final mark whole and narrows the gaps to 3.33 and the spaces
  to 3.37.
- **0.25pt baseline grid** (Word quantizes baselines to 0.25pt online, 0.24
  local; body, header, footer and cell baselines and table/paragraph rules
  follow it since 2026-11-08, `current_focus/fundamentals.md` §2). Open:
  footnote text gets neither grid nor stretch; table rules ignore w:vAlign's shift
  (`pdf/table.rs`); japanese_interlibrary_loan's
  cell rows are 0.25pt multiples in Word (27.5, 28, 39.25) but 27.45, 27.85,
  39.5 in ours, so the layout may quantize row heights. Residuals to
  re-measure now the grid is in: greensboro (Arial 11pt at 1.5 lines: ours
  18.97, Word 19.0), romanian_candidate_declaration (borders drift 0.1-0.3pt
  per row), case69 (last line 15.00 vs 14.83 under `vAlign=center`), case33's
  list lines (16.115 vs 16.0), uk_commercial page 11's notes block (0.67pt
  short).
- **Mixed Latin/East Asian justification** (issue #142, `MixedJustify` in
  `pdf/layout.rs`): a Latin letter glued to a CJK character ("abc一二三def")
  measures the gap plus ~5pt (autoSpaceDE and something else) on both sides;
  Word's squeezed spaces come in 0.25pt steps and it let the repro's final
  period hang 2.9pt where we squeeze the spaces fully; `Distribute` keeps
  the old per-character spread.
- **Tabbed lines and autoSpaceDE**: `build_tabbed_line` adds the quarter-em
  gap now; whether a justified tabbed line stretches it like a space is
  unprobed (it is not marked as one).
- **`w:ind` character units** (issue #143, `apply_indent_chars`):
  numbering-level `*Chars` are not read (`docx/numbering.rs` reads only the
  twip values); headers and footnotes use no grid delta.
- **Paragraph shading bottom** (sao_paulo_procurement_contract p1,
  2026-11-15, one fixture, probe first): Word's F2F2F2 paragraph shading
  ends at 325.60, ours at 325.85 (0.25pt low); not ink at luma < 200.
- **Highlight under exact line spacing**: body and cell lines fill the exact
  line box (probes 2026-12-05); text-box and header paragraphs still fill the
  single-spaced text box (`RenderOpts::exact_line` unset there, unprobed).
- **Paragraph borders** (issue #145): table cell borders keep their own dash arrays and draw wave and thin/thick pairs
  as one line (`pdf::cell_draw::draw_border` has no Wave or ThinThick arm). Layout already uses
  the measured band (thickThin = 2× width, probe dblprobe/tt12 2026-12-05: thin line outside,
  thick inside, a half-width gap); drawing the pair needs the cell side passed in.
- **Trailing punctuation**: Word never lets a Latin mark hang past the margin
  (`overflowPunct` is not what it does). The CJK half-mark allowance
  (`punct_half_out`) was probed with `.` only; `, ; : ! ?` assumed. Issue
  #142's "introduction." still wraps: with Word's glyph advances the line
  sits 0.4pt inside the cap, with ours 0.4pt outside.
- **Mixed East Asian + Latin line height**: usep_handbook's checkbox lines (☐
  in MS Gothic, text in Calibri) are 1.53pt taller than Word's. Not the
  mixed-run rule: a Word online probe (2026-12-05, tests/output/probes/
  2026-12-05/mixedlh: 11pt ☐ + Calibri with and without usep's tab and
  hanging indent, Gothic 11/16 with Calibri 16/11, SimSun 10.5 with Times
  12) now matches line for line (the East Asian half-leadings are whole
  font units); usep gained 1.4pp from it but its own lines still need a
  look.
- A line holding a Wingdings PUA symbol (U+F0EE in a teal heading band,
  corpus clean/2261da4dae, online export in tests/output/probes/2026-12-05/
  onlexp) sits 0.76pt above Word's, and everything below with it.
- **Header and footer heights** come from the lines drawn
  (`hf_paragraph_text`), with a second pass when a page's field values
  move the body. Still measured apart from the draw: the full-width measure
  beside a centred float (ut_koer), top-and-bottom floats and text boxes
  (they extend the measure, not the drawn flow), empty paragraphs with a
  chart or SmartArt height. The header's "short picture" test compares
  against the spaced line, the body's against the natural line (body probe
  row R4 supports natural; the header is unprobed).
- **Lone inline picture leading** is the picture run's from compat 15
  (probe header-picture-leading, 2026-12-27) and the mark's before (one
  legacy fixture, picture-mark-leading-mark22-line360-text0); a compat-14
  lone-picture row from an online export would confirm the gate. Text boxes
  and several-picture paragraphs take the run's font unprobed; charts and
  SmartArt keep the mark.
- **Compound borders** (`BorderStyle::stripes`, probe compound-borders
  2026-12-27): paragraph box corners are not joined (Word joins them as it
  does page borders); table cell borders draw their own way in
  `pdf/table.rs`/`cell_draw.rs`, only the band follows the stripes; Word
  fills the gap white, we leave it unpainted; `triple` draws one line;
  MediumGap below sz 4, corners between sides with different line counts,
  dashed and wave page borders, and the fixed-side rule in rotated content
  are unmeasured. No fixture has art borders.
- **NBSP stretch before compat 15** (tried, reverted): Word widens NBSPs with
  word spaces before compat 15, but not after one-letter words ("k
  dopracování" in czech_expert) and with uneven shares. Stretching all moved
  croatian +1.2 J, russian_construction −7.4, czech_expert −5.2. Needs a probe
  of NBSPs after one-letter words and runs of NBSPs.
- docGrid: East Asian lines sit 0.17pt lower in Word on average (case79, 17
  lines). Multiples below 1 are untested. At-least spacing snaps to the grid
  except at least 0pt (Word online probe, 2026-11-16).
- A whitespace-only run between bold and italic runs (slovak_constitution)
  does not set the line's ascent in Word; whether it counts at all is open.
- Small caps: a space at a run boundary only sees its own run.
- Compat-15 left tab stops past the margin: Word puts the tab on a line of its
  own and the text at the margin below (probes P1, P6, P7); we wrap to the far
  stop.
- Tab stops: decimal precision unverified; bar tabs act as left stops and draw
  no line (no `Bar` variant in `TabAlignment`).
- Underlines (`UnderlineStyle`, `line_render::thick_underline` /
  `wave_bands`; fixtures cases/underline-thick-heavy, -wave, -color; probe
  kit `tests/output/probe_ustyle/`, `fine.txt` and
  `wall.txt` hold Word's thick and wave geometry at 6–40pt in four fonts;
  `gen_*.py` build the probe documents, `measure*.py` read the lines from
  Word's PDFs, `cmp_deco.py` compares ours against them; the kit is
  gitignored and lives only in the main checkout).
  Open: the thick/wave model is exact on 105/140 (thick) and 115/140 (wave)
  probe lines and 0.25pt off on the rest (Arial 24 thick 2.25 vs Word 2.0);
  at 6–11pt Word lifts both lines towards the baseline (Arial 8–12, Times
  6–8, Calibri 6), which no metric tried explains. Word steps its wave
  1.0005pt per half-wave (0.03pt drift per 63pt), we 1pt. `w:u`
  themeTint/themeShade are not applied. Word draws nothing for an unknown
  `w:u` value; we draw single. A tab in a `words` run is still underlined
  (unprobed).
- `w:beforeLines`/`w:afterLines` (Word probe kit
  `tests/output/probe_lines/`) are read from the
  paragraph and its style chain; docDefaults and table-style `w:spacing`
  still take only the twips. Notes count a line as 12pt whatever the grid.
- `w:textAlignment` (all four laid out; probe kits in fixtures
  text_align_*, generators in the main checkout's `tests/output/ta-probes/`).
  Open: under exact spacing a picture taller than the line in a
  baseline-aligned paragraph keeps Word's line at its exact height (picture
  cut off), ours grows by the picture (last row of
  text_align_top_bottom_picture and text_align_grid_picture). Single-probe
  outliers: bottom + exact 40pt beside a tab put the content bottom-flush
  (text_align_top_bottom_picture #34), and bottom + double at a grid page
  top took five cells. Exact-spaced and grid lines are aligned in body
  paragraphs only, not cells, headers or text boxes; math zones keep their
  baseline; text-only exact lines under center are unprobed. The `bands.rs`
  look-ahead (`line_h_with_picture`) still sizes a grid picture line as
  picture + descent, where the drawing takes whole cells.
- Line grid, text baselines: in a text-only line of several cells Word's
  text sits higher than our cell-centre rule (36pt Times New Roman in three
  15.6pt cells: 0.8pt, text_align_grid_picture #56); beside a picture under
  baseline or bottom alignment it sits 0.4-0.5pt lower than ours while the
  pictures match (#22, #25, #39), not explained by the 0.25pt rounding.
- `w:mirrorMargins`: parsed (used for odd/even filler pages and the change-bar
  side), never applied to the margins. Do not just swap left/right on even
  pages: victorian_universal_design_policy sets it, yet Word online keeps
  its A3 section's 851tw left margin on even page 8 (text at 42.5pt).
  Probe Word online before implementing.
  **[desktop]** Even pages do swap (left 54pt, right 36pt: text starts at 54 on
  page 1, 36 on page 2), an 18pt gutter moves to the right side there (72 and
  36), and `w:gutterAtTop` turns the swap off. That contradicts the page above.
  Probe: those margins on four portrait pages, then with a gutter, then
  `gutterAtTop`, then a landscape section starting on an even page.
- Below compat 15 without `overrideTableStyleFontSizeAndJustification`, a
  table style's font size beats Normal's (unless it is 10pt); we always let
  Normal win.
- Below single spacing (auto m < 1): header/footer, textbox and footnote
  paragraphs keep the old rule (no probe, no fixture).
- Line breaking: a hyphen at the start of a word (" -5") also breaks before
  the digit; scan the references for `\s-$` line ends. Two adjacent
  `w:noBreakHyphen` (parsed to `-`) become a break opportunity; map them to
  U+2011 if a fixture shows it.
- Distributed alignment: Latin lines with spaces spread across one gap too few
  (Word counts spaces as distributable characters; see the `ponytail:` note on
  `char_justify_gaps`). Kashida on Arabic text is unprobed (the Latin
  kashida reserve is done). thaiDistribute on Thai text is untested.
- `eastAsiaTheme="minorHAnsi"` (997 runs in the corpus) is ignored by
  `resolve_east_asia_font`. Resolving every slot (tried 2026-10-31 and again
  on top of the cs-font writer restart, 2026-11-03) changes 3–4 fixtures
  without moving glyph x towards Word; no fixture needs it yet.
- Writer restarts (probe 4, `current_focus/fundamentals.md` item 1): Word
  also restarts where `noProof` (not parsed) or `szCs` (parsed, not compared)
  differ, and at ~490-character internal boundaries no model can see.
- Missing fonts: names with `;` (Word takes "Open Sans;Arial" literally, we
  split), and "Open Sans" → Segoe UI (`git show 009cde6cc:current_focus/merge-regressions.md`
  item 5). Courier → Courier New is Windows' substitute, unverified for Mac
  Word.
- **Online glyph positioning** (`src/pdf/glyph_grid.rs`,
  `current_focus/fundamentals.md` §2, probes 1–5). Left exact: RTL.
  Regressions from the 2026-10-30 merge still below their pre-merge score
  (Jaccard points): case142 (−1). The 12 Quartz-produced references (case63/64,
  door_air_cooling_unit_spec, missing_font_substitution, 8 vml-*) lose up to
  9.6: they place glyphs at exact positions; best-effort, not tuned for.

## Tables

- tbRl cells (2026-12-26): text without East Asian characters is turned
  90° clockwise in `top_to_bottom_frame`; a cell with any East Asian
  character still stacks every character upright, Latin and digits too,
  where Word turns those with the line. Links, bookmarks and comment anchors
  are dropped in turned cells (btLr too).
- Table style run properties are written over the cell's runs after they
  are resolved (`docx::tables`): the complex-script ones now come through
  `ParseContext::cell_complex`, the Latin ones (ascii font, sz, b, i) still
  as a post-pass, so complex-script letters split off a plain run take the
  style's ascii font, and the style's own rFonts do not follow basedOn.

- Autofit widths (bench #188): `tblW 0 auto` with `tcW` in row 1 only,
  cell spacing and `tblGrid` before `tblPr`: Word shrinks column 1 to about
  min content plus a share, we keep the tcW (`clean/d7fdee1f87`,
  `clean/7546c69e4c`); `tcW` disagreeing with `tblGrid`: Word follows the
  grid (`clean/03aa687c07`).
- autofit-nested-unsized-columns: three of its 55 nested rules are still a
  pixel right of Word's.
- Compat 14: a top-level table whose style sets only cell margins (no
  tblInd) is not outdented by its left margin in Word; we hang it 5.5pt into
  the margin (autofit-nested-unsized-columns-compat14 case S). Probe a style
  with `tblInd w:w="0"` (Table Grid) before changing `has_table_style`.
- Cell paragraphs miss body rules (bench #188): `clean/e33a1cf779` still runs
  50 pages against 48, cause of the last two not looked for; the numbering
  level's tab stop is not a stop for tabs inside a cell's text (the body adds
  it; unprobed); contextual spacing at a cell's end is limited to the default
  paragraph style (`clean/c934a90fba`); cell text in a style without basedOn
  and an empty `pPrDefault` spaced 278/240 instead of single, and a TOC
  losing a linked character style's caps (`clean/12d245d664`).

- dutch_government_budget_letter: a borderless one-row table ~2pt short;
  an old +0.5pt/row fudge used to hide part of it.
- **Text matrices Word starts inside a run** (2026-12-25): `tools/glyph_x_diff.py`
  has 88.0% of starts exact (76% past 450pt), mean glyph distance 0.018pt. Open:
  - The 256/512-character writer pieces count again from some line starts:
    the first full line below a float (paragraph-offset-frame-immediate-long:
    Word splits at 165 + 256, ours at 256; textbox-wrap-beside at 37 + 256;
    case40 the same with 512), a page top (through-picture-moves: 641 + 256;
    case22) and a column top (case81: 97 + 256, though not at the next
    column's 431). Only the first piece after such a start is counted from
    it: the ones after end on the run's own multiples again
    (through-picture-moves 897, then 1024; case81 353, then 512). A survey of
    every run over 256 characters (2009 in 180 fixtures) has 1641 of the
    predicted splits in Word's PDFs and 82 not, these among them.
    irish_school_enrollment_form's one-run paragraphs of 290-340 characters
    have no split at all, which a restart at their second or third line
    would explain; nothing in the document says why. Needs each chunk's
    offset in its run at layout time (`break_into_writer_pieces` works on
    the parsed run), and Word probes of what restarts the count.
  - Below compat 15 a document with `w:themeFontLang@eastAsia` (the
    python-docx template) does not split at its runs' multiples of 512
    (2 of 27 long runs); probe 4 saw its splits near multiples of 490
    document characters. Ours writes no pieces there.
  - Curly quotes, "[", "]" and ";" stand alone in uk_commercial_lease_template
    (’ 85%) and ” in western_australia_mooring_regulations (94%). Not the East
    Asian slot rule of the Vietnamese letters: with quotes in it 65 fixtures
    moved away from Word.
  - A run with a real border (run-borders, kartaly_council_amendments_2021):
    the text after it starts one pixel right of ours; only `w:bdr@frame` is
    modelled (word by word).
  - Whether a tab inside a `w:r` restarts the piece count (ours does: the tab
    splits the run), and where an unshaped font without a `kern` table gets
    its pairs (ours keeps GPOS), are unprobed.
  - `theme::resolve_east_asia_font` leaves `eastAsiaTheme="minorHAnsi"`
    unresolved for drawing; `east_asia_slot` exists beside it only for the
    Vietnamese rule and goes when that resolves every slot.
  - Right-to-left words: 2% of starts exact, cause unknown. East Asian text
    after another glyph: 58%.
  - Fixtures whose glyphs moved away from Word with the writer pieces (mean
    glyph distance, pt): irish_school_enrollment_form 0.002 to 0.007 and
    paragraph-offset-frame-immediate-long 0.024 to 0.041 (both above),
    czech_council_resolutions_2023 0.037 to 0.041,
    french_sexual_health_youth_strategy 0.015 to 0.018,
    lithuanian_railway_transport_code 0.036 to 0.038, polish_tender_declaration
    0.071 to 0.073, super_editor_dropcaps 0.025 to 0.027; the last five not
    traced.
- **Autofit column widths 1-3 device pixels off**, so later columns' text is
  too: erasmus_plus (its four-column tables: rules at 777 and 809 px for
  Word's 779 and 812) and japanese_rirekisho (61 of 136 vertical rules off,
  48% of text starts exact). A widened column is the next whole twip above
  its longest word; whether Word keeps every width in whole twips is open.
- **Right-aligned table in an outlined text box**: ours starts one pixel off
  Word's (529 against 530 px).
- **Double-bordered rules of polish_ministry_accessibility_report** end 2 px
  before or after Word's.
- **field-result-formatting** (2026-12-25): its text starts are exact but the
  glyphs after them moved from 0.063 to 0.065pt off Word with the second
  stretch round; not explained.
- **Glyph x, found by reading the code, none probed** (2026-12-26):
  - The footnote pass (`pdf/mod.rs`, the loop over `all_footnote_ids`) never
    sets `ctx.page_width` or `ctx.page_height`, so footnote text is
    stretched over the width of the page set last: wrong in a document with
    mixed page sizes.
  - Underlines, highlights and links take their device x from the line start
    (`device_x`), text after an aligned tab from the column edge
    (`device_grid`'s `flush`). With an indent off the 0.25pt grid the two
    can sit one pixel apart.
  - `device_grid` recognises the Latin/East Asian gap from geometry
    (`scripts_meet` and a gap under the font size) though layout records it
    as `WordChunk::auto_space_before`; whether the two always agree is
    unchecked.
  - The emboldened glyph's extra font unit (`FontEntry::lookup_width`)
    applies only where `avg_char_width` is known and uses the primary face's
    units per em for a glyph a fallback face draws.
- **Lower than before the glyph rounds** (baselines of 2026-12-22):
  math-eqarr-scripts (Jaccard 51.2 to 49.8) and
  deleted-cell-opens-markup-pane@markup (25.8 to 25.5). In the first the
  equation rows are not on Word's 0.25pt grid (our baselines run from 0.3pt
  above Word's at the page top to 0.7pt below at its foot) and 30% of the
  glyphs are a pixel left or right. The references that are not online
  exports account for the other drops.
- **Left by the issue #206 probes** (Word online, 2026-12-27; documents and
  PDFs in `tests/output/i206/` of the main checkout):
  - Table widths (`preferred_columns`), what the table-width-from-cells-*
    fixtures leave: a saved grid that already fills the width is kept, where
    Word sizes the columns from the cells again (`in/open-merged-min.docx`,
    table 8); in a table squeezed to its least width, a merged cell's long word
    over columns that ask for more than it gives the left columns up to 10pt
    more in Word (-merged-words-squeezed, tables 1 to 6 and 8); a merged
    word over columns without widths leaves them 4pt too wide
    (-merged-words, the last table). Rows with cell spacing miss one border
    width per gap in height (-spacing, Jaccard 21).
  - Table indents: counting them, first line included, as a column's least
    width in every AutoFit table helps khabarovsk (+3.3) but costs chiseldon
    22.9, so only `preferred_columns` does; the rule between them is unknown.
  - Missing CJK fonts without a fontTable entry: Word online draws Han text
    character by character in MS Mincho and Microsoft JhengHei, except under
    the GB2312 names (SimSun); Chinese Windows Word uses SimSun for all, as we
    do. Latin letters under such a name are Cambria, ours SimSun. A declared
    charset 00, family auto draws kana in MS Mincho, ours MS Gothic.
  - Typed text: the space between an ideograph and a Latin word takes the
    Latin font's width (3pt at 12pt), ours the East Asian font's 6pt
    (styleref-heading-level: the heading and the even header). A field's result
    has it right.
  - cjk-missing-font-no-table-entry and fixed-pct-unsized-columns keep the
    reporter's desktop PDFs: the first for the rule above, the second because
    the online export tags no header row there, for no reason we found.
- **Nested percentage-width tables** (`apply_nested_pct_width`): whether Word
  keeps their outer border bands inside the share, as it does for others from
  compat 15, is unprobed.
- **Equation glyphs after the first**: Word adds up box widths rounded to
  pixels, we round each glyph's exact place, so about 24% of starts are off.
- Five references are desktop exports, on a 0.24pt grid (toc-placeholder,
  toc-section-page-labels, toc-table-cell-targets, toc-table-cell-target-moved,
  toc-table-of-figures-style), as are eight vml-group-nested*. Word online does
  not update the toc-* documents' fields (the page says "Update field in
  Word."), so re-exporting those needs the entries built into the docx first.

- **Column rules Word's grid misses** (2026-12-26): `tools/rule_x_diff.py`
  has 92% of the suite's vertical rules within 0.03pt of Word's (28408 of
  30735; 1073 of the rest are run-borders' run borders, another matter).
  Still off by a grid cell:
  - erasmus_plus' centred one-column tables with 0.75pt borders: Word's right
    rule is where the table's right edge rounds to (2095 px for 342.7 +
    1752.6), not at the left edge's pixel plus the width's (2096), which is
    Word's place in every other centred or right-aligned table of the suite
    (turkish_chemistry: 234.8 + 1911.6 is 2147). Five rules.
  - A right-to-left table of Word 2013 layout with a negative indent
    (persian_isfahan_livestock_statistics): all 45 rules and its text one
    pixel right of Word's.
  - Floating tables before compat 15 (case46: 37 rules a pixel left), and a
    pixel right in radiographer_interventional_job_desc (64),
    chinese_student_union_nomination_form (40) and
    australian_higher_education_guidelines (37).
  - hf-floating-table-band-flow page 10, where Word moves an identical table
    one cell left and we do not.
  - Centred cell text takes its slack from our column edges: a column whose
    rule moved a pixel can leave its text one off
    (vietnamese_surveying_mapping_norms: "1" at 326.375 for Word's 326.13).
  Word's horizontal rules run to the vertical band's outer edge in tiles with
  corner squares; ours stop at the column line. A wide-page probe's page-2
  table sat 0.75pt left of page 1's (Word, text unmoved).

- **Autofit vs Word** (2026-10-05 x-drift survey): case45 (tblW 4000, tcW 4680
  per cell) keeps Word's saved grid 2091/1909, we split 100/100; case61's
  200-twip column is widened to fit its text by Word (its "merged" cells
  carry no gridSpan), and its table 2 first column is 9.6pt too wide in
  ours; case52/53 whole columns shifted 7–11pt; air_pollution's
  dot lines fit 42 dots in Word, 41 in ours. Re-measure after the
  preferred-cell-width work (PR #149).
- **Over-wide AutoFit cells** (2026-11-08, case100 probes): squeezed by room
  above each column's longest word. erasmus_plus's three slightly-over tables
  (cells ~446pt on 439pt) come out up to 1.6pt per column off Word's grid,
  which spares some columns that rule would cut (−1.1 J); federal_procurement's
  merged-cell table is within 1.5pt.
- Some rows run slightly short (slovak_eu_directive ~0.03pt per row); a
  vMerge/colspan test table gets a far too narrow column. Plain 30-row
  tables (TNR 10.5, Arial 9, Calibri 13) match Word's rules within 0.01pt
  (probe 2026-12-05, tests/output/probes/2026-12-05/rowq), so it is not row
  height rounding.
- Nested tables use neither compat rule for the outdent
  (`render_nested_table`); needs a compat 14/15 probe. A nested header table
  (logo beside a title table) can sit 5–7pt low.
- Nested table in a fixed host: in a fixed 396pt host Word draws the 40%
  nested table's picture page-centred (control-02-fixed-outer) where we keep
  the nested table at the cell's left; the nested width/position in a fixed
  host is unprobed.
- Single-row nested tables: global nested-table origin/float positioning,
  horizontal positioning and explicit/page/column horizontal anchors of
  nested floats remain.
- The must-split path (row taller than a page) tests only `!cant_split`, so an
  exact row taller than a page splits; Word likely clips it. Unprobed.
- Column auto-fit measures cells without footnote/endnote marks (the
  reference run's text is empty).
- `tblW` vs oversized `gridCol` is unclamped (no fixture triggers it).
- A percentage table sizes from content only without a saved grid (#189);
  with a saved grid and unsized cells it keeps the grid's proportions, and a
  nested percentage table never content-fits. Both unprobed. The overflow
  split (min + share of max − min) is up to 0.7pt off Word with 5.4pt margins.
- Cell image paragraphs don't follow the short-picture rule (unverified
  since the cell picture-line changes of 2026-11-07/08).
- Vertical CJK cell text: `render_vertical_cjk_cell` sizes by chars ×
  font_size, ignoring paragraph spacing (misaligned in merged cells).
- Labels hanging outside a cell (probe Word first).

## Floats, frames and wrapping

- Inline table against a wrapping shape (dienten_sewer_connection_application,
  2026-12-26): a column-wide table starts below a square-wrapped text box's
  wrap bottom, as below a floating table (`positioning::inline_table_top`).
  From the fixture only: probe a table narrow enough to fit beside the
  shape (does Word move it sideways, keep it beside, or clear it?) and a
  shape with wrapTopAndBottom, tight and through, compat 14 and 15.
- Side margin anchors: `leftMargin` is measured (align right and an offset);
  `rightMargin`, `insideMargin`, `outsideMargin` and the VML
  `*-margin-area` names follow §20.4.3.4 unprobed, `character` is still the
  column, and a cell float anchored to a margin area keeps the cell rule.

- Compat 15 margin- and page-anchored frames are placed before their
  page's lines (`PageBuilder::place_page_frames`, from one trial layout).
  Not covered: `notBeside`/`none` and full-width frames (text before the
  anchor does not step below), multi-column sections, a table meeting a
  frame further down the page, a paragraph running on from the previous
  page. The trial is single-shot: a frame that pushes its own anchor to
  another page is not laid out again. Only margin-top frames are measured;
  an empty frame's box no longer counts its paragraphs' space before/after
  (unmeasured, the fixtures have none). yAlign without vAnchor is unprobed
  in compat 14.

- Floats across a page break (bench #188): a 3-page page-anchored table is
  lifted by the overflow of the row crossing the margin so that row stays whole,
  we split it (`clean/1587a40694`); `over_placed_text` amplifies a 0.46pt
  drift into an extra page (`29379c07bf`); a paragraph-relative wrapSquare
  picture is measured from above the paragraph's own `w:before` even when the
  collapse absorbed it (`clean/559dcf675c`, `own_space_before`,
  `float_overflow_h`); a topAndBottom text drop decided on page 1 is not
  redone after the paragraph moves (`clean/cda773cac7`).

- Inside/outside (`PageBuilder::sheet`), unprobed corners: a nested floating
  table's `tblpXSpec` inside/outside still draws as left in its cell
  (`render_nested_table` aligns only center/right); a floating table that
  moves on to the next page keeps the x resolved for the sheet it was met on
  (`FloatingTablePos::resolve` in `mod.rs`); the bookmark prepass counts
  sheets without Word's blank odd/even pages.
- A floating table replaces the float zone of an earlier one that text has
  not reached yet (`pb.float_zone` holds one table zone). An earlier export
  of inside-outside-alignment-hf put T1 (margin, tblpY 180pt) before its
  anchor paragraph's end and T2 (360pt) next: Word wraps the paragraph after
  T2 beside T1, ours runs through it; with T2 moved after that paragraph,
  ours wraps too.
- inside-outside-alignment-*: a wrapNone cell picture over its
  cell's text: Word paints the picture over the text, we draw the text on
  top. An inline centred table overlapping a wrapSquare float (an earlier
  export of the probe) centres in the room beside the float in Word; we
  centre it in the column. A left-aligned (or even-page outside) cell
  picture starts 0.5pt right of ours (126.5 against 126.0).
- Footer/header text boxes in fresh documents (probes 2026-12-10, kit
  gen_footer.py in the session scratchpad): Word draws a wrap=none spAutoFit
  box's leading spaces at zero width and shows a bare page number where the
  section asks for numberInDash, while ningbo_tech_center's box keeps both.
  Not modelled: we keep the spaces and the format everywhere. Find what
  ningbo's box has (mc:AlternateContent with a VML fallback, its footer
  style, 仿宋_GB2312 runs) before changing either.
- `double_wide_char_spacing` (character spacing doubled on East Asian runs
  under balanceSingleByteDoubleByteWidth) still follows the settings flag alone;
  spaces now need a CJK default East Asian font too. Probe whether the
  character spacing does as well.

- Lines with text on BOTH sides of a bothSides float still take the dual-region
  path, which justifies only when the left part has gaps and lacks the
  single-region breaker's rules (an over-wide word leaving the line empty);
  per-line shading beside a float covers single-region lines only, not hanging
  indents or a first line moved below a float (no Word example yet).

- Text-box lines on the page grid (2026-11-26) still miss by one 0.25pt
  cell in some boxes; the misses follow page position, not shape, so a
  constant layout error does not explain them. case34 (centre-anchored
  shapes, text 33.21pt below every box top): raw vs Word de-stretched
  134.01/134.25, 263.61/263.75, 393.21/393.00, 522.81/522.75,
  652.41/652.50; the first two and last rows land a cell high, the others
  match. three-wrapping-floats-one-page: two identical page-relative boxes
  (tops 311.81 and 396.85) need the last line's space after in the line box
  (title: 326.00) and without it (info: 410.75); group-fill-inheritance's
  two-line boxes also want it without. header-textbox-line-metrics-bottom
  (bottom-anchored, Tahoma 8pt) lands at 146.50 for Word's 146.75. Probed
  (2026-11-30, 72 online exports of that box with its height stepped 0.025
  and 0.05pt, Tahoma 8-12pt): at 8pt Word steps at box bottom 148.55-148.60
  (we at 148.35-148.40 and 148.60-148.65), the empty paragraphs above make no
  difference, and at 9-12pt Word's baseline is not monotonic in box height
  (it moves a cell down, then back up), so no rounding of the box bottom
  fits; the grid rule still beats no grid there (mean 0.109 vs 0.114pt,
  30 vs 6 of 52 exact). textbox-inline-image-text-clip: the line after a
  picture line in a box sits 0.17pt low before rounding. Next: the same
  probe top- and centre-anchored, with and without space after.

- Bands (`Band`, full-width floats) live beside `FloatZone`; one mechanism
  with a full-width flag would be cleaner.
- The page pre-scan estimates where the page ends from plain line counts and
  stops at the first table; an anchor that lands on the next page anyway
  keeps its band on this one too.
- Paragraph-relative topAndBottom pictures below their anchor's text still
  reserve in the anchor (textboxes and groups are bands; no
  `hangs_below_anchor` check for pictures).
- Page-relative left/right alignment before compat 15
  (`HRelativeFrom::LegacyPage`, probe kit of 2026-12-27): VML shapes follow
  the same rule in Word, but `parse_vml_box_style` does not read
  `mso-position-horizontal:left/right` at all (only centre). Unprobed:
  floating OLE/VML pictures (`vml_object.rs`), quarter-turned pictures,
  page-relative floating tables (`tblpXSpec`) and frames, a document
  without a settings part, a left-aligned effect extent at the margin.
- Lines reaching a float's top (`FloatZone::reached_by`): exact, at-least and
  grid lines count their whole height, frames follow the picture rule, and a
  polygon is tested by its frame's top; all unprobed. Floating tables keep
  two thresholds of their own (20% beside one float, the line's top beside
  several).
- Bordered paragraphs beside a float: the wrap geometry starts at the slot top
  (`eff_top` in `paragraph.rs`), the text a top border band lower. The
  look-ahead hides it by raising the zone; other floats get no correction.
- section-first-page-textbox p2: after a `w:br` beside a both-sides float Word
  goes on in the free space right of it on the same line; ours starts a new
  line, the text below 36pt low (seen 2026-12-22, unprobed).
- Text-anchored body frames without an explicit offset (`lifted_frame` lifts
  only offset frames), and wrap-around frames reaching into the text
  (croatian_grant's two), still flow inline.
- Lines wholly beside a float are drawn on the glyph device grid from the
  pixel nearest the float's edge, verified beside drop caps only. Beside
  pictures, text boxes and explicit-width frames Word's line start sits a
  part of a pixel off the grid (case41 +0.08pt, frame-moves-to-next-column
  +0.18pt, paragraph-offset-frame-immediate-long +0.11pt): the float's edge
  or the column x is rounded by a rule no probe has yet. Lines with text on
  both sides of a float still keep exact positions.
  Accepted regressions from snapping those starts to the nearest pixel:
  frame-moves-to-next-column and frame-page-break-opens-column (J 93.5 →
  93.2, S −0.2: the "AFTER FRAME" line at the top of column 2, Word 360.20,
  ours 360.02), paragraph-offset-frame-immediate-long (S 96.0 → 95.9: two
  lines beside the frame, Word 321.13, ours 321.02),
  french_sexual_health_youth_strategy (S 84.4 → 84.3: one line on page 2,
  Word 175.33, ours 175.27).
- Drop caps: the next paragraph's own space before and indents, and
  `w:position` other than the −5pt Word writes, are unprobed.
- `content_h` in `render_paragraph_block` includes the room reserved for a
  topAndBottom float below the lines; borders still use it (shading doesn't).
  Unverified against Word.
- Header flow (and `textbox_span`) reserves `height_pt` for TopAndBottom
  textboxes while the body uses `textbox_height`.
- pendulum: Word places the 144pt-tall images on pages 2 and 6 14.8pt higher
  than the others despite identical `posOffset=0`.
- Look-back wrapping beyond the paragraph directly before an anchor needs a
  paginator or two-pass layout.
- Tight vs Through: both wrap to the polygon's per-scanline outer extent
  (`poly_scanline`); Through should fill concavities. case42's 53-vertex
  polygon wrap breaks lines differently from Word.
- Off-page `posOffset` (learning_cultures rId14: 334pt-wide image placed past
  the page edge): Word clamps or reflows; a naive right-edge clamp regressed
  stem_partnerships.
- Group-level flipH/flipV/rot are ignored except for linear connectors;
  image/text/arc mirroring in groups is open. Canvas/group inside
  paragraph-level `mc:AlternateContent` grabs only the first wsp.
- Wrapped running-head pictures: tall final pictures and three-picture
  layouts keep residual discrepancies.
- Inline pictures: `w:position` on a picture's run is ignored
  (french_sexual_health p2: Word lowers it 3pt); a lone rotated picture in a
  table cell, text box or header is drawn unrotated; run pictures swap their
  sides past 45° in every compat mode, lone ones only from 15 (compat 14 run
  pictures unprobed); Word seems to ignore an `effectExtent` after
  `a:graphic` (case183's second header picture, 0.75pt).
- Anchored SmartArt with wrapping other than wrapNone is laid out as inline
  (no fixture).

## Columns and sections

- transition_to_work_deed p86: in a continuous two-column section Word's
  second column starts 6pt lower (80.7 vs 74.7), apparently keeping the
  heading's space before at the column top where we drop it. On p88 the
  header is 2.9pt lower in ours and the body follows (+3.0pt).
- Footnotes in a multi-column section flow through the columns
  (`footnotes::flow_notes`, case82), but not yet: notes cited in tables,
  unequal column widths, a balanced region (continuous break after it) or a
  page whose notes need its whole body (no split to the next page in a
  flow; such a region falls back to per-column notes). No fixture has any
  of these. A page whose area cycles (the larger area pushes a reference
  off, the smaller keeps it) takes the larger and leaves space above the
  notes; Word's choice is unprobed (60-paragraph two-column stress copy of
  case82's generate.py; the Word export failed this session). case82's
  note marks sit 1.6pt above Word's (637.62 vs 639.20 on p3) and note
  lines drift 0.2–0.4pt, which keeps its pages near J 85.
- case80's 4-column region: Word's separator runs one line (15pt) below
  column 1's last space after; unexplained. The table probe's region ends
  1.6pt off. Each balancing trial lays the region out again.

## Footnotes and endnotes

- Note separators (probe kit `tests/output/probe_sep/`,
  `gen.py`, letters a–v): the rule still sits 0.1–0.3pt above Word's
  (strikeout position), and an exact-line note's baseline 0.13pt above
  (357.60 vs 357.73; the note block may sit on the 0.25pt grid). Word's
  standard separator for a missing separator note and for continuation
  separators is unprobed, as are at-least note lines and a Normal style that
  differs from docDefaults under the standard separator.
- Footnote paragraphs other than numbered ones are hand-built in
  `parse_footnotes` (endnotes already use `build_paragraph`): borders,
  shading, `style_id`, contextual spacing missing; note tables are flattened
  to one paragraph per row (`Footnote { paragraphs }` should become blocks).
- Inline endnotes are not paginated (`render_endnotes_inline` ponytail;
  erasmus' endnote block runs past page 3's margin); `endnotePr
  pos="sectEnd"` unsupported.

## Tracked changes and comments

- Markup view, bench #188 (Word for Mac All Markup only, probe first):
  deleted paragraph marks in headers/footers laid out as extra lines, offsetting
  the body (`5ad6e6d44f` ×3); a footnote separator with a deleted mark keeps a
  second line (`b6f757462e`, `parse_note_separator`); justified lines with
  inserted runs end one space short (`d06f02170c`, `underline_line_end`);
  deleted numbered paragraphs labelled "2.1." where Word shows "2.", and a
  larger gap after a deleted topAndBottom picture (`2b328caeee`); page borders
  only in `sectPrChange` drawn by Word, header of `line=14 auto` paragraphs
  8.1pt short (`87dc2ebfec`); old numbering under `pPrChange` not drawn.

- Revision markup (Word's inline All Markup: author colours, underline /
  strike, deleted text kept in the layout, change bars, moves) is opt-in:
  `ConvertOptions::revisions(RevisionView::Markup)` / `DOCXIDE_REVISIONS=markup`
  / CLI `--markup`; the final view stays the default. The measured rules
  live in the code comments and git history (the focus doc, removed
  2026-11-16, is in history before that date). door_air (#259/#260) is the
  fixture whose reference shows markup, in balloons (out of scope).
  External tracked corpus (Word for Mac inline-markup references, main
  checkout `tests/output/corpus-src/neurotic_docx_bench/`, scorer
  `tools/corpus_score.py <dir> <cli --markup> <label>`): a 148-document
  sample scores 63.91 Jaccard; most remaining losses are not code
  (author colours follow the reference Mac's author memory, so one author
  prints in several colours; Roboto Bold and Ubuntu missing here; Palatino
  is Mac-only and Word for Mac uses its hhea box).
- Open, in order: (1) the page's text re-flowing below a page-anchored
  floating table that fits (p24a/p24g; needs the page re-laid once the
  float lands, our render is single-pass); (2) a header that overlaps the
  body on later pages (a press-release family whose header holds an
  inserted and a deleted copy of a `wpg` group: Word starts page 3's body
  at the top margin, we ~60pt lower); (3) an auto table whose cells' `tcW`
  sum to twice the column (Word centres it off both page edges); (4) change
  bars in footnotes and text boxes (headers and footers have them;
  unprobed); (5) mirrored margins: bars use the right-side rule only on odd
  pages; (6) the renumbered-label colour 0078D4 is measured with one author
  only; (7) a 24pt exact line fits at our page foot (baseline 771.2 on an
  A4 body ending 769.9) where Word moves it on; (8) under a wholly deleted
  header Word prints an extra empty 12pt line no `w:p` accounts for (what-
  ifs and a minimal p25 repro do not show it; unexplained).

## Pictures, shapes, charts

- Strict OOXML (bench #188, `with_comments_tracking/ab85c77154`): `wps` shapes
  written under the `wp` prefix inside a wordprocessingShape `graphicData`
  are dropped; a WMF stored as `image1.bin` is not drawn; `c:title` with no
  `c:tx` and `autoTitleDeleted=0` should draw "Chart Title".

- Inline picture effects (inline-picture-effects-clip-contexts): Word paints a
  picture's reflection over the text drawn after it (later lines of its
  paragraph, later paragraphs of its cell or text box); we draw that text on
  top. The fixture's split paragraph keeps two lines after its picture at the
  foot of page 3 in Word, one in ours. Seen in a first version of that probe:
  a wrapTopAndBottom text box 20pt below its anchor pushes the next
  paragraph below it in Word, ours draws the paragraph under the box.

- firstLineChars with a fitText first run that carries w:spacing, off a
  `lines` grid (none or linesAndChars): Word's saved "電話番号" region
  (w:spacing 53 on 電話番, fitText 1200) indents 13.65pt a character there
  but 16.3pt under a lines grid; we use the fitted gap (16.3) everywhere.
  Hand-built regions with more spacing than the fit (w:spacing 53 or 200 on
  every run) gave 12.8 / 7.7pt and moved with neighbouring regions sharing a
  w:id, so probe with fresh ids. Compressing fitText scales at the rounded
  percentage (91% for 55/60.5pt) under a lines grid but looked like 90% off
  it. Fixture: cases/first-line-chars-scaled-runs pages 2-3, row 18.
- belgian_youth_program_certificate: the KSA logo (an inline picture in a
  text box whose paragraph has ind left=−142 firstLine=142) is drawn 7.2pt
  left of Word's, as if one of the two indents were dropped (not yet
  confirmed which).
- Shape outer shadows (shape-outer-shadow): an unfilled shape's shadow is
  not drawn (Word shadows its outline and text, box 5); text-less header
  rectangles take another path and draw none (classroom_weekly_newsletter);
  sharp shadow edges sit 0.1–0.4pt inside Word's (grown by half the line,
  Word looks nearer the whole line).
- Picture effects: 3D (`a:sp3d` unread; `a:scene3d` only sets the camera
  rotation; case58), preset shadows (`a:prstShdw`), floating
  header/footer pictures draw no effects and block ones lack inner shadow
  and reflection, inner shadow on shapes and text boxes (glow, reflection,
  soft edge and outer shadow are done; gradient or picture fills, dashed
  outlines and, for glow and soft edge, boxes sized at layout still take
  the old banded layers). Soft-edge and reflection masks are built
  on the uncropped source; SmartArt pictures use their own draw path.
- EMF: clipping regions and opaque text backgrounds; immediate-mode segments
  and mid-path SaveDc/RestoreDc; mixed vector+bitmap EMFs (the bitmap is
  dropped). EMF+ ([MS-EMFPLUS]): only a metafile whose one drawing is a
  DrawImage of a bitmap object is read (`emf_plus_bitmap`), stretched over
  the frame; EMF+ vector records, several images and indexed or 16-bit
  pixel formats draw nothing.
- SVG pictures (`asvg:svgBlip`) draw as vector Form XObjects (shapes, paths,
  solid paints, strokes, dashes, transforms, `.class` stylesheets; the viewBox
  is stretched to the frame like Word does). Anything else keeps the PNG
  fallback: `text`, `use`, `image` (indigenous_innovation_sandbox_agreement's
  icons), gradients, opacity, clip paths, filters, nested `svg`, the 130 less
  common colour names. Word online rasterises SVGs at 2× their pixel size;
  desktop Word emits the vectors with a ~0.7px inset in a 161×81px box for a
  160×80 drawing (unmodelled, no online reference does it).
- SmartArt: `dsp:grpSp` groups, `dsp:cxnSp` connectors (only direct `dsp:sp`
  children of `spTree` are read); the layout engine for files without the
  `dsp:drawing` fallback (not planned).
- Charts: surface, stock, pie-of-pie/bar-of-pie, combo (only the first
  type), secondary axes; see `current_focus/3d_charts.md`.
- WordArt level 5: VML gradient/pattern fills, VML shadow, shapetype →
  prstTxWarp mapping.
- Picture bullets (rule in `pdf/list_label.rs`, probe picbullet-probe
  2026-12-27): the probe's opaque 15px pictures are 0.25–0.5pt under the
  rule from 12pt up (9.75, 17.75, 33.5 for 10, 18, 34) where the fixture's
  transparent GIF is exact; probe one opaque and one transparent 15px
  picture at every size 8–40pt plus 16, 20 and 24px heights. Unmeasured: a
  PNG with its own resolution, metafile bullets (shape height taken as
  natural height), exact and at-least spacing (the line-height rule is
  gated to single/multiple), `lvlJc` centre (0.25pt right of Word) and
  right-to-left items. A `numPicBullet` holding only a `w:drawing` is not
  read. Cell, header/footer and footnote items keep their `Lbl` tag.
- VML text boxes with a shape type: types whose formulas use arcs or
  trigonometry stay rectangles; the wave title of toporec_death_register_2014
  sets its text 2.0pt below Word's (Word's clip starts 17.08pt under the box
  top, the type's textboxrect plus the default inset gives 19.05). Probe: a
  wave with `adj` 0 / 2809 / 4459, `v:textbox inset="0,0,0,0"` against the
  default.
- `a:clrChange` is applied to PNG and BMP pixels only (a JPEG keeps its
  colours, like its alphaModFix), and scheme colours are not read.
- From compat 15 a wrapping `behindDoc` float is stacked in front of the
  text; VML shapes with a negative z-index and a wrap are not covered (no
  reference shows one).

## RTL / BiDi

GPOS mark anchors (harakat off-centre); mirrored brackets: glyphs are drawn
left to right as Word does (2026-11-09, so MuPDF and pdfinfo read Word's
text), but Word maps the mirrored glyph back to the logical character
through a second font subset where we use ActualText; no joining across
runs that differ in formatting; lines with tabs order each stretch between
tabs on its own (`bidi::reorder_tabbed_lines`, #190), without the lookahead
past the tab or onto the next line that untabbed lines use for trailing
neutrals; right-to-left lines are on Word's device grid from the right end
(`glyph_grid::drawn_positions_rtl`), except: runs with font-positioned
marks and float-split or character-justified lines stay word by word (Word
writes marked runs glyph by glyph with TD moves and device steps that are
not the plain advances: MV Boli letters 24.29 px wide step 23, 24, 25);
Word also writes shaped fonts that way (saudi_valuers' Sakkal Majalla), which
we cannot tell without the shaper; no 125-glyph matrix limit, no hinted
widths for Hebrew and Arabic, no leading space glyph; table cells round the
right edge as one sum (classroom: one cell edge 0.07 px over a boundary ends
on 1956 in Word, 1957 in ours); list labels keep the first placement;
rtl-tab-reorder's Arabic line is 0.27pt off (two glyphs near the 0.46
threshold); "ab" first on a bidi line ends a pixel past the margin in Word.
Right-to-left tables in compat 15 (`w:bidiVisual`: right grid line a whole
band in, rules counted from the right) are measured with 0.5pt borders
only; right-aligned and `tblpX` floating ones are unverified.
arabic_uae_renewable_energy p1: the TOC lines span 107.3–496.0pt in Word,
94.4–483.1 in ours. dhivehi_performance_review_form row 5 orders a plain paragraph's right-to-left
runs differently from Word (`current_focus/rtl.md` §3.2);
the Dubai documents (arabic_uae_*) reflow a few lines per page: Word shapes
the Dubai font (food_security p2: the "ي" of "في" advances 19 px against
its 30.29 px width), so this is the shaping gap below, not the line edge.
Complex-script letters in a run without `w:rtl`/`w:cs`
(`fonts::plain_complex_fonts`, probe of 73 rows 2026-12-27): italic Arabic
goes to Sakkal Majalla, which `fonts/` lacks; faces with no italic of their
own (Lucida Console, Segoe Script, Impact) draw empty boxes in Word and keep
the cs font in ours; bold italic, decorative faces, non-Arabic letters the
stand-in lacks and a missing font Word substitutes with Calibri are
unprobed; the font is chosen before the table-style font pass.

Arabic shaping stops at presentation forms: Word applies the font's own
GSUB contextual alternates and GPOS kerning. saudi_valuers_board_candidacy_form
(Sakkal Majalla, J 77.6) has every line 2–6% wider in ours with the right
edges equal: Word's "لجنة" starts with a 4.59pt jeem variant where the
initial form is 5.71pt, "على" is 3.61 + 3.08 against 4.62 + 2.39, and
"را" is kerned 1.56pt closer. Times New Roman lines match glyph for glyph
(open_european_social_science_journal), so this is per font and needs a
shaper.

## Office Math

Each needs a Word online probe first (corpus refs are print exports); rules in
`current_focus/office-math.md`.
1. Inline radicals over tall contents: Word's surd sits 0.3–0.6pt lower than
   the half-surplus rule at every size.
2. Display ∫ with empty limits: line 2pt deeper in Word.
3. 𝑥₁ at 12pt sits 0.25pt left of Word with its 1's top-left kern.
4. Sized-run path (runs unlike their m:ctrlPr): decided zone-wide, ssty off
   for every glyph; probe fractions, limits and mixed ctrlPr sizes.
5. case221's "[matrix],  a/b/c": Word sets the fraction 23.25pt after the
   comma at 11pt, ours 6.7; probe rows in `current_focus/office-math.md`.
6. `m:smallFrac` on with a nested display fraction: unmeasured.

## Accessibility

- Word flattens some multi-cell layout tables to P
  (nested-negative-float-center-anchor's outer 2×3, who_prescribing,
  bush_fires); one-cell ones are done (`TableTags::top_level`), no rule
  found for the rest.
- A shape without a text body is an artifact with no element in ours; Word
  tags each as a Figure with an (often empty) alt text
  (group-align-vertical: 72 Figures against our 18;
  picture-connector-outline-compound 42 against 19). Decide on merit: a
  decorative rule is rightly an artifact, a shape with alt text is not.

Backlog:
1. Math speech reads matrices and accents as their contents in order.
2. Link rects and outline destinations ignore the comment-pane zoom and
   vAlign (no fixture has links with either).
3. Wingdings 2 and Webdings extract as private-use code points.
4. The space fallback lays U+2002/2003/2009/202F out at U+0020's width.
5. `anchor_seq` counts per parse pass: textboxes from paragraph-level
   `mc:Choice` sort after every run-level anchor.
6. A row split across pages never draws the textboxes and connectors
   anchored in its cells (`render_partial_cell_content` has no
   `render_cell_floating_shapes`); no fixture yet, `a11y_missing` would show it.
7. A paragraph wholly in another language could carry `/Lang` on its P
   instead of a Span.
8. Anchored SmartArt with a wrap other than wrapNone is laid out inline (no
   fixture).

## Other features

- `ADVANCE`: `\d` is measured (wa_building_regulations: whole points, the
  field's line only, the line as much deeper, the marks size the line).
  `\u`, `\l`, `\r`, `\x` move the pen by the same reading and `\y` is not
  read. Probe, one field per row before "text more text" in a 12pt
  paragraph and once mid-line: `\u 6`, `\l 20`, `\r 20`, `\x 100` (indented
  paragraph too), `\y 300`, `\d 5.4` / `5.5` / `5.6` (truncation or rounding).
- EMF: a dual EMF/EMF+ picture (Visio previews) is drawn from its EMF
  records; Word's text in vietnamese_pspice's diagrams is 1.6% larger and
  set at natural advances (8.50pt against our 8.36 with the record's dx),
  0.65pt higher, which reads like the EMF+ DrawString records.
- Leads from the 2026-12-26 hunt, none worked on:
  leadership_employee_performance_study p4, table rows under the first data
  row sit 1.0–1.25pt high (rows 12.5 / 16.0 / 10.5 in Word against 11.5 /
  15.95 / 10.25; 2.25pt borders, a vMerged first column, a superscript
  row); wa_building_regulations p52's form table runs one row over the page.
- Typed spaces after a comma in a math run (case221's ",  " before a nested
  fraction: Word leaves 22pt, we leave 6.75). Probe 2026-12-27, display, 11pt
  Cambria Math (downloads/math-comma-space-probe-2026-12-27 of the main
  checkout), gap from the comma's end to what follows: no space 2.0, one
  space 2.0, two spaces 22.0 (2 em; the same before a letter, a fraction, a
  nested fraction, after a bracket, and with the comma and spaces in
  separate runs), three spaces 9.0. After "x": one space 4.5, two 7.0; after
  ";" two spaces 6.85; after "]" two spaces 6.9. So a space is 2.5pt
  elsewhere, the first one after a comma adds nothing, and exactly two
  after a comma make 2 em. Not built: one size cannot tell 2 em from 22pt,
  and four spaces are unmeasured. Probe: ",  " at 9, 14 and 24pt, and
  one to six spaces after a comma.
- A nested fraction's outer bar overhangs the inner one by 1.25pt a side at
  11pt in Word (9.0 against 6.5 wide); ours are equally wide (case221).
- Contextual spacing: below compat 15 the paragraph above dropping its space
  after also drops the next one's space before (vietnamese_pspice p4, compat
  12, on → off). Two compat-15 documents keep it (radiographer_interventional
  p4, okay_not_okay p1), so the rule is gated on the mode; compat 14 follows
  12 unmeasured, and the mode may stand in for something else (in the
  compat-12 pair the upper paragraph's setting comes from the shared style).
  Probe: two same-style paragraphs, upper on / lower off and the mirror, the
  setting once on the style and once direct, in compat 12, 14 and 15, with
  and without `doNotUseHTMLParagraphAutoSpacing`.
- A paragraph that is only a page break, before compat 15: four Quartz
  corpus documents in compat 12/14 get no blank page where we make one
  (6.2–14.3pt of room under 11.5–14.7pt lines); two in compat 15/16 do get
  one. Probe: a break-only paragraph after text leaving 2, 8 and 11pt under
  an 11pt Arial line, compat 14 against 15.
- Field codes: SEQ fields in text boxes, headers and footers keep their cache
  (`resolve_seq_fields` walks body paragraphs only). TOC regeneration
  ignores `\p` separators, `\b` scopes and TC fields, and indents a contents
  table "toc N" by 11pt × (N − 1) when the style is missing (unprobed). The
  left stop after a list label steps by 11pt (`add_toc_label_stop`, Windows
  Word); Word for Mac steps by 12pt at any size, and gives a short level-1
  label twice its font size first (`tests/output/i206/upd/`). Its stock "toc N"
  style is the Normal size × (N − 1) in with 5pt after, where the toc-*
  fixtures' Windows Word leaves no space. A
  cell paragraph counts as at its row's top, so one a split row carries to
  the next page points at the row's first page; a Word-written TOC spanning
  paragraphs is still drawn as cached. PAGEREFs print the measured page, as Word's export does,
  so TOC numbers in uk_commercial_lease_template (18 of 95) and
  carbon_farming_initiative_rule (5 of 160) show where our pagination drifts.
- Issue #147 follow-up: the "(1)" labels of `rust.docx` sat 12pt below
  Word's. Issue #164 traced the same 12pt to `textAlignment="center"` (a PNG
  of the equation's size reproduces it; baseline alignment matches the low
  place), now laid out; recheck `rust.docx` when at hand. The MathType-generated
  WMF previews of its `both.docx` draw nothing in our output, where Word
  paints each as a picture (a bitmap record our WMF vector path skips).
- Issue #145 follow-ups: a table style's `tblStylePr` (firstRow…) `vAlign`
  is not read (base `tcPr` and `jc` are); table styles are still walked per
  table (`style_chain`) instead of flattened at load like paragraph styles;
  the row-split predictor (`first_chunks_fit`) and `find_cell_split` encode
  the first chunk twice; list labels in headers, text boxes and footnotes do
  not follow a centred or right-aligned first line as body and cell labels
  do.
- Body PAGE/NUMPAGES (issue #140): a PAGE in a paragraph that spans two pages
  shows the first page's number, and fields in table cells keep their cached
  result. `IF` over STYLEREF in the body prints its cache.
- Pictures: opaque palette PNGs stay Indexed only when not resampled
  (`images.rs` `palette_png`). Word also keeps some at 288 ppi unresampled
  (indigenous_innovation's 1889×9 strip, learning_cultures' 14×16 4-bit
  icon) while it resamples dutch_government's 3072×2078 one to RGB; find
  that threshold. Palette PNGs with tRNS go RGB + SMask in Word, always
  Flate; `word_prefers_jpeg` can still pick JPEG for one (ut_koer,
  polish_municipal: check).
- altChunk HTML: `ul`/`ol`/`li` are dropped by the converter.
- `tblGrid`-less column inference (`row_widths`) doesn't add `gridBefore`
  columns (Word always writes a tblGrid).

## Parked

- **Hyphenation** (issue #39): Word's online converter never hyphenates; the
  8 `hyphenation/` fixtures wait for desktop-Word references with proofing
  tools. When it lands it is a `ConvertOptions` field (`hyphenation`, default
  off; `DOCXIDE_HYPHENATION=1`, `--hyphenate`) like `resample_pictures`
  (issue #138), honouring `w:autoHyphenation` only when switched on.
- **Embedded-font references** (issue #139, 2026-10-30): Word online can use
  fonts embedded in the docx (case8's Feb 2026 reference draws Press Start 2P
  as `___WRD_EMBED_SUB_1437`), and whole Latin fonts survive
  `tools/word_export.py --preset online` (sample500kB embeds DejaVu Sans and
  Open Sans, 2026-12-23; all-0xAA fontKey, and the .rels part needs a content
  type). Failed there on 2026-10-30: 楷体_GB2312 full or subset, under
  either name, and even case8's Press Start bytes in another document all
  fell back to YaHei; case8 itself now hangs Word (its fontTable rels list
  rId20 four times). `--preset print` does use them. Next step: export
  `tests/output/i139/gb2312font/embed4/issue139_gb2312.docx` through Word on
  the web to tell the docx apart from the Mac export path.

## Fonts

- **The requested font first** (follow-up asked for 2026-12-29): a font the
  document names should be drawn whenever a usable copy of it exists, and
  today some names give way regardless. `word_substitute` maps Times → Times
  New Roman, Courier → Courier New and Helvetica → Arial before any lookup, so
  a copy of those supplied in a font directory, with `ConvertOptions::font`
  or embedded in the document is never drawn (measured online for an embedded
  Helvetica only). An installed family beats the document's embedded copy
  (`try_font`). A family only macOS ships counts as missing when its fontTable
  entry has an altName, and Helvetica Neue always (Sylfaen, as Word online):
  there a supplied copy is drawn, but Apple's own face never is, whatever the
  caller wants. Needs one rule for what "we have the font" means (supplied by
  the caller, installed on the system, embedded in the document) set against
  what Word online would draw, instead of per-name cases; probably the
  caller's fonts always win and system faces follow Word. Probe first: Word
  online with embedded copies named Times, Courier and Helvetica Neue.
- **Script rise** (2026-12-26, probes `tests/output/fundamentals/script_rise/`:
  49 fonts at 8 to 36pt, `pdf::layout::script_shift`). Still off Word's:
  - East Asian faces: Yu Gothic, MS Gothic, Meiryo and Malgun Gothic match at
    no size (rises of 0.4 of the size where the box rule gives less or more).
  - The drop under Word's own script size: Arial Black 12pt 2.0 and 36pt 5.0,
    ours 1.5 and 4.5.
  - Half-point misses left: Verdana 10, 16 and 18pt, Times New Roman 36pt,
    Arial 14pt, Consolas 9.5, 11 and 16pt, and one or two subscript sizes of
    Cambria, Georgia and Courier New.
  - A superscript list label (`docx/numbering.rs`) still rises 0.35 per em.
  - Bahnschrift gets Word's own 0.6 size and rises of neither face (3.5, 4,
    5.5, 8.5, 12.5 at 10 to 36pt).
- **Line box: hhea or win** (2026-12-26, probes
  `tests/output/fundamentals/first_baseline/`, 265 font names at a page top,
  `fonts::embed::latin_box`). Open:
  - Why Calibri, Calibri Light and Palatino Linotype keep the win box when
    asked for by name is unknown: nothing in the fonts Word embeds separates
    Calibri from Constantia. Only these three of 28 differing faces do, so
    another name may turn up.
  - A missing font Word maps by itself: Bosch Office Sans (fontTable entry,
    no altName) is drawn in Calibri with the win box; Braggadocio and Lucida
    Blackletter, with no fontTable entry in the probe, in Calibri with the
    hhea box. We keep the win box for every such fallback.
    brazilian_logistics_study gains 38 exact baselines with hhea there.
  - Local builds that differ from the ones Word embeds, so lines stay off
    whatever the rule: Sylfaen (ours hhea 2062/635/0, Word's 1510/576/611),
    Elephant, Bell MT, Mongolian Baiti, Goudy Old Style, Latha, Tunga,
    Gautami, Cordia New, Stencil. Fetch the Windows builds.
- **Baselines a pixel off** (`tools/baseline_y_diff.py`, 2026-12-26): 2,098 of
  107,122. Whole pages shifted 0.25pt from their first line: the first page
  of a section that starts with a frame or a table
  (frame-not-beside-height p2, section-first-page-table-moves p2),
  primary_care_safeguarding_annual_review p2, p5 and p6 (pages opening with a
  heading; p3 and p4 are exact) and scottish_fundraising_awards_campaign p2.
  Most lines off: uk_commercial_lease_template (219), case13 (190),
  environmental_law_clinic_china (124), arizona_physical_education_standards
  (112).
- A CJK-capable default East Asian font (`docx::is_cjk_face`) is known by
  name, fontTable charset, or as Arial Unicode MS by name; Word reads the face's
  own code pages (Arial Unicode MS counts with no fontTable entry). Read OS/2
  `ulCodePageRange1` bits 17–21 from the font file if another pan-Unicode face
  turns up.
- Substitutions to probe online (bench #188): Word draws Myriad Pro as Segoe
  UI, we Calibri (`clean/1fef0faeb8`, `clean/42148810f2`); a complex-script
  run in a missing charset-B2 font ("B Compset") draws in Arial in Word, Calibri
  in ours (`clean/eed409137e`, theme minor Arab font Arial; complex-script
  fallback in `resolve.rs`).

- ningbo_tech_center p3: "（T-1年）" draws "T" unkerned before the hyphen in
  Word (6.5pt) although the run has w:kern 2; a fresh document with the same
  run kerns it (5.5), with or without a linesAndChars grid. Cause unknown.
- Standard ligatures (`w14:ligatures`, liga type-4 lookups) form only inside
  one model run. Word ligates across runs that differ in colour (probe
  2026-12-03: black "kolekt" + red "ivní" draws the "ti" ligature in black),
  and probably across other changes that keep the face and size. Also open:
  a ligature whose glyph the text uses as a character (U+FB01 next to "fi")
  stays unligated; vertical stacked cell text stacks a ligature as one glyph;
  contextual/historical/discretional values change nothing for Calibri and
  Aptos, unchecked for other faces.
- Glyph grid with ligatures: Word's writer seems to aim at ideal positions
  built from the ligature's component letters (t + i, 6.773pt) while drawing
  the ligature glyph (6.684pt); we aim at the ligature's own advance, so dot
  leaders after a ligature catch up one device pixel less (czech_health
  "Objektivní nález" dots: Word pitch 8.278, unligated 8.2725, ours 8.2666;
  "Duševní" 8.261 / 8.262 / 8.250). czech_health 82.5 -> 82.0 J. Probe a "ti"
  + 40 "…" line before changing `glyph_grid::drawn_positions`.
- An at-least line whose minimum wins bottom-aligns at the deepest descent
  of all its faces in Word (Arial 20pt at-least 30 with ☑: baseline 0.78pt
  higher, Segoe UI Symbol's deeper descent); `boxed_line_ascent` only looks
  at the paragraph's tallest run, and per-line sizing keeps the paragraph's
  baseline when the pitch doesn't change. Same gap for mixed-font lines.
- With only a regular face embedded, our bold run falls back to the charset
  substitute (Microsoft YaHei in issue #139) instead of emboldening the
  embedded face (the embedded lookup needs an exact name/bold/italic key);
  untested against Word.
- ※ ‥ ‧ ‵ in a Latin run come from MS Gothic in Word, the East Asian slot
  rather than a fallback; we rescue them from Segoe UI Symbol
  (`SYMBOL_FALLBACK_FONTS` order; U+2027 is not in the hint list).
- Bahnschrift: Word online draws it as 1-bit glyph bitmaps over invisible
  Calibri text (which is why its PDFs list Calibri), with Bahnschrift's
  advances. We draw an installed static face (Light, SemiBold, Rounded and
  Rounded Bold are in the font mirror) and fall back to Calibri on fitted
  Bahnschrift line metrics otherwise. Plain "Bahnschrift" and its bold have
  no static face, so bahnschrift-heading-metrics still draws Calibri: the
  variable font's instances would have to be made. Open from the earlier
  probes (kit in `.worktrees/issue-148/tests/output/swiss-probes/`, online
  export):
  - The constants (`BAHNSCHRIFT_ASCENT` 0.9965, `BAHNSCHRIFT_LINE_H` 1.2004)
    are fitted from the PDFs, not read from the font. Office's cloud copy of
    Bahnschrift Light (`~/Library/Group
    Containers/UBF8T346G9.Office/FontCache/4/CloudFonts/Bahnschrift/`) has win
    2036/422 on 2048 = ascent 0.9941, line 1.2002 em. The 0.0024 em extra
    ascent is the same excess Calibri shows (0.9521 in the font, 0.954
    measured), so store the font's values and let the usual rule add it.
  - The "Helv" comment in `register_font` still says Word falls to Calibri
    for an altName Bahnschrift; with a face installed the altName is drawn.
  - "Helvetica 55 Roman" with swiss's fontTable entry but no altName is still
    Bahnschrift-measured Calibri in Word; we draw Arial (the "Helv" rule). What
    makes Word pick Bahnschrift there is unknown (a "Zqx Sans" entry with
    Bahnschrift's panose gets plain Calibri).
  - A missing font Word draws in Calibri puts its baseline 0.9715 em down
    (hhea ascent + lineGap), not real Calibri's 0.954; the line stays 1.221 em.
    We use 0.952.
  - "Zqx Sans" with no fontTable entry draws Calibri in Word (python-docx's
    template, Calibri theme), where `family_fallback` says Cambria; check
    whether the theme's minor font decides.
- Bundle metric-compatible open fonts behind a feature flag (Liberation
  Sans/Serif/Mono, Carlito, Caladea) for servers and Docker; today only
  installed fonts and the assets repo count (Carlito/Caladea are used when
  installed).

## Architecture and code structure

- Supplied fonts still reach `FontIndex` through a thread-local; passing
  `&options.fonts` with the index (about 6 signatures) would delete
  `install`. `pdf::render`/`render_pass` return `Result` but never fail.
- Other repos still on the pre-0.22 API (need the user's OK): the
  docxide-template README example, docxide-demo `src/main.rs`
  (`convert_docx_bytes_to_pdf_bytes`).
- **Paginator extraction**: a pass producing `Vec<Page>` of positioned
  elements, so widow/keep logic leaves the render loop, look-back wrapping
  becomes possible and PAGE/NUMPAGES resolve after layout.
- Cell and footnote paragraphs bypass `paragraph::build_paragraph`
  (`docx/tables.rs`, the hand-built branch of `parse_footnotes`): cells
  default outline level and never get `mark_revised`
  (no change bar for a cell paragraph whose mark alone is revised;
  `paragraph.rs` sets it, `tables.rs` does not); one shared pPr resolver
  would close it.
- One per-line height model shared by body, cells and headers (`pdf/mod.rs`
  alone computes a paragraph's line height six ways, `plain_line_h` with the
  `unsized_line_metrics` fallback and `para_line_h` without, and counts
  lines two ways: `paragraph_line_count` vs `line_count`; merging them moves
  output); one widow/orphan split helper for body split, keep-with-next and
  cell splits; run-boundary breaks from UAX #14 over the paragraph's joined
  text (`breaks_between` tests a two-character pair, so a URL split across
  runs can still break after `/`); one table-left-x function for body,
  header and nested tables; one new-page helper.
- One picture model: `docx/paragraph.rs` hoists a lone inline picture into
  `Paragraph::image` while two or more stay in runs; one shared
  `draw_embedded_image` for the five block-picture draw copies (rotation +
  effects; mod.rs, header_footer.rs, layout.rs, positioning.rs, table.rs); a
  shared `decode_raster` so `a:lum`, crop and soft-edge apply once and reach
  `embed_reflection`.
- Floating-table keep-together could be geometric (`fp.y > saved`) instead of
  reading raw `tblpY` (`text_anchor_offset`).
- Spring-cleaning leftovers (the full "Not done" list, unchecked since
  2026-10: `git show 009cde6cc:current_focus/spring_cleaning.md`): `assemble_pdf_pages`
  parameter bundling, `PageBuilder` (parallel `all_*` Vecs) →
  `Vec<FinishedPage>`, the 4× textbox layout.
- `pdf/images.rs`: the seven per-kind name maps remain beside the shared
  `ImageKey` XObjects; `build_paragraph_lines` taking `&HashMap<usize,
  &str>`; pair `image_names` + `effect_names`; inline image maps are keyed
  by (block, run) and refiltered per paragraph (key them by block).
- A fitted (`spAutoFit`) vertical-text box grows across to its text when
  drawn (`textbox_render::textbox_width`); wrap zones (`positioning.rs`)
  and a cell box's position still use its stored width.
- VML text boxes' text sits 0.5–0.7pt off Word's in textbox-vertical-text
  (boxes 3, 4, 15; DrawingML ones within 0.4pt): check whether Word adds
  half the outline to VML insets as it does for DrawingML.
- Header text boxes clip their text at the box, not inside the insets as body
  boxes do (textbox-vertical-text box 16: Word cuts the second line).
- Header text boxes (`header_footer.rs` `render_hf_textbox`) re-implement
  `textbox_render::render_single_textbox` / `render_textbox_paragraphs`,
  which already take `hf_sub`: the header copy ignores picture descent and
  the `size_break_lines`/`size_unsized_lines`/`size_mark_line` passes and
  uses a 3-way hanging rule (textbox_render's is 4-way). Routing it through
  textbox_render is the fix, but moves header output.
- A document whose header or footer fields change its height takes a full
  extra render pass, and each page with such fields one more layout of that
  header or footer, without the picture cache unless the document already
  qualified for one.

### Restructurings left by the v0.20.2 simplify review (2026-11-07)

Each is a larger change; every entry says what it buys and what it risks.
All are meant to keep output identical unless the entry says otherwise.

- Change bars (markup view): endnote bars are collected by the header/footer
  pass and drawn on the first page's header stream, not the endnotes' page;
  text-box ghost passes (outline, shadow, temporary recording) still record
  bars into the real `PageBuilder::change_bars`. No fixture shows either.
- **Split paragraphs share the paragraph ending** (`pdf/mod.rs`, the split
  path returns early around line 6358). It copies page-break-after handling
  and leading/trailing float rendering, and does not run the shared ending's
  `column_break_after` (line ~7133): check whether a split paragraph with a
  column break after loses it. `FragmentPlan` (Beside/Below/NextPage/
  PageBottom) re-does wrapping by hand instead of installing the trailing
  float as a `float_zone`. Change: let the split path fall through to the
  common ending and route the trailing float through the float-zone
  machinery. Large, touches the hottest pagination code; worth it because
  every new end-of-paragraph rule otherwise needs a second copy. Expect a
  few fixtures to move if the hand-rolled wrap differs from the zone's.
- **One page-end estimator and per-section bands** (`pdf/mod.rs`
  `paragraph_bands`, `prescan_page_bands`, the margin-frame trial layout, the
  `splits_for_sure` local in the 3-paragraph float look-ahead). Four
  separate guesses at where a page ends, and `paragraph_bands` (which lays
  out each blocking textbox) runs per page in the pre-scan and again in
  `step_below_bands`. Change: compute bands once per single-column section
  as a per-block `Vec` and one `estimate_para_height(p, col_w)` that the
  band collectors and the look-ahead read; the look-ahead's "three
  paragraphs" limit becomes "anchor estimated on this page". Large; the
  estimator merge moves output (the two line counters differ), the band
  cache alone does not. Part of the Paginator extraction above.
- **One float-blocks-band rule** (`pdf/positioning.rs` `textbox_blocks_band` vs
  `positioning.rs` `image_blocks_band`; `hangs_below_anchor` exists for
  textboxes only). The two already differ: `side_room(wrap_text)` for
  textboxes, `no_strip_beside`'s `left.max(right)` for pictures. Change: one
  predicate over a shared float-box view (x, w, wrap type, wrap text,
  v_rel). Medium; decide first which side-room rule is Word's, since
  unifying picks one.
- **One vertical region resolver** (`positioning.rs` `resolve_fi_y_top`,
  `header_footer.rs` `resolve_tb_y_top`, which already builds a local
  region tuple, and two header copies at ~719 (pictures) and ~2013 (text
  boxes)). TopMargin/BottomMargin (837485a50) was patched into all four.
  Change: `VRelativeFrom::region(sp) -> (top, bottom)` used by every
  non-paragraph anchor. Small to medium; `(H+h)/2` vs `H-(H-h)/2` can differ
  in the last f32 bit, so check the visual hashes.
- **Typed cell width** (`docx/tables.rs` `tcW`, `model/table.rs`). `width`
  holds pct values misread as twips ("25%" → 0.005) next to `width_pct`,
  which the layout uses; `apply_nested_pct_width`'s proportional scaling relies on
  the misread values. Change: parse `tcW` into `Dxa | Pct | Auto`. Large and
  output-moving (cells written as `NN%` start reading right); worth it when
  pct-width tables next misbehave.
- **chartEx legend through `render_chart_legend`** (`pdf/charts_ex.rs`
  ~185–275 is a second legend engine: own key/gap constants, row centring,
  right column; it imports only `render_swatch`). Change: let
  `render_chart_legend` take the text style and key/entry gaps, give 2-D
  charts a 10pt-black style. Large-ish; worth it the next time either
  legend changes.
- **List label as styled segments** (`pdf/list_label.rs`, `Paragraph`'s
  `list_label_revision` / `list_label_renumbered`). The markup view draws the
  label's strike/underline and the renumbered "4.2." by special-case code.
  Change: segments of (text, strike, underline, colour). Large for a
  markup-only gain; only if labels grow more styling.
- **Bahnschrift as a table row** (`fonts/resolve.rs` `register_font`: the rule
  sits in five places — primary filter, altName reject, Helv skip,
  hard-coded "Calibri", metric override). Change: one
  `[(prefix, drawn_face, ascent, line_h)]` table; see Fonts for the open
  trigger and constants questions, which should be settled first.

## Performance

- File size: `src/pdf/table.rs` and list labels still write a `Td` and `Tj`
  per word (body lines are one TJ). Still larger than Word's export:
  missing_font_substitution, case42 (images), 8 `vml-*`, 4
  `picture-padding-*`.
- JPEG decode is most of what pictures still cost (case59: five 5000-px
  photos shown at 211×224). A scaled (DCT 1/2–1/8) decode for large
  downscales would cut it; zune-jpeg has none. PNG/BMP resampling still
  runs serially through the `image` crate's scalar filter. Passing JPEG bytes
  through as DCTDecode would be a fidelity trade-off: Word always
  re-encodes, and `images.rs` follows it on purpose.
- Repeated WinAnsi conversion (line building, rendering, autofit);
  allocating `font_key()` at 9 sites; `WordChunk` clones font names.
- Apart from JPEG re-encoding (scoped threads in `images.rs`), the library
  is single-threaded: font scanning, metrics, per-paragraph wrapping and XML
  parsing are candidates for parallelism.
- Column balancing re-lays the region per trial (`trial_at`).
- PAGEREFs print the measured page (70b1c8c3c), so a document whose TOC
  targets land elsewhere than the pre-pass estimated renders twice:
  carbon_farming_initiative_rule 0.19 -> 0.30 s, uk_commercial_lease_template
  0.20 -> 0.31 s (release CLI, best of 3). A closer pre-pass estimate skips it.
  The pass that is thrown away still embeds every font, compresses every
  page and packs the object streams (`pdf/mod.rs` `render`): 23 fixtures
  render twice and take a quarter of the suite's conversion time, and that
  write-out is about 19% of theirs. Splitting `render_pass` into layout and
  write-out would drop it; only body page fields are known beforehand to
  need the second pass.
- Stream compression is still about a quarter of conversion time (profile
  2026-12-25, in-process over all fixtures; every stream is at level 6).
  zlib-rs, already linked through `zip`, at level 6: 13% less time in
  total for 1.5% more bytes. A picture's Flate size decides between Flate
  and JPEG (`word_prefers_jpeg`), and student_seizure_information_sheet and
  arabic_uae_food_security came out 40% smaller with it, so pictures need
  the visual suite; page, object and font streams decide nothing. Page
  streams are independent and could go through `parallel_map`;
  `compression::level()` is per thread, so workers need the level passed.
- Lossless pictures compress on the main thread (`zlib_until` in
  `images.rs` `encode_rgb`) while JPEG jobs have four workers: a quarter of
  the time of picture-heavy documents (learning_cultures_dissertation,
  brazilian_logistics_study).
- `FontSource::read` reads the whole font file for every font in every pass:
  4% of conversion time and the peak heap of small documents
  (polish_building_procurement_spec, a 25 KB docx, holds one 23 MB file).
  `discovery.rs` already maps font files with memmap2.
- The font index scan runs once per process, so every CLI run pays it: 13 ms
  with a warm cache against a median conversion of 0.84 ms. It rewrites the
  cache file even when nothing changed, lists every directory although its
  mtime matched, and keys the cache by the path as given and replaces it:
  each worktree reaches `fonts/` through its own symlink, so worktrees evict
  each other and the next run parses 379 font files again.
- Zip parts are read into empty buffers (`read_zip_text`, `read_zip_bytes`):
  document.xml grows by doubling, six reallocations up to 10.8 MB in
  vietnamese_surveying_mapping_norms. The entry's size is known.
- `update_styleref_from_para` joins the text of every styled paragraph and
  inserts it into two maps whether or not the document has a STYLEREF field
  (1.5% of long text documents); `seen_fonts` is a SipHash map of `String`
  keys looked up per run.

## Test harness and tooling

- Palette comparison (`tests/suite/palette_comparison.rs`, opt-in): not a
  baseline and not on the comparison site yet. Decide after some use whether
  it earns a baseline column. Greedy transport approximates the earth mover's
  distance. Photos and logos keep a floor of a few points from JPEG and
  resampling differences (mongolian_human_rights_law 78.5 and oahu 84.6 with
  the same DCT sizes as Word); a pixel-aligned colour check inside pictures
  would separate encoder noise from wrong colours. The 2026-12-12 rerun's
  low scorers without a colour error, checked side by side:
  environmental_law_clinic_china 60.0 (1007 coloured pixels, one blue
  hyperlink: edge smoothing alone), student_seizure 73.0, italian_teacher
  78.2, oahu 79.2, strategi 83.0, americas 85.8, anchor_meadow 87.6. Their
  PNGs carry only sRGB/gAMA 1/2.2, so no colour-management rule hides there.
  A minimum coloured-pixel count or ink-weighted median would keep tiny
  documents from dominating the report.
- Engine-comparison site: veraPDF already runs once per fixture; if runs
  grow, batch it per shard via a `page-metrics` pre-pass.
  `engine_compare.py` `pdf_creator()` truncates Quartz producers at the
  first `)`.
  The site is close to GitHub Pages' 1 GB (`SITE_PAGES`): another engine or
  many more fixtures means fewer pages per document or another host.
- Pagination check without a reference PDF: Word saves its own page starts as
  `w:lastRenderedPageBreak` (174 of 1413 fixtures have them). Comparing them
  with our breaks would triage documents that have no reference. They are as
  old as the last save and come from desktop Word, so a mismatch is a lead.
- SSIM with ±8px search (~17 CPU-s for a 205-page fixture): rayon over the
  window search, integral images, SIMD, if turnaround becomes a bottleneck.
- Text boundary (`tests/common/text_boundary.rs`): since 2026-11-09 our
  fragments join the line of the nearest Word fragment within 3pt and lines
  pair by longest common subsequence; open: a page shifted by reflow above
  (18pt in one case) lands on whichever Word lines sit at its tops. 40
  fixtures (mostly cases/ accepted visual-only, e.g. through-picture-*,
  ul-trail-space-*, identical-parts-and-fonts) have no text_boundary/a11y
  baselines.
- Page-hash drift (2026-11-15): a full visual suite in a fresh worktree at
  1617388ed plus the #164 commits flagged 146 fixtures as visually changed,
  with score moves up to 0.2pp (case82 SSIM -0.2), although every one of
  their PDFs was byte-identical to origin/main's CLI output. Not
  investigated: the committed hashes may come from another rasterizer or
  font set. The suite's generated.pdf for case30 and charts_ex also differed
  from the CLI's with DOCXIDE_NO_FONT_CACHE=1 (each deterministic), which
  points at the font-index cache. Accept only the fixtures a change touches.
