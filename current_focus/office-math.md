# Office Math (OMML) layout

Equations used to be flattened into text runs (`a/b`, `√(…)`, `(…)`), so
fractions, radicals, matrices and big operators drew wrong and lines kept the
text's height. Now each `m:oMath` zone is laid out as a box by `src/math/`,
driven by the math font's OpenType MATH table (Cambria Math, face 1 of
`fonts/Cambria.ttc`). Word's math engine is where that table comes from, so
its constants hold. The rules below are Word's, measured from its exports.

Evidence: Word online probes (python-docx documents with OMML injected,
exported with `tools/word_export.py`), the pendulum fixture's online
reference, and the external corpus's one-construct-per-document math test
documents (local print exports: 0.24pt position grid, otherwise the same
geometry). Online positions snap to 0.25pt, so single readings carry ±0.125pt.

## Fixtures

`cases/case221`, `scraped/pendulum_mechanics_oscillation_lab`, and the probe
fixtures `cases/math-*` (each with its `generate.py`): `math-wrap-right`,
`math-script-kerns-12pt`/`-24pt`, `math-subsup-12pt`/`-24pt`, `math-subsup-shifts-12pt`/`-24pt`,
`math-run-size`, `math-ctrlpr-size`, `math-empty-arguments`,
`math-empty-function-matrix`, `math-spacing-12pt`/`-24pt`,
`math-digit-scripts-36pt`, `math-inline-break-scripts`, `math-eqarr-scripts`.

## Pipeline

- `docx/math.rs`: OMML → `model::MathZone` tree (one zone per `m:oMath`;
  `display` when its parent is `m:oMathPara`), and `m:mathPr` →
  `model::MathSettings`. A zone becomes one `Run` with `math: Some(zone)`; its
  `text` is the linear form (extraction, fallback), `formula` the spoken /Alt.
- The math font is the installed family; a copy the docx embeds is used
  only when the family is missing (it is a subset: vietnamese_pspice's
  embedded Cambria Math has no bold alphabet, and Word draws 𝐈 = 𝐈𝐋 − …
  from the installed font).
- `pdf/fonts.rs::register_math_font`: before any font is embedded, every zone
  is laid out (`math::layout`) and the math font is embedded with the glyphs
  the boxes draw, by glyph id (`FontContext::extra_glyphs`; script alternates
  and stretched variants have no character). ToUnicode maps each id to the
  character it stands for. No font with a MATH table: zones draw their text.
- `pdf/layout.rs`: a zone is one `WordChunk` (`math: Some(box)`), drawn glyph
  by glyph with `Tm` inside the Formula marked content; rules go with the
  line's decorations.
- Tagging: a zone is a Formula read by its `/Alt`. A paragraph (body,
  textbox or table cell) holding one zone and nothing else is that Formula,
  block-level, not a P around it: the equation is the block, and the P only
  added empty text around it (case221: three display equations).

## Rules

### Sizes and glyphs
- Script sizes: base × ScriptPercentScaleDown (73%), scriptscript × 60%,
  **floored to the half point**: 9→6.5/5, 10→7/6, 11→8/6.5, 12→8.5/7,
  13→9/7.5, 14→10/8, 16→11.5/9.5, 20→14.5/12.
- Script-level glyphs are the `ssty` alternates (1st for script, 2nd for
  scriptscript): widths match Word's to 0.01pt.
- Letters are drawn as Mathematical Alphanumeric Symbols. No `m:sty`: Latin
  and lowercase Greek italic (𝑇 U+1D447, 𝜋, 𝜗), digits and capital Greek
  upright; `b` → bold, `bi` → bold italic, `p` → as typed; `m:scr` picks the
  alphabet (Letterlike holes: ℝ, ℒ, ℎ…). A hyphen-minus draws as − (U+2212).

- `m:nor` text is set in the run's own font (its `w:rPr` resolved like a text
  run's: family, bold, size; Calibri when it has none), upright whatever
  `m:sty` says, scaled down in scripts (8.5pt in a 12pt zone's superscript),
  as one ordinary atom with the usual spacing around it; a hyphen stays a
  hyphen and an = gets no operator space. Its ink, not the text font's line
  box, sizes it: the math lines keep their height (probe `mp14_nor`, Calibri
  and Times New Roman documents: positions within 0.1pt).

- A structure takes its size from its `m:ctrlPr` (Word writes it like the
  runs'), else the paragraph style's. When its runs are sized otherwise
  (`w:sz` with no ctrlPr: python-docx documents), Word draws script levels
  in the base glyphs (no `ssty`), sets scripts at the base's bare advance
  as if it were a box (no italic correction, kerns or overhang; shifts hang
  from its ink), and takes the shifts and SpaceAfterScript at the
  structure's size: 9pt runs in 12pt text raise a superscript 4.50 (12pt's
  SuperscriptShiftUp). Probes `mp33_runsize` (label and paragraph-mark sizes
  don't matter), `mp34_ctrlpr`, `mp_sizes`: within 0.25pt.

### Spacing
- TeX's table with thin 3/18, medium 4/18, thick 5/18 em: `a+b` 2.67pt each
  side of + at 12pt, `=` 3.33pt. A binary sign at the start, after an
  operator, relation, opening or punctuation is unary (no space).
- An italic glyph keeps its italic correction before an upright atom (𝑇
  then `=`: 4.44 + 0.35 = 4.79, Word 4.75; 𝑥+, 𝑏), 𝜋√, 𝑥𝑦²) unless that atom
  is an ordinary character: 𝑎1, 𝑏c (m:sty p) and 𝑣 followed by m:nor text
  set tight (probes `mp_spacing`, `mp17_wrap`, `mp14_nor`; a long display
  equation's terms come out 0.6pt narrower each).
- A function name is an operator: thin space before an ordinary argument,
  none before a delimiter (`sin x`, `sin(x)`). A unary sign before a function
  keeps that thin space: Word's "−sin θ" has 2.04pt after the minus (zone
  start 1.79), as do "=−sin", "(−sin", "−log" and "−∑" (probe `mp8_fn`).
- After a script: SpaceAfterScript.

- A stacked fraction is TeX's inner atom: a thin space from ordinary
  neighbours, operators and punctuation (𝑎½𝑏: 9.32pt between a and b, a
  medium space to a binary operator, a thick one to a relation, none
  inside fences); a linear fraction stays ordinary (probes `mp_spacing`,
  `mp25_empty`).

### Structures
- Fractions: MATH fraction shifts and gaps; display numerator 9.05 / denominator
  7.95 at 12pt (Word 9.05 / 7.95); inline parts at script size, 7.0 / 6.0.
  No padding: the bar is exactly as wide as the wider part.
- Scripts: superscript at advance + italic correction, subscript at the
  advance, each moved by the MATH cut-in kerns of a lone-glyph base: a
  superscript by the base's top-right kern plus the bottom-left kern of the
  script's first glyph (𝑒^𝑥: 65 + 65 units; x^10 by its 1), a subscript by the base's
  bottom-right kern plus its first glyph's top-left (𝑒_max: −60; 𝑎₁'s 1:
  −65, within 0.09pt at 12/18/24/36pt; 𝑥₁ within 0.27pt but 0.25 too far
  left at 12pt, where without the kern it was right). The script's corner
  is read the shift below each height, the subscript's too: 𝑥₄'s 4 (−120
  only above 0) takes none (`mp36_variants`). Each kern is read at the
  script's near edge and at the base's ink edge and the larger taken
  (OpenType's rule; no probe has the two differ). The superscript overhangs
  its box by the italic correction: what follows starts at advance + kern +
  script width + SpaceAfterScript. Probes `mp30_norscript`, `mp31_subsup`
  (12, 24pt; m:nor and math scripts, sSub, sSup, sSubSup): one-glyph scripts
  start within 0.1pt of Word at 24pt (𝑦² 0.15); `mp6_break`'s a_i x^i
  terms drift 0.22pt instead of 0.42. MATH shift rules for the heights.
- sSubSup: when the scripts' ink comes nearer than SubSuperscriptGapMin,
  Word opens the gap half down, half up (x_i^2: i 2.45 → 2.75, 2 4.40 →
  4.75 at 12pt), then lifts the superscript alone until its bottom reaches
  SuperscriptBottomMaxWithSubscript (x_i^y's y to 12.25 at 24pt, whichever
  subscript). OpenType lifts first and lowers the subscript for the rest,
  which put x_i^2's i 0.6pt too low. Probe `mp32_subsup_shift` (12 rows ×
  12, 24pt): every shift within 0.25pt.
- Radicals: the surd is the first variant at least body + gap + rule tall.
  Inline, a taller surd shares its surplus above and below the body (the
  gap grows by half); in display the bar keeps the display gap and the
  surplus all goes below (display √(a/b): bar 17.55pt up at 12pt, the
  half-surplus rule says 18.13). Word lowers the surd at most
  RadicalVerticalGap (the text-style one, in display too) below its designed
  place, so over short contents the bar sits higher (√x: 10.0pt up at 12pt,
  not 9.45), and a surd that then no longer reaches below the body gives way
  to the next variant (√y, √g, √p take the 8.91pt surd). Probes `mp3_rad`
  (12, 24pt) and `mp7_rad` (10, 16, 36, 72pt; 14 bodies inline, 5 display):
  every variant agrees, bars within ±0.26pt in display; all 36 `mp5_delim`
  delimiter probes now agree.
- In display math a fraction never shrinks its parts: a nested a/b/c keeps
  12pt letters at 12pt (text-style shifts inside). Inline, the parts drop a
  script level (pendulum's π/2 at 11.5 of 16pt).
- `m:d` delimiters are centred on the math axis even at base size (Word draws
  `(x)` 0.5pt up at 12pt). With `m:grow` on (default) they take the first
  variant at least δ − 3/8 em tall, δ = TeX's axis-symmetric cover height
  2·max(asc − axis, desc + axis), and always one size past a delimiter inside
  them: all 36 probes (`mp5_delim`: x, y, b², x+y, inline and display
  fractions, nested fractions, delimiters and radicals) agree for a
  shortfall in [4.47, 4.58) pt at 12pt, and at least 0.8 of 2δ (TeX's
  delimiterfactor; any share in [0.77, 0.85) fits 119 of 121 delimiters,
  `mp36_variants`' (½) and (𝑎/2) at 12–36pt among them). A
  `m:sepChr` without a value draws no separator.
- A delimiter whose glyphs stretch past their base form is an inner atom:
  a thin space from ordinary neighbours (𝑎(½)𝑐, a matrix in parentheses;
  not 𝑎(𝑥)𝑐 or 𝑎(𝑥²)𝑐). Probe `mp35_spacing`, `mp25_empty`.
- A scripted letter starts upright and ends without its base's italic
  correction: 𝑎𝑥² keeps 𝑎's correction before the 𝑥; the atom ends at its
  scripts (plus the correction when a superscript clears it) and
  SpaceAfterScript, so + after 𝑥₁ sits no correction further. Probe
  `mp35_spacing`: every glyph within 0.15pt at 24pt but a subscript 1.
- A paragraph holding an `m:oMathPara` and text of its own is aligned like
  its text, from the margin (`mp33_runsize` row H, one row). Only the
  alignment follows: the zone still lays out, wraps and keeps lines as
  display math.
- A typed space in a math run is width only: the atoms either side of it
  are classed and spaced as neighbours and the space comes on top. At 14pt
  (polish_equation_systems_lesson): "2 ∙3" has the dot 6.25pt after the 2
  (3.08 space + 3.11 medium) and 3.04 before the 3; "11 ≠ -2" 6.99 / 7.04
  around ≠ (space + thick); "= -2" a unary minus 7.07 after the =. A space
  with nothing after it stands alone (the zone ", " is comma + 0.22em space).
- A large operator typed into a run (∑, ∏, ∫ … as a character, not an
  `m:nary`) is an ordinary character: "n∑xy" and "(∑x)" set tight
  (leadership_employee_performance_study; only ∑ measured, the rest of
  Unicode's large-operator class follows it).
- `m:smallFrac` ("reduce size of nested fractions in display equations")
  leaves a display fraction's own parts at text size with the display
  shifts (leadership: 12pt parts, 9.0 up / 10.75 down over a radical); the
  fraction nested inside drops a script level (the nested half is the
  setting's meaning, not yet measured).
- An empty function argument is spaced like an inner atom (sin⬚ then 𝑐 a
  thin space further, `mp25_empty`); an empty script base acts as a lone
  glyph, so □²'s 2 rises by SuperscriptShiftUp (`mp24_empty`).
- An empty argument keeps its room: an invisible ⬚ (U+2B1A) at the
  argument's size, ink height included, in place of an empty or absent
  numerator, denominator, script, script base, n-ary limit, radicand,
  radical degree (unless `m:degHide`), delimiter content or matrix cell
  (probes `mp23_nary`–`mp26_empty`: within 0.45pt). A hidden n-ary limit
  that has content shows it anyway: a hidden sub's before the sup's, a
  hidden sup's at the start of the operand. In display math the operand of
  an n-ary operator with limits beside it starts right where the limits
  end, with no thin space; inline the thin space stays.
- Display n-ary operators take the first variant at least 1.5 ×
  DisplayOperatorMinHeight: all 20 operators probed take their 1.91–2.15em
  variant, never the ∫ family's 1.35em one (the bar lies in (1.35, 1.91] em).
  Inline operators keep the base glyph and put limits beside it whatever
  `limLoc` says.
- Matrices: columns an em apart; rows step like math-font lines (14.16pt at
  12pt for plain rows), taller ink pushing them apart; the grid is measured
  and centred on the axis by its ink (heading-to-row distances match Word to
  0.05pt). Display cells keep display style (a cell's a/b shifts 9.12/7.92).
- Equation arrays: a row's `&`s split it into segments (odd: alignment
  point, even: padding). Each segment keeps its place in the row laid out
  whole, a space between atoms going with the segment before; columns take
  the widest segment, the segment before an alignment point flush right to
  it, the one after flush left; no extra space at an even `&`. Rows without
  any `&` are centred. Rows step a math line apart (14.06pt at 12pt) unless
  their ink comes within StackDisplayStyleGapMin (inline too): 17.5 under a
  display a/b row, 15.8 under an inline one; a row with an `&` stands as tall
  as the ampersand glyph (20.0 under the a/b row). Probes `mp11_eqarr`–
  `mp13_eqarr`: alignment within 0.3pt, row steps within 0.26pt. The spoken
  form skips the `&`s and pauses between rows.
- Display operators' limits drop from the operator's ink like a box's
  scripts (display ∫: 13.7pt up, 11.3pt down at 12pt); inline operators'
  limits sit like a letter's (inline ∑: 4.8 up, 2.8 down).
- Group characters (`m:groupChr`): a brace or arrow keeps its designed place
  (a ⏟ hangs below the baseline) unless the content comes within the
  stretch-stack gap: x+y+z's descenders push the brace 1.44pt down, a+b+c's
  leave it. With `m:vertJc` on the character's side (top when absent, so any
  pos="top" brace without vertJc; bot when present without a value) the
  content shrinks to a script-size limit of the character: the character
  keeps its designed place and the limit sits a stretch stack's shift away
  (6.91pt down, 9.38 up at 12pt, whatever the character and content),
  further only to clear the character's ink by the stretch-stack gap (an a/b
  under an arrow: 8.18 down, 10.82 up). A bracket pair draws the form its
  side calls for (a ⏞ asked to go below is a ⏟; also ⏜⏝ and ⎴⎵), and an
  `m:chr` without a value draws none. Probes `mp9_gc` (3 characters × pos ×
  vertJc × 2 bodies, 12 and 24pt: all within 0.27pt) and `mp10_gc`.
- Accents (`m:acc`): the widest variant that fits within the base on both
  sides of its top-accent attachment, 2·min(attachment, advance −
  attachment) (a several-glyph base attaches at its centre, so its width):
  𝑥 and 𝑏 take the 4.88pt hat, 𝐻 the 6.81, 𝑎𝑏 and 𝑥𝑦𝑧 the 11.34, 𝐴 (apex at
  5.32 of 7.60) the narrowest. Over a base taller than
  FlattenedAccentBaseHeight the accent takes its `flac` form. An extensible
  accent (⃗) stretches to that room when its assembly fits it, else takes
  its glyph. The accent rises by the base's height above AccentBaseHeight.
  Probe `mp22_acc` (6 accents × 7 bases): every glyph as Word's, positions
  within 0.44pt.
- `m:borderBox`: an overbar's gap and rule all round (border 1.94pt off 12pt
  content, 0.72pt rule).
- A display-math paragraph takes its own `m:oMathParaPr/m:jc` (centred by
  default) over the paragraph's `w:jc`: Word centres a `w:jc="both"` cell's
  equation.

- A zone ending in an italic glyph keeps that glyph's italic correction in
  its width: text after 𝑥̂ starts 0.36pt further on (probe `mp22_acc`;
  pendulum's "𝑙 del" now within 0.1pt).

### Line heights
- A line holding math is sized as if the zone were text in the math font's
  hhea box (Cambria Math: 0.95em above, 0.222em below; its win metrics are
  several ems and never used). A display-math paragraph's line comes out
  exactly so (12pt `x=1`: 11.4 + 2.67).
- Ink above that ascent less MathLeading (0.146em), and ink below the
  descent, stretch the line **unscaled** by the line spacing (OpenType MATH's
  MathLeading rule; Calibri and Arial, 12 and 24pt, single and 1.5: an inline
  a/b line grows 1.75–2.0pt above and 2.5–3.5pt below either way). Exact
  spacing never stretches.

### Line breaking
- An inline zone is one box. It is glued to text it touches without a space:
  pendulum's "cambiando la lunghezza 𝑙 del filo" moves "𝑙 del" to the next
  line together (nothing may break before "del").
- A zone too long for its line breaks after a top-level binary or relation
  operator, whatever `m:brkBin` says (with brkBin before or no mathPr alike:
  "… + 𝑎5𝑥5 +" / "𝑎6𝑥6 + …"; a broken minus isn't repeated). Probe
  `mp6_break`: our breaks match Word's on all three lines.
- A display equation too wide for its line breaks before a binary or
  relation operator (after it with `m:brkBin` after), filling each line;
  but when a relation fits at least `m:wrapIndent` into the line, the line
  ends there however much more would fit (y=a+b+cd= breaks before its second
  =, y=a+b+c= at 69.8pt doesn't). Continuation lines start `m:wrapIndent`
  (1440 twips by default) further in, and the lines are aligned as a group:
  centred, the widest line (indent included) decides where they all start.
  The equation never splits over pages. Probes `mp17_wrap`–`mp21_relmin`:
  every line's start and end within 0.6pt.
- `m:wrapRight`: the first line flush left, continuation lines flush right
  across the measure, no wrap indent, so a relation anywhere past the line
  start ends the line (y=a1x1+… puts 𝑦 alone on line 1). Probe
  `mp18_wright`, one equation: all four lines within 0.4pt.
- Each part of a broken zone is as tall as its own atoms: a fraction at the
  zone's start raises only the first line (probe `mp16_brk`: baselines within
  0.18pt).
- An `&` outside an equation array is an ordinary character: Word draws it
  (probe `mp15`).

## Open

- `cases/case221`'s display zone "[matrix],  a/b/c" (comma, two typed
  spaces, a nested fraction): Word puts the fraction 23.25pt after the comma
  at 11pt, ours 6.7 (comma + two 2.42pt spaces + a thin space). Not the
  space width (polish's four spaces before "gdzie" are 4 × 3.08pt). Probe,
  display, one row each: ", a/b", ",  a/b", ",  x", "x  a/b", ";  a/b".
- `m:smallFrac` on with a fraction inside a display fraction: sizes and
  shifts unmeasured (probe: a/b over c, smallFrac on and off, 12 and 24pt).
- Radicals inline over tall contents (b, H, 1, ℓ, x+1): Word's surd sits
  0.3–0.6pt lower than the half-surplus rule at every size from 10 to 72pt
  (an absolute offset, not a fraction of the em; the drop limit shows the
  same). Not found in the MATH constants; snapping is ±0.25pt.
- 𝑥₁ at 12pt: with its 1's top-left kern 0.25pt left of Word's (7 in
  `mp_lines`/`mp13_eqarr`, `mp36_variants_12`), right without it; 𝑎₁ and
  𝑥₁ at 18–36pt want the kern. `math-subsup-shifts-12pt` drops 0.1 J from
  it.
- The sized-run path is probed for scripts only, yet it switches `ssty`
  off for every glyph of the zone (fraction parts, limits, radical
  degrees), and one zone-wide flag (first run's size vs the first
  `m:ctrlPr`) decides it; Word decides per structure.
- Placeholders, from the old list: sin⬚ exact; □²'s 2 0.14pt high (was 0.5
  low); an inline ∫ with absent limits within 0.1pt, its operand 0.33pt
  late (`mp23_nary` row F).
- A display ∫ with empty limits makes a line 2pt deeper in Word
  (`mp23_nary` row 9); an empty radicand's line sits 0.25pt low
  (`mp24_empty` row E).
