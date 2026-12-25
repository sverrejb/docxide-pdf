# Synthetic non-breaking hyphen fonts

These tiny fonts contain only generated geometric outlines; no system or third-party font data is used. They are test fixtures under the library license.

- `ascii`: only U+002D, advance 400.
- `unicode`: U+002D and U+2010, advance 500 for U+2010.
- `native`: also U+2011, advance 700, to detect accidental replacement.
- `none`: none of these hyphens, an unsupported-character negative control.
- `zero-width-controls.ttf`: same geometric base as `none`, with a cmap mapping `1`, `2`, `U+200B`–`U+200F`, and `U+FEFF` (lacking `U+2060`/`U+2064`) to test non-drawing format control filtering.

All widths use 1000 units/em.

# Synthetic ligature font

`liga.ttf` has rectangles for f, i, k, t and v (advances 300, 250, 500, 350,
500), `liga` ligatures ffi (780), ff (560), fi (520) and ti (580) for the
Latin and default scripts, and `kern` pairs k + t and k + ti (−20). Built
with fontTools' FontBuilder and feaLib; 1000 units/em.

`kern-and-gpos.ttf` is `liga.ttf` with a `kern` table added that holds the
one pair f + i (−30), which its GPOS lacks.

# Synthetic composition font

`compose.ttf` has rectangles for o (advance 500), c (450), the precomposed
U+00F3 (500) and the zero-advance combining marks U+0301 and U+0317, with no
precomposed c + U+0317. Built with fontTools' FontBuilder; 1000 units/em.

# Synthetic figures font

`figures.ttf` has rectangles for 0, 1, 2 (advance 500) and space (250),
`pnum` substitutes for 0 (550) and 1 (300), and an `onum` 1 (400), for the
Latin and default scripts. Built with fontTools' FontBuilder and feaLib;
1000 units/em.
