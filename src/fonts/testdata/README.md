# Synthetic non-breaking hyphen fonts

These tiny fonts contain only generated geometric outlines; no system or third-party font data is used. They are test fixtures under the library license.

- `ascii`: only U+002D, advance 400.
- `unicode`: U+002D and U+2010, advance 500 for U+2010.
- `native`: also U+2011, advance 700, to detect accidental replacement.
- `none`: none of these hyphens, an unsupported-character negative control.
- `zero-width-controls.ttf`: same geometric base as `none`, with a cmap mapping `1`, `2`, `U+200B`–`U+200F`, and `U+FEFF` (lacking `U+2060`/`U+2064`) to test non-drawing format control filtering.

All widths use 1000 units/em.
