# Table and header layout controls

Synthetic OOXML documents with Microsoft Word for Windows PDF exports.
The PDF metadata is stripped. All documents use compatibility mode 15 and
Arial. No customer files or fonts are embedded in the DOCX packages.

* `indent-*` varies the first-line indent in twips on a saved two-column
  AutoFit grid. Compare the second column's start and the row heights.
* `break-*` varies the table indent (twips) and line width (eighths of a
  point). Check the first row on page two. The 8 and 12 controls keep the
  heavier outer band. The 4 cases use a shared half-point rule.
* `split-*` places a vertically centered label next to a cell containing
  many paragraphs. `columns-37` splits a four-column row with wrapping text.
  The short label must retain its vertical alignment.
* `nested-*` varies the inner row count inside a fixed host. `fields-4500`
  places an AutoFit grid with two underlined fields in an AutoFit host.
  Keep the preferred-width squeeze when the inner grid is too wide.
* `landscape` uses seven columns and a negative indent on a landscape page.
* `paired-header` uses two horizontal connectors anchored to the same
  horizontal position. Inspect the stroke locations above the body.

The landscape and header probes exercise the drawing paths. At 100 dpi
with a one-pixel tolerance, both already score 100 before these changes.
