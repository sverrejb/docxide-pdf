"""Generate autofit-nested-unsized-columns

Nested AutoFit tables of auto width with neither a saved grid (bare
`<w:gridCol/>`) nor cell widths, inside host cells with twip widths. Word
sizes them from their content like a top-level table (#201): max-content
columns when they fit, else the room of the host cell shared by max - min.

Tests:
- A "x" beside a sentence that wraps, in a full-width host cell
- B one column holding a sentence that wraps
- C short words that fit (no stretching)
- D a wrapping sentence in a narrow host cell beside a wide one
- E two wrapping sentences side by side
- F a host with no grid or cell widths of its own around case A's table
- G, H cases A and E with 108 tw left/right cell margins on both tables
- I, J, K case A with a 3pt nested border, a 3pt host border, no nested border
- L case A with a 600 tw tblInd on the nested table
- S (compat-14 sibling only) case A with both tables in a table style that
  sets 108 tw margins
"""

import pathlib
import sys
import zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def p(text):
    return f'<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def borders(sz=4, val="single"):
    return ''.join(f'<w:{s} w:val="{val}" w:sz="{sz}" w:space="0" w:color="auto"/>'
                   for s in ["top", "left", "bottom", "right", "insideH", "insideV"])


B = borders()
THICK = borders(24)
NONE = borders(0, "nil")
AUTO = '<w:tblW w:w="0" w:type="auto"/>'


MAR = '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'


def tbl(grid, rows, mar="", b=B, ind="", style=""):
    """grid: list of twips or None (bare gridCol); rows: list of lists of (tcW or None, content xml)."""
    g = "".join(f'<w:gridCol w:w="{w}"/>' if w else "<w:gridCol/>" for w in grid)
    body = ""
    for row in rows:
        cells = ""
        for w, content in row:
            tcpr = f'<w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>' if w else ""
            cells += f"<w:tc>{tcpr}{content}</w:tc>"
        body += f"<w:tr>{cells}</w:tr>"
    return (f'<w:tbl><w:tblPr>{style}{AUTO}{ind}<w:tblBorders>{b}</w:tblBorders>{mar}'
            f'<w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>{g}</w:tblGrid>{body}</w:tbl>')


def nested(texts, mar="", b=B, ind="", style=""):
    return tbl([None] * len(texts[0]), [[(None, p(t)) for t in row] for row in texts], mar, b, ind, style) + p("")


LONG = ("This sentence is long enough that it cannot fit on one line of the host cell, "
        "so the nested table has to wrap it inside its column.")
LONG2 = "A second sentence of some length that also wraps across several lines here."
FULL = 9354
inner = {
    "A": [["x", LONG]],
    "B": [[LONG]],
    "C": [["Name", "Value"], ["Example", "Short text"]],
    "E": [[LONG, LONG2]],
}
# Run as the compat-14 sibling's generator (see its generate.py), the same
# cases in compatibility mode 14 plus S, both tables in a table style with
# 108 tw margins.
COMPAT14 = __name__ == "compat14"
STYLE = '<w:tblStyle w:val="Grid"/>'
GRID_STYLE = ('<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr>'
              '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
              '</w:tblCellMar></w:tblPr></w:style>')
body = ""
for name in "ABC":
    body += p(name) + tbl([FULL], [[(FULL, nested(inner[name]))]]) + p("")
body += p("D") + tbl([3000, FULL - 3000], [[(3000, nested(inner["A"])), (FULL - 3000, p("Wide neighbour cell"))]]) + p("")
body += p("E") + tbl([FULL], [[(FULL, nested(inner["E"]))]]) + p("")
body += p("F") + tbl([None], [[(None, nested(inner["A"]))]]) + p("")
for name, src in [("G", "A"), ("H", "E")]:
    body += p(name) + tbl([FULL], [[(FULL, nested(inner[src], MAR))]], MAR) + p("")
for name, host_b, nested_b in [("I", B, THICK), ("J", THICK, B), ("K", B, NONE)]:
    body += p(name) + tbl([FULL], [[(FULL, nested(inner["A"], b=nested_b))]], b=host_b) + p("")
IND = '<w:tblInd w:w="600" w:type="dxa"/>'
body += p("L") + tbl([FULL], [[(FULL, nested(inner["A"], ind=IND))]]) + p("")
if COMPAT14:
    body += p("S") + tbl([FULL], [[(FULL, nested(inner["A"], style=STYLE))]], style=STYLE) + p("")

document = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>' + body
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1000" w:right="1134" w:bottom="1000" w:left="1418" w:header="708" w:footer="708" w:gutter="0"/>'
    "</w:sectPr></w:body></w:document>"
)
styles = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {W}><w:docDefaults>'
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
    '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    + (GRID_STYLE if COMPAT14 else "") + "</w:styles>"
)
settings = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}>'
    '<w:defaultTabStop w:val="709"/><w:compat>'
    f'<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{14 if COMPAT14 else 15}"/>'
    "</w:compat></w:settings>"
)
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    "</Types>"
)
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
package_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>'
)
document_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/>'
    f'<Relationship Id="rId2" Type="{rel}/settings" Target="settings.xml"/></Relationships>'
)
here = pathlib.Path(__file__).parent
out = (here.parent / "autofit-nested-unsized-columns-compat14" if COMPAT14 else here) / "input.docx"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", package_rels)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", document_rels)
    z.writestr("word/styles.xml", styles)
    z.writestr("word/settings.xml", settings)
print(f"wrote {out}", file=sys.stderr)
