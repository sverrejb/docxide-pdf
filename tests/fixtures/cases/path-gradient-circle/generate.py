#!/usr/bin/env python3
"""path-gradient-circle: a:path path="circle" fills on several boxes.

Probes how Word draws a circle path gradient (beside a path="rect" control
and a two-stop black/white ramp): square and 2:1 / 1:2 boxes,
centred, corner, Office 2007 theme (fill background fill style 2: l50 t-80 r50 b180) and
rectangular foci, a two-stop ellipse, and shapes taking the theme's circle
background fill styles through fillRef idx 1002 and 1003. Three-stop black/grey/white ramps blend
straight in sRGB, so grey level reads off the gradient position.

Run from the repo root: python3 tests/fixtures/cases/path-gradient-circle/generate.py
"""

import os
import re
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Inches

OUT = Path("tests/fixtures/cases/path-gradient-circle/input.docx")

WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
EMU = 12700  # per pt

GREY3 = [(0, "000000"), (50, "808080"), (100, "FFFFFF")]
TWO = [(0, "4472C4"), (100, "ED7D31")]
BW = [(0, "000000"), (100, "FFFFFF")]

# (x pt, y pt, w pt, h pt, preset, stops, fillToRect l t r b in %[, path]);
# stops None: no spPr fill, the style's fillRef idx (1001+ = bgFillStyleLst) instead
SHAPES = [
    (36, 36, 120, 120, "rect", GREY3, (50, 50, 50, 50)),
    (180, 36, 192, 96, "rect", GREY3, (50, 50, 50, 50)),
    (396, 36, 192, 96, "rect", GREY3, (50, 50, 50, 50), "rect"),
    (180, 156, 192, 96, "rect", GREY3, (0, 0, 100, 100)),
    (396, 156, 192, 96, "rect", GREY3, (50, -80, 50, 180)),
    (36, 180, 120, 120, "rect", BW, (50, 50, 50, 50)),
    (36, 324, 120, 120, "ellipse", TWO, (50, 50, 50, 50)),
    (180, 276, 192, 96, "rect", GREY3, (25, 25, 25, 25)),
    (396, 276, 96, 192, "rect", GREY3, (50, 50, 50, 50)),
    (180, 396, 192, 96, "rect", None, 1002),
    (180, 516, 192, 96, "ellipse", None, 1003),
    (36, 468, 120, 120, "rect", GREY3, (25, 25, 25, 25)),
]


def fill_xml(stops, to_rect, path):
    if stops is None:
        return ""
    gs = "".join(f'<a:gs pos="{p * 1000}"><a:srgbClr val="{c}"/></a:gs>' for p, c in stops)
    l, t, r, b = (v * 1000 for v in to_rect)
    return (
        f'<a:gradFill flip="none" rotWithShape="1"><a:gsLst>{gs}</a:gsLst>'
        f'<a:path path="{path}"><a:fillToRect l="{l}" t="{t}" r="{r}" b="{b}"/></a:path>'
        f'<a:tileRect/></a:gradFill>'
    )


def anchor(i, x, y, w, h, prst, stops, to_rect, path="circle"):
    cx, cy = w * EMU, h * EMU
    fill_idx = to_rect if stops is None else 1
    style = (
        '<wps:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>'
        f'<a:fillRef idx="{fill_idx}"><a:schemeClr val="accent1"/></a:fillRef>'
        '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>'
    )
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"'
        f' relativeHeight="{i + 1}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{x * EMU}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{y * EMU}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{i + 1}" name="Shape {i + 1}"/><wp:cNvGraphicFramePr/>'
        f'<a:graphic xmlns:a="{A_NS}"><a:graphicData uri="{WPS_NS}"><wps:wsp xmlns:wps="{WPS_NS}">'
        f'<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml(stops, to_rect, path)}'
        f'<a:ln><a:noFill/></a:ln></wps:spPr>{style}<wps:bodyPr/>'
        f'</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    )


doc = Document()
for section in doc.sections:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
p = doc.add_paragraph()
p.add_run("SHAPES_PLACEHOLDER")
tmp = tempfile.mktemp(suffix=".docx")
doc.save(tmp)

shapes = "".join(anchor(i, *s) for i, s in enumerate(SHAPES))
with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/document.xml":
            xml = data.decode()
            if "xmlns:wp=" not in xml:
                xml = xml.replace("<w:document ", f'<w:document xmlns:wp="{WP_NS}" ', 1)
            xml = re.sub(
                r"<w:r>.*?<w:t>SHAPES_PLACEHOLDER</w:t>\s*</w:r>",
                lambda _: shapes,
                xml,
                count=1,
                flags=re.DOTALL,
            )
            data = xml.encode()
        zout.writestr(item, data)
os.unlink(tmp)
print(f"Generated {OUT}")
