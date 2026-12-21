"""Groups (wpg) anchored with positionV align top/center/bottom.

Page 1: page- and margin-relative top/center/bottom groups at fixed x.
Page 2: vertical alignment combined with positionH align (margin/page
left/center/right), topMargin/bottomMargin-relative centring, and a
square-wrapped group whose text must flow around the aligned box.
Each group's child space has a non-zero chOff so the children's offsets
must be counted from the aligned group edge; every group holds a text box,
two shapes, a picture and a line connector.
Last page: page-relative positionH align left/right with distL/distR of
0, 9 and 18pt, groups and single shapes, at fixed vertical offsets.
"""
import io
import re
import zipfile
from pathlib import Path

import docx
from docx.enum.text import WD_BREAK
from PIL import Image

EMU = 12700
HERE = Path(__file__).parent

LOREM = (
    "Grouped shapes keep their offsets inside the group while the group itself "
    "is aligned on the page. This paragraph supplies body text so the anchors "
    "sit in ordinary flowing text and wrapping can be seen. "
)

_ids = iter(range(100, 10000))


def shape(kind, x, y, w, h, fill, chx, chy, text=None):
    sid = next(_ids)
    geom = {"rect": "rect", "ellipse": "ellipse", "tri": "triangle"}[kind]
    spPr = (
        f'<wps:spPr><a:xfrm><a:off x="{chx + x * EMU}" y="{chy + y * EMU}"/>'
        f'<a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm>'
        f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
        f'<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>'
    )
    if text:
        return (
            f'<wps:wsp><wps:cNvPr id="{sid}" name="T{sid}"/><wps:cNvSpPr txBox="1"/>{spPr}'
            f'<wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
            f'<w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
            f'</w:txbxContent></wps:txbx>'
            f'<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp>'
        )
    return (
        f'<wps:wsp><wps:cNvPr id="{sid}" name="S{sid}"/><wps:cNvSpPr/>{spPr}'
        f'<wps:bodyPr/></wps:wsp>'
    )


def picture(x, y, w, h, chx, chy):
    sid = next(_ids)
    return (
        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:nvPicPr><pic:cNvPr id="{sid}" name="P{sid}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{PIC_RID}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="{chx + x * EMU}" y="{chy + y * EMU}"/>'
        f'<a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
    )


def line(x, y, w, h, chx, chy):
    sid = next(_ids)
    return (
        f'<wps:wsp><wps:cNvPr id="{sid}" name="L{sid}"/><wps:cNvCnPr/>'
        f'<wps:spPr><a:xfrm><a:off x="{chx + x * EMU}" y="{chy + y * EMU}"/>'
        f'<a:ext cx="{w * EMU}" cy="{h * EMU}"/></a:xfrm>'
        f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        f'<a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></wps:spPr>'
        f'<wps:bodyPr/></wps:wsp>'
    )


def anchor(h, v, w, ht, graphic, wrap="none", dist=9):
    gid = next(_ids)

    def pos(tag, rel, p):
        inner = f"<wp:align>{p[1]}</wp:align>" if p[0] == "align" else f"<wp:posOffset>{int(p[1] * EMU)}</wp:posOffset>"
        return f'<wp:{tag} relativeFrom="{rel}">{inner}</wp:{tag}>'

    wrap_xml = {
        "none": "<wp:wrapNone/>",
        "square": '<wp:wrapSquare wrapText="bothSides"/>',
    }[wrap]
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="{dist * EMU}" distR="{dist * EMU}" simplePos="0" '
        f'relativeHeight="{gid}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>{pos("positionH", *h)}{pos("positionV", *v)}'
        f'<wp:extent cx="{w * EMU}" cy="{ht * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'{wrap_xml}<wp:docPr id="{gid}" name="Drawing {gid}"/><wp:cNvGraphicFramePr/>'
        f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{graphic}</a:graphic>'
        f'</wp:anchor></w:drawing></w:r>'
    )


def single(h, v, label, dist):
    """A lone wps text box, for comparing page alignment with a group's."""
    w, ht = 80, 20
    # A lone shape is named by its wp:docPr; wps:cNvPr belongs to group members.
    wsp = re.sub(r'<wps:cNvPr [^>]*/>', "", shape("rect", 0, 0, w, ht, "4472C4", 0, 0, text=label))
    graphic = (
        f'<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        + wsp
        + "</a:graphicData>"
    )
    return anchor(h, v, w, ht, graphic, dist=dist)


def group(h, v, label, wrap="none", w=80, ht=64, dist=9):
    """h, v: (relativeFrom, ('align', val) | ('off', pt))."""
    chx, chy = 1_000_000, 500_000
    kids = (
        shape("rect", 0, 0, w, 20, "4472C4", chx, chy, text=label)
        + shape("ellipse", 4, 24, 24, ht - 24, "ED7D31", chx, chy)
        + picture(31, 24, 18, ht - 38, chx, chy)
        + line(31, ht - 10, 18, 8, chx, chy)
        + shape("tri", w - 28, 30, 24, ht - 30, "70AD47", chx, chy)
    )
    graphic = (
        f'<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">'
        f'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{w * EMU}" cy="{ht * EMU}"/><a:chOff x="{chx}" y="{chy}"/>'
        f'<a:chExt cx="{w * EMU}" cy="{ht * EMU}"/></a:xfrm></wpg:grpSpPr>{kids}</wpg:wgp>'
        f'</a:graphicData>'
    )
    return anchor(h, v, w, ht, graphic, wrap=wrap, dist=dist)

PAGE1 = [
    (("page", ("off", 20)), ("page", ("align", "top")), "page top"),
    (("page", ("off", 118)), ("page", ("align", "center")), "page center"),
    (("page", ("off", 216)), ("page", ("align", "bottom")), "page bottom"),
    (("page", ("off", 314)), ("margin", ("align", "top")), "margin top"),
    (("page", ("off", 412)), ("margin", ("align", "center")), "margin center"),
    (("page", ("off", 510)), ("margin", ("align", "bottom")), "margin bottom"),
]
PAGE2 = [
    (("margin", ("align", "left")), ("topMargin", ("align", "center")), "L / topM center"),
    (("margin", ("align", "center")), ("margin", ("align", "bottom")), "C / margin bottom"),
    (("margin", ("align", "right")), ("bottomMargin", ("align", "center")), "R / botM center"),
    (("page", ("align", "right")), ("page", ("align", "top")), "page R / top"),
    (("page", ("align", "left")), ("page", ("align", "bottom")), "page L / bottom"),
]
SQUARE = (("margin", ("align", "right")), ("margin", ("align", "center")), "R / center sq")
# (left?, group?, dist): one row each, 56pt apart.
PAGE_EDGE = [(side, grp, dist) for grp in (True, False) for side in ("left", "right") for dist in (0, 9, 18)]


def page_edge(i, side, grp, dist):
    h = ("page", ("align", side))
    v = ("page", ("off", 60 + i * 56))
    label = f"{'grp' if grp else 'box'} {side} d{dist}"
    return group(h, v, label, dist=dist, ht=48) if grp else single(h, v, label, dist)

d = docx.Document()
png = io.BytesIO()
img = Image.new("RGB", (36, 36), (112, 48, 160))
for yy in range(12, 24):
    for xx in range(36):
        img.putpixel((xx, yy), (255, 192, 0))
img.save(png, format="PNG")
png.seek(0)
PIC_RID, _ = d.part.get_or_add_image(png)
p = d.add_paragraph(LOREM)
p1 = p
for _ in range(3):
    d.add_paragraph(LOREM)
br = d.add_paragraph().add_run()
br.add_break(WD_BREAK.PAGE)
p2 = d.add_paragraph(LOREM)
for _ in range(14):
    d.add_paragraph(LOREM)
d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
p3 = d.add_paragraph("Page-relative alignment against the page edge.")

MARK1 = "GROUPS_PAGE_ONE"
MARK2 = "GROUPS_PAGE_TWO"
MARK3 = "GROUPS_PAGE_EDGE"
p1.add_run(MARK1)
p2.add_run(MARK2)
p3.add_run(MARK3)

buf = io.BytesIO()
d.save(buf)
zin = zipfile.ZipFile(buf)
out = io.BytesIO()
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/document.xml":
            xml = data.decode("utf8")
            g1 = "".join(group(*g) for g in PAGE1)
            g2 = "".join(group(*g) for g in PAGE2) + group(*SQUARE, wrap="square", w=120, ht=90)
            xml = xml.replace(f"<w:r><w:t>{MARK1}</w:t></w:r>", g1)
            g3 = "".join(page_edge(i, *e) for i, e in enumerate(PAGE_EDGE))
            xml = xml.replace(f"<w:r><w:t>{MARK2}</w:t></w:r>", g2)
            xml = xml.replace(f"<w:r><w:t>{MARK3}</w:t></w:r>", g3)
            assert MARK1 not in xml and MARK2 not in xml and MARK3 not in xml
            data = xml.encode("utf8")
        zout.writestr(item, data)
(HERE / "input.docx").write_bytes(out.getvalue())
