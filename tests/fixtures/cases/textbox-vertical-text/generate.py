"""Generate textbox-vertical-text: text boxes whose text runs sideways

DrawingML bodyPr@vert and VML v:textbox layout-flow turn a text box's text 90 or
270 degrees: lines run along the box's height and wrap at its width. Two A4 pages,
Arial 10pt, black 0.75pt outlines, insets l=2 t=6 r=10 b=14 pt (asymmetric, to
show which inset lands where once the text turns):

1. DrawingML vert, tall (40 x 160pt), page offset
2. DrawingML vert270, tall, page offset
3. VML layout-flow:vertical + mso-layout-flow-alt:bottom-to-top, tall, page offset
4. VML layout-flow:vertical, tall, page offset
5. DrawingML eaVert, tall, page offset (Latin text)
6. DrawingML vert, tall, aligned right in the margin
7. DrawingML vert, wide (160 x 60pt), page offset
8. DrawingML vert270, wide, page offset
9. DrawingML vert, tall, wrapSquare, with body text wrapping beside it

Page 2:
10. vert, anchor ctr
11. vert, centred paragraph, grey fill
12. vert270, two paragraphs, anchor b
13. vert, spAutoFit, more text than fits
14. vert text box in a group, beside a plain rectangle
15. VML bottom-to-top, wide (160 x 60pt)
16. vert, tall, in the header (every page)
17. vert, tall, anchored in a table cell
18. vert, spAutoFit, 20pt wide, in the header (every page)
19. vert, spAutoFit, 20pt wide, anchored in the table cell

usage: python3 generate.py
"""

import pathlib
import zipfile

EMU = 12700
NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="wp14"'
)
SECT = ('<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>")
INSETS = (2, 6, 10, 14)  # l, t, r, b
WORDS = "alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike".split()


def emu(pt):
    return int(round(pt * EMU))


def content(n, words=9, paras=1, jc=None):
    ppr = f'<w:pPr><w:jc w:val="{jc}"/></w:pPr>' if jc else ""
    return "<w:txbxContent>" + "".join(
        f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{n}{chr(97 + i) if paras > 1 else ""} {" ".join(WORDS[:words])}'
        "</w:t></w:r></w:p>" for i in range(paras)) + "</w:txbxContent>"


def wsp(n, vert, w, h, x=0, y=0, anchor="t", fill=None, autofit="noAutofit", words=9, paras=1, jc=None):
    l, t, r, b = INSETS
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    return (
        f'<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/>'
        f'<a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'{fill_xml}<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>'
        f"<wps:txbx>{content(n, words, paras, jc)}</wps:txbx>"
        f'<wps:bodyPr rot="0" vert="{vert}" wrap="square" lIns="{emu(l)}" tIns="{emu(t)}" rIns="{emu(r)}" '
        f'bIns="{emu(b)}" anchor="{anchor}"><a:{autofit}/></wps:bodyPr></wps:wsp>')


def dml(n, vert, w, h, x=None, y=60, align=None, wrap=None, rel="page", **kw):
    hpos = (f'<wp:positionH relativeFrom="margin"><wp:align>{align}</wp:align></wp:positionH>' if align
            else f'<wp:positionH relativeFrom="{"column" if rel == "paragraph" else rel}">'
            f'<wp:posOffset>{emu(x)}</wp:posOffset></wp:positionH>')
    wrap_xml = '<wp:wrapSquare wrapText="bothSides"/>' if wrap else "<wp:wrapNone/>"
    return anchor_xml(n, hpos, y, w, h, wrap_xml, "wordprocessingShape", wsp(n, vert, w, h, **kw), rel)


def group(n, x, y):
    w, h = 100, 160
    xfrm = (f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/><a:chOff x="0" y="0"/>'
            f'<a:chExt cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>')
    rect = (f'<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="{emu(60)}" y="0"/><a:ext cx="{emu(40)}" '
            f'cy="{emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill>'
            '<a:srgbClr val="A0A0A0"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>')
    body = (f"<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>{xfrm}</wpg:grpSpPr>"
            + wsp(n, "vert", 40, h) + rect + "</wpg:wgp>")
    hpos = f'<wp:positionH relativeFrom="page"><wp:posOffset>{emu(x)}</wp:posOffset></wp:positionH>'
    return anchor_xml(n, hpos, y, w, h, "<wp:wrapNone/>", "wordprocessingGroup", body)


def anchor_xml(n, hpos, y, w, h, wrap_xml, kind, body, vrel="page"):
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="{emu(9)}" distR="{emu(9)}" simplePos="0" '
        f'relativeHeight="{n}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>{hpos}'
        f'<wp:positionV relativeFrom="{vrel}"><wp:posOffset>{emu(y)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{emu(w)}" cy="{emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap_xml}'
        f'<wp:docPr id="{n}" name="Shape {n}"/><wp:cNvGraphicFramePr/>'
        f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{kind}">'
        f"{body}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>")


SHAPETYPE = ('<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
             '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>')


def vml(n, flow, x, y=60, w=40, h=160):
    l, t, r, b = INSETS
    return (
        f'<w:r><w:pict>{SHAPETYPE if n == 3 else ""}<v:shape id="_x0000_s{1000 + n}" type="#_x0000_t202" '
        f'style="position:absolute;margin-left:{x}pt;margin-top:{y}pt;width:{w}pt;height:{h}pt;z-index:{n};'
        'mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" strokeweight=".75pt">'
        f'<v:textbox style="{flow}" inset="{l}pt,{t}pt,{r}pt,{b}pt">{content(n)}</v:textbox>'
        "</v:shape></w:pict></w:r>")


def para(runs, before=0):
    return f'<w:p><w:pPr><w:spacing w:before="{before}" w:after="0"/></w:pPr>{runs}</w:p>'


tall = dict(w=40, h=160)
anchors = "".join([
    dml(1, "vert", x=60, **tall),
    dml(2, "vert270", x=130, **tall),
    vml(3, "layout-flow:vertical;mso-layout-flow-alt:bottom-to-top", x=200),
    vml(4, "layout-flow:vertical", x=270),
    dml(5, "eaVert", x=340, **tall),
    dml(6, "vert", align="right", **tall),
    dml(7, "vert", x=60, y=260, w=160, h=60),
    dml(8, "vert270", x=260, y=260, w=160, h=60),
])
filler = " ".join(WORDS * 4)
body = [para(anchors + '<w:r><w:t>Vertical text boxes</w:t></w:r>'),
        para(dml(9, "vert", x=60, y=380, w=50, h=200, wrap=True)
             + f'<w:r><w:t xml:space="preserve">9 {filler}</w:t></w:r>', before=5600)]
body += [para(f'<w:r><w:t xml:space="preserve">{i} {filler}</w:t></w:r>') for i in range(10, 16)]
body.append(para('<w:r><w:br w:type="page"/></w:r>'))
body.append(para("".join([
    dml(10, "vert", x=60, anchor="ctr", **tall),
    dml(11, "vert", x=130, fill="D9D9D9", jc="center", **tall),
    dml(12, "vert270", x=200, anchor="b", paras=2, words=4, **tall),
    dml(13, "vert", x=270, autofit="spAutoFit", words=13, paras=2, **tall),
    group(14, x=340, y=60),
    vml(15, "layout-flow:vertical;mso-layout-flow-alt:bottom-to-top", x=60, y=260, w=160, h=60),
]) + "<w:r><w:t>Page 2</w:t></w:r>"))
cell = para(dml(17, "vert", x=10, y=10, rel="paragraph", **tall)
            + dml(19, "vert", x=70, y=10, w=20, h=150, rel="paragraph", autofit="spAutoFit")
            + "<w:r><w:t>Cell</w:t></w:r>")
body.append(para("", before=7000))
body.append('<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblBorders>'
            + "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                      for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
            + '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
            '<w:tr><w:trPr><w:trHeight w:val="4000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>'
            f"</w:tcPr>{cell}</w:tc></w:tr></w:tbl>")
body.append(para(""))
header = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>'
          + para(dml(16, "vert", x=20, y=300, w=30, h=200)
                 + dml(18, "vert", x=540, y=300, w=20, h=150, autofit="spAutoFit")
                 + "<w:r><w:t>Header</w:t></w:r>") + "</w:hdr>")

document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
            + "".join(body) + SECT + "</w:body></w:document>")
styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}><w:docDefaults>'
          '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
          '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>'
          '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
          "</w:docDefaults></w:styles>")
settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {NS}><w:defaultTabStop w:val="708"/>'
            '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
            'w:val="15"/></w:compat></w:settings>')
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    "</Types>")
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
package_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>')
document_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/>'
                 f'<Relationship Id="rId2" Type="{rel}/settings" Target="settings.xml"/>'
                 f'<Relationship Id="rId3" Type="{rel}/header" Target="header1.xml"/></Relationships>')
path = pathlib.Path(__file__).parent / "input.docx"
with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
    for name, data in [("[Content_Types].xml", content_types), ("_rels/.rels", package_rels),
                       ("word/document.xml", document), ("word/_rels/document.xml.rels", document_rels),
                       ("word/styles.xml", styles), ("word/settings.xml", settings),
                       ("word/header1.xml", header)]:
        z.writestr(name, data)
print(f"wrote {path}")
