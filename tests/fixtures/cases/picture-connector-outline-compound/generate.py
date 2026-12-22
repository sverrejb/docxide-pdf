"""Generate picture-connector-outline-compound: a:ln cmpd on pictures and
connectors.

Word draws a compound outline as parallel lines splitting the outline width
(shape-outline-compound covers text boxes). This probes the same on pictures
and on connectors, where an open line has no outside, so direction variants
show which side the thick line takes, and line ends show how arrowheads meet
the parallel lines.

Tests:
- inline pictures with a:ln cmpd dbl, thickThin, thinThick, tri at 3pt and 8pt
- floating pictures: thinThick 8pt rect, tri 8pt ellipse clip
- straight connectors at 8pt: every type left to right, thickThin flipped,
  vertical (down and flipV up), diagonal (and flipH); thickThin at 3pt
- line ends: triangle/arrow, stealth/oval, triangle at 3pt, diamond
- bentConnector3 thickThin and tri, arc dbl
- VML: o:spt 32 line with v:stroke linestyle thickThin, picture with
  linestyle thinThin
Page 2:
- arc thickThin (which side is outward on an open curve)
- diagonal thickThin with flipV and with flipH + flipV
- curvedConnector3 and leftBracket / rightBrace shapes with thickThin
- 6pt single outlines on pictures with only a:sp3d (bevel), only an empty
  a:sp3d, only a:scene3d, only an outer shadow, scene3d with each sp3d, a
  rotated light rig, a contour: which one centres the outline (case57)
"""

import pathlib
import struct
import zipfile
import zlib

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = (
    f'xmlns:w="{W_NS}" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)
WPS_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
PIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture"
EMU = 12700
COLOR = "1F3864"


def png(w, h, rgb):
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))

    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def ln(width_pt, cmpd, ends=""):
    return (
        f'<a:ln w="{int(width_pt * EMU)}" cmpd="{cmpd}"><a:solidFill><a:srgbClr val="{COLOR}"/></a:solidFill>'
        f'<a:miter lim="800000"/>{ends}</a:ln>'
    )


def pic_graphic(idx, w, h, width_pt, cmpd, geom="rect", extra=""):
    return (
        f'<a:graphic><a:graphicData uri="{PIC_URI}"><pic:pic><pic:nvPicPr><pic:cNvPr id="{idx}" name="Picture {idx}"/>'
        '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
        f'</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{ln(width_pt, cmpd)}{extra}</pic:spPr></pic:pic>'
        '</a:graphicData></a:graphic>'
    )


def inline_pic(idx, w_pt, h_pt, width_pt, cmpd):
    w, h = int(w_pt * EMU), int(h_pt * EMU)
    e = int(width_pt * EMU / 2)
    return (
        f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{w}" cy="{h}"/><wp:effectExtent l="{e}" t="{e}" r="{e}" b="{e}"/>'
        f'<wp:docPr id="{idx}" name="Picture {idx}"/><wp:cNvGraphicFramePr/>'
        f'{pic_graphic(idx, w, h, width_pt, cmpd)}</wp:inline></w:drawing></w:r>'
        '<w:r><w:t xml:space="preserve">   </w:t></w:r>'
    )


def anchor(idx, x_pt, y_pt, w_pt, h_pt, graphic):
    w, h = int(w_pt * EMU), int(h_pt * EMU)
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
        f'relativeHeight="{idx}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin"><wp:posOffset>{int(x_pt * EMU)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="margin"><wp:posOffset>{int(y_pt * EMU)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{w}" cy="{h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{idx}" name="Shape {idx}"/><wp:cNvGraphicFramePr/>'
        f'{graphic(w, h)}</wp:anchor></w:drawing></w:r>'
    )


def connector(prst, width_pt, cmpd, flip_h=False, flip_v=False, head=None, tail=None):
    flips = (' flipH="1"' if flip_h else "") + (' flipV="1"' if flip_v else "")
    ends = (f'<a:headEnd type="{head}"/>' if head else "") + (f'<a:tailEnd type="{tail}"/>' if tail else "")

    def graphic(w, h):
        return (
            f'<a:graphic><a:graphicData uri="{WPS_URI}"><wps:wsp><wps:cNvCnPr/>'
            f'<wps:spPr><a:xfrm{flips}><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom><a:noFill/>{ln(width_pt, cmpd, ends)}</wps:spPr>'
            '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>'
        )

    return graphic


def floating_pic(idx, width_pt, cmpd, geom, extra=""):
    return lambda w, h: pic_graphic(idx, w, h, width_pt, cmpd, geom, extra)


def shape(prst, width_pt, cmpd):
    def graphic(w, h):
        return (
            f'<a:graphic><a:graphicData uri="{WPS_URI}"><wps:wsp><wps:cNvSpPr/>'
            f'<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom><a:noFill/>{ln(width_pt, cmpd)}</wps:spPr>'
            '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>'
        )

    return graphic


def vml_style(idx, x_pt, y_pt, w_pt, h_pt):
    return (
        f"position:absolute;margin-left:{x_pt}pt;margin-top:{y_pt}pt;width:{w_pt}pt;height:{h_pt}pt;"
        f"z-index:{idx};mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin"
    )


CMPD = ["dbl", "thickThin", "thinThick", "tri"]

paras = []
idx = 1
for width in [3.0, 8.0]:
    runs = []
    for cmpd in CMPD:
        runs.append(inline_pic(idx, 80, 50, width, cmpd))
        idx += 1
    paras.append(f'<w:p><w:pPr><w:spacing w:after="240"/></w:pPr>{"".join(runs)}</w:p>')

shapes = []


def add(x, y, w, h, graphic):
    global idx
    shapes.append(anchor(idx, x, y, w, h, graphic))
    idx += 1


add(0, 150, 90, 60, floating_pic(idx, 8.0, "thinThick", "rect"))
add(130, 150, 110, 60, floating_pic(idx, 8.0, "tri", "ellipse"))
add(280, 150, 90, 60, floating_pic(idx, 3.0, "thickThin", "rect"))

add(0, 250, 200, 0, connector("straightConnector1", 8.0, "thickThin"))
add(240, 250, 200, 0, connector("straightConnector1", 8.0, "thickThin", flip_h=True))
add(0, 285, 200, 0, connector("straightConnector1", 8.0, "thinThick"))
add(240, 285, 200, 0, connector("straightConnector1", 3.0, "thickThin"))
add(0, 320, 200, 0, connector("line", 8.0, "dbl"))
add(240, 320, 200, 0, connector("line", 8.0, "tri"))
add(0, 355, 0, 80, connector("straightConnector1", 8.0, "thickThin"))
add(40, 355, 0, 80, connector("straightConnector1", 8.0, "thickThin", flip_v=True))
add(90, 355, 110, 80, connector("straightConnector1", 8.0, "thickThin"))
add(240, 355, 110, 80, connector("straightConnector1", 8.0, "thickThin", flip_h=True))

add(10, 470, 190, 0, connector("straightConnector1", 8.0, "thickThin", head="triangle", tail="arrow"))
add(250, 470, 190, 0, connector("straightConnector1", 8.0, "tri", head="stealth", tail="oval"))
add(10, 505, 190, 0, connector("straightConnector1", 3.0, "dbl", head="triangle", tail="triangle"))
add(250, 505, 190, 0, connector("straightConnector1", 8.0, "thinThick", tail="diamond"))

add(0, 540, 200, 70, connector("bentConnector3", 8.0, "thickThin"))
add(240, 540, 200, 70, connector("bentConnector3", 8.0, "tri"))
add(0, 630, 90, 80, connector("arc", 8.0, "dbl"))

shapes.append(
    f'<w:r><w:pict><v:shape id="vline{idx}" o:spid="_x0000_s{1024 + idx}" o:spt="32" coordsize="21600,21600" '
    f'path="m,l21600,21600e" filled="f" style="{vml_style(idx, 120, 650, 180, 0)}" '
    f'strokecolor="#{COLOR.lower()}" strokeweight="8pt"><v:stroke linestyle="thickThin"/></v:shape></w:pict></w:r>'
)
idx += 1
shapes.append(
    f'<w:r><w:pict><v:shape id="vpic{idx}" o:spid="_x0000_s{1024 + idx}" o:spt="75" coordsize="21600,21600" '
    f'path="m,l,21600r21600,l21600,xe" style="{vml_style(idx, 340, 630, 90, 60)}" stroked="t" '
    f'strokecolor="#{COLOR.lower()}" strokeweight="8pt"><v:stroke linestyle="thinThin"/>'
    '<v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r>'
)
idx += 1

paras.append(f'<w:p>{"".join(shapes)}</w:p>')

shapes = []
add(0, 0, 90, 80, connector("arc", 8.0, "thickThin"))
add(130, 0, 110, 80, connector("straightConnector1", 8.0, "thickThin", flip_v=True))
add(280, 0, 110, 80, connector("straightConnector1", 8.0, "thickThin", flip_h=True, flip_v=True))
add(0, 120, 200, 70, connector("curvedConnector3", 8.0, "thickThin"))
add(260, 120, 30, 80, shape("leftBracket", 8.0, "thickThin"))
add(340, 120, 40, 80, shape("rightBrace", 8.0, "thickThin"))
THREE_D = [
    "<a:sp3d><a:bevelT w=\"25400\" h=\"19050\"/></a:sp3d>",
    "<a:sp3d/>",
    "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"twoPt\" dir=\"t\"/></a:scene3d>",
    "<a:effectLst><a:outerShdw blurRad=\"50800\" dist=\"38100\" dir=\"2700000\" algn=\"tl\" rotWithShape=\"0\">"
    "<a:srgbClr val=\"000000\"><a:alpha val=\"40000\"/></a:srgbClr></a:outerShdw></a:effectLst>",
]
SCENE = "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"twoPt\" dir=\"t\"/></a:scene3d>"
THREE_D += [
    SCENE + "<a:sp3d><a:bevelT w=\"25400\" h=\"19050\"/></a:sp3d>",
    SCENE + "<a:sp3d/>",
    "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"twoPt\" dir=\"t\">"
    "<a:rot lat=\"0\" lon=\"0\" rev=\"7200000\"/></a:lightRig></a:scene3d>",
    "<a:sp3d contourW=\"7620\"><a:contourClr><a:srgbClr val=\"333333\"/></a:contourClr></a:sp3d>",
]
for i, extra in enumerate(THREE_D):
    add((i % 4) * 115, 250 + (i // 4) * 100, 90, 60, floating_pic(idx, 6.0, "sng", "rect", extra))
paras.append(f'<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{"".join(shapes)}</w:p>')

document = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
    + "".join(paras)
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1418" w:header="708" w:footer="708" w:gutter="0"/>'
    "</w:sectPr></w:body></w:document>"
)

styles = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="{W_NS}"><w:docDefaults>'
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults></w:styles>"
)

content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="png" ContentType="image/png"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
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
    f'<Relationship Id="rIdImg" Type="{rel}/image" Target="media/image1.png"/></Relationships>'
)

out = pathlib.Path(__file__).parent / "input.docx"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", package_rels)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", document_rels)
    z.writestr("word/styles.xml", styles)
    z.writestr("word/media/image1.png", png(64, 40, (0xFF, 0xE6, 0x99)))
print(f"wrote {out}")
