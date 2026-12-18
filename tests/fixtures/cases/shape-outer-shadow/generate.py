"""Generate shape-outer-shadow: DrawingML shapes with an a:outerShdw

One A4 page, Arial 10pt. Text boxes at page offsets, wrapNone, filled FFF2CC with
a black 0.75pt outline unless noted:

1. rect, 6pt at 135 deg (down-left), black 40%, no blur
2. roundRect, the same shadow
3. rect, 3pt at 90 deg (down), blurRad 4pt, black 35%
4. rect, no offset, blurRad 10pt, black 50%
5. rect without fill (outline and text only), 6pt at 45 deg, black 40%
6. ellipse, 4pt at 45 deg, red, no blur
7. rect in the header, 4pt at 45 deg, black 50%, no blur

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
    'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="wp14"'
)
SECT = ('<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>")


def emu(pt):
    return int(round(pt * EMU))


def shape(n, x, y, w, h, shadow, prst="rect", fill="FFF2CC"):
    dist, deg, blur, color, alpha = shadow
    alpha_xml = f'<a:alpha val="{int(alpha * 1000)}"/>' if alpha < 100 else ""
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{n}" '
        'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{emu(x)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{emu(y)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{emu(w)}" cy="{emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{n}" name="Shape {n}"/><wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
        f'<a:effectLst><a:outerShdw blurRad="{emu(blur)}" dist="{emu(dist)}" dir="{deg * 60000}" algn="ctr" '
        f'rotWithShape="0"><a:srgbClr val="{color}">{alpha_xml}</a:srgbClr></a:outerShdw></a:effectLst></wps:spPr>'
        f'<wps:txbx><w:txbxContent><w:p><w:r><w:t>Box {n}</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
        '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
        'anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def para(runs):
    return f'<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>{runs}</w:p>'


anchors = "".join([
    shape(1, 80, 120, 150, 80, (6, 135, 0, "000000", 40)),
    shape(2, 320, 120, 150, 80, (6, 135, 0, "000000", 40), prst="roundRect"),
    shape(3, 80, 280, 150, 80, (3, 90, 4, "000000", 35)),
    shape(4, 320, 280, 150, 80, (0, 0, 10, "000000", 50)),
    shape(5, 80, 440, 150, 80, (6, 45, 0, "000000", 40), fill=None),
    shape(6, 320, 440, 150, 80, (4, 45, 0, "FF0000", 100), prst="ellipse"),
])
body = [para(anchors + "<w:r><w:t>Outer shadows</w:t></w:r>")]
document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
            + "".join(body) + SECT + "</w:body></w:document>")
header = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>'
          + para(shape(7, 80, 600, 150, 80, (4, 45, 0, "000000", 50)) + "<w:r><w:t>Header</w:t></w:r>")
          + "</w:hdr>")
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
