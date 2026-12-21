"""Generate shape-outline-compound: a:ln cmpd and VML v:stroke linestyle

Word draws a compound outline as parallel lines splitting the outline width;
this probes every compound type at two widths, as DrawingML text boxes
(a:ln cmpd) and as VML text boxes (v:stroke linestyle), on a light fill so the
gaps show what lies under them.

Tests:
- a:ln cmpd dbl, thickThin, thinThick, tri at 3pt and 8pt on rect text boxes
- the same at 8pt on an ellipse and a roundRect (curved outlines)
- v:stroke linestyle thinThin, thickThin, thinThick, thickBetweenThin at 3pt
  and 8pt on v:rect text boxes
"""

import pathlib
import zipfile

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = (
    f'xmlns:w="{W_NS}" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)
WPS_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
EMU = 12700

CMPD = ["dbl", "thickThin", "thinThick", "tri"]
VML = ["thinThin", "thickThin", "thinThick", "thickBetweenThin"]


def label_xml(label):
    return (
        f'<w:txbxContent><w:p><w:r><w:rPr><w:sz w:val="16"/></w:rPr>'
        f'<w:t xml:space="preserve">{label}</w:t></w:r></w:p></w:txbxContent>'
    )


def wsp(w, h, cmpd, width_pt, label, geom):
    return (
        f'<a:graphic><a:graphicData uri="{WPS_URI}"><wps:wsp><wps:cNvSpPr txBox="1"/>'
        f'<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="FFE699"/></a:solidFill>'
        f'<a:ln w="{int(width_pt * EMU)}" cmpd="{cmpd}"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>'
        f'<a:miter lim="800000"/></a:ln></wps:spPr>'
        f'<wps:txbx>{label_xml(label)}</wps:txbx>'
        f'<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
        f'anchor="ctr" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>'
    )


def anchored(idx, x_pt, y_pt, w_pt, h_pt, cmpd, width_pt, geom="rect"):
    w, h = int(w_pt * EMU), int(h_pt * EMU)
    return (
        f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
        f'relativeHeight="{idx}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin"><wp:posOffset>{int(x_pt * EMU)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="margin"><wp:posOffset>{int(y_pt * EMU)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{w}" cy="{h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{idx}" name="Shape {idx}"/><wp:cNvGraphicFramePr/>'
        f'{wsp(w, h, cmpd, width_pt, f"{geom} {cmpd} {width_pt:g}pt", geom)}</wp:anchor></w:drawing></w:r>'
    )


def vml_rect(idx, x_pt, y_pt, w_pt, h_pt, linestyle, width_pt):
    style = (
        f"position:absolute;margin-left:{x_pt}pt;margin-top:{y_pt}pt;width:{w_pt}pt;height:{h_pt}pt;"
        f"z-index:{idx};mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin"
    )
    return (
        f'<w:r><w:pict><v:rect id="vml{idx}" o:spid="_x0000_s{1024 + idx}" style="{style}" '
        f'fillcolor="#ffe699" strokecolor="#1f3864" strokeweight="{width_pt:g}pt">'
        f'<v:stroke linestyle="{linestyle}"/>'
        f'<v:textbox>{label_xml(f"VML {linestyle} {width_pt:g}pt")}</v:textbox>'
        f'</v:rect></w:pict></w:r>'
    )


shapes = []
idx = 1
for row, width in enumerate([3.0, 8.0]):
    for col, cmpd in enumerate(CMPD):
        shapes.append(anchored(idx, col * 120, row * 70, 100, 50, cmpd, width))
        idx += 1
shapes.append(anchored(idx, 0, 140, 140, 70, "tri", 8.0, "ellipse"))
idx += 1
shapes.append(anchored(idx, 170, 140, 140, 70, "thickThin", 8.0, "roundRect"))
idx += 1
for row, width in enumerate([3.0, 8.0]):
    for col, ls in enumerate(VML):
        shapes.append(vml_rect(idx, col * 120, 250 + row * 70, 100, 50, ls, width))
        idx += 1

body = f'<w:p>{"".join(shapes)}</w:p>'

document = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
    + body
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
    f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/></Relationships>'
)

out = pathlib.Path(__file__).parent / "input.docx"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", package_rels)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", document_rels)
    z.writestr("word/styles.xml", styles)
print(f"wrote {out}")
