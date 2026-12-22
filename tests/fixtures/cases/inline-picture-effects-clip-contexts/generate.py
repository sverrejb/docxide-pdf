"""Generate inline-picture-effects-clip-contexts: inline picture effects outside whole body paragraphs

Follow-up to inline-picture-reflection-clip, which showed that Word clips an
inline picture and its effects to its paragraph's box (top of its space
before to the foot of its own space after, full page width) in whole body
paragraphs. This probes the other places a paragraph is laid out:

Header: a picture alone in its paragraph (reflection) above a text paragraph.
Footer: a text paragraph, then a picture, a line break and a text line.
Page 1, a table:
  row 1 (at least 130pt high): a picture alone; a picture, break, text line;
        a picture with 24pt space after
  row 2 (at least 130pt high): a picture with a 20pt outer shadow straight
        down; a picture with a 10pt glow; a picture between words
  row 3 (auto height): a picture alone; a picture with a blurred shadow; a
        picture with the glow; row 4 (auto height) text only
Page 2, a 220pt text box: a picture alone above a text paragraph; a picture
        with the 20pt shadow above a text paragraph; a 70pt text box holding a
        50pt picture alone; then body paragraphs: a glow picture alone above a
        text paragraph, a blurred-shadow picture alone above one
Page 3-4, one paragraph of line-broken text lines split over the page break:
        a picture with one text line after it at the foot of page 3, and a
        picture followed by text lines on page 4.

Arial 10pt, single spacing, no space after unless stated; reflections are
full strength (stA = endA = 100%). Compat mode 15 unless an argument says
otherwise.
"""
import struct, sys, zipfile, zlib, pathlib

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"')
EMU = 12700
REFL = ('<a:reflection blurRad="0" stA="100000" endA="100000" endPos="100000" dist="0" '
        'dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>')
SHADOW = (f'<a:outerShdw blurRad="0" dist="{20 * EMU}" dir="5400000" algn="tl" rotWithShape="0">'
          '<a:srgbClr val="000000"/></a:outerShdw>')
GLOW = f'<a:glow rad="{10 * EMU}"><a:srgbClr val="00B050"/></a:glow>'
BLUR_SHADOW = (f'<a:outerShdw blurRad="{8 * EMU}" dist="{10 * EMU}" dir="5400000" algn="tl" rotWithShape="0">'
               '<a:srgbClr val="000000"/></a:outerShdw>')


def png(w, h):
    rows = b""
    for y in range(h):
        c = (200, 40, 40) if y < h // 3 else ((40, 160, 40) if y < 2 * h // 3 else (40, 40, 200))
        rows += b"\x00" + bytes(c) * w
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))


def inline(n, size=50, effect=REFL):
    cx = cy = size * EMU
    return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{n}" name="Picture {n}"/><a:graphic><a:graphicData '
            'uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst>{effect}</a:effectLst></pic:spPr></pic:pic>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


def t(s):
    return f'<w:r><w:t xml:space="preserve">{s}</w:t></w:r>'


BR = '<w:r><w:br/></w:r>'


def p(runs, before=0, after=0, brk=False, widow=True):
    pb = '<w:pageBreakBefore/>' if brk else ''
    wc = '' if widow else '<w:widowControl w:val="0"/>'
    return f'<w:p><w:pPr>{pb}{wc}<w:spacing w:before="{before * 20}" w:after="{after * 20}"/></w:pPr>{runs}</w:p>'


def cell(content, w=3000):
    return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{content}</w:tc>'


def row(cells, h=130):
    tr = f'<w:trPr><w:trHeight w:val="{h * 20}" w:hRule="atLeast"/></w:trPr>' if h else ''
    return f'<w:tr>{tr}{"".join(cells)}</w:tr>'


bd = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
             for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
table = ('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/>'
         f'<w:tblBorders>{bd}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
         '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
         + row([cell(p(inline(20))),
                cell(p(inline(21) + BR + t("Text line under the picture"))),
                cell(p(inline(22), after=24) + p(t("Next paragraph")))])
         + row([cell(p(inline(23, effect=SHADOW)) + p(t("Next paragraph"))),
                cell(p(inline(24, effect=GLOW)) + p(t("Next paragraph"))),
                cell(p(t("Before ") + inline(25, size=30) + t(" after")))])
         + row([cell(p(inline(26))), cell(p(inline(27, effect=BLUR_SHADOW))), cell(p(inline(28, effect=GLOW)))], h=0)
         + row([cell(p(t("Row below"))), cell(p(t("Row below"))), cell(p(t("Row below")))], h=0)
         + '</w:tbl>')

def textbox(n, tb_w, tb_h, content):
  return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{n}" '
           'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
           '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
           f'<wp:positionV relativeFrom="paragraph"><wp:posOffset>{20 * EMU}</wp:posOffset></wp:positionV>'
           f'<wp:extent cx="{tb_w * EMU}" cy="{tb_h * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
           '<wp:wrapNone/>' f'<wp:docPr id="{n}" name="Text Box {n}"/><a:graphic>'
           '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>'
           '<wps:cNvSpPr txBox="1"/><wps:spPr>'
           f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{tb_w * EMU}" cy="{tb_h * EMU}"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>'
           '<a:ln w="6350"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></wps:spPr>'
           '<wps:txbx><w:txbxContent>' + content + '</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" '
           'rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp>'
           '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')

split = []
for i in range(47):
    split.append(t(f"Split paragraph line {i + 1}") + BR)
split.append(inline(50) + BR)
for i in range(47, 62):
    split.append(t(f"Split paragraph line {i + 1}") + BR)
split.append(inline(51) + BR)
for i in range(62, 68):
    split.append(t(f"Split paragraph line {i + 1}") + BR)
split.append(t("Split paragraph last line"))

tb1 = textbox(40, 220, 220, p(inline(41)) + p(t("Text box paragraph after the picture"))
              + p(inline(42, effect=SHADOW), before=12) + p(t("Text box paragraph after the shadow")))
tb2 = textbox(45, 220, 70, p(inline(46)))
body = [p(t("Table cells")), table, p(t("After the table")),
        p(t("Text box") + tb1, brk=True), p(t("After the text box"), before=250),
        p(t("Short text box") + tb2), p(t("After the short text box"), before=100),
        p(inline(47, effect=GLOW)), p(t("Body paragraph after the glow picture")),
        p(inline(48, effect=BLUR_SHADOW), before=12), p(t("Body paragraph after the blurred shadow")),
        p("".join(split), brk=True, widow=False),
        p(t("Paragraph after the split paragraph"))]

header = (p(inline(60, size=40)) + p(t("Header paragraph after the picture paragraph")))
footer = (p(t("Footer paragraph before the picture")) + p(inline(61, size=30) + BR + t("Footer text line under the picture")))

compat = sys.argv[1] if len(sys.argv) > 1 else "15"
out = pathlib.Path(sys.argv[2] if len(sys.argv) > 2 else pathlib.Path(__file__).parent / "input.docx")
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>' + "".join(body)
            + '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/>'
            '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
            'w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>')
hdr = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{header}</w:hdr>'
ftr = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {NS}>{footer}</w:ftr>'
styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr>'
          '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/>'
          '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
          '</w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
          '<w:name w:val="Normal"/></w:style></w:styles>')
settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}><w:defaultTabStop w:val="720"/>'
            '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
            f'w:val="{compat}"/></w:compat></w:settings>')
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
      '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
      '</Types>')
pr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>')
dr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/>'
      f'<Relationship Id="rId2" Type="{rel}/settings" Target="settings.xml"/>'
      f'<Relationship Id="rIdH" Type="{rel}/header" Target="header1.xml"/>'
      f'<Relationship Id="rIdF" Type="{rel}/footer" Target="footer1.xml"/>'
      f'<Relationship Id="rIdImg" Type="{rel}/image" Target="media/p.png"/></Relationships>')
hfr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
       f'<Relationship Id="rIdImg" Type="{rel}/image" Target="media/p.png"/></Relationships>')
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", ct)
    z.writestr("_rels/.rels", pr)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", dr)
    z.writestr("word/header1.xml", hdr)
    z.writestr("word/footer1.xml", ftr)
    z.writestr("word/_rels/header1.xml.rels", hfr)
    z.writestr("word/_rels/footer1.xml.rels", hfr)
    z.writestr("word/styles.xml", styles)
    z.writestr("word/settings.xml", settings)
    z.writestr("word/media/p.png", png(60, 60))
print("wrote", out)
