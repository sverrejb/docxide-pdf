"""Generate inside-outside-alignment-hf: inside/outside in headers, footer tables and tblpXSpec

Follow-up to inside-outside-alignment-{mirror,plain,start}: the places where
inside/outside still resolved as on the first sheet. Four sheets, one section,
no mirror margins:

- Header: a paragraph indented 216pt with a 100x30pt wrapSquare picture,
  margin-relative, inside. On odd sheets the picture sits left, clear of the
  indented text; on even sheets it sits right and the text wraps beside it,
  so the header runs to more lines and pushes the body further down.
- Footer: a two-cell table; cell 1 holds a 30pt picture, column-relative,
  outside, wrapNone; cell 2 a text box, column-relative, inside, wrapNone.
- Body: three floating tables, vertAnchor page: T1 margin outside, T2 margin
  inside, T3 page outside (tblpXSpec), with text wrapping around them.

Section 2 starts on sheet 3 and restarts numbering at 10, so sheets 3 and 4
show 10 and 11: the sides follow the sheet, not the number shown.
"""
import pathlib, struct, zipfile, zlib

here = pathlib.Path(__file__).parent
EMU = 12700
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"')
WPS_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
PIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def png(n=32):
    rows = []
    for y in range(n):
        row = bytearray([0])
        for x in range(n):
            edge = min(x, y, n - 1 - x, n - 1 - y) < 3
            row += bytes((0, 0, 0)) if edge else bytes((90, 120, 200))
        rows.append(bytes(row))

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", n, n, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"".join(rows))) + chunk(b"IEND", b""))


ids = iter(range(1, 10000))
emu = lambda v: int(round(v * EMU))


def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def anchor(w, h, h_from, align, y, wrap, uri, graphic, v_from="paragraph", in_cell=False):
    i = next(ids)
    return ('<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
            f'relativeHeight="{i}" behindDoc="0" locked="0" layoutInCell="{int(in_cell)}" allowOverlap="1">'
            '<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="{h_from}"><wp:align>{align}</wp:align></wp:positionH>'
            f'<wp:positionV relativeFrom="{v_from}"><wp:posOffset>{emu(y)}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{emu(w)}" cy="{emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'{wrap}<wp:docPr id="{i}" name="Drawing {i}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="{uri}">{graphic}</a:graphicData></a:graphic>'
            '</wp:anchor></w:drawing></w:r>')


def picture(w, h, h_from, align, y, wrap, **kw):
    g = ('<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="sq.png"/><pic:cNvPicPr/></pic:nvPicPr>'
         '<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
         f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
         '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>')
    return anchor(w, h, h_from, align, y, wrap, PIC_URI, g, **kw)


def textbox(w, h, h_from, align, y, label, **kw):
    g = ('<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
         f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
         '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F4B183"/></a:solidFill>'
         '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>'
         f'<wps:txbx><w:txbxContent><w:p>{run(label)}</w:p></w:txbxContent></wps:txbx>'
         '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
         'anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp>')
    return anchor(w, h, h_from, align, y, "<wp:wrapNone/>", WPS_URI, g, **kw)


BORDERS = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                  for s in ("top", "left", "bottom", "right", "insideH", "insideV"))


def float_table(h_anchor, spec, y_twips, width, label, fill):
    return ('<w:tbl><w:tblPr>'
            f'<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="page" w:horzAnchor="{h_anchor}" '
            f'w:tblpXSpec="{spec}" w:tblpY="{y_twips}"/>'
            f'<w:tblW w:w="{width}" w:type="dxa"/><w:tblBorders>{BORDERS}</w:tblBorders>'
            '<w:tblLayout w:type="fixed"/></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid>'
            f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>'
            f'<w:p>{run(label)}</w:p><w:p>{run("second line")}</w:p></w:tc></w:tr></w:tbl>')


def footer_table():
    pic = picture(30, 30, "column", "outside", 0, "<wp:wrapNone/>", in_cell=True)
    tb = textbox(80, 24, "column", "inside", 0, "inside", in_cell=True)
    tc = lambda content: ('<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>'
                          f'<w:p>{content}</w:p><w:p/><w:p/></w:tc>')
    return ('<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:jc w:val="center"/>'
            f'<w:tblBorders>{BORDERS}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>'
            f'<w:tr>{tc(pic + run("F1 outside"))}{tc(tb + run("F2"))}</w:tr></w:tbl>')


HEADER_TEXT = ("Header text indented to the middle of the page wraps beside the inside picture only where "
               "that picture sits on the right, so even sheets get a taller header than odd ones and "
               "their body text starts lower down the page. ")
FILL = ("Body text runs beside the floating tables so the wrap shows which side each one took. "
        "The quick brown fox jumps over the lazy dog near the river bank. ")


def page(n, last):
    body = (f'<w:p>{run(f"Sheet {n} (shows {n if n < 3 else n + 7}): T1 margin outside, T2 margin inside, T3 page outside.")}</w:p>'
            + float_table("margin", "outside", 2730, 2880, "T1 margin outside", "C5E0B4")
            + f"<w:p>{run(FILL * 3)}</w:p>"
            + float_table("margin", "inside", 7200, 2880, "T2 margin inside", "BDD7EE")
            + f"<w:p>{run(FILL * 3)}</w:p>"
            + float_table("page", "outside", 10800, 2160, "T3 page outside", "FFE699")
            + f"<w:p>{run(FILL * 3)}</w:p>")
    if n == 2:
        body += f"<w:p><w:pPr>{sect_pr()}</w:pPr></w:p>"
    elif not last:
        body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    return body


def sect_pr(start=None):
    pg = f'<w:pgNumType w:start="{start}"/>' if start else ""
    return ('<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>'
            '<w:footerReference w:type="default" r:id="rIdFtr"/><w:type w:val="nextPage"/>'
            '<w:pgSz w:w="12240" w:h="15840"/>'
            '<w:pgMar w:top="1080" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" '
            f'w:footer="360" w:gutter="0"/>{pg}</w:sectPr>')


def build():
    body = "".join(page(n, n == 4) for n in range(1, 5))
    sect = sect_pr(10)
    doc = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}'
           f'{sect}</w:body></w:document>')
    header = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>'
              '<w:p><w:pPr><w:ind w:left="4320"/></w:pPr>'
              + picture(100, 30, "margin", "inside", 0, '<wp:wrapSquare wrapText="bothSides"/>')
              + run(HEADER_TEXT) + '</w:p></w:hdr>')
    footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {NS}>' + footer_table()
              + '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
              '<w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
    styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}><w:docDefaults>'
              '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>'
              '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>')
    settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {NS}><w:defaultTabStop w:val="720"/>'
                '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')
    ov = lambda p, t: f'<Override PartName="/word/{p}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{t}+xml"/>'
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
          + ov("document.xml", "document.main") + ov("styles.xml", "styles") + ov("settings.xml", "settings")
          + ov("header1.xml", "header") + ov("footer1.xml", "footer") + "</Types>")
    rels = lambda items: ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                          + "".join(f'<Relationship Id="{i}" Type="{REL}/{t}" Target="{g}"/>' for i, t, g in items) + "</Relationships>")
    rel_img = ("rIdImg", "image", "media/sq.png")
    with zipfile.ZipFile(here / "input.docx", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels([("rId1", "officeDocument", "word/document.xml")]))
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels([
            ("rId1", "styles", "styles.xml"), ("rId2", "settings", "settings.xml"),
            ("rIdHdr", "header", "header1.xml"), ("rIdFtr", "footer", "footer1.xml"), rel_img]))
        z.writestr("word/_rels/header1.xml.rels", rels([rel_img]))
        z.writestr("word/_rels/footer1.xml.rels", rels([rel_img]))
        z.writestr("word/styles.xml", styles)
        z.writestr("word/settings.xml", settings)
        z.writestr("word/header1.xml", header)
        z.writestr("word/footer1.xml", footer)
        z.writestr("word/media/sq.png", png())
    print(f"wrote {here / 'input.docx'}")


build()
