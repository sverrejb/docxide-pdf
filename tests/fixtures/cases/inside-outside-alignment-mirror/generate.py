"""Generate inside-outside-alignment-{mirror,plain,start}: inside/outside on odd and even sheets

Word resolves wp:align inside/outside and w:framePr xAlign inside/outside per
page by the page's place in the document (its sheet), not the number it shows:
inside is left and outside right on odd sheets, the other way round on even
ones. Each page holds the same objects:

- A: 72pt picture, wrapSquare, margin-relative, outside;
- B: text box, wrapNone, page-relative, inside;
- C: 50pt picture, wrapSquare, column-relative, inside;
- D: shaded frame, margin-relative, xAlign outside;
- E: shaded frame, page-relative, xAlign inside;
- F: a 30pt picture in a table cell, column-relative, outside;

then text that wraps around A. C sits below the table: an inline table
overlapping a wrapping float centres in the room beside it, which is not what
this tests. The footer prints the page number and holds G, a text box,
wrapNone, margin-relative, outside. Section 1 has sheets 1-4; section 2
restarts numbering at 10, so sheet 5 shows an even number yet keeps its odd
sheet's sides. Margins are 72pt on both sides so mirrored margins do not move
the text area.

- mirror: w:mirrorMargins; Word inserts a blank sheet 5 so that page 10 lands
  on even sheet 6.
- plain: no mirror margins; sheet 5 shows 10.
- start: no mirror margins, section 1 numbered from 2 and section 2 from 11.

Run with variant names to rebuild only those.
"""
import pathlib, struct, sys, zipfile, zlib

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


def anchor(w, h, h_from, align, y, wrap, uri, graphic, v_from="page", in_cell=False):
    i = next(ids)
    v_pos = (f'<wp:positionV relativeFrom="{v_from}"><wp:posOffset>{emu(y)}</wp:posOffset></wp:positionV>')
    return ('<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
            f'relativeHeight="{i}" behindDoc="0" locked="0" layoutInCell="{int(in_cell)}" allowOverlap="1">'
            '<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="{h_from}"><wp:align>{align}</wp:align></wp:positionH>{v_pos}'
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


def textbox(w, h, h_from, align, y, label):
    g = ('<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
         f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
         '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F4B183"/></a:solidFill>'
         '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>'
         f'<wps:txbx><w:txbxContent><w:p>{run(label)}</w:p></w:txbxContent></wps:txbx>'
         '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
         'anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp>')
    return anchor(w, h, h_from, align, y, "<wp:wrapNone/>", WPS_URI, g)


SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'


def frame(h_anchor, x_align, y_twips, label):
    return ('<w:p><w:pPr><w:framePr w:w="2400" w:hSpace="180" w:wrap="around" '
            f'w:vAnchor="page" w:hAnchor="{h_anchor}" w:xAlign="{x_align}" w:y="{y_twips}"/>'
            '<w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="000000"/>'
            '<w:left w:val="single" w:sz="8" w:space="4" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="8" w:space="1" w:color="000000"/>'
            '<w:right w:val="single" w:sz="8" w:space="4" w:color="000000"/></w:pBdr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="C5E0B4"/></w:pPr>'
            f'{run(label)}</w:p>')


def cell_table():
    pic_run = picture(30, 30, "column", "outside", 0, "<wp:wrapNone/>", v_from="paragraph", in_cell=True)
    tc = lambda content: ('<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>'
                          f'<w:p>{content}</w:p><w:p/></w:tc>')
    borders = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                      for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    return ('<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:jc w:val="center"/>'
            f'<w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>'
            f'<w:tr>{tc(pic_run + run("F: cell outside"))}{tc(run("second cell"))}</w:tr></w:tbl>')


FILL = ("Body text runs beside the floating pictures so the wrap shows which side each one took. "
        "The quick brown fox jumps over the lazy dog near the river bank. ")


def page(label, last=False, sect=""):
    anchors = (picture(72, 72, "margin", "outside", 100, SQUARE)
               + textbox(130, 40, "page", "inside", 190, "B: page inside")
               + picture(50, 50, "column", "inside", 300, SQUARE))
    body = (f'<w:p>{run(label + " A outside margin, B inside page, C inside column.")}{anchors}</w:p>'
            + "".join(f"<w:p>{run(FILL * 2)}</w:p>" for _ in range(3))
            + frame("margin", "outside", 7600, "D: frame outside margin")
            + frame("page", "inside", 8800, "E: frame inside page")
            + cell_table())
    brk = "" if last else '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    if sect:
        body += f"<w:p><w:pPr>{sect}</w:pPr></w:p>"
    elif not last:
        body += brk
    return body


def sect_pr(start=None):
    pg = f'<w:pgNumType w:start="{start}"/>' if start else ""
    return ('<w:sectPr><w:footerReference w:type="default" r:id="rIdFtr"/><w:type w:val="nextPage"/>'
            '<w:pgSz w:w="12240" w:h="15840"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" '
            f'w:footer="720" w:gutter="0"/>{pg}</w:sectPr>')


def build(name, mirror, starts=(None, 10)):
    out = here.parent / name
    out.mkdir(exist_ok=True)
    body = "".join(page(f"Section 1 sheet {n}.") for n in range(1, 4))
    body += page("Section 1 sheet 4.", sect=sect_pr(starts[0]))
    body += (page(f"Section 2 sheet 5 (shows {starts[1]}).")
             + page(f"Section 2 sheet 6 (shows {starts[1] + 1}).", last=True))
    doc = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}'
           f'{sect_pr(starts[1])}</w:body></w:document>')
    footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {NS}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
              '<w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
              + textbox(110, 30, "margin", "outside", 730, "G: footer outside") + '</w:p></w:ftr>')
    styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}><w:docDefaults>'
              '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>'
              '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>')
    mm = "<w:mirrorMargins/>" if mirror else ""
    settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {NS}>{mm}<w:defaultTabStop w:val="720"/>'
                '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')
    ov = lambda p, t: f'<Override PartName="/word/{p}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{t}+xml"/>'
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
          + ov("document.xml", "document.main") + ov("styles.xml", "styles") + ov("settings.xml", "settings")
          + ov("footer1.xml", "footer") + "</Types>")
    rels = lambda items: ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                          + "".join(f'<Relationship Id="{i}" Type="{REL}/{t}" Target="{g}"/>' for i, t, g in items) + "</Relationships>")
    with zipfile.ZipFile(out / "input.docx", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels([("rId1", "officeDocument", "word/document.xml")]))
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels([
            ("rId1", "styles", "styles.xml"), ("rId2", "settings", "settings.xml"),
            ("rIdFtr", "footer", "footer1.xml"), ("rIdImg", "image", "media/sq.png")]))
        z.writestr("word/styles.xml", styles)
        z.writestr("word/settings.xml", settings)
        z.writestr("word/footer1.xml", footer)
        z.writestr("word/media/sq.png", png())
    print(f"wrote {out / 'input.docx'}")


VARIANTS = {
    "mirror": dict(mirror=True),
    "plain": dict(mirror=False),
    "start": dict(mirror=False, starts=(2, 11)),
}
for v in sys.argv[1:] or VARIANTS:
    build(f"inside-outside-alignment-{v}", **VARIANTS[v])
