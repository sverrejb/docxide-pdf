"""Generate inline-picture-reflection-clip: how far an inline picture's reflection reaches

Word draws an inline picture and its effects inside a full-width clip of its
paragraph's box: from the top of its own space before to the foot of its own
space after. A reflection below a picture alone on its line therefore shows
only over that spacing (and any lines below it in the same paragraph); the
next paragraph's space before is outside. Floating pictures and inline shapes
are not clipped.

Every case is a label, the picture paragraph and two following paragraphs, in
10pt Arial at single spacing. The picture is 60pt with a full-strength
reflection (stA = endA = 100%). Run with an argument to set compatibilityMode
(default 14; the online export clips the same way in 15).

1. space after 0, the next paragraph's space before 0: nothing shows
2. space after 0, the next paragraph's space before 24pt: nothing shows
3. space after 24pt: a 24pt strip
4. space before 18pt, after 6pt: a 6pt strip
5. the picture, a line break and a text line: the strip under the text line
6. the picture between words: the text line's descent
7. 1.5 lines: the extra leading below the picture
8. effectExtent b=30pt: the 30pt extent
9. a floating (square) picture: the whole reflection
10. an inline shape: the whole reflection
11. two pictures on one line: nothing shows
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
REFL = ('<a:effectLst><a:reflection blurRad="0" stA="100000" endA="100000" endPos="100000" dist="0" '
        'dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>')


def png(w, h):
    rows = b""
    for y in range(h):
        c = (200, 40, 40) if y < h // 3 else ((40, 160, 40) if y < 2 * h // 3 else (40, 40, 200))
        rows += b"\x00" + bytes(c) * w
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))


def pic(n, size=60, eb=0):
    cx = cy = size * EMU
    return (f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{REFL}</pic:spPr></pic:pic>')


def inline(n, size=60, eb=0):
    cx = cy = size * EMU
    ee = f'<wp:effectExtent l="0" t="0" r="0" b="{eb * EMU}"/>' if eb else ''
    return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>{ee}'
            f'<wp:docPr id="{n}" name="Picture {n}"/><a:graphic><a:graphicData '
            'uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' + pic(n, size)
            + '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


def floating(n, size=60):
    cx = cy = size * EMU
    return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
            f'relativeHeight="{n}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
            '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
            '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>'
            f'<wp:docPr id="{n}" name="Float {n}"/><a:graphic><a:graphicData '
            'uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' + pic(n, size)
            + '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def shape(n, size=60):
    cx = cy = size * EMU
    return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{n}" name="Shape {n}"/><a:graphic>'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>'
            f'<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C04040"/></a:solidFill>'
            f'<a:ln><a:noFill/></a:ln>{REFL}</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing></w:r>')


def t(s):
    return f'<w:r><w:t xml:space="preserve">{s}</w:t></w:r>'


def p(runs, before=0, after=0, line=None, brk=False):
    ln = f' w:line="{line}" w:lineRule="auto"' if line else ''
    pb = '<w:pageBreakBefore/>' if brk else ''
    return f'<w:p><w:pPr>{pb}<w:spacing w:before="{before * 20}" w:after="{after * 20}"{ln}/></w:pPr>{runs}</w:p>'


FOLLOW = t("Following paragraph text line one, long enough to show whether the reflection paints over it.")
CASES = [
    ("1 after 0, next before 0", lambda n: p(inline(n)), dict()),
    ("2 after 0, next before 24", lambda n: p(inline(n)), dict(before=24)),
    ("3 after 24, next before 0", lambda n: p(inline(n), after=24), dict()),
    ("4 before 18 after 6", lambda n: p(inline(n), before=18, after=6), dict()),
    ("5 picture, break, second line", lambda n: p(inline(n) + '<w:r><w:br/></w:r>' + t("Second line of the picture paragraph")), dict()),
    ("6 picture between words", lambda n: p(t("Before ") + inline(n) + t(" after the picture")), dict()),
    ("7 line 1.5, after 0", lambda n: p(inline(n), line=360), dict()),
    ("8 effectExtent b=30", lambda n: p(inline(n, eb=30)), dict()),
    ("9 floating square", lambda n: p(floating(n) + t("Anchor paragraph text beside the floating picture.")), dict()),
    ("10 inline shape", lambda n: p(shape(n)), dict()),
    ("11 two pictures on one line", lambda n: p(inline(n) + t(" ") + inline(n + 50, size=40)), dict()),
]

body = []
for i, (label, make, nxt) in enumerate(CASES):
    n = 10 + i
    body.append(p(t(f"Case {label}"), brk=(i > 0 and i % 3 == 0)))
    body.append(make(n))
    body.append(p(FOLLOW, before=nxt.get("before", 0)))
    body.append(p(t("Second following paragraph."), after=12))

compat = sys.argv[1] if len(sys.argv) > 1 else "14"
out = pathlib.Path(sys.argv[2] if len(sys.argv) > 2 else pathlib.Path(__file__).parent / "input.docx")
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>' + "".join(body)
            + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
            'w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>')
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
      '</Types>')
pr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>')
dr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/>'
      f'<Relationship Id="rId2" Type="{rel}/settings" Target="settings.xml"/>'
      f'<Relationship Id="rIdImg" Type="{rel}/image" Target="media/p.png"/></Relationships>')
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", ct)
    z.writestr("_rels/.rels", pr)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", dr)
    z.writestr("word/styles.xml", styles)
    z.writestr("word/settings.xml", settings)
    z.writestr("word/media/p.png", png(60, 60))
print("wrote", out)
