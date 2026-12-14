"""Where a structure's size comes from: 9pt runs with and without a 9pt
m:ctrlPr, with a Cambria Math rFonts, and 12pt runs under a 9pt ctrlPr.
Sized like its runs (Word's own markup) a structure lays out as usual.

Reference: Word's online export (tools/word_export.py).
usage: python3 generate.py [output.docx]
"""
import sys
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.oxml import parse_xml
MNS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

def r(t, sty=None):
    s = f'<m:rPr><m:sty m:val="{sty}"/></m:rPr>' if sty else ''
    return f'<m:r>{s}<m:t xml:space="preserve">{t.replace("&","&amp;").replace("<","&lt;")}</m:t></m:r>'
def f(n, d, typ=None):
    p = f'<m:fPr><m:type m:val="{typ}"/></m:fPr>' if typ else ''
    return f'<m:f>{p}<m:num>{n}</m:num><m:den>{d}</m:den></m:f>'
def sup(b, s): return f'<m:sSup><m:e>{b}</m:e><m:sup>{s}</m:sup></m:sSup>'
def sub(b, s): return f'<m:sSub><m:e>{b}</m:e><m:sub>{s}</m:sub></m:sSub>'
def subsup(b, s, p): return f'<m:sSubSup><m:e>{b}</m:e><m:sub>{s}</m:sub><m:sup>{p}</m:sup></m:sSubSup>'
def rad(e, deg=None):
    if deg is None:
        return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{e}</m:e></m:rad>'
    return f'<m:rad><m:deg>{deg}</m:deg><m:e>{e}</m:e></m:rad>'
def nary(ch, lo, hi, e, loc=None):
    l = f'<m:limLoc m:val="{loc}"/>' if loc else ''
    return f'<m:nary><m:naryPr><m:chr m:val="{ch}"/>{l}</m:naryPr><m:sub>{lo}</m:sub><m:sup>{hi}</m:sup><m:e>{e}</m:e></m:nary>'
def d(e, beg=None, end=None):
    p = ''.join(x for x in (f'<m:begChr m:val="{beg}"/>' if beg else '', f'<m:endChr m:val="{end}"/>' if end else ''))
    return f'<m:d>{"<m:dPr>"+p+"</m:dPr>" if p else ""}<m:e>{e}</m:e></m:d>'
def func(name, e): return f'<m:func><m:fName>{r(name, "p")}</m:fName><m:e>{e}</m:e></m:func>'
def omath(x): return f'<m:oMath {MNS}>{x}</m:oMath>'
def para(x): return f'<m:oMathPara {MNS}><m:oMath>{x}</m:oMath></m:oMathPara>'

def build(path, items, size=12, font='Calibri', line=1.0, after=0):
    doc = Document()
    st = doc.styles['Normal']
    st.font.name = font; st.font.size = Pt(size)
    st.paragraph_format.space_after = Pt(after); st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.line_spacing = line
    for it in items:
        p = doc.add_paragraph()
        for part in it:
            if part.startswith('<m:'):
                p._p.append(parse_xml(part))
            else:
                p.add_run(part)
    doc.save(path)


out = sys.argv[1] if len(sys.argv) > 1 else str(Path(__file__).with_name('input.docx'))
WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def rpr(sz, font):
    f = '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>' if font else ''
    s = f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>' if sz else ''
    return f'<w:rPr>{f}{s}</w:rPr>' if (f or s) else ''
def rs(t, sz, font):
    return f'<m:r>{rpr(sz, font)}<m:t xml:space="preserve">{t}</m:t></m:r>'
def ctrl(sz, font):
    p = rpr(sz, font)
    return f'<m:ctrlPr>{p}</m:ctrlPr>' if p else ''
def zone(rsz, csz, font):
    R = lambda t: rs(t, rsz, font)
    c = ctrl(csz, font)
    ss = f'<m:sSubSup><m:sSubSupPr>{c}</m:sSubSupPr><m:e>{R("x")}</m:e><m:sub>{R("i")}</m:sub><m:sup>{R("2")}</m:sup></m:sSubSup>' if c else subsup(R('x'), R('i'), R('2'))
    sp = f'<m:sSup><m:sSupPr>{c}</m:sSupPr><m:e>{R("x")}</m:e><m:sup>{R("y")}</m:sup></m:sSup>' if c else sup(R('x'), R('y'))
    return ss + R(' ') + sp
def row(label, rsz, csz, font):
    return f'<w:p {WNS} {MNS}><w:r><w:t xml:space="preserve">{label} </w:t></w:r><m:oMath>{zone(rsz, csz, font)}</m:oMath></w:p>'
# Which property makes Word lay 9pt math runs out with the style's script
# shifts and no ssty (mp33_runsize)? The structures' m:ctrlPr, or the runs' font?
P = [
    row('A', 18, None, False),  # as mp33 row B
    row('B', 18, 18, False),    # ctrlPr sized like the runs
    row('C', 18, None, True),   # runs in Cambria Math, no ctrlPr
    row('D', 18, 18, True),     # Word's own markup
    row('E', None, 18, False),  # only the structures sized
]
doc = Document()
st = doc.styles['Normal']; st.font.name = 'Calibri'; st.font.size = Pt(12)
st.paragraph_format.space_after = Pt(0); st.paragraph_format.space_before = Pt(0)
body = doc.element.body
for p in P:
    body.insert(len(body) - 1, parse_xml(p))
doc.save(out)
