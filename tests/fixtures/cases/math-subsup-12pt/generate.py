"""sSubSup at 12 pt: sub and superscript after 𝑥, 𝑒 and 1, m:nor scripts, a
box superscript (𝑦²), text after the scripts, display math; row H sizes its
math runs 12pt by w:sz (in the 24pt document that differs from the style,
which Word lays out without ssty glyphs).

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
def nr(t):
    return f'<m:r><m:rPr><m:nor/></m:rPr><m:t xml:space="preserve">{t}</m:t></m:r>'
def rs(t, sz):
    return f'<m:r><w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:sz w:val="{sz}"/></w:rPr><m:t xml:space="preserve">{t}</m:t></m:r>'
L = [
    ['A ', omath(subsup(r('x'), r('i'), r('2')))],
    ['B ', omath(subsup(r('e'), r('i'), r('x')))],
    ['C ', omath(subsup(r('e'), nr('max'), nr('max')))],
    ['D ', omath(subsup(r('1'), r('i'), r('2')))],
    ['E ', omath(subsup(r('x'), r('i'), sup(r('y'), r('2'))))],
    ['F ', omath(sup(r('y'), r('2')))],
    ['G ', omath(subsup(r('x'), r('i'), r('2')) + r('+1'))],
    ['H ', omath(subsup(rs('x', 24), rs('i', 24), rs('2', 24)))],
    [para(subsup(r('x'), r('i'), r('2')))],
]
build(out, L, size=12)
