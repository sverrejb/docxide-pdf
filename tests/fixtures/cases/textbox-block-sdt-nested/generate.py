"""Generate textbox-block-sdt-nested: block wrappers inside DrawingML and VML text boxes

Supplements textbox-block-sdt. A DrawingML text box (left) holds a block-level w:sdt around a
table, a w:sdt nested in a w:sdt, and a block w:customXml; a VML text box (right) holds a block
w:sdt. The same story follows in the body (control).
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "textbox-block-sdt"))
import generate as g  # noqa: E402
from generate import block_sdt, para, run, textbox, write_docx  # noqa: E402

g.NS += ' xmlns:v="urn:schemas-microsoft-com:vml"'


def sdt(i, alias, content):
    return (
        f'<w:sdt><w:sdtPr><w:alias w:val="{alias}"/><w:tag w:val="{alias}"/><w:id w:val="{3000 + i}"/></w:sdtPr>'
        f"<w:sdtContent>{content}</w:sdtContent></w:sdt>"
    )


def cell(text):
    return f'<w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr>{para(run(text))}</w:tc>'


def table(rows):
    border = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                     for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    return (
        f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>{border}</w:tblBorders></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="1700"/><w:gridCol w:w="1700"/></w:tblGrid>'
        + "".join(f"<w:tr>{cell(a)}{cell(b)}</w:tr>" for a, b in rows)
        + "</w:tbl>"
    )


def vml_textbox(inner):
    return (
        '<w:r><w:pict><v:rect id="VmlBox" style="position:absolute;margin-left:290pt;margin-top:8pt;'
        'width:170pt;height:110pt;z-index:2" fillcolor="#FDEBD0" stroked="f">'
        f"<v:textbox><w:txbxContent>{inner}</w:txbxContent></v:textbox></v:rect></w:pict></w:r>"
    )


STORY = (
    para(run("Prices:"))
    + sdt(1, "Price table", table([("Basic", "10 EUR"), ("Premium", "25 EUR")]))
    + para(run("Nested control:"))
    + sdt(2, "Outer", sdt(3, "Inner", para(run("Inside two controls", bold=True))))
    + '<w:customXml w:uri="urn:example:fixture" w:element="note">'
    + para(run("Inside custom XML", bold=True))
    + "</w:customXml>"
)
VML_STORY = para(run("VML box:")) + block_sdt(4, "Signed by", "Jane Example")

if __name__ == "__main__":
    body = para(run("Left: DrawingML text box. Right: VML text box. Below: the same story in the body."))
    body += para(textbox(1, 0, 0.3, 8, 6.5, STORY) + vml_textbox(VML_STORY))
    body += para() * 16
    body += para(run("Same story in the body:", bold=True)) + STORY + VML_STORY
    write_docx(Path(__file__).resolve().parent / "input.docx", body)
