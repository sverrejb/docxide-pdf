"""Generate hidden-paragraph-mark-style-separator: how Word joins across a hidden paragraph mark

Supplements hidden-paragraph-mark-joins with the real use of a hidden mark, Word's style separator
(w:vanish + w:specVanish on the mark), to show which paragraph's properties the joined line takes:
A. Heading 1 (space before/after, keepNext) | Normal body text over three lines, justified.
B. Left-aligned, no indent | right-aligned with a 4 cm left indent and space after, two lines.
C. A chain: three paragraphs, the first two with a hidden mark.
D. w:vanish alone on the mark (no w:specVanish).
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "hidden-paragraph-mark-joins"))
import generate as g  # noqa: E402
from generate import para, run, write_docx  # noqa: E402

g.STYLES = g.STYLES.replace(
    "</w:styles>",
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/>'
    '<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/></w:rPr></w:style>'
    "</w:styles>",
)
SEPARATOR = "<w:rPr><w:vanish/><w:specVanish/></w:rPr>"
VANISH = "<w:rPr><w:vanish/></w:rPr>"
LONG = ("Body text that continues on the heading's line and runs on long enough to wrap "
        "over several lines, so the joined paragraph shows its alignment and indents. ")

if __name__ == "__main__":
    body = para(run("A. Heading 1 | Normal, justified"))
    body += para(run("1. Scope"), '<w:pStyle w:val="Heading1"/>' + SEPARATOR)
    body += para(run(LONG * 2), '<w:jc w:val="both"/><w:spacing w:after="240"/>')
    body += para(run("Next paragraph."))
    body += para(run("B. Left | right-aligned with 4 cm left indent"), '<w:spacing w:before="360"/>')
    body += para(run("Left part, "), SEPARATOR)
    body += para(run(LONG), '<w:jc w:val="right"/><w:ind w:left="2268"/><w:spacing w:after="240"/>')
    body += para(run("Next paragraph."))
    body += para(run("C. Chain of three"), '<w:spacing w:before="360"/>')
    body += para(run("First, "), SEPARATOR) + para(run("second, "), SEPARATOR) + para(run("third."))
    body += para(run("Next paragraph."))
    body += para(run("D. w:vanish without w:specVanish"), '<w:spacing w:before="360"/>')
    body += para(run("Before the mark, "), VANISH) + para(run("after the mark."))
    body += para(run("Next paragraph."))
    write_docx(Path(__file__).resolve().parent / "input.docx", body)
