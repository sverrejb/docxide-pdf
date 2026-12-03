"""Generate wrap-earlier-float-square: square-wrapped floats from different paragraphs wrap together

Supplements wrap-earlier-float-zone with wrapSquare and running text. Page 1: a tall picture at
the left; a small icon anchored a few paragraphs lower at the right edge, in an empty paragraph;
then body text that runs between both, then below the icon beside the picture only. Page 2: the
mirror image (picture right, icon left).
"""
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "wrap-earlier-float-zone"))
from generate import page_break, para, png, run, wrap_through_picture, write_docx  # noqa: E402

TEXT = (
    "Word lays each line out beside every float that still reaches it, whichever paragraph anchored "
    "the float. This sentence keeps going so that the paragraph runs past the small icon and then "
    "continues beside the tall picture alone, before it finally reaches the full column width. "
)


def square_picture(*args):
    xml = wrap_through_picture(*args)
    return re.sub(r"<wp:wrapThrough.*?</wp:wrapThrough>", '<wp:wrapSquare wrapText="bothSides"/>', xml)


def page(title, ids, photo_x, icon_x):
    out = para(run(title, bold=True))
    out += para(square_picture(ids[0], "rIdPhoto", photo_x, 0.3, 9, 9))
    out += para() * 3
    out += para(square_picture(ids[1], "rIdIcon", icon_x, 0.1, 2.5, 2.5))
    out += para(run(TEXT * 3)) + para(run(TEXT * 2))
    return out


if __name__ == "__main__":
    body = page("Page 1: picture left, icon right", (1, 2), 0, 14.5) + page_break()
    body += page("Page 2: picture right, icon left", (3, 4), 8, 0)
    images = [("rIdPhoto", png(220, 220, (150, 150, 150))), ("rIdIcon", png(40, 40, (60, 120, 200)))]
    write_docx(Path(__file__).resolve().parent / "input.docx", body, images)
