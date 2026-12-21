"""Regenerate src/docx/word_cmyk_grid.bin, Word's CMYK -> RGB for JPEG pictures.

    python3 tools/cmyk_grid_probe.py build DIR      # DIR/grid0..2.docx
    python3 tools/word_export.py --preset online --out DIR/out DIR/grid*.docx
    python3 tools/cmyk_grid_probe.py read DIR       # DIR/word_cmyk_grid.bin

Each document holds one CMYK JPEG of 16 px flat patches (ink levels 0, 32, ...,
224, 255 per channel; three K levels per document) at 150 ppi, under the
export's 192 ppi resampling, so Word's re-encoded picture keeps one pixel per
source pixel. The patch centres are read back from the PDF's image XObject.
Word ignores the JPEG's ICC profile for the picture itself, so none is
embedded. Needs Pillow, python-docx and mutool.
"""

import glob
import os
import re
import subprocess
import sys
import zipfile

from PIL import Image

LEVELS = [0, 32, 64, 96, 128, 160, 192, 224, 255]
PATCH = 16
COLS = 27


def patches(part):
    ks = LEVELS[part * 3 : part * 3 + 3]
    return [(c, m, y, k) for k in ks for c in LEVELS for m in LEVELS for y in LEVELS]


def build(out):
    from docx import Document
    from docx.shared import Cm, Inches

    os.makedirs(out, exist_ok=True)
    for part in range(3):
        cells = patches(part)
        im = Image.new("CMYK", (COLS * PATCH, len(cells) // COLS * PATCH))
        for i, p in enumerate(cells):
            x, y = (i % COLS) * PATCH, (i // COLS) * PATCH
            im.paste(p, (x, y, x + PATCH, y + PATCH))
        jpg = os.path.join(out, f"grid{part}.jpg")
        im.save(jpg, quality=100, subsampling=0)
        # python-docx rejects CMYK JPEGs: insert a placeholder, then swap the bytes.
        placeholder = os.path.join(out, "placeholder.jpg")
        Image.new("RGB", im.size, "white").save(placeholder)
        doc = Document()
        doc.sections[0].top_margin = doc.sections[0].bottom_margin = Cm(1)
        doc.add_picture(placeholder, height=Inches(im.size[1] / 150))
        tmp = os.path.join(out, "tmp.docx")
        doc.save(tmp)
        with zipfile.ZipFile(tmp) as zi, zipfile.ZipFile(
            os.path.join(out, f"grid{part}.docx"), "w", zipfile.ZIP_DEFLATED
        ) as zo:
            for item in zi.infolist():
                data = zi.read(item.filename)
                if item.filename.startswith("word/media/"):
                    data = open(jpg, "rb").read()
                zo.writestr(item, data)
        os.remove(tmp)


def read(out):
    rgb = {}
    for part in range(3):
        pdf = os.path.abspath(os.path.join(out, "out", f"grid{part}.pdf"))
        info = subprocess.run(["mutool", "info", "-I", pdf, "1"], capture_output=True, text=True).stdout
        obj = re.search(r"\((\d+) 0 R\)\s*$", next(l for l in info.splitlines() if "DCT" in l)).group(1)
        dest = os.path.join(out, f"x{part}")
        os.makedirs(dest, exist_ok=True)
        subprocess.run(["mutool", "extract", "-r", pdf, obj], cwd=dest, capture_output=True, check=True)
        im = Image.open(glob.glob(os.path.join(dest, "image-*"))[0]).convert("RGB")
        for i, p in enumerate(patches(part)):
            x, y = (i % COLS) * PATCH, (i // COLS) * PATCH
            rgb[p] = im.getpixel((x + PATCH // 2, y + PATCH // 2))
    order = [(c, m, y, k) for c in LEVELS for m in LEVELS for y in LEVELS for k in LEVELS]
    with open(os.path.join(out, "word_cmyk_grid.bin"), "wb") as f:
        f.write(bytes(v for p in order for v in rgb[p]))


if __name__ == "__main__":
    {"build": build, "read": read}[sys.argv[1]](sys.argv[2])
