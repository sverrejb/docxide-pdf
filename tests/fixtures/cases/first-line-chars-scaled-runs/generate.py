"""Generate first-line-chars-scaled-runs: what one character of firstLineChars is

A firstLineChars / hangingChars indent counts characters of the first run.
Each paragraph varies that run's character scale (w:w), its fit-text width
(w:fitText, a fresh id per paragraph) and letter spacing, with a label
followed by a bar so both the indent and the label's width can be measured.
"tokyo" and "phone saved" copy tokyo_housing_market_questionnaire's labels
as Word saved them (multi-run regions, w:w and w:spacing from the fit).

One page per section grid: lines, none, linesAndChars (charSpace 4096).
"""

import pathlib
import zipfile

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
FONT = '<w:rFonts w:ascii="MS Mincho" w:eastAsia="MS Mincho" w:hAnsi="MS Mincho" w:hint="eastAsia"/>'

GRIDS = [
    '<w:docGrid w:type="lines" w:linePitch="360"/>',
    "",
    '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="4096"/>',
]

# (label, ind attributes, run properties of the label runs, label text); FIT
# stands for a w:fitText with a fresh id, and a list of texts is one run each,
# the last with the extra properties after "|".
LABEL = "Ｅ-ｍａｉｌ"
PHONE = "電話番号"
LONG = "長い段落の折り返し確認用の文章です。" * 3
FL = 'w:firstLineChars="1000"'
FL2 = 'w:firstLineChars="2000"'
HANG = 'w:leftChars="1000" w:hangingChars="500"'
VARIANTS = [
    ("plain", FL, "", LABEL),
    ("w99", FL, '<w:w w:val="99"/>', LABEL),
    ("w50", FL, '<w:w w:val="50"/>', LABEL),
    ("w200", FL, '<w:w w:val="200"/>', LABEL),
    ("w95", FL2, '<w:w w:val="95"/>', LABEL),
    ("w67", FL2, '<w:w w:val="67"/>', LABEL),
    ("w33", FL2, '<w:w w:val="33"/>', LABEL),
    ("sp40", FL, '<w:spacing w:val="40"/>', LABEL),
    ("sp-40", FL, '<w:spacing w:val="-40"/>', LABEL),
    ("w50 sp40", FL, '<w:spacing w:val="40"/><w:w w:val="50"/>', LABEL),
    ("w99 sp40", FL2, '<w:spacing w:val="40"/><w:w w:val="99"/>', LABEL),
    ("w99 twips", 'w:firstLine="2000"', '<w:w w:val="99"/>', LABEL),
    ("tokyo", FL, '<w:w w:val="99"/>FIT1199', ["Ｅ", "-", "ｍａｉ", 'ｌ|<w:spacing w:val="3"/>']),
    ("fit1199", FL, "FIT1199", LABEL),
    ("fit1100", FL2, "FIT1100", LABEL),
    ("fit1800", FL, "FIT1800", LABEL),
    ("sp0 fit1200", FL, "FIT1200", PHONE),
    ("phone saved", FL, "FIT1200", ['電話番|<w:spacing w:val="53"/>', "号"]),
    ("w50 hang", HANG, '<w:w w:val="50"/>', LONG),
    ("w200 hang", HANG, '<w:w w:val="200"/>', LONG),
    ("sp40 hang", HANG, '<w:spacing w:val="40"/>', LONG),
]


FIT_IDS = iter(range(100, 1000))


def rpr(extra, fit=""):
    return f'<w:rPr>{FONT}{extra}<w:kern w:val="0"/><w:sz w:val="22"/><w:szCs w:val="22"/>{fit}</w:rPr>'


def para(n, ind, extra, text, sect=""):
    fit = ""
    if "FIT" in extra:
        extra, width = extra.split("FIT")
        fit = f'<w:fitText w:val="{width}" w:id="{next(FIT_IDS)}"/>'
    parts = [text] if isinstance(text, str) else text
    runs = ""
    for part in parts:
        part, _, own = part.partition("|")
        # w:spacing must come before w:w and w:fitText in w:rPr.
        props = own + extra if own else extra
        runs += f'<w:r>{rpr(props, fit)}<w:t xml:space="preserve">{part}</w:t></w:r>'
    runs += f'<w:r>{rpr("")}<w:t>｜{n}</w:t></w:r>'
    ppr = f'<w:pPr><w:spacing w:before="0" w:after="0"/><w:ind {ind}/>{sect}</w:pPr>'
    return f"<w:p>{ppr}{runs}</w:p>"


def sect_pr(grid):
    return (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" '
        f'w:bottom="1304" w:left="1418" w:header="851" w:footer="992" w:gutter="0"/>{grid}</w:sectPr>'
    )


body = []
for s, grid in enumerate(GRIDS):
    for n, (label, ind, extra, text) in enumerate(VARIANTS):
        last = n == len(VARIANTS) - 1 and s < len(GRIDS) - 1
        body.append(para(n + 1, ind, extra, text, sect_pr(grid) if last else ""))

document = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>'
    + "".join(body) + sect_pr(GRIDS[-1]) + "</w:body></w:document>"
)
styles = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}><w:docDefaults>'
    f'<w:rPrDefault><w:rPr>{FONT}<w:kern w:val="2"/>'
    '<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:jc w:val="both"/></w:pPr></w:pPrDefault>'
    '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
    "</w:styles>"
)
settings = (
    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {NS}><w:defaultTabStop w:val="840"/>'
    '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
    "</w:settings>"
)
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    "</Types>"
)
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
package_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>'
)
document_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/>'
    f'<Relationship Id="rId2" Type="{rel}/settings" Target="settings.xml"/></Relationships>'
)

out = pathlib.Path(__file__).parent / "input.docx"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", package_rels)
    z.writestr("word/document.xml", document)
    z.writestr("word/_rels/document.xml.rels", document_rels)
    z.writestr("word/styles.xml", styles)
    z.writestr("word/settings.xml", settings)
print(f"wrote {out}")
