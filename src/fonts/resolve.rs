//! Resolving a run's font to a face: embedded fonts, the fontTable, Word's substitution and CJK rules, and per-character rescue fonts.

use super::*;

/// Font metrics bundled with resolution metadata from the font discovery phase.
struct ResolvedFont {
    metrics: FontMetrics,
    synthetic_bold: bool,
    synthetic_italic: bool,
    font_source: Option<FontSource>,
    /// The program, when it is the document's embedded copy.
    embedded_data: Option<std::sync::Arc<Vec<u8>>>,
    face_index: u32,
}

/// What a font is resolved against: the document's embedded fonts and
/// fontTable, the characters the font has to cover, and whether it is for Word
/// text (DrawingML text with no fontTable entry keeps the last resort).
#[derive(Clone, Copy)]
pub(crate) struct FontContext<'a> {
    pub(crate) embedded_fonts: &'a EmbeddedFonts,
    pub(crate) font_table: &'a FontTable,
    pub(crate) used_chars: &'a FastSet<char>,
    pub(crate) word_text: bool,
    /// The document's text is shaped (`DocumentSettings::open_type_features`):
    /// its kerning pairs come from GPOS too. Other text is kerned by GDI,
    /// which reads the `kern` table alone.
    pub(crate) shaped: bool,
    /// Glyphs to embed by original id, with the character each reads as
    /// (math's script-size alternates and stretched variants have none).
    pub(crate) extra_glyphs: Option<&'a BTreeMap<u16, char>>,
    /// The text of the runs that draw standard ligatures in this font, one
    /// run per line: only the ligatures it holds are embedded.
    pub(crate) ligature_text: &'a str,
    /// The text of the runs in this font that ask for number features, by
    /// the features: only the figures it holds are embedded.
    pub(crate) figure_text: &'a [(crate::model::NumberForms, String)],
    /// The text of the runs with combining marks in this font, one run per
    /// line: only the compositions it holds are embedded.
    pub(crate) composition_text: &'a str,
    /// The installed fonts, scanned for this conversion's directories.
    pub(crate) font_index: &'a FontIndex,
    pub(crate) font_files: &'a FontFiles,
}

/// The object numbers one font occupies, allocated before resolution so every
/// candidate writes to the same slots.
#[derive(Clone, Copy)]
pub(crate) struct FontRefs {
    pub(crate) font: Ref,
    pub(crate) descriptor: Ref,
}

fn try_font(
    pdf: &mut Pdf,
    candidate: &str,
    bold: bool,
    italic: bool,
    refs: FontRefs,
    win_box: bool,
    // False for a family only macOS ships, which Word online lacks: then only
    // the document's own copy can draw it.
    installed_faces: bool,
    alloc: &mut impl FnMut() -> Ref,
    ctx: &FontContext,
) -> Option<ResolvedFont> {
    let mut embed = |data: &[u8], face_index: u32| {
        embed::embed_truetype(pdf, refs, candidate, data, face_index, win_box, ctx, alloc)
    };

    // An installed family wins over the document's embedded copy; the copy
    // only stands in for a font the machine lacks (online and Mac probe
    // 2026-11-09: Courier New embedded as "Times New Roman" prints in the
    // installed Times New Roman, embedded as an unknown name in Courier).
    let installed = installed_faces
        .then(|| ctx.font_index.find_font_file(candidate, bold, italic))
        .flatten()
        .and_then(|(source, face_index, face_bold, face_italic)| {
            let metrics = embed(&source.read()?, face_index)?;
            Some(ResolvedFont {
                metrics,
                synthetic_bold: bold && !face_bold,
                synthetic_italic: italic && !face_italic,
                font_source: Some(source),
                embedded_data: None,
                face_index,
            })
        });
    installed.or_else(|| {
        let data = ctx
            .embedded_fonts
            .get(&(candidate.to_lowercase(), bold, italic))?;
        let metrics = embed(data, 0)?;
        Some(ResolvedFont {
            metrics,
            synthetic_bold: false,
            synthetic_italic: false,
            font_source: None,
            embedded_data: Some(data.clone()),
            face_index: 0,
        })
    })
}

fn lookup_font_table<'a>(
    font_table: &'a FontTable,
    name: &str,
) -> Option<&'a crate::model::FontTableEntry> {
    font_table.get(name).or_else(|| {
        let lower = name.to_lowercase();
        font_table
            .iter()
            .find(|(k, _)| k.to_lowercase() == lower)
            .map(|(_, v)| v)
    })
}

/// For a font that resolves nowhere else: Arial, then its metric clones, then
/// what a bare Linux or macOS box has.
const LAST_RESORT_FONTS: &[&str] = &[
    "Arial",
    "Liberation Sans",
    "Arimo",
    "Helvetica",
    "DejaVu Sans",
];

/// Faces Windows' font linking uses for glyphs the run's font lacks.
///
/// `cjk_fallback_fonts` only lists CJK faces, and a CJK face can lack symbols
/// that Word still draws: SimSun has U+25A1 (□) but not U+2611 (☑), so a
/// checkbox run in 宋体 came out with a blank where Word shows a checked box.
/// The rescue path (`rescue_fonts`) appends these for every gap and lets glyph
/// coverage pick the leader, so pure-CJK gaps still resolve to the CJK list.
const SYMBOL_FALLBACK_FONTS: &[&str] = &[
    "Segoe UI Symbol",
    "Segoe UI Emoji",
    "Arial Unicode MS",
    "MS Gothic",
    "Noto Sans Symbols 2",
    "DejaVu Sans",
];

const BAHNSCHRIFT_ASCENT: f32 = 0.9965;

const BAHNSCHRIFT_LINE_H: f32 = 1.2004;

fn is_bahnschrift(name: &str) -> bool {
    name.starts_with("Bahnschrift")
}

/// Word's face for a missing font with no usable altName: Cambria for a roman
/// family or no fontTable entry at all, Calibri for every other family. Panose,
/// pitch and the theme fonts play no part; local and online exports agree
/// (fixture fonts/missing_font_substitution).
///
/// An Arabic (B2) or Hebrew (B1) charset picks its own face, for Latin text in
/// that font too (rtl-font-fallback probes, Word online 2026-12-15): Arabic
/// roman is Sakkal Majalla, modern Tahoma, any other family Arial; Hebrew roman
/// is Times New Roman, auto and swiss Arial. Persian "B Zar"/"B Nazanin"
/// entries are B2 auto, so their text is Arial, not Calibri.
pub(crate) fn family_fallback(family: Option<FontFamily>, charset: Option<u8>) -> &'static str {
    match (charset, family) {
        (Some(0xB2), Some(FontFamily::Roman)) => "Sakkal Majalla",
        (Some(0xB2), Some(FontFamily::Modern)) => "Tahoma",
        (Some(0xB1), Some(FontFamily::Roman)) => "Times New Roman",
        (Some(0xB2), Some(_)) | (Some(0xB1), Some(FontFamily::Auto | FontFamily::Swiss)) => "Arial",
        (_, Some(FontFamily::Roman) | None) => "Cambria",
        _ => "Calibri",
    }
}

/// Where Word draws the complex-script letters of `text` that leave their
/// run's face (`name` in this style) when the run has neither `w:rtl` nor
/// `w:cs`. The cs font plays no part there, and each letter goes its own way
/// (rfonts_script_tester; plain-run-complex-fallback probe, Word online
/// 2026-12-27: 21 faces, regular, bold and italic, Arabic and Hebrew):
/// - a letter the run's face has stays in it (Calibri, Tahoma, Segoe UI;
///   Hebrew in Calibri Italic next to Arabic that leaves it) and is not listed;
/// - any other takes a stand-in family in the run's style: Courier New for a
///   monospaced face (Consolas, Lucida Console), Times New Roman for a script
///   design (Comic Sans MS, Segoe Script), Arial for a PANOSE sans serif
///   (Aptos, Verdana, Candara, Century Gothic, Trebuchet MS, Impact) and Times
///   New Roman for the rest (Cambria, Georgia, Book Antiqua, Palatino
///   Linotype, Constantia, and the Cambria a missing font becomes);
/// - an Arabic letter that style of the stand-in lacks (its italics) is Sakkal
///   Majalla, or Arial Unicode MS after Courier New.
///
/// `None` leaves a letter to the caller: Word draws the stand-in italic's
/// empty boxes for Arabic when the run's face has no italic of its own
/// (Lucida Console, Segoe Script, Impact), and no other script was probed
/// past its stand-in.
pub(crate) fn plain_complex_fonts(
    font_index: Option<&FontIndex>,
    name: &str,
    bold: bool,
    italic: bool,
    text: &str,
) -> Vec<(char, Option<&'static str>)> {
    let letters: FastSet<char> = text
        .chars()
        .filter(|&c| crate::docx::is_complex_script_char(c))
        .collect();
    let find = |name| font_index.and_then(|index| index.find_font_file(name, bold, italic));
    // The letters a face has and the family that stands in for it.
    let probe = |found: &Option<(FontSource, u32, bool, bool)>| {
        let (source, face_index, ..) = found.as_ref()?;
        source.probe(*face_index, |face| {
            let has = chars_in_face(face, &letters);
            // OS/2: sFamilyClass at 30, PANOSE family kind at 32 and serif
            // style at 33 (`face_is_script_design`; 11 to 15 are the sans).
            let os2 = face
                .raw_face()
                .table(ttf_parser::Tag::from_bytes(b"OS/2"))
                .unwrap_or_default();
            let script = os2_script_design(os2);
            let sans = os2.get(32) == Some(&2) && matches!(os2.get(33), Some(11..=15));
            let stand_in = match (face.is_monospaced(), script, sans) {
                (true, ..) => "Courier New",
                (false, false, true) => "Arial",
                _ => "Times New Roman",
            };
            (has, stand_in)
        })
    };
    let own = find(primary_font_name(name));
    let (own_has, family) = probe(&own).unwrap_or((FastSet::default(), "Times New Roman"));
    let stand_in = find(family);
    let family_has = probe(&stand_in).map(|(has, _)| has);
    let own_italic = own.is_none_or(|(.., face_italic)| face_italic == italic);
    let last = match family {
        "Courier New" => "Arial Unicode MS",
        _ => "Sakkal Majalla",
    };
    letters
        .iter()
        .filter(|c| !own_has.contains(c))
        .map(|&c| {
            let face = match &family_has {
                Some(has) if !has.contains(&c) => {
                    (own_italic && ('\u{0600}'..='\u{06FF}').contains(&c)).then_some(last)
                }
                _ => Some(family),
            };
            (c, face)
        })
        .collect()
}

/// True if the face declares itself a script/handwriting design
/// (OS/2 sFamilyClass class 10, or PANOSE family kind 3 "Latin Script").
fn face_is_script_design(source: &FontSource, face_index: u32) -> bool {
    source
        .probe(face_index, |face| {
            face.raw_face()
                .table(ttf_parser::Tag::from_bytes(b"OS/2"))
                .is_some_and(os2_script_design)
        })
        .unwrap_or(false)
}

fn os2_script_design(os2: &[u8]) -> bool {
    // sFamilyClass high byte at offset 30, PANOSE bFamilyType at offset 32
    os2.get(30) == Some(&10) || os2.get(32) == Some(&3)
}

/// The names Word lays out by the face's win box, not its hhea box
/// (`embed::latin_box`): asked for as Calibri, a line's first baseline is
/// 0.952 em under its top; the same Calibri drawn for a missing Carlito has
/// it 0.971 em under (hhea ascender and line gap). Calibri Light and Palatino
/// Linotype (1.050, not 1.065) are the other two of the 265 names probed.
fn keeps_win_box(family: &str) -> bool {
    ["Calibri", "Calibri Light", "Palatino Linotype"]
        .iter()
        .any(|name| family.trim().eq_ignore_ascii_case(name))
}

/// A face's hhea ascent and descent per em. Read from the table itself:
/// ttf-parser's `ascender()` switches to the typo values under USE_TYPO_METRICS.
pub(crate) fn hhea_box(source: &FontSource, face_index: u32) -> Option<(f32, f32)> {
    source.probe(face_index, |face| {
        let hhea = face.tables().hhea;
        let units = face.units_per_em() as f32;
        (
            hhea.ascender as f32 / units,
            -(hhea.descender as f32) / units,
        )
    })
}

/// Names Word draws with its own face even where the OS has one: Mac Word sets
/// "Times" in Times New Roman (no fontTable entry, or altName Times New Roman),
/// and Windows maps Times, Courier and Helvetica to Times New Roman, Courier New
/// and Arial. Word's online export, which made most references, runs on Windows;
/// local Mac Word draws macOS Helvetica. Apple's Times, Courier and Helvetica are
/// indexed only as Mac-only faces (`discovery`).
fn word_substitute(name: &str) -> Option<&'static str> {
    match name.to_ascii_lowercase().as_str() {
        "times" => Some("Times New Roman"),
        "courier" => Some("Courier New"),
        "helvetica" => Some("Arial"),
        _ => None,
    }
}

fn is_helvetica_neue(name: &str) -> bool {
    name.trim().eq_ignore_ascii_case("Helvetica Neue")
}

/// The core Windows face Word online draws for a missing code-page variant of
/// it (probes 2026-12-03, 36 rows): any name starting with "Arial" is Arial
/// ("Arial CYR", "ArialZqx", "Arial Black CYR") and any starting with "Courier"
/// is Courier New, whatever the fontTable family or charset. Times New Roman
/// follows the Windows FontSubstitutes table only with that entry's own
/// charset: "Times New Roman CYR" with charset CC is Times, with 00 Cambria;
/// "Times New Roman CE" is Calibri at any charset and is left to the fallback.
fn windows_core_family(name: &str, charset: Option<u8>) -> Option<&'static str> {
    let lower = name.to_ascii_lowercase();
    if lower.starts_with("arial") {
        return Some("Arial");
    }
    if lower.starts_with("courier") {
        return Some("Courier New");
    }
    let code_page = match lower.strip_prefix("times new roman ")? {
        "cyr" => 0xCC,
        "baltic" => 0xBA,
        "greek" => 0xA1,
        "tur" => 0xA2,
        _ => return None,
    };
    (charset == Some(code_page)).then_some("Times New Roman")
}

/// The family of a missing name that is an installed face's full name: Word
/// draws "Arial Bold" (fontTable family roman, no altName) in Arial at the run's
/// own weight, ArialMT for the 37 plain runs of welsh_palliative_care_abstract_form
/// and Arial-BoldMT for its one w:b run. An altName comes first: "Bradley Hand
/// Bold" with altName Courier New is Courier New (pendulum_mechanics_oscillation_lab).
// The online export takes the face's weight and slant too: since the
// welsh_palliative reference was re-exported online, its plain "Arial Bold"
// runs draw in Arial-BoldMT (the desktop export had ArialMT).
fn family_of_face_name(name: &str) -> Option<(&str, bool, bool)> {
    [
        ("Bold Italic", true, true),
        ("Bold", true, false),
        ("Italic", false, true),
        ("Regular", false, false),
    ]
    .iter()
    .find_map(|&(style, b, i)| Some((name.strip_suffix(style)?.strip_suffix(' ')?, b, i)))
}

fn known_font_alias(name: &str) -> Option<&'static str> {
    match name {
        // Word's own mapping for LibreOffice's metric clones; Liberation Mono,
        // Arimo and Tinos get none (Cambria, like any unknown name).
        "Liberation Sans" => Some("Arial"),
        "Liberation Serif" => Some("Times New Roman"),
        "Carlito" => Some("Calibri"),
        // The other way round, for machines without Office's fonts (a stock Mac or Linux box):
        // Word's default faces fall to their metric-compatible clones instead of Arial, which
        // keeps line breaks and pagination. Only reached when the real font isn't installed.
        "Calibri" => Some("Carlito"),
        "Cambria" => Some("Caladea"),
        "Palatino Linotype" => Some("Palatino"),
        "標楷體" | "DFKai-SB" => Some("BiauKai"),
        _ => None,
    }
}

fn has_cjk_chars(chars: &FastSet<char>) -> bool {
    chars.iter().any(|&c| crate::docx::is_east_asian_char(c))
}

#[derive(Copy, Clone, PartialEq, Eq, Debug)]
enum CjkScript {
    Unknown,
    SimplifiedChinese,
    TraditionalChinese,
    Japanese,
    Korean,
}

/// Korean if any Hangul, Japanese if any kana; Han alone is ambiguous → Unknown.
fn script_of_chars(chars: impl Iterator<Item = char>) -> CjkScript {
    let mut script = CjkScript::Unknown;
    for c in chars {
        match c as u32 {
            0x1100..=0x11FF | 0x3130..=0x318F | 0xAC00..=0xD7AF => return CjkScript::Korean,
            0x3040..=0x30FF | 0x31F0..=0x31FF => script = CjkScript::Japanese,
            _ => {}
        }
    }
    script
}

/// Whether a font family name is a Chinese, Japanese or Korean face (SimSun,
/// ＭＳ 明朝, Batang…); Times New Roman as a document's East Asian font is not.
pub(crate) fn is_cjk_family(name: &str) -> bool {
    classify_cjk_script(name, None, &FastSet::default()) != CjkScript::Unknown
}

/// Script of a missing CJK font: the fontTable charset first (what Word itself
/// keys substitution on), then the font name, then the text it has to render.
fn classify_cjk_script(
    primary: &str,
    charset: Option<u8>,
    used_chars: &FastSet<char>,
) -> CjkScript {
    match charset {
        Some(0x80) => return CjkScript::Japanese,
        Some(0x81) | Some(0x82) => return CjkScript::Korean,
        Some(0x86) => return CjkScript::SimplifiedChinese,
        Some(0x88) => return CjkScript::TraditionalChinese,
        _ => {}
    }
    // Simplified-Chinese family names (宋体/仿宋/黑体/楷体 + 华文 variants).
    const SC_HINTS: &[&str] = &[
        "宋体",
        "仿宋",
        "黑体",
        "楷体",
        "华文",
        "微软雅黑",
        "方正",
        "SimSun",
        "SimHei",
        "FangSong",
        "KaiTi",
        "Microsoft YaHei",
        "STSong",
        "STFangsong",
        "STKaiti",
        "STHeiti",
        "STZhongsong",
    ];
    // Traditional-Chinese hints.
    const TC_HINTS: &[&str] = &[
        "細明體",
        "新細明體",
        "標楷體",
        "微軟正黑體",
        "華康",
        "PMingLiU",
        "MingLiU",
        "DFKai-SB",
        "Microsoft JhengHei",
    ];
    // Japanese hints (kanji/kana forms + common font names).
    const JA_HINTS: &[&str] = &[
        "明朝",
        "ゴシック",
        "メイリオ",
        "游明朝",
        "游ゴシック",
        "ＭＳ明朝",
        "ＭＳ ゴシック",
        "ＭＳ Ｐ明朝",
        "ＭＳ Ｐゴシック",
        "MS Mincho",
        "MS Gothic",
        "MS PMincho",
        "MS PGothic",
        "Meiryo",
        "Yu Mincho",
        "Yu Gothic",
        "Hiragino",
    ];
    // Korean hints.
    const KO_HINTS: &[&str] = &[
        "바탕",
        "돋움",
        "굴림",
        "궁서",
        "맑은 고딕",
        "나눔",
        "Batang",
        "Dotum",
        "Gulim",
        "Gungsuh",
        "Malgun Gothic",
        "Nanum",
    ];

    let by_name = [
        (SC_HINTS, CjkScript::SimplifiedChinese),
        (TC_HINTS, CjkScript::TraditionalChinese),
        (JA_HINTS, CjkScript::Japanese),
        (KO_HINTS, CjkScript::Korean),
    ]
    .into_iter()
    .find(|(hints, _)| hints.iter().any(|h| primary.contains(h)));
    if let Some((_, script)) = by_name {
        return script;
    }
    match script_of_chars(primary.chars()) {
        CjkScript::Unknown => script_of_chars(used_chars.iter().copied()),
        s => s,
    }
}

/// Substitutes for a missing CJK font, best first: one list for every platform,
/// vendored Word fonts leading so local and CI agree, Apple and Noto faces
/// trailing, and the lookup skips what is absent. `serif` (fontTable family
/// roman) picks Batang over Malgun Gothic and so on, as Word does. Evidence per
/// row: roadmap, "CJK Rendering Polish".
fn cjk_fallback_fonts(script: CjkScript, serif: bool) -> &'static [&'static str] {
    use CjkScript::*;
    match (script, serif) {
        (Korean, true) => &[
            "Batang",
            "Malgun Gothic",
            "Gulim",
            "AppleMyungjo",
            "Apple SD Gothic Neo",
            "Noto Serif CJK KR",
            "Noto Sans CJK KR",
            "Arial Unicode MS",
        ],
        (Korean, false) => &[
            "Malgun Gothic",
            "Gulim",
            "Batang",
            "Apple SD Gothic Neo",
            "AppleGothic",
            "Noto Sans CJK KR",
            "Arial Unicode MS",
        ],
        (Japanese, true) => &[
            "MS Mincho",
            "Yu Mincho",
            "MS Gothic",
            "Yu Gothic",
            "Meiryo",
            "Hiragino Mincho ProN W3",
            "Hiragino Kaku Gothic ProN W3",
            "Noto Serif CJK JP",
            "Noto Sans CJK JP",
            "Arial Unicode MS",
        ],
        (Japanese, false) => &[
            "MS Gothic",
            "Yu Gothic",
            "Meiryo",
            "MS Mincho",
            "Yu Mincho",
            "Hiragino Kaku Gothic ProN W3",
            "Hiragino Sans W3",
            "Noto Sans CJK JP",
            "Arial Unicode MS",
        ],
        (SimplifiedChinese, true) => &[
            "SimSun",
            "Microsoft YaHei",
            "Songti SC",
            "PingFang SC",
            "Hiragino Sans GB W3",
            "Noto Serif CJK SC",
            "Noto Sans CJK SC",
            "Arial Unicode MS",
        ],
        (SimplifiedChinese, false) => &[
            "Microsoft YaHei",
            "SimSun",
            "PingFang SC",
            "Hiragino Sans GB W3",
            "Songti SC",
            "Noto Sans CJK SC",
            "Arial Unicode MS",
        ],
        (TraditionalChinese, true) => &[
            "PMingLiU",
            "MingLiU",
            "Microsoft JhengHei",
            "Songti TC",
            "PingFang TC",
            "Noto Serif CJK TC",
            "Noto Sans CJK TC",
            "Arial Unicode MS",
        ],
        // Word rendered the missing script-family 標楷體 in Microsoft YaHei
        // (taiwanese_education_fraud_ruling), the same face it uses for missing
        // Simplified fonts, so YaHei leads the sans list here too.
        (TraditionalChinese, false) => &[
            "Microsoft YaHei",
            "Microsoft JhengHei",
            "PMingLiU",
            "MingLiU",
            "PingFang TC",
            "Songti TC",
            "Noto Sans CJK TC",
            "Arial Unicode MS",
        ],
        // Han only. Kanji missing from a Korean face are usually Japanese
        // shinjitai (the reference rescued Batang's gaps with MS Mincho), while
        // SimSun/YaHei cover all 20 902 unified ideographs and catch the rest.
        (Unknown, true) => &[
            "MS Mincho",
            "SimSun",
            "PMingLiU",
            "Batang",
            "Songti SC",
            "Hiragino Mincho ProN W3",
            "Noto Serif CJK SC",
            "Noto Sans CJK SC",
            "Arial Unicode MS",
        ],
        (Unknown, false) => &[
            "Microsoft YaHei",
            "MS Gothic",
            "Malgun Gothic",
            "PMingLiU",
            "PingFang SC",
            "Hiragino Sans GB W3",
            "Noto Sans CJK SC",
            "Arial Unicode MS",
        ],
    }
}

const HAN_RESCUE_FONTS: [&str; 3] = ["MS Mincho", "Microsoft JhengHei", "Yu Gothic"];

/// The advances of `text` in the named font, in em; `None` when the font is
/// not installed. For the parser, which has no registered fonts yet.
pub(crate) fn text_width_em(
    font_index: Option<&FontIndex>,
    name: &str,
    bold: bool,
    italic: bool,
    text: &str,
) -> Option<f32> {
    let (source, face_index, ..) =
        font_index?.find_font_file(primary_font_name(name), bold, italic)?;
    source.probe(face_index, |face| {
        let advances = text
            .chars()
            .filter_map(|c| face.glyph_hor_advance(face.glyph_index(c)?))
            .map(f32::from)
            .sum::<f32>();
        advances / f32::from(face.units_per_em())
    })
}

/// The chars the named font has glyphs for; none when it is not installed.
fn covered_chars(name: &str, chars: &FastSet<char>, font_index: &FontIndex) -> FastSet<char> {
    let Some((source, face_index, ..)) = font_index.find_font_file(name, false, false) else {
        return FastSet::default();
    };
    source
        .probe(face_index, |face| chars_in_face(face, chars))
        .unwrap_or_default()
}

fn chars_in_face(face: &ttf_parser::Face, chars: &FastSet<char>) -> FastSet<char> {
    chars
        .iter()
        .copied()
        .filter(|&c| face.glyph_index(c).is_some())
        .collect()
}

/// Fonts for the characters the resolved fonts lack, each with the characters
/// it draws. Word picks per character: kanji missing from Batang came out in
/// MS Mincho, and in one document ⇒ came from Cambria Math while ☑ came from
/// Segoe UI Symbol. Han-only gaps go face by face through `HAN_RESCUE_FONTS`;
/// other East Asian gaps share the best-covering CJK face; every other
/// character takes the first face in `symbol_candidates` that has it.
pub(crate) fn rescue_fonts(
    missing: &FastSet<char>,
    font_index: &FontIndex,
) -> Vec<(String, FastSet<char>)> {
    let (mut cjk, other): (FastSet<char>, FastSet<char>) = missing
        .iter()
        .partition(|&&ch| crate::docx::is_east_asian_char(ch));
    let mut groups: BTreeMap<String, FastSet<char>> = BTreeMap::new();
    if !cjk.is_empty() && script_of_chars(cjk.iter().copied()) == CjkScript::Unknown {
        // Han alone goes per character: what MS Mincho has, then Microsoft
        // JhengHei, then Yu Gothic (corpus 150b0fad13 and c9d39a9243, Chinese
        // under Calibri with no East Asian language: Word's online and Mac
        // exports agree, where SimSun would cover it all).
        for name in HAN_RESCUE_FONTS {
            let have = covered_chars(name, &cjk, font_index);
            if !have.is_empty() {
                cjk.retain(|c| !have.contains(c));
                groups.insert(name.to_string(), have);
            }
        }
    }
    if !cjk.is_empty() {
        groups.insert(cjk_rescue_font(&cjk, font_index), cjk);
    }
    let mut covered: HashMap<&str, FastSet<char>> = HashMap::new();
    for ch in other {
        let font = symbol_candidates(ch)
            .find(|&name| {
                covered
                    .entry(name)
                    .or_insert_with(|| covered_chars(name, missing, font_index))
                    .contains(&ch)
            })
            // Nothing has it: the symbol face draws its .notdef, as before.
            .unwrap_or(SYMBOL_FALLBACK_FONTS[0]);
        // The chosen face leads; the rest stay behind it for `register_font`.
        let chain = std::iter::once(font)
            .chain(symbol_candidates(ch).filter(|&n| n != font))
            .collect::<Vec<_>>()
            .join(";");
        groups.entry(chain).or_default().insert(ch);
    }
    groups.into_iter().collect()
}

/// The characters of `chars` that `rescue_fonts` finds no face for: an
/// East Asian one always gets a CJK face, any other none of its
/// `symbol_candidates` has.
pub(crate) fn unrescuable(chars: &FastSet<char>, font_index: &FontIndex) -> FastSet<char> {
    let mut covered: HashMap<&str, FastSet<char>> = HashMap::new();
    chars
        .iter()
        .copied()
        .filter(|&ch| {
            !crate::docx::is_east_asian_char(ch)
                && !symbol_candidates(ch).any(|name| {
                    covered
                        .entry(name)
                        .or_insert_with(|| covered_chars(name, chars, font_index))
                        .contains(&ch)
                })
        })
        .collect()
}

/// Word's fallback order for a non-East-Asian character the run font lacks
/// (online export probe 2026-10-29: 151 characters under Arial, Aptos, Calibri
/// and Times New Roman). Misc Symbols and Dingbats (☑ ★ ✓ ♠) come from the
/// symbol face even when Arial has them; everything else from the first of
/// Arial, Cambria Math and the symbol face with the glyph (‒ from Arial, ⇒ ‐ ∀
/// from Cambria Math, ‱ ⁎ from Segoe UI Symbol).
fn symbol_candidates(ch: char) -> impl Iterator<Item = &'static str> {
    let lead: &[&str] = match ch {
        '\u{2600}'..='\u{27BF}' => &[],
        // Thaana: Word links Dhivehi to MV Boli (rtl-font-fallback probe: a
        // missing font drawn in Calibri, which lacks Thaana).
        '\u{0780}'..='\u{07BF}' => &["MV Boli"],
        _ => &["Arial", "Cambria Math"],
    };
    lead.iter().chain(SYMBOL_FALLBACK_FONTS).copied()
}

/// Font for East Asian characters the resolved fonts lack, shared by all of
/// them. The best-covering candidate leads and the rest follow in list order,
/// semicolon-separated so `register_font` tries each in turn.
fn cjk_rescue_font(missing: &FastSet<char>, font_index: &FontIndex) -> String {
    let script = script_of_chars(missing.iter().copied());
    // Hangul/kana gaps take the sans default (맑은 고딕 / MS Gothic); Han-only
    // gaps lead with MS Mincho, see `cjk_fallback_fonts`.
    let mut candidates: Vec<&str> =
        cjk_fallback_fonts(script, script == CjkScript::Unknown).to_vec();
    // Symbols (☑, □, ✓) are not CJK: Word draws them from the linked symbol
    // face, so give them their own candidates instead of the Han list.
    candidates.extend(SYMBOL_FALLBACK_FONTS);

    let mut best = (0usize, 0usize);
    for (i, name) in candidates.iter().enumerate() {
        let coverage = covered_chars(name, missing, font_index).len();
        if coverage > best.0 {
            best = (coverage, i);
        }
        if coverage == missing.len() {
            break;
        }
    }
    let lead = candidates[best.1];
    std::iter::once(lead)
        .chain(candidates.iter().copied().filter(|n| *n != lead))
        .collect::<Vec<_>>()
        .join(";")
}

pub(crate) fn register_font(
    pdf: &mut Pdf,
    font_name: &str,
    bold: bool,
    italic: bool,
    pdf_name: String,
    alloc: &mut impl FnMut() -> Ref,
    ctx: &FontContext,
) -> FontEntry {
    // Bare wasm has no clock: no timings there.
    #[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
    let t0 = std::time::Instant::now();
    let refs = FontRefs {
        font: alloc(),
        descriptor: alloc(),
    };

    let primary = primary_font_name(font_name);
    // Which box the face is laid out with (`embed::latin_box`), by how the
    // name got its face. A font found by its own name or by the fontTable's
    // altName has its hhea box: Carlito and Museo Sans 300, both with altName
    // Calibri, put Calibri's baseline 0.971 em under the line top
    // (double-underline, go_math_grade4_guide). One Word maps by itself keeps
    // the win box: Bosch Office Sans, no altName, has Calibri's at 0.952
    // (bosch_software_ai_announcement).
    let win_box = std::cell::Cell::new(keeps_win_box(primary));

    let style = std::cell::Cell::new((bold, italic));
    let installed_faces = std::cell::Cell::new(true);
    let mut try_candidate = |name: &str| {
        let (bold, italic) = style.get();
        let installed = installed_faces.get();
        try_font(pdf, name, bold, italic, refs, win_box.get(), installed, alloc, ctx)
    };

    // Word looks the run's whole name up: "Archivo;sans-serif" has no entry
    // even when "Archivo" has one.
    let table_entry = lookup_font_table(ctx.font_table, font_name.trim());
    let script = classify_cjk_script(primary, table_entry.and_then(|e| e.charset), ctx.used_chars);
    // The declared script, not the sampled text, decides whether this is a CJK
    // slot: an empty Korean paragraph's mark font still resolves to Batang.
    let needs_cjk = script != CjkScript::Unknown || has_cjk_chars(ctx.used_chars);
    // No fontTable entry counts as roman, as in `family_fallback`, and Han text
    // then is Simplified Chinese (issue #206, Windows Word: 楷体_GB2312 and
    // NonExistentSC without an entry are SimSun, whatever the Normal style's
    // font; FakeAutoSC and FakeSwissSC with one are Microsoft YaHei).
    // Word online agrees for the GB2312 names only: it draws Han text in other
    // unknown names in MS Mincho and Microsoft JhengHei by the character, w:lang
    // or not. One face for all of it is kept. Hangul is Malgun Gothic there.
    let no_entry = table_entry.is_none() && ctx.word_text;
    let serif = (no_entry && script != CjkScript::Korean)
        || table_entry.is_some_and(|e| e.family == FontFamily::Roman);
    let script = match script {
        CjkScript::Unknown if no_entry => CjkScript::SimplifiedChinese,
        script => script,
    };
    // List order, not glyph coverage: Word substitutes the whole run by script and
    // family and rescues single missing glyphs per character (`rescue_fonts`).
    let try_list =
        |label: &str, names: &[&str], tc: &mut dyn FnMut(&str) -> Option<ResolvedFont>| {
            names.iter().find_map(|&name| {
                log::debug!("Trying {label} \"{name}\" for \"{primary}\"");
                let m = tc(name)?;
                log::info!("Font substitution: {primary} → {label} \"{name}\"");
                Some(m)
            })
        };
    let cjk_fonts = cjk_fallback_fonts(script, serif);

    // The fontTable altName only stands in for a missing font: Word draws an
    // installed Calibri (altName DejaVu Sans, chinese_student_union) and Source
    // Sans Pro (altName Corbel) as requested. A macOS-only face counts as missing
    // when there is an altName, since the reference may come from Windows Word,
    // which lacks it.
    // Math fonts are excluded: an altName like "Cambria Math" (seen for "Korinna
    // BT") has enormous win ascent/descent metrics that balloon every line; Word
    // substitutes body text with a normal family fallback instead.
    let has_alt = table_entry.is_some_and(|e| e.alt_name.is_some());
    // Helvetica Neue counts as missing without an altName too: Pages names it
    // as theme font, and Word online, which has no such face, draws Sylfaen
    // (Helv probe 2026-10-23; russian_resume_template_columns sat 1.5pt high
    // on Apple's taller empty lines). A copy the caller supplies, in a font
    // directory or in memory, is no Mac-only face and is drawn.
    let apple_only = |name: &str| {
        (has_alt || is_helvetica_neue(name)) && ctx.font_index.is_mac_only_family(name)
    };
    let bahnschrift = is_bahnschrift(primary)
        || table_entry
            .and_then(|e| e.alt_name.as_deref())
            .is_some_and(is_bahnschrift);
    let result = font_name
        .split(';')
        .map(first_css_name)
        .map(|s| word_substitute(s).unwrap_or(s))
        // Bahnschrift is tried like any name: Word online draws it as glyph
        // bitmaps over invisible text (pupil_digital_leader_role_poster: 1-bit
        // images, advances of Bahnschrift SemiBold, 351.9pt where Calibri gives
        // 318.7), so an installed static face is the drawing to match.
        .find_map(|c| {
            installed_faces.set(!apple_only(c));
            let m = try_candidate(c);
            installed_faces.set(true);
            m
        })
        .or_else(|| {
            let entry = table_entry?;
            let alt = entry.alt_name.as_ref()?;
            // "SignPainter-HouseScript": Word-for-Mac writes this cursive face as
            // altName for fonts missing on the authoring machine (e.g. Merriweather);
            // it never reflects what the reference render used.
            if alt.contains("Math") || alt == "SignPainter-HouseScript" {
                return None;
            }
            win_box.set(false);
            let m = try_candidate(alt)?;
            // Reject a script/handwriting altName for a non-script family: Word on
            // macOS records whatever it substituted on screen (e.g. Merriweather →
            // SignPainter-HouseScript), but the reference machine had the real font.
            // A cursive body face is always worse than the family fallback.
            if entry.family != crate::model::FontFamily::Script
                && m.font_source
                    .as_ref()
                    .is_some_and(|s| face_is_script_design(s, m.face_index))
            {
                log::info!("Rejecting script-classified altName \"{alt}\" for {primary}");
                return None;
            }
            log::info!("Font substitution: {primary} → altName \"{alt}\"");
            Some(m)
        })
        .or_else(|| {
            win_box.set(true);
            let (family, b, i) = family_of_face_name(primary)?;
            style.set((bold || b, italic || i));
            let m = try_candidate(family);
            style.set((bold, italic));
            m
        })
        .or_else(|| {
            let alias = known_font_alias(primary)?;
            let m = try_candidate(alias)?;
            log::info!("Font substitution: {primary} → alias \"{alias}\"");
            Some(m)
        })
        .or_else(|| {
            // Word draws a missing name starting with "Helv" as Arial (Helvetica 45
            // Light, Helvetica Foo, HelveticaNeue ThinCond, Helv; probes 2026-10-23;
            // swiss_materials' "Helvetica 35 Thin" with an unused Corbel Light
            // altName) unless the altName is Bahnschrift: Word online finds that
            // variable font but cannot export it and falls to the family fallback
            // (Helvetica 55 Roman -> Calibri). "Zqx Helvetica" is not a match, and
            // "Helvetica Neue" alone is Sylfaen.
            if bahnschrift || !primary.to_ascii_lowercase().starts_with("helv") {
                return None;
            }
            // ponytail: Arial where Sylfaen is not installed, as for the other
            // Helv names; Word's own second choice is unprobed.
            let sylfaen = is_helvetica_neue(primary)
                .then(|| try_candidate("Sylfaen"))
                .flatten();
            let family = if sylfaen.is_some() { "Sylfaen" } else { "Arial" };
            let m = sylfaen.or_else(|| try_candidate("Arial"))?;
            log::info!("Font substitution: {primary} → Helvetica family \"{family}\"");
            Some(m)
        })
        .or_else(|| {
            let family = windows_core_family(primary, table_entry.and_then(|e| e.charset))?;
            let m = try_candidate(family)?;
            log::info!("Font substitution: {primary} → Windows family \"{family}\"");
            Some(m)
        })
        .or_else(|| {
            // Likewise a missing one-word name starting with "Times" is Times
            // New Roman (Word for Mac probe panose: "TimesLT" and "TimesXY"
            // with any panose; "Zorblax" with Times New Roman's panose is
            // still Cambria). A Lithuanian decree in "TimesLT" wrapped a word
            // early on every line in Cambria and ran a page over. A spaced
            // variant is not: "Times New Roman CYR" is Cambria in Word
            // (a Tatar health document, 71 → 12 when it was drawn in Times).
            let lower = primary.to_ascii_lowercase();
            if !lower.starts_with("times") || lower.contains(' ') {
                return None;
            }
            let m = try_candidate("Times New Roman")?;
            log::info!("Font substitution: {primary} → Times family \"Times New Roman\"");
            Some(m)
        })
        // CJK fallback before Word's Latin defaults, which lack CJK glyphs and
        // would produce squares
        .or_else(|| {
            if !needs_cjk {
                return None;
            }
            try_list("CJK fallback", cjk_fonts, &mut try_candidate)
        })
        .or_else(|| {
            // DrawingML text (SmartArt) with no fontTable entry keeps the last
            // resort: case60's "Futura Medium" is Arial in Word's export.
            if table_entry.is_none() && !ctx.word_text {
                return None;
            }
            let family = table_entry.map(|e| e.family);
            let fallback = if bahnschrift {
                "Calibri"
            } else if table_entry.is_some_and(|e| e.thaana) {
                "MV Boli"
            } else {
                family_fallback(family, table_entry.and_then(|e| e.charset))
            };
            let m = try_candidate(fallback)?;
            log::info!("Font substitution: {primary} → family {family:?} fallback \"{fallback}\"");
            Some(m)
        })
        // A real font before the standard-14 Helvetica, which is neither
        // embedded nor ToUnicode-mapped (PDF/UA 7.21.4.1). Word gives an
        // unknown font Arial: case60's SmartArt "Futura Medium" embeds ArialMT.
        .or_else(|| try_list("last resort", LAST_RESORT_FONTS, &mut try_candidate));

    // Every char the resolved font lacks, not just CJK: Word's font linking
    // rescues any missing glyph per character, and a CJK face can lack a
    // symbol the document uses (SimSun has □ but not ☑), which used to render
    // as a blank. When no face resolved at all, only CJK is rescued: the
    // standard-14 Helvetica fallback can draw Latin but not Han.
    let missing_chars: FastSet<char> = ctx
        .used_chars
        .iter()
        .copied()
        .filter(|&ch| !super::encoding::is_non_drawing_format_char(ch))
        .filter(|ch| match result.as_ref() {
            Some(r) => !r.metrics.char_to_gid.contains_key(ch) || r.metrics.stand_ins.contains(ch),
            None => crate::docx::is_east_asian_char(*ch),
        })
        .collect();

    let mut entry = match result {
        Some(r) => FontEntry {
            widths_1000: r.metrics.widths_1000,
            line_h_ratio: Some(r.metrics.line_h_ratio),
            ascender_ratio: Some(r.metrics.ascender_ratio),
            grid_line_ratio: r.metrics.grid_line_ratio,
            plain_line_h_ratio: Some(r.metrics.plain_line_h_ratio),
            grid_baseline_shift: Some(r.metrics.grid_baseline_shift),
            superscript_ratio: r.metrics.superscript_ratio,
            subscript_ratio: r.metrics.subscript_ratio,
            script_offsets: r.metrics.script_offsets,
            underline: r.metrics.underline,
            strikeout: r.metrics.strikeout,
            east_asian: r.metrics.east_asian,
            avg_char_width: r.metrics.avg_char_width,
            hinted_widths: r.metrics.hinted_widths,
            plain_ascender_ratio: Some(r.metrics.plain_ascender_ratio),
            leading_ratio: Some(r.metrics.leading_ratio),
            drop_slack_ratio: Some(r.metrics.drop_slack_ratio),
            ascii_widths: None,
            char_to_gid: Some(r.metrics.char_to_gid),
            notdef_codes: r.metrics.notdef_codes,
            char_widths_1000: Some(r.metrics.char_widths_1000),
            char_ink_1000: Some(r.metrics.char_ink_1000),
            kern_pairs: if r.metrics.kern_pairs.is_empty() {
                None
            } else {
                Some(r.metrics.kern_pairs)
            },
            mark_anchors: r.metrics.mark_anchors,
            space_advances_1000: r.metrics.space_advances_1000,
            ligatures: r.metrics.ligatures,
            figures: r.metrics.figures,
            compositions: r.metrics.compositions,
            synthetic_bold: r.synthetic_bold,
            synthetic_italic: r.synthetic_italic,
            font_source: r.font_source,
            face_index: r.face_index,
            gid_remap: r.metrics.gid_remap,
            code_glyphs: r.metrics.code_glyphs,
            ps_name: Some(r.metrics.ps_name),
            embedded_data: r.embedded_data,
            ..FontEntry::unresolved(pdf_name, refs.font, missing_chars)
        },
        None => {
            // Pick the matching standard-14 Helvetica variant so a bold/italic run of an
            // unresolved font still renders bold/italic. Previously this always emitted plain
            // Helvetica, dropping the weight for every unresolved font across the corpus.
            let base_font: &'static str = match (bold, italic) {
                (true, true) => "Helvetica-BoldOblique",
                (true, false) => "Helvetica-Bold",
                (false, true) => "Helvetica-Oblique",
                (false, false) => "Helvetica",
            };
            log::warn!(
                "Font not found: {font_name} bold={bold} italic={italic} — using {}",
                base_font
            );
            pdf.type1_font(refs.font)
                .base_font(Name(base_font.as_bytes()))
                .encoding_predefined(Name(b"WinAnsiEncoding"));
            FontEntry {
                standard_font: Some(base_font),
                ..FontEntry::unresolved(pdf_name, refs.font, missing_chars)
            }
        }
    };

    // Word online measures Bahnschrift lines with Bahnschrift's own metrics; where
    // no static face is installed we draw Calibri glyphs on them (100pt
    // probes 2026-11-07: baseline 0.9965 em below the line top, 1.2004 em lines, for
    // "Bahnschrift" and for swiss_materials' Helvetica 55 Roman with altName
    // Bahnschrift Light; real Calibri lines are 0.954/1.221).
    if bahnschrift && entry.font_source.is_some() {
        entry.set_line_box(BAHNSCHRIFT_ASCENT, BAHNSCHRIFT_LINE_H);
    }

    // Only the first name the document asks for, as Word looks it up (Helvetica
    // is Arial): the fallbacks tried after it are ours. A Mac-only face the
    // lookup skipped above is missing too.
    let requested = word_substitute(primary).unwrap_or(primary);
    let key = (requested.to_lowercase(), bold, italic);
    let skipped = apple_only(requested) && !ctx.embedded_fonts.contains_key(&key);
    let found = ctx.embedded_fonts.contains_key(&key) || ctx.font_index.exact_face(&key).is_some();
    if !requested.is_empty() && (skipped || !found) {
        entry.missing = Some(missing::MissingFont {
            name: requested.to_owned(),
            bold,
            italic,
            replaces: (requested != primary).then(|| primary.to_owned()),
        });
    }

    #[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
    log::debug!(
        "register_font: {font_name} bold={bold} italic={italic} → {:.1}ms",
        t0.elapsed().as_secs_f64() * 1000.0,
    );

    entry
}

#[cfg(test)]
mod tests {
    #[test]
    fn missing_font_fallback_follows_arabic_and_hebrew_charsets() {
        use super::family_fallback as f;
        use crate::model::FontFamily::*;
        assert_eq!(f(Some(Auto), Some(0xB2)), "Arial");
        assert_eq!(f(Some(Swiss), Some(0xB2)), "Arial");
        assert_eq!(f(Some(Modern), Some(0xB2)), "Tahoma");
        assert_eq!(f(Some(Roman), Some(0xB2)), "Sakkal Majalla");
        assert_eq!(f(Some(Auto), Some(0xB1)), "Arial");
        assert_eq!(f(Some(Roman), Some(0xB1)), "Times New Roman");
        assert_eq!(f(Some(Auto), Some(0x00)), "Calibri");
        assert_eq!(f(Some(Roman), Some(0x00)), "Cambria");
        assert_eq!(f(None, None), "Cambria");
    }

    use super::*;

    #[test]
    fn plain_run_complex_letters_leave_only_a_face_without_them() {
        let (alef, shin) = ('\u{0627}', '\u{05E9}');
        let face = |name, bold, italic, letter: char| {
            let text = format!("Abc {alef}{shin}");
            let index = Some(discovery::test_index());
            plain_complex_fonts(index, name, bold, italic, &text)
                .into_iter()
                .find(|(c, _)| *c == letter)
                .map(|(_, face)| face)
        };
        // None: the letter stays in the run's face.
        assert_eq!(face("Calibri", false, false, alef), None);
        assert_eq!(face("Calibri", false, true, shin), None);
        for (name, stand_in) in [
            ("Cambria", "Times New Roman"),
            ("Comic Sans MS", "Times New Roman"),
            ("No Such Face", "Times New Roman"),
            ("Aptos", "Arial"),
            ("Century Gothic", "Arial"),
            ("Consolas", "Courier New"),
        ] {
            for (bold, italic, letter) in [
                (false, false, alef),
                (true, false, alef),
                (false, false, shin),
                (false, true, shin),
            ] {
                let got = face(name, bold, italic, letter);
                assert_eq!(got, Some(Some(stand_in)), "{name} {bold} {italic}");
            }
        }
        // The stand-ins' italics have no Arabic.
        let last = Some(Some("Sakkal Majalla"));
        assert_eq!(face("Cambria", false, true, alef), last);
        assert_eq!(face("Aptos", false, true, alef), last);
        assert_eq!(face("Calibri", false, true, alef), last);
        assert_eq!(face("Arial", false, true, alef), last);
        let unicode = Some(Some("Arial Unicode MS"));
        assert_eq!(face("Consolas", false, true, alef), unicode);
        assert_eq!(face("Courier New", false, true, alef), unicode);
        // Lucida Console has no italic of its own: Word draws boxes.
        assert_eq!(face("Lucida Console", false, true, alef), Some(None));
        assert_eq!(
            face("Lucida Console", false, true, shin),
            Some(Some("Courier New"))
        );
    }

    #[test]
    fn word_defaults_fall_back_to_their_metric_clones() {
        assert_eq!(known_font_alias("Calibri"), Some("Carlito"));
        assert_eq!(known_font_alias("Cambria"), Some("Caladea"));
        assert_eq!(known_font_alias("Carlito"), Some("Calibri"));
        // Asked for by these names, a face keeps its win box; Carlito's
        // stand-in Calibri and Constantia do not.
        assert!(keeps_win_box("Calibri") && keeps_win_box("calibri light"));
        assert!(keeps_win_box("Palatino Linotype"));
        assert!(!keeps_win_box("Carlito") && !keeps_win_box("Constantia"));
    }

    #[test]
    fn a_face_used_under_two_styles_embeds_one_font_file() {
        let face = std::sync::Arc::new(include_bytes!("testdata/nb-hyphen-native.ttf").to_vec());
        let embedded: EmbeddedFonts = [false, true]
            .map(|bold| (("synthetic hyphen".to_string(), bold, false), face.clone()))
            .into();
        let chars: FastSet<char> = "-\u{2011}".chars().collect();
        let ctx = FontContext {
            embedded_fonts: &embedded,
            font_table: &FontTable::new(),
            used_chars: &chars,
            word_text: true,
            shaped: true,
            extra_glyphs: None,
            ligature_text: "",
            figure_text: &[],
            composition_text: "",
            font_index: discovery::test_index(),
            font_files: &FontFiles::default(),
        };
        let mut pdf = Pdf::new();
        let mut next = 0;
        let mut alloc = || {
            next += 1;
            Ref::new(next)
        };
        for (bold, name) in [(false, "F1"), (true, "F2")] {
            let entry = register_font(
                &mut pdf,
                "Synthetic Hyphen",
                bold,
                false,
                name.into(),
                &mut alloc,
                &ctx,
            );
            assert!(entry.font_source.is_none(), "{name} uses the embedded face");
        }
        let pdf = String::from_utf8_lossy(&pdf.finish()).into_owned();
        let font_files: Vec<&str> = pdf
            .split("/FontFile2 ")
            .skip(1)
            .map(|rest| rest.split_once(" R").expect("indirect reference").0)
            .collect();
        assert_eq!(font_files.len(), 2);
        assert_eq!(font_files[0], font_files[1]);
        let stream = format!("{} obj", font_files[0]);
        assert!(pdf.contains(&stream), "{stream} is written");
        assert_eq!(pdf.matches("/Length1").count(), 1);
        assert!(!pdf.contains(" 00000 f"), "no object number is left unused");
    }

    #[test]
    fn cjk_script_from_charset_then_name_then_text() {
        let none = FastSet::default();
        assert_eq!(
            classify_cjk_script("Whatever", Some(0x80), &none),
            CjkScript::Japanese
        );
        assert_eq!(
            classify_cjk_script("HY헤드라인M", Some(0x81), &none),
            CjkScript::Korean
        );
        assert_eq!(
            classify_cjk_script("X", Some(0x86), &none),
            CjkScript::SimplifiedChinese
        );
        assert_eq!(
            classify_cjk_script("X", Some(0x88), &none),
            CjkScript::TraditionalChinese
        );
        // Hangul in the name is a hint by itself.
        assert_eq!(
            classify_cjk_script("HY헤드라인M", None, &none),
            CjkScript::Korean
        );
        // Otherwise the text decides; Han alone stays Unknown.
        let kana: FastSet<char> = "表タイトル".chars().collect();
        assert_eq!(
            classify_cjk_script("Mystery", None, &kana),
            CjkScript::Japanese
        );
        let han: FastSet<char> = "発表".chars().collect();
        assert_eq!(
            classify_cjk_script("Mystery", None, &han),
            CjkScript::Unknown
        );
    }

    #[test]
    fn cjk_fallback_picks_word_face_by_family() {
        // Word substituted the roman-family HY헤드라인M with Batang in the reference.
        assert_eq!(cjk_fallback_fonts(CjkScript::Korean, true)[0], "Batang");
        assert_eq!(
            cjk_fallback_fonts(CjkScript::Korean, false)[0],
            "Malgun Gothic"
        );
        assert_eq!(
            cjk_fallback_fonts(CjkScript::Japanese, true)[0],
            "MS Mincho"
        );
        assert_eq!(cjk_fallback_fonts(CjkScript::Unknown, true)[0], "MS Mincho");
    }

    #[test]
    fn missing_glyphs_take_words_fallback_per_character() {
        let lead = |missing: &str, ch: char| {
            rescue_fonts(&missing.chars().collect(), discovery::test_index())
                .into_iter()
                .find(|(_, chars)| chars.contains(&ch))
                .map(|(chain, _)| chain.split(';').next().unwrap().to_string())
        };
        // One document, three faces, as in Word's export.
        let missing = "\u{2010}\u{21D2}\u{2611}\u{2605}\u{2012}\u{2031}";
        assert_eq!(lead(missing, '\u{2010}').as_deref(), Some("Cambria Math"));
        assert_eq!(lead(missing, '\u{21D2}').as_deref(), Some("Cambria Math"));
        assert_eq!(
            lead(missing, '\u{2611}').as_deref(),
            Some("Segoe UI Symbol")
        );
        assert_eq!(
            lead(missing, '\u{2605}').as_deref(),
            Some("Segoe UI Symbol")
        );
        assert_eq!(lead(missing, '\u{2012}').as_deref(), Some("Arial"));
        assert_eq!(
            lead(missing, '\u{2031}').as_deref(),
            Some("Segoe UI Symbol")
        );
        // Misc Symbols skip Arial even where it has the glyph.
        assert_eq!(
            lead("\u{2660}", '\u{2660}').as_deref(),
            Some("Segoe UI Symbol")
        );
    }

    #[test]
    fn code_page_variants_map_to_core_windows_faces() {
        let f = windows_core_family;
        assert_eq!(f("Arial CYR", None), Some("Arial"));
        assert_eq!(f("ArialZqx", Some(0)), Some("Arial"));
        assert_eq!(f("Courier New CE", Some(0xEE)), Some("Courier New"));
        assert_eq!(f("Courier Zqx", None), Some("Courier New"));
        assert_eq!(
            f("Times New Roman CYR", Some(0xCC)),
            Some("Times New Roman")
        );
        assert_eq!(
            f("Times New Roman Greek", Some(0xA1)),
            Some("Times New Roman")
        );
        assert_eq!(f("Times New Roman CYR", Some(0)), None);
        assert_eq!(f("Times New Roman CE", Some(0xEE)), None);
        assert_eq!(f("Verdana CYR", Some(0xCC)), None);
    }

    #[test]
    fn missing_fonts_resolve_as_word_does() {
        // Rows of the fixture fonts/missing_font_substitution.
        type Entry<'a> = Option<(&'a str, FontFamily, Option<&'a str>)>;
        let resolve_text = |text: &str, run: &str, entry: Entry| {
            let table: FontTable = entry
                .map(|(name, family, alt)| {
                    let alt_name = alt.map(Into::into);
                    let e = crate::model::FontTableEntry {
                        alt_name,
                        family,
                        charset: None,
                        latin_code_page: true,
                        thaana: false,
                    };
                    (name.to_string(), e)
                })
                .into_iter()
                .collect();
            let mut next = 0;
            let mut alloc = || {
                next += 1;
                Ref::new(next)
            };
            let chars: FastSet<char> = text.chars().collect();
            let ctx = FontContext {
                embedded_fonts: &EmbeddedFonts::new(),
                font_table: &table,
                used_chars: &chars,
                word_text: true,
                shaped: true,
                extra_glyphs: None,
                ligature_text: "",
                figure_text: &[],
                composition_text: "",
                font_index: discovery::test_index(),
                font_files: &FontFiles::default(),
            };
            let entry = register_font(
                &mut Pdf::new(),
                run,
                false,
                false,
                "F1".into(),
                &mut alloc,
                &ctx,
            );
            let Some(FontSource::File(path)) = entry.font_source else {
                panic!("resolved to a file");
            };
            path.file_name().unwrap().to_string_lossy().to_lowercase()
        };
        let resolve = |run: &str, entry: Entry| resolve_text("Ab", run, entry);
        use FontFamily::*;
        let aptos = Some("Aptos");
        // The altName only stands in for a missing font.
        assert_eq!(
            resolve("Calibri", Some(("Calibri", Swiss, aptos))),
            "calibri.ttf"
        );
        assert_eq!(
            resolve("Zqx Dalt", Some(("Zqx Dalt", Swiss, aptos))),
            "aptos.ttf"
        );
        // No usable altName: Cambria for roman or no entry, Calibri otherwise.
        assert_eq!(
            resolve("Zqx Broman", Some(("Zqx Broman", Roman, None))),
            "cambria.ttc"
        );
        assert_eq!(
            resolve("Zqx Bauto", Some(("Zqx Bauto", Auto, Some("sans-serif")))),
            "calibri.ttf"
        );
        assert_eq!(resolve("Zqx Alpha", None), "cambria.ttc");
        // Han text: SimSun without an entry, by charset and family with one.
        assert_eq!(resolve_text("摘要", "Zqx Han", None), "simsun.ttc");
        assert_eq!(resolve_text("摘要", "楷体_GB2312", None), "simsun.ttc");
        assert_eq!(resolve_text("한국어", "Zqx Hangul", None), "malgun.ttf");
        assert_eq!(
            resolve_text("摘要", "Zqx Hauto", Some(("Zqx Hauto", Auto, None))),
            "msyh.ttc"
        );
        // A "X;Y" run has no entry even when "X" does.
        assert_eq!(
            resolve("Zqx Elist;sans-serif", Some(("Zqx Elist", Auto, None))),
            "cambria.ttc"
        );
        // Windows' and Word's own name mappings beat the altName.
        assert_eq!(
            resolve("Helvetica", Some(("Helvetica", Swiss, aptos))),
            "arial.ttf"
        );
        // Helvetica Neue is Sylfaen (under its Office cloud-cache file name)
        // where no face or only Apple's system face has the name.
        assert_eq!(resolve("Helvetica Neue", None), "40127598111.ttf");
        assert_eq!(resolve("Liberation Sans", None), "arial.ttf");
        assert_eq!(
            resolve("Arial CYR", Some(("Arial CYR", Roman, None))),
            "arial.ttf"
        );
        // A face's full name resolves to that face of its family, not to the
        // missing-font fallback.
        assert_eq!(
            resolve("Arial Bold", Some(("Arial Bold", Roman, None))),
            "arialbd.ttf"
        );
        assert_eq!(
            resolve(
                "Arial Bold",
                Some(("Arial Bold", Auto, Some("Courier New")))
            ),
            "courier new.ttf"
        );
    }

    #[test]
    fn a_supplied_helvetica_neue_is_no_mac_only_face() {
        // Apple's own file stands in for a copy the caller supplies.
        let Ok(data) = std::fs::read("/System/Library/Fonts/HelveticaNeue.ttc") else {
            return;
        };
        let index = discovery::test_index();
        assert!(index.is_mac_only_family("Helvetica Neue"));
        let mut fonts = crate::fonts::memory::MemoryFonts::default();
        fonts.add(data);
        let _installed = crate::fonts::memory::install(&std::sync::Arc::new(fonts));
        assert!(!index.is_mac_only_family("Helvetica Neue"));
    }

    #[test]
    fn non_drawing_format_chars_are_not_missing_or_embedded() {
        const UNMAPPED: &[u8] = include_bytes!("testdata/nb-hyphen-none.ttf");
        const MAPPED: &[u8] = include_bytes!("testdata/zero-width-controls.ttf");
        let ignored = [
            '\u{200B}', '\u{200C}', '\u{200D}', '\u{200E}', '\u{200F}', '\u{FEFF}',
        ];
        let growing = ['\u{2060}', '\u{2064}'];
        let chars: FastSet<char> = ['1', '2']
            .into_iter()
            .chain(ignored)
            .chain(growing)
            .collect();
        let empty_index = FontIndex::for_setup(
            &crate::ConvertOptions::new()
                .system_fonts(false)
                .font_setup(),
        );

        // Test both a face lacking all six controls and one that maps all six.
        for font_bytes in [UNMAPPED, MAPPED] {
            let mut mem = super::memory::MemoryFonts::default();
            assert_eq!(mem.add(font_bytes.to_vec()), 1);
            let _guard = super::memory::install(&std::sync::Arc::new(mem));
            let mut next = 0;
            let mut alloc = || {
                next += 1;
                Ref::new(next)
            };
            let ctx = FontContext {
                embedded_fonts: &EmbeddedFonts::new(),
                font_table: &FontTable::default(),
                used_chars: &chars,
                word_text: true,
                shaped: true,
                ligature_text: "",
                figure_text: &[],
                composition_text: "",
                extra_glyphs: None,
                font_index: empty_index,
                font_files: &FontFiles::default(),
            };
            let entry = register_font(
                &mut Pdf::new(),
                "NB Hyphen Fixture none",
                false,
                false,
                "F1".into(),
                &mut alloc,
                &ctx,
            );
            let cmap = entry.char_to_gid.as_ref().expect("resolved synthetic font");
            for ch in ignored {
                assert!(
                    !entry.missing_chars.contains(&ch),
                    "U+{:04X} should not trigger fallback",
                    ch as u32
                );
                assert!(
                    !cmap.contains_key(&ch),
                    "U+{:04X} should not be embedded in cmap",
                    ch as u32
                );
                assert_eq!(entry.char_width_1000(ch), 0.0);
            }
            for ch in growing {
                assert!(
                    entry.missing_chars.contains(&ch),
                    "U+{:04X} should still trigger fallback",
                    ch as u32
                );
            }
        }
    }
}
