use std::cell::Cell;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};

use super::media::{MediaParts, read_image_from_zip};
use super::styles::{ParagraphStyle, parse_font_size, rfonts_ascii_name};
use super::vml_shape::vml_style_prop;
use super::{
    REL_NS, VML_NS, WML_NS, parse_hex_color, parse_pt, twips_attr, wml, wml_attr, wml_bool,
};
use crate::model::{
    Alignment, EmbeddedImage, ImageFormat, LabelPicture, LabelRevision, LabelSuffix, ListItem,
    Paragraph, Run,
};
use pdf_writer::types::ListNumbering;

#[derive(Clone, Default)]
pub(super) struct LevelDef {
    pub(super) num_fmt: String,
    pub(super) lvl_text: String,
    pub(super) indent_left: f32,
    pub(super) indent_hanging: f32,
    pub(super) tab_stop: Option<f32>,
    pub(super) start: u32,
    pub(super) label_font_size: Option<f32>,
    pub(super) label_vert_align: Option<String>,
    /// The level's own b, i and color, None when it leaves them to the
    /// paragraph mark (Some(None) is color="auto").
    pub(super) label_bold: Option<bool>,
    pub(super) label_italic: Option<bool>,
    pub(super) label_caps: Option<bool>,
    pub(super) label_color: Option<Option<[u8; 3]>>,
    /// The level's own `w:highlight` name, resolved with the document's
    /// highlight palette (`NumberingInfo::css_highlights`).
    pub(super) label_highlight: Option<String>,
    pub(super) suff: String,
    pub(super) jc: Alignment,
    pub(super) label_font: Option<String>,
    /// `w:lvlPicBulletId`: the `w:numPicBullet` drawn as the bullet.
    pub(super) pic_bullet: Option<String>,
    /// §17.9.4 isLgl: render every %N reference in this level's lvlText as
    /// decimal regardless of the referenced level's own numFmt.
    pub(super) is_lgl: bool,
    /// §17.9.10 lvlRestart: 1-based level whose use restarts this level (that
    /// level "or any earlier"). `Some(0)` = never restart; `None` = default
    /// (restart on any earlier level).
    pub(super) lvl_restart: Option<u32>,
    /// §17.9.23 pStyle: styleId this level is associated with. A paragraph using
    /// that style picks THIS level regardless of the style's numPr ilvl.
    pub(super) pstyle: Option<String>,
}

#[derive(Default)]
pub(super) struct ListLabelInfo {
    pub(super) indent_left: f32,
    pub(super) indent_hanging: f32,
    pub(super) tab_stop: Option<f32>,
    pub(super) label: String,
    /// `Paragraph::list_number`.
    pub(super) number: String,
    pub(super) font: Option<String>,
    pub(super) east_asia_font: Option<String>,
    pub(super) font_size: Option<f32>,
    pub(super) line_font_size: Option<f32>,
    pub(super) rise: f32,
    pub(super) bold: bool,
    pub(super) italic: bool,
    pub(super) color: Option<[u8; 3]>,
    pub(super) highlight: Option<[u8; 3]>,
    /// Markup view: the item is a tracked deletion or insertion.
    pub(super) revision: Option<LabelRevision>,
    /// Markup view: chars of the original number in a renumbered live item's label.
    pub(super) renumbered: Option<usize>,
    pub(super) suff: String,
    pub(super) jc: Alignment,
    pub(super) picture: Option<LabelPicture>,
    /// None when the paragraph shows no label.
    pub(super) item: Option<ListItem>,
}

impl ListLabelInfo {
    /// A default Paragraph carrying this label: the `..` base of the body and
    /// cell paragraph literals. The indents and the num tab stay with the
    /// caller, which merges them with the paragraph's own.
    pub(super) fn into_paragraph(self) -> Paragraph {
        Paragraph {
            list_label: self.label,
            list_number: self.number,
            list_label_font: self.font,
            list_label_east_asia_font: self.east_asia_font,
            list_label_font_size: self.font_size,
            list_label_line_font_size: self.line_font_size,
            list_label_rise: self.rise,
            list_label_bold: self.bold,
            list_label_italic: self.italic,
            list_label_color: self.color,
            list_label_highlight: self.highlight,
            list_label_revision: self.revision,
            list_label_renumbered: self.renumbered,
            list_label_jc: self.jc,
            list_label_suff: label_suffix(&self.suff),
            list_label_picture: self.picture,
            list_item: self.item,
            ..Paragraph::default()
        }
    }
}

/// The tagged L's `/ListNumbering`: the level's number format, or for
/// bullets the glyph (Word's own Symbol •, Courier New o and Wingdings ▪, in
/// their private-use or Unicode form). Word itself says None for a Unicode
/// bullet in a text font.
fn list_numbering(num_fmt: &str, label: &str) -> ListNumbering {
    match num_fmt {
        "bullet" => match label.chars().next() {
            // Symbol draws its 0xB7 (·) as a bullet.
            Some('\u{F0B7}' | '\u{F06C}' | '•' | '●' | '·') => ListNumbering::Disc,
            Some('o' | '◦' | '○') => ListNumbering::Circle,
            Some('\u{F0A7}' | '\u{F06E}' | '▪' | '■') => ListNumbering::Square,
            _ => ListNumbering::None,
        },
        "decimal" | "decimalZero" => ListNumbering::Decimal,
        "lowerRoman" => ListNumbering::LowerRoman,
        "upperRoman" => ListNumbering::UpperRoman,
        "lowerLetter" => ListNumbering::LowerAlpha,
        "upperLetter" => ListNumbering::UpperAlpha,
        _ => ListNumbering::None,
    }
}

/// List numbering state carried across one story's paragraphs (body,
/// header, endnotes…), keyed by abstract list id so every numId sharing an
/// abstract definition shares one counter stream.
#[derive(Default)]
pub(super) struct ListCounters {
    /// Current value per (abstract list, level).
    pub(super) counters: HashMap<(u32, u8), u32>,
    /// The same counters as the original document had them, before the
    /// tracked changes: deleted items count, inserted ones do not
    /// (`ItemRevision`). Equal to `counters` outside the markup view.
    pub(super) original: HashMap<(u32, u8), u32>,
    /// Level most recently used per abstract list.
    pub(super) last_seen_level: HashMap<u32, u8>,
    /// (numId, level) startOverrides already applied.
    pub(super) applied_overrides: HashSet<(u32, u8)>,
}

#[derive(Default)]
pub(super) struct NumberingInfo {
    pub(super) abstract_nums: HashMap<String, HashMap<u8, LevelDef>>,
    pub(super) num_to_abstract: HashMap<String, String>,
    pub(super) start_overrides: HashMap<String, HashMap<u8, u32>>,
    /// Full per-level redefinitions from w:num/w:lvlOverride/w:lvl (§17.9.5),
    /// keyed by numId. These replace the abstract level entirely.
    pub(super) level_overrides: HashMap<String, HashMap<u8, LevelDef>>,
    /// The document's highlight palette (`ThemeFonts::css_highlights`).
    pub(super) css_highlights: bool,
    pub(super) picture_bullets: Vec<PictureBullet>,
}

/// A `w:numPicBullet`: its id, its picture at the size its VML shape gives,
/// and whether a paragraph draws it.
pub(super) struct PictureBullet {
    id: String,
    image: EmbeddedImage,
    used: Cell<bool>,
}

impl NumberingInfo {
    /// `Document::picture_bullets`.
    pub(super) fn used_picture_bullets(&self) -> Vec<Option<EmbeddedImage>> {
        self.picture_bullets
            .iter()
            .map(|b| b.used.get().then(|| b.image.clone()))
            .collect()
    }
}

fn parse_level_def(lvl: roxmltree::Node) -> Option<(u8, LevelDef)> {
    let ilvl = lvl
        .attribute((WML_NS, "ilvl"))
        .and_then(|v| v.parse::<u8>().ok())?;
    let lvl_text = wml_attr(lvl, "lvlText").unwrap_or("").to_string();
    // §17.9.17: an omitted numFmt means decimal. Keep the bullet fallback
    // only for symbol-style lvlText without %N placeholders, where decimal
    // would drop the bullet glyph's symbol font.
    let num_fmt = wml_attr(lvl, "numFmt")
        .map(|s| s.to_string())
        .unwrap_or_else(|| {
            let has_placeholder = placeholder_starts(&lvl_text).next().is_some();
            if has_placeholder { "decimal" } else { "bullet" }.to_string()
        });
    let start = wml_attr(lvl, "start")
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(1);
    let ppr = wml(lvl, "pPr");
    let ind = ppr.and_then(|p| wml(p, "ind"));
    let indent_left = ind
        .and_then(|n| twips_attr(n, "start").or_else(|| twips_attr(n, "left")))
        .unwrap_or(0.0);
    let indent_hanging = ind.and_then(|n| twips_attr(n, "hanging")).unwrap_or(0.0);
    let tab_stop = ppr.and_then(|p| wml(p, "tabs")).and_then(|tabs| {
        tabs.children()
            .filter(|n| n.has_tag_name((WML_NS, "tab")))
            .find_map(|t| twips_attr(t, "pos"))
    });
    let rpr = wml(lvl, "rPr");
    // §17.3.2.26: characters past U+007F take the hAnsi font. Word draws
    // welsh_palliative_care_abstract_form's "·" marker (ascii Lucida Grande,
    // hAnsi Symbol) as Symbol's large bullet.
    let rpr_font = rpr.and_then(|r| {
        let hansi = (!lvl_text.is_ascii())
            .then(|| wml(r, "rFonts")?.attribute((WML_NS, "hAnsi")))
            .flatten();
        hansi.map(str::to_string).or_else(|| rfonts_ascii_name(r))
    });
    let label_font_size = rpr.and_then(parse_font_size);
    let label_vert_align = rpr
        .and_then(|r| wml_attr(r, "vertAlign"))
        .map(str::to_string);
    let label_bold = rpr.and_then(|r| wml_bool(r, "b"));
    let label_italic = rpr.and_then(|r| wml_bool(r, "i"));
    let label_caps = rpr.and_then(|r| wml_bool(r, "caps"));
    let label_color = rpr.and_then(|r| wml_attr(r, "color")).map(parse_hex_color);
    let label_highlight = rpr
        .and_then(|r| wml_attr(r, "highlight"))
        .map(str::to_string);
    let suff = wml_attr(lvl, "suff").unwrap_or("tab").to_string();
    let pic_bullet = wml_attr(lvl, "lvlPicBulletId").map(str::to_string);
    let jc = match wml_attr(lvl, "lvlJc") {
        Some("center") => Alignment::Center,
        Some("right" | "end") => Alignment::Right,
        _ => Alignment::Left,
    };
    let is_lgl = wml_bool(lvl, "isLgl").unwrap_or(false);
    let lvl_restart = wml_attr(lvl, "lvlRestart").and_then(|v| v.parse::<u32>().ok());
    let pstyle = wml_attr(lvl, "pStyle").map(|s| s.to_string());
    Some((
        ilvl,
        LevelDef {
            num_fmt,
            lvl_text,
            indent_left,
            indent_hanging,
            tab_stop,
            start,
            label_font_size,
            label_vert_align,
            label_bold,
            label_italic,
            label_caps,
            label_color,
            label_highlight,
            suff,
            jc,
            label_font: rpr_font,
            pic_bullet,
            is_lgl,
            lvl_restart,
            pstyle,
        },
    ))
}

pub(super) fn parse_numbering<R: Read + Seek>(
    zip: &mut zip::ZipArchive<R>,
    media: &mut MediaParts,
) -> NumberingInfo {
    let Some(xml_content) = super::read_zip_text(zip, "word/numbering.xml") else {
        return NumberingInfo::default();
    };
    let Ok(xml) = roxmltree::Document::parse(&xml_content) else {
        return NumberingInfo::default();
    };

    let mut abstract_nums = HashMap::new();
    let mut num_to_abstract = HashMap::new();
    let mut num_style_link = HashMap::new();
    let mut style_link_target = HashMap::new();
    let mut start_overrides = HashMap::new();
    let mut level_overrides = HashMap::new();
    let mut inherit_start: Vec<(String, String, u8)> = Vec::new();
    let mut picture_bullets = Vec::new();
    let mut rels = None;

    let root = xml.root_element();

    for node in root.children() {
        if node.tag_name().namespace() != Some(WML_NS) {
            continue;
        }
        match node.tag_name().name() {
            "numPicBullet" => {
                // Word writes the picture as VML, inside an mc:Choice when it
                // adds a DrawingML copy (saudi_valuers_board_candidacy_form).
                // ponytail: a numPicBullet holding only a w:drawing is not read.
                let image = node
                    .descendants()
                    .find(|n| n.has_tag_name((VML_NS, "imagedata")))
                    .and_then(|data| {
                        let style = data.parent()?.attribute("style")?;
                        let pt = |key| vml_style_prop(style, key).and_then(parse_pt);
                        let rels = rels.get_or_insert_with(|| {
                            super::relationships::parse_part_relationships(
                                zip,
                                "word/numbering.xml",
                            )
                        });
                        let id = data.attribute((REL_NS, "id"))?;
                        read_image_from_zip(id, rels, zip, media, pt("width")?, pt("height")?)
                    });
                if let (Some(id), Some(image)) = (node.attribute((WML_NS, "numPicBulletId")), image)
                {
                    picture_bullets.push(PictureBullet {
                        id: id.to_string(),
                        image,
                        used: Cell::new(false),
                    });
                }
            }
            "abstractNum" => {
                let Some(abs_id) = node.attribute((WML_NS, "abstractNumId")) else {
                    continue;
                };
                let levels: HashMap<u8, LevelDef> = node
                    .children()
                    .filter(|n| n.has_tag_name((WML_NS, "lvl")))
                    .filter_map(parse_level_def)
                    .collect();
                abstract_nums.insert(abs_id.to_string(), levels);
                if let Some(link) = wml_attr(node, "numStyleLink") {
                    num_style_link.insert(abs_id.to_string(), link.to_string());
                }
                if let Some(link) = wml_attr(node, "styleLink") {
                    style_link_target.insert(link.to_string(), abs_id.to_string());
                }
            }
            "num" => {
                let Some(num_id) = node.attribute((WML_NS, "numId")) else {
                    continue;
                };
                let Some(abs_id) = wml_attr(node, "abstractNumId") else {
                    continue;
                };
                num_to_abstract.insert(num_id.to_string(), abs_id.to_string());
                let mut starts: HashMap<u8, u32> = HashMap::new();
                let mut lvl_defs: HashMap<u8, LevelDef> = HashMap::new();
                for ovr in node
                    .children()
                    .filter(|n| n.has_tag_name((WML_NS, "lvlOverride")))
                {
                    let ovr_ilvl = ovr
                        .attribute((WML_NS, "ilvl"))
                        .and_then(|v| v.parse::<u8>().ok());
                    if let (Some(ilvl), Some(val)) = (
                        ovr_ilvl,
                        wml_attr(ovr, "startOverride").and_then(|v| v.parse::<u32>().ok()),
                    ) {
                        starts.insert(ilvl, val);
                    }
                    // Full level redefinition (§17.9.5) — replaces the
                    // abstract level entirely.
                    if let Some(lvl) = wml(ovr, "lvl")
                        && let Some((ilvl, def)) = parse_level_def(lvl)
                    {
                        // Except a start it leaves out: Word numbers a run of
                        // one-item lists overriding only numFmt/lvlText 2.,
                        // 3., 4. from their abstract levels' starts.
                        if wml(lvl, "start").is_none() {
                            inherit_start.push((num_id.to_string(), abs_id.to_string(), ilvl));
                        }
                        lvl_defs.insert(ilvl, def);
                    }
                }
                if !starts.is_empty() {
                    start_overrides.insert(num_id.to_string(), starts);
                }
                if !lvl_defs.is_empty() {
                    level_overrides.insert(num_id.to_string(), lvl_defs);
                }
            }
            _ => {}
        }
    }

    for (num_id, abs_id, ilvl) in inherit_start {
        let start = abstract_nums
            .get(&abs_id)
            .and_then(|l| l.get(&ilvl))
            .map(|d| d.start);
        if let (Some(start), Some(def)) = (
            start,
            level_overrides
                .get_mut(&num_id)
                .and_then(|m| m.get_mut(&ilvl)),
        ) {
            def.start = start;
        }
    }

    // Resolve numStyleLink → styleLink chains
    for (abs_id, style_name) in &num_style_link {
        let Some(target_abs_id) = style_link_target.get(style_name) else {
            continue;
        };
        let Some(source_levels) = abstract_nums.get(target_abs_id).cloned() else {
            continue;
        };
        if source_levels.is_empty() {
            continue;
        }
        let entry = abstract_nums.entry(abs_id.clone()).or_default();
        if entry.is_empty() {
            *entry = source_levels;
        }
    }

    NumberingInfo {
        abstract_nums,
        num_to_abstract,
        start_overrides,
        level_overrides,
        css_highlights: false,
        picture_bullets,
    }
}

fn to_roman(mut n: u32) -> String {
    const TABLE: &[(u32, &str)] = &[
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ];
    let mut result = String::new();
    for &(value, numeral) in TABLE {
        while n >= value {
            result.push_str(numeral);
            n -= value;
        }
    }
    result
}

fn to_letter(value: u32, base: u8) -> String {
    if value == 0 {
        return String::new();
    }
    let mut n = value - 1;
    let mut result = String::new();
    loop {
        result.insert(0, (base + (n % 26) as u8) as char);
        if n < 26 {
            break;
        }
        n = n / 26 - 1;
    }
    result
}

pub(crate) fn format_number(value: u32, num_fmt: &str) -> String {
    match num_fmt {
        "decimal" => value.to_string(),
        "decimalZero" => format!("{value:02}"),
        // No-break spaces: they keep the font's width under
        // balanceSingleByteDoubleByteWidth, which widens the literal spaces
        // around the field (Word: ningbo_tech_center's "- 1 -" keeps YaHei's
        // 4.2pt spaces at 14pt, the two before it take 7.0), and the number
        // never wraps apart.
        "numberInDash" => format!("-\u{a0}{value}\u{a0}-"),
        "lowerLetter" => to_letter(value, b'a'),
        "upperLetter" => to_letter(value, b'A'),
        "lowerRoman" => to_roman(value),
        "upperRoman" => to_roman(value).to_uppercase(),
        "decimalEnclosedCircle" => match value {
            // ①-⑳, ㉑-㉟, ㊱-㊿; Word falls back to decimal past 50
            1..=20 => char::from_u32(0x2460 + value - 1).unwrap().to_string(),
            21..=35 => char::from_u32(0x3251 + value - 21).unwrap().to_string(),
            36..=50 => char::from_u32(0x32B1 + value - 36).unwrap().to_string(),
            _ => value.to_string(),
        },
        "decimalFullWidth" => value
            .to_string()
            .chars()
            .map(|c| char::from_u32(0xFF10 + c as u32 - '0' as u32).unwrap())
            .collect(),
        "aiueoFullWidth" => {
            const AIUEO: [char; 46] = [
                'ア', 'イ', 'ウ', 'エ', 'オ', 'カ', 'キ', 'ク', 'ケ', 'コ', 'サ', 'シ', 'ス', 'セ',
                'ソ', 'タ', 'チ', 'ツ', 'テ', 'ト', 'ナ', 'ニ', 'ヌ', 'ネ', 'ノ', 'ハ', 'ヒ', 'フ',
                'ヘ', 'ホ', 'マ', 'ミ', 'ム', 'メ', 'モ', 'ヤ', 'ユ', 'ヨ', 'ラ', 'リ', 'ル', 'レ',
                'ロ', 'ワ', 'ヲ', 'ン',
            ];
            match value {
                1..=46 => AIUEO[value as usize - 1].to_string(),
                _ => value.to_string(),
            }
        }
        // East Asian counting, as the spec spells the sequences out. Below 100
        // the Chinese, Taiwanese and Japanese systems agree (一 … 十, 十一 …
        // 九十九; Word's 九、十、十一 in jinhu_nursing_room_usage_rules).
        // ponytail: from 100 only the "thousand" systems are written out
        // (一百零一, standard reading, no Word sample); the others fall back to
        // decimal until a fixture shows Word's 一○○ form.
        "taiwaneseCountingThousand" | "chineseCountingThousand" => cjk_counting(value),
        "taiwaneseCounting" | "chineseCounting" | "japaneseCounting" if value < 100 => {
            cjk_counting(value)
        }
        "ideographDigital" | "taiwaneseDigital" | "japaneseDigitalTenThousand" => value
            .to_string()
            .chars()
            .map(|c| CJK_DIGITS[c as usize - '0' as usize])
            .collect(),
        "ideographTraditional" if (1..=10).contains(&value) => {
            HEAVENLY_STEMS[value as usize - 1].to_string()
        }
        "ideographZodiac" if (1..=12).contains(&value) => {
            EARTHLY_BRANCHES[value as usize - 1].to_string()
        }
        "cardinalText" => english_words(value, false),
        "ordinalText" => english_words(value, true),
        "ordinal" => {
            let suffix = match (value % 10, value % 100) {
                (_, 11..=13) => "th",
                (1, _) => "st",
                (2, _) => "nd",
                (3, _) => "rd",
                _ => "th",
            };
            format!("{value}{suffix}")
        }
        "none" => String::new(),
        _ => value.to_string(),
    }
}

const CJK_DIGITS: [char; 10] = ['〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
const HEAVENLY_STEMS: [char; 10] = ['甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '壬', '癸'];
const EARTHLY_BRANCHES: [char; 12] = [
    '子', '丑', '寅', '卯', '辰', '巳', '午', '未', '申', '酉', '戌', '亥',
];

/// Chinese numerals with place words: 十, 十一, 二十, 一百零一, 一千一百一十.
fn cjk_counting(value: u32) -> String {
    if value == 0 || value > 9999 {
        return value.to_string();
    }
    let mut out = String::new();
    let mut gap = false;
    for (place, unit) in [(1000, Some('千')), (100, Some('百')), (10, Some('十')), (1, None)] {
        let digit = value / place % 10;
        if digit == 0 {
            gap = !out.is_empty();
            continue;
        }
        if gap {
            out.push('零');
            gap = false;
        }
        // Ten to nineteen drop the leading one: 十一, not 一十一.
        if !(place == 10 && digit == 1 && out.is_empty()) {
            out.push(CJK_DIGITS[digit as usize]);
        }
        out.extend(unit);
    }
    out
}

/// Word's cardinalText / ordinalText in English: "One", "Twenty-one",
/// "First", "Twenty-first".
// ponytail: English only; Word spells these in the paragraph's language.
fn english_words(value: u32, ordinal: bool) -> String {
    const ONES: [&str; 20] = [
        "zero",
        "one",
        "two",
        "three",
        "four",
        "five",
        "six",
        "seven",
        "eight",
        "nine",
        "ten",
        "eleven",
        "twelve",
        "thirteen",
        "fourteen",
        "fifteen",
        "sixteen",
        "seventeen",
        "eighteen",
        "nineteen",
    ];
    const ONES_TH: [&str; 20] = [
        "zeroth",
        "first",
        "second",
        "third",
        "fourth",
        "fifth",
        "sixth",
        "seventh",
        "eighth",
        "ninth",
        "tenth",
        "eleventh",
        "twelfth",
        "thirteenth",
        "fourteenth",
        "fifteenth",
        "sixteenth",
        "seventeenth",
        "eighteenth",
        "nineteenth",
    ];
    const TENS: [&str; 10] = [
        "", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety",
    ];
    fn below_100(n: u32, ordinal: bool) -> String {
        if n < 20 {
            return if ordinal {
                ONES_TH[n as usize]
            } else {
                ONES[n as usize]
            }
            .to_string();
        }
        let tens = TENS[(n / 10) as usize];
        match n % 10 {
            0 if ordinal => format!("{}ieth", &tens[..tens.len() - 1]),
            0 => tens.to_string(),
            u => format!("{tens}-{}", below_100(u, ordinal)),
        }
    }
    let words = if value < 100 {
        below_100(value, ordinal)
    } else if value < 1000 {
        let rest = value % 100;
        let hundreds = format!("{} hundred", ONES[(value / 100) as usize]);
        match rest {
            0 if ordinal => format!("{hundreds}th"),
            0 => hundreds,
            _ => format!("{hundreds} {}", below_100(rest, ordinal)),
        }
    } else {
        return value.to_string();
    };
    let mut c = words.chars();
    c.next()
        .map(|f| f.to_uppercase().chain(c).collect())
        .unwrap_or_default()
}

fn normalize_bullet_text(text: &str) -> String {
    text.chars()
        .map(|c| {
            let cp = c as u32;
            if (0xF000..=0xF0FF).contains(&cp) {
                symbol_pua_to_unicode(cp).unwrap_or(c)
            } else {
                c
            }
        })
        .collect()
}

fn symbol_pua_to_unicode(cp: u32) -> Option<char> {
    let sym = cp - 0xF000;
    let mapped = match sym {
        0xB7 => '\u{2022}', // bullet •
        0xA7 => '\u{25A0}', // black square ■ (Wingdings §)
        0xA8 => '\u{25CB}', // white circle ○
        0xD8 => '\u{2666}', // diamond ◆
        0x76 => '\u{221A}', // check mark √
        _ => return char::from_u32(sym),
    };
    Some(mapped)
}

/// §17.9.23: true if `style_id` is `owner` or transitively basedOn `owner`.
/// The level's pStyle link covers derived styles (e.g. a "(2nd Style)" heading
/// basedOn the base heading), which Word auto-numbers at the level.
fn style_matches_owner(
    style_id: Option<&str>,
    owner: &str,
    styles: &HashMap<String, ParagraphStyle>,
) -> bool {
    let mut cur = style_id;
    // bounded to avoid spinning on a malformed basedOn cycle
    for _ in 0..32 {
        match cur {
            Some(id) if id == owner => return true,
            Some(id) => cur = styles.get(id).and_then(|s| s.based_on.as_deref()),
            None => return false,
        }
    }
    false
}

/// A list item's tracked state, as it numbers in the markup view.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ItemRevision {
    /// Plain, or any item outside the markup view.
    Live,
    /// Its paragraph mark is a tracked insertion (in the author's colour):
    /// not in the original numbering. `true` when moved here.
    Inserted([u8; 3], bool),
    /// Mark and every run are tracked deletions: not in the final numbering.
    /// `true` when moved away.
    Deleted([u8; 3], bool),
}

pub(super) fn item_revision(p: roxmltree::Node, revisions: &super::Revisions) -> ItemRevision {
    if !revisions.markup {
        return ItemRevision::Live;
    }
    if let Some(rev) = fully_deleted_item(p) {
        return ItemRevision::Deleted(revisions.revision_color(rev), super::is_move(rev));
    }
    match super::mark_revision(p, "ins") {
        Some(rev) => ItemRevision::Inserted(revisions.revision_color(rev), super::is_move(rev)),
        None => ItemRevision::Live,
    }
}

/// A list paragraph whose mark and every run are tracked deletions: the
/// mark's `w:del`.
fn fully_deleted_item<'a>(p: roxmltree::Node<'a, 'a>) -> Option<roxmltree::Node<'a, 'a>> {
    let del = super::mark_revision(p, "del")?;
    p.descendants()
        .filter(|n| n.has_tag_name((WML_NS, "r")))
        .all(|r| {
            r.ancestors().skip(1).take_while(|a| *a != p).any(|a| {
                a.tag_name().namespace() == Some(WML_NS)
                    && matches!(a.tag_name().name(), "del" | "moveFrom")
            })
        })
        .then_some(del)
}

pub(super) fn parse_list_info(
    num_pr: Option<roxmltree::Node>,
    style_num_id: Option<&str>,
    style_num_ilvl: Option<u8>,
    effective_style_id: Option<&str>,
    paragraph_styles: &HashMap<String, ParagraphStyle>,
    numbering: &NumberingInfo,
    lists: &mut ListCounters,
    mark: Option<&Run>,
    revision: ItemRevision,
) -> ListLabelInfo {
    let ListCounters {
        counters,
        original,
        last_seen_level,
        applied_overrides,
    } = lists;
    let (num_id, ilvl) = if let Some(np) = num_pr {
        let nid = wml_attr(np, "numId");
        let il = wml_attr(np, "ilvl")
            .and_then(|v| v.parse::<u8>().ok())
            .unwrap_or(0);
        (nid, il)
    } else if let Some(sn) = style_num_id {
        (Some(sn), style_num_ilvl.unwrap_or(0))
    } else {
        return ListLabelInfo::default();
    };
    let Some(num_id_str) = num_id else {
        return ListLabelInfo::default();
    };
    if num_id_str == "0" {
        return ListLabelInfo::default();
    }
    let Some(abs_id) = numbering.num_to_abstract.get(num_id_str) else {
        return ListLabelInfo::default();
    };
    let Some(levels) = numbering.abstract_nums.get(abs_id.as_str()) else {
        return ListLabelInfo::default();
    };
    // lvlOverride level redefinitions on the numId replace abstract levels.
    let num_lvl_overrides = numbering.level_overrides.get(num_id_str);
    let lookup_level = |lvl: u8| -> Option<&LevelDef> {
        num_lvl_overrides
            .and_then(|m| m.get(&lvl))
            .or_else(|| levels.get(&lvl))
    };
    let Some(def) = lookup_level(ilvl) else {
        return ListLabelInfo::default();
    };

    // §17.9.23: a level's pStyle names the single paragraph style that
    // auto-numbers at that level. When numbering is inherited from a style (no
    // direct paragraph numPr) and the resolved level is owned by a DIFFERENT
    // style, Word suppresses the number — the paragraph keeps the list indent
    // and sits at the hanging position, with no label and no counter advance.
    // The link applies to derived styles too: "SH Heading 2 (2nd Style)"
    // (basedOn "SH Heading 2") inherits the level's numbering and Word numbers
    // it like its base, so walk the basedOn chain rather than matching the
    // named style only.
    if num_pr.is_none()
        && let Some(owner) = def.pstyle.as_deref()
        && !style_matches_owner(effective_style_id, owner, paragraph_styles)
    {
        return ListLabelInfo {
            indent_left: def.indent_left,
            indent_hanging: def.indent_hanging,
            tab_stop: def.tab_stop,
            ..ListLabelInfo::default()
        };
    }

    // Key counters by abstractNumId so all numIds sharing the same
    // abstract definition share a single counter stream.
    let abs_key: u32 = abs_id.parse().unwrap_or(0);

    // Reset deeper-level counters when returning to a higher level, honoring
    // each deeper level's §17.9.10 lvlRestart. The trigger is the level we just
    // moved to (`ilvl`). Default (None) restarts on any earlier level; Some(0)
    // never restarts; Some(k) restarts only when the trigger level is `k` "or
    // any earlier" (0-based ilvl < k), and is ignored when k names a level
    // deeper than the deeper level itself (k > deeper+1) → default restart.
    if let Some(&prev) = last_seen_level.get(&abs_key) {
        for deeper in (ilvl + 1)..=prev {
            let restarts = match lookup_level(deeper).and_then(|d| d.lvl_restart) {
                Some(0) => false,
                Some(k) if k <= (deeper as u32) + 1 => (ilvl as u32) < k,
                _ => true,
            };
            if restarts {
                counters.remove(&(abs_key, deeper));
                original.remove(&(abs_key, deeper));
            }
        }
    }
    last_seen_level.insert(abs_key, ilvl);

    // Apply startOverride: when a numId carries a restart directive,
    // force-reset the shared counter on first encounter.
    let override_start = numbering
        .start_overrides
        .get(num_id_str)
        .and_then(|m| m.get(&ilvl))
        .copied();
    let num_key_original: u32 = num_id_str.parse().unwrap_or(0);
    if let Some(restart) = override_start
        && applied_overrides.insert((num_key_original, ilvl))
    {
        // First time seeing this numId+ilvl override — reset the
        // shared counter so the next increment produces restart.
        counters.insert((abs_key, ilvl), restart - 1);
        original.insert((abs_key, ilvl), restart - 1);
    }

    let start = override_start.unwrap_or(def.start);
    // Markup view: Word numbers a deleted item by the original document's
    // numbering (plain and deleted items) and a live one by the final
    // numbering (plain and inserted); a live item whose two numbers differ
    // shows both, the original first (Word for Mac probe p11b, 2026-11-05:
    // A plain, B C deleted, D plain, E F inserted, G deleted, H plain number
    // 1, 2, 3, "4.2.", 3, 4, 5, "6.5."; a list of only deleted items counts
    // 1, 2, 3). An item whose mark alone is deleted still has live text and
    // numbers as live (corpus: 1.2, 1.3, 1.4 under deleted marks).
    let advance = |stream: &mut HashMap<(u32, u8), u32>| {
        *stream
            .entry((abs_key, ilvl))
            .and_modify(|c| *c += 1)
            .or_insert(start)
    };
    let (final_counter, original_counter) = match revision {
        ItemRevision::Live => (Some(advance(counters)), Some(advance(original))),
        ItemRevision::Inserted(..) => (Some(advance(counters)), None),
        // A moved-away item also shows the level's start number as its final
        // one, without taking a number (Word for Mac probes 2026-11-09:
        // plain, plain, two moved away, plain number 1, 2, "3.1.", "4.1.",
        // "5.3."; in a list starting at 5, "7.5.", "8.5.").
        ItemRevision::Deleted(_, true) => (Some(start), Some(advance(original))),
        ItemRevision::Deleted(..) => (None, Some(advance(original))),
    };
    // The label is coloured and struck or underlined like the item's text
    // (probe p11b: "2." struck in the author's colour before "B deleted",
    // "3." underlined before "E inserted").
    let (label_revision, revision_color) = match revision {
        ItemRevision::Live => (None, None),
        ItemRevision::Inserted(c, moved) | ItemRevision::Deleted(c, moved) => {
            let deleted = matches!(revision, ItemRevision::Deleted(..));
            (Some(LabelRevision { deleted, moved }), Some(c))
        }
    };
    let mut renumbered: Option<usize> = None;
    let (stream, current_counter) = match (final_counter, original_counter) {
        (Some(c), _) => (&*counters, c),
        (None, o) => (&*original, o.unwrap_or(start)),
    };

    let is_bullet = def.num_fmt == "bullet";
    let original_had_pua = is_bullet
        && def
            .lvl_text
            .chars()
            .any(|c| (0xF000..=0xF0FF).contains(&(c as u32)));
    let (label, number) = if is_bullet {
        let label = if original_had_pua && def.label_font.is_some() {
            // Keep PUA chars for symbol fonts — their cmaps expect PUA encoding
            def.lvl_text.clone()
        } else {
            let text = normalize_bullet_text(&def.lvl_text);
            if text.is_empty() {
                "\u{2022}".to_string()
            } else {
                text
            }
        };
        (label, String::new())
    } else {
        let expand = |template: &str, stream: &HashMap<(u32, u8), u32>, current: u32| {
            let mut label = template.to_string();
            for lvl_idx in 0..9u8 {
                let placeholder = format!("%{}", lvl_idx + 1);
                if label.contains(&placeholder) {
                    let ref_def = lookup_level(lvl_idx);
                    let lvl_counter = if lvl_idx == ilvl {
                        current
                    } else {
                        stream
                            .get(&(abs_key, lvl_idx))
                            .copied()
                            .unwrap_or(ref_def.map(|d| d.start).unwrap_or(1))
                    };
                    // §17.9.4: isLgl shows every referenced level in Arabic
                    // numerals; decimalZero already is one ("Section 1.01" under
                    // a cardinalText "Article One" level).
                    let fmt = ref_def.map(|d| d.num_fmt.as_str()).unwrap_or("decimal");
                    let lvl_fmt = if def.is_lgl && fmt != "decimalZero" {
                        "decimal"
                    } else {
                        fmt
                    };
                    label = label.replace(&placeholder, &format_number(lvl_counter, lvl_fmt));
                }
            }
            label
        };
        let mut label = expand(&def.lvl_text, stream, current_counter);
        if let (Some(f), Some(o)) = (final_counter, original_counter)
            && f != o
        {
            // Word strikes the original number and underlines the final one
            // in its numbering-change colour (p11b: "4." struck, "2."
            // underlined, both 0078D4 with a single author).
            let orig = expand(&def.lvl_text, original, o);
            renumbered = Some(orig.chars().count());
            label = orig + &label;
        }
        (
            label,
            expand(placeholder_span(&def.lvl_text), stream, current_counter),
        )
    };
    let picture = def.pic_bullet.as_deref().and_then(|id| {
        let bullets = &numbering.picture_bullets;
        let bullet = bullets.iter().position(|b| b.id == id)?;
        let image = &bullets[bullet].image;
        // A raster's natural height is its pixel rows at 96 per inch; a
        // metafile has none apart from its shape's.
        let natural = match image.format {
            ImageFormat::Emf | ImageFormat::Svg => image.display_height,
            _ => image.pixel_height as f32 * 0.75,
        };
        (natural > 0.0).then(|| {
            bullets[bullet].used.set(true);
            LabelPicture {
                bullet,
                width: image.display_width / natural,
                height: image.display_height / natural,
            }
        })
    });
    // The mark's caps reach the label too: uk_commercial's SH Schedule
    // Heading style numbers its empty paragraphs "SCHEDULE 1".
    let (label, number) = if def.label_caps.unwrap_or(mark.is_some_and(|m| m.caps)) {
        (label.to_uppercase(), number.to_uppercase())
    } else {
        (label, number)
    };
    // Word draws a list label in the paragraph mark's format under the
    // level's own rPr; the text runs never count. Probed on k4's "5." (mark
    // without rPr, Arial 10pt text): the label is Calibri 11pt from
    // docDefaults; a Courier New 14pt mark draws a Courier New 14pt label;
    // mark b, i and color reach the label; a level rFonts beats the mark's
    // font; a bold italic blue first run changes nothing. A level's b="0"
    // and color="auto" undo the mark's (renewable_dispatch's ListSubhead1:
    // bold style, regular black "4.").
    let font_size = def.label_font_size.or(mark.map(|m| m.font_size));
    // Rise per em, as for a script run (`vert_y_offset`).
    let script_rise = match def.label_vert_align.as_deref() {
        Some("superscript") => 0.35,
        Some("subscript") => -0.14,
        _ => 0.0,
    };
    ListLabelInfo {
        indent_left: def.indent_left,
        indent_hanging: def.indent_hanging,
        tab_stop: def.tab_stop,
        font: def
            .label_font
            .clone()
            .or_else(|| mark.map(|m| m.font_name.clone())),
        east_asia_font: mark.and_then(|m| m.east_asia_font_name.clone()),
        // Sized and raised as a superscript run (swiss_materials' numbers:
        // 11.5pt level, Word draws 7.5pt, 4pt up).
        font_size: font_size.map(|s| {
            if script_rise == 0.0 {
                s
            } else {
                // ponytail: 0.65 is the common OS/2 script size; runs use
                // the face's own ratio, which needs the font loaded.
                (s * 0.65 * 2.0).round() / 2.0
            }
        }),
        line_font_size: font_size.filter(|_| script_rise != 0.0),
        rise: font_size.map_or(0.0, |s| s * script_rise),
        bold: def.label_bold.unwrap_or(mark.is_some_and(|m| m.bold)),
        italic: def.label_italic.unwrap_or(mark.is_some_and(|m| m.italic)),
        color: revision_color
            .or(renumbered.map(|_| [0x00, 0x78, 0xD4]))
            .or(def.label_color.unwrap_or(mark.and_then(|m| m.color))),
        // A level's highlight marks its label and tab like the mark's
        // (Word online probe 2026-12-05: a cyan level highlight on items whose
        // text is plain or yellow).
        highlight: def
            .label_highlight
            .as_deref()
            .and_then(|n| super::highlight_color(n, numbering.css_highlights))
            .or(mark.and_then(|m| m.highlight)),
        revision: label_revision,
        renumbered,
        suff: def.suff.clone(),
        jc: def.jc,
        picture,
        item: Some(ListItem {
            level: ilvl,
            list_id: abs_key,
            numbering: list_numbering(&def.num_fmt, &label),
        }),
        label,
        number,
    }
}

/// The part of a lvlText from its first `%N` placeholder to the end of its
/// last: the numbers and the delimiters between them, without the literal
/// text around ("第 %1 章" → "%1", "%1.%2." → "%1.%2"), as STYLEREF `\t`
/// shows them.
fn placeholder_span(lvl_text: &str) -> &str {
    let mut starts = placeholder_starts(lvl_text);
    let Some(first) = starts.next() else {
        return "";
    };
    let last = starts.last().unwrap_or(first);
    &lvl_text[first..last + 2]
}

/// Byte offsets of a lvlText's `%N` placeholders.
fn placeholder_starts(lvl_text: &str) -> impl Iterator<Item = usize> + '_ {
    lvl_text
        .as_bytes()
        .windows(2)
        .enumerate()
        .filter(|(_, w)| w[0] == b'%' && w[1].is_ascii_digit())
        .map(|(i, _)| i)
}

pub(super) fn label_suffix(suff: &str) -> LabelSuffix {
    match suff {
        "space" => LabelSuffix::Space,
        "nothing" => LabelSuffix::Nothing,
        _ => LabelSuffix::Tab,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn picture_bullet_reaches_the_paragraphs_that_use_it() {
        let ns = format!(
            r#"xmlns:w="{WML_NS}" xmlns:v="{VML_NS}" xmlns:r="{REL_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#
        );
        let pict = |rid: &str| {
            format!(
                r#"<w:pict><v:shapetype id="t75"/><v:shape style="width:22.5pt;height:45pt"><v:imagedata r:id="{rid}"/></v:shape></w:pict>"#
            )
        };
        // The second as Word 2010+ writes it, beside a DrawingML copy.
        let numbering = format!(
            r#"<w:numbering {ns}><w:numPicBullet w:numPicBulletId="0">{}</w:numPicBullet><w:numPicBullet w:numPicBulletId="1"><mc:AlternateContent><mc:Choice Requires="v">{}</mc:Choice><mc:Fallback><w:drawing/></mc:Fallback></mc:AlternateContent></w:numPicBullet><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:lvlPicBulletId w:val="1"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
            pict("rId1"),
            pict("rId1"),
        );
        let document = format!(
            r#"<w:document {ns}><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        );
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;
        let mut png = Vec::new();
        image::RgbImage::new(15, 30)
            .write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)
            .unwrap();
        let doc = crate::docx::parse_parts(&[
            ("word/document.xml", document.into_bytes()),
            ("word/numbering.xml", numbering.into_bytes()),
            ("word/_rels/numbering.xml.rels", rels.as_bytes().to_vec()),
            ("word/media/image1.png", png),
        ]);
        let crate::model::Block::Paragraph(item) = &doc.sections[0].blocks[0] else {
            panic!("list item")
        };
        assert_eq!(
            item.list_label_picture,
            Some(LabelPicture {
                bullet: 1,
                width: 1.0,
                height: 2.0
            }),
            "a 15×30 px picture is 22.5pt tall at 96 per inch; its shape doubles it"
        );
        // Only the bullet a paragraph draws is kept for embedding.
        let kept: Vec<_> = doc
            .picture_bullets
            .iter()
            .map(|b| b.as_ref().map(|i| (i.pixel_width, i.pixel_height)))
            .collect();
        assert_eq!(kept, [None, Some((15, 30))]);
    }

    #[test]
    fn placeholder_span_keeps_numbers_and_inner_delimiters() {
        assert_eq!(placeholder_span("第 %1 章"), "%1");
        assert_eq!(placeholder_span("%1.%2."), "%1.%2");
        assert_eq!(placeholder_span("Chapter %1:"), "%1");
        assert_eq!(placeholder_span("•"), "");
        assert_eq!(placeholder_span("50% off %1"), "%1");
    }

    // --- Decimal ---

    #[test]
    fn test_format_number_decimal() {
        assert_eq!(format_number(1, "decimal"), "1");
        assert_eq!(format_number(10, "decimal"), "10");
        assert_eq!(format_number(999, "decimal"), "999");
    }

    #[test]
    fn test_format_number_decimal_zero() {
        assert_eq!(format_number(1, "decimalZero"), "01");
        assert_eq!(format_number(9, "decimalZero"), "09");
        assert_eq!(format_number(10, "decimalZero"), "10");
        assert_eq!(format_number(99, "decimalZero"), "99");
        assert_eq!(format_number(7, "numberInDash"), "-\u{a0}7\u{a0}-");
        assert_eq!(format_number(1, "cardinalText"), "One");
        assert_eq!(format_number(21, "cardinalText"), "Twenty-one");
        assert_eq!(format_number(20, "ordinalText"), "Twentieth");
        assert_eq!(format_number(3, "ordinalText"), "Third");
        assert_eq!(format_number(112, "ordinal"), "112th");
        assert_eq!(format_number(22, "ordinal"), "22nd");
    }

    #[test]
    fn test_format_number_cjk_formats() {
        assert_eq!(format_number(1, "decimalEnclosedCircle"), "①");
        assert_eq!(format_number(20, "decimalEnclosedCircle"), "⑳");
        assert_eq!(format_number(21, "decimalEnclosedCircle"), "㉑");
        assert_eq!(format_number(50, "decimalEnclosedCircle"), "㊿");
        assert_eq!(format_number(51, "decimalEnclosedCircle"), "51");
        assert_eq!(format_number(12, "decimalFullWidth"), "１２");
        assert_eq!(format_number(1, "aiueoFullWidth"), "ア");
        assert_eq!(format_number(46, "aiueoFullWidth"), "ン");
        assert_eq!(format_number(47, "aiueoFullWidth"), "47");
        let thousand = |n| format_number(n, "taiwaneseCountingThousand");
        assert_eq!(thousand(9), "九");
        assert_eq!(thousand(10), "十");
        assert_eq!(thousand(13), "十三");
        assert_eq!(thousand(20), "二十");
        assert_eq!(thousand(99), "九十九");
        assert_eq!(thousand(101), "一百零一");
        assert_eq!(thousand(110), "一百一十");
        assert_eq!(thousand(1010), "一千零一十");
        assert_eq!(format_number(21, "japaneseCounting"), "二十一");
        assert_eq!(format_number(100, "chineseCounting"), "100");
        assert_eq!(format_number(120, "ideographDigital"), "一二〇");
        assert_eq!(format_number(3, "ideographTraditional"), "丙");
        assert_eq!(format_number(11, "ideographTraditional"), "11");
        assert_eq!(format_number(12, "ideographZodiac"), "亥");
    }

    // --- Letters ---

    #[test]
    fn test_format_number_lower_letter() {
        assert_eq!(format_number(1, "lowerLetter"), "a");
        assert_eq!(format_number(2, "lowerLetter"), "b");
        assert_eq!(format_number(26, "lowerLetter"), "z");
        assert_eq!(format_number(27, "lowerLetter"), "aa");
        assert_eq!(format_number(28, "lowerLetter"), "ab");
    }

    #[test]
    fn test_format_number_upper_letter() {
        assert_eq!(format_number(1, "upperLetter"), "A");
        assert_eq!(format_number(26, "upperLetter"), "Z");
        assert_eq!(format_number(27, "upperLetter"), "AA");
    }

    // --- Roman numerals ---

    #[test]
    fn test_format_number_lower_roman() {
        assert_eq!(format_number(1, "lowerRoman"), "i");
        assert_eq!(format_number(2, "lowerRoman"), "ii");
        assert_eq!(format_number(3, "lowerRoman"), "iii");
        assert_eq!(format_number(4, "lowerRoman"), "iv");
        assert_eq!(format_number(5, "lowerRoman"), "v");
        assert_eq!(format_number(9, "lowerRoman"), "ix");
        assert_eq!(format_number(10, "lowerRoman"), "x");
        assert_eq!(format_number(14, "lowerRoman"), "xiv");
        assert_eq!(format_number(40, "lowerRoman"), "xl");
        assert_eq!(format_number(99, "lowerRoman"), "xcix");
    }

    #[test]
    fn test_format_number_upper_roman() {
        assert_eq!(format_number(1, "upperRoman"), "I");
        assert_eq!(format_number(4, "upperRoman"), "IV");
        assert_eq!(format_number(14, "upperRoman"), "XIV");
        assert_eq!(format_number(1999, "upperRoman"), "MCMXCIX");
    }

    // --- Edge cases ---

    #[test]
    fn test_format_number_none() {
        assert_eq!(format_number(5, "none"), "");
    }

    #[test]
    fn test_format_number_unknown_falls_back_to_decimal() {
        assert_eq!(format_number(42, "unknownFormat"), "42");
    }

    #[test]
    fn test_to_letter_zero() {
        assert_eq!(to_letter(0, b'a'), "");
    }

    #[test]
    fn test_to_roman_large() {
        assert_eq!(to_roman(2024), "mmxxiv");
        assert_eq!(to_roman(3999), "mmmcmxcix");
    }

    // --- Level parsing ---

    fn parse_lvl(xml: &str) -> (u8, LevelDef) {
        let doc = roxmltree::Document::parse(xml).unwrap();
        parse_level_def(doc.root_element()).unwrap()
    }

    #[test]
    fn test_missing_numfmt_with_placeholder_defaults_to_decimal() {
        let (ilvl, def) = parse_lvl(
            r#"<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl>"#,
        );
        assert_eq!(ilvl, 0);
        assert_eq!(def.num_fmt, "decimal");
    }

    #[test]
    fn test_missing_numfmt_without_placeholder_stays_bullet() {
        let (_, def) = parse_lvl(
            r#"<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"><w:lvlText w:val="&#xF0B7;"/></w:lvl>"#,
        );
        assert_eq!(def.num_fmt, "bullet");
    }

    #[test]
    fn test_lvl_override_replaces_abstract_level() {
        let mut numbering = NumberingInfo::default();
        let abstract_def = LevelDef {
            num_fmt: "decimal".into(),
            lvl_text: "%1.".into(),
            indent_left: 36.0,
            indent_hanging: 18.0,
            start: 1,
            suff: "tab".into(),
            ..Default::default()
        };
        let override_def = LevelDef {
            num_fmt: "upperLetter".into(),
            lvl_text: "%1)".into(),
            indent_left: 10.0,
            indent_hanging: 5.0,
            ..abstract_def.clone()
        };
        numbering
            .abstract_nums
            .insert("0".into(), HashMap::from([(0u8, abstract_def)]));
        numbering.num_to_abstract.insert("5".into(), "0".into());
        numbering
            .level_overrides
            .insert("5".into(), HashMap::from([(0u8, override_def)]));

        let mut lists = ListCounters::default();
        let info = parse_list_info(
            None,
            Some("5"),
            Some(0),
            None,
            &HashMap::new(),
            &numbering,
            &mut lists,
            None,
            ItemRevision::Live,
        );
        assert_eq!(info.label, "A)");
        assert_eq!(info.indent_left, 10.0);
        assert_eq!(info.indent_hanging, 5.0);
    }

    #[test]
    fn test_islgl_forces_referenced_levels_decimal() {
        // §17.9.4: lvl0 upperRoman, lvl1 decimal+isLgl with lvlText "%1.%2.".
        // isLgl must force the %1 (upperRoman) reference to decimal → "1.1.".
        let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let (_, lvl0) = parse_lvl(&format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="0"><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl>"#
        ));
        let (_, lvl1) = parse_lvl(&format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="1"><w:numFmt w:val="decimal"/><w:isLgl/><w:lvlText w:val="%1.%2."/></w:lvl>"#
        ));
        assert!(lvl1.is_lgl);

        let mut numbering = NumberingInfo::default();
        numbering
            .abstract_nums
            .insert("0".into(), HashMap::from([(0u8, lvl0), (1u8, lvl1)]));
        numbering.num_to_abstract.insert("100".into(), "0".into());

        let mut lists = ListCounters::default();
        let lvl0_info = parse_list_info(
            None,
            Some("100"),
            Some(0),
            None,
            &HashMap::new(),
            &numbering,
            &mut lists,
            None,
            ItemRevision::Live,
        );
        assert_eq!(lvl0_info.label, "I.");
        let lvl1_info = parse_list_info(
            None,
            Some("100"),
            Some(1),
            None,
            &HashMap::new(),
            &numbering,
            &mut lists,
            None,
            ItemRevision::Live,
        );
        // Without isLgl this would be "I.1."; isLgl forces %1 to decimal.
        assert_eq!(lvl1_info.label, "1.1.");
    }

    #[test]
    fn test_lvlrestart_zero_keeps_continuous_numbering() {
        // §17.9.10: lvl1 carries lvlRestart=0, so its counter must NOT reset
        // when lvl0 advances — sub-items run (1)(2)(3)(4) across the headings.
        let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let (_, lvl0) = parse_lvl(&format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#
        ));
        let (_, lvl1) = parse_lvl(&format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlRestart w:val="0"/><w:lvlText w:val="(%2)"/></w:lvl>"#
        ));
        assert_eq!(lvl1.lvl_restart, Some(0));

        let mut numbering = NumberingInfo::default();
        numbering
            .abstract_nums
            .insert("0".into(), HashMap::from([(0u8, lvl0), (1u8, lvl1)]));
        numbering.num_to_abstract.insert("100".into(), "0".into());

        let mut lists = ListCounters::default();
        let mut label = |ilvl: u8| {
            parse_list_info(
                None,
                Some("100"),
                Some(ilvl),
                None,
                &HashMap::new(),
                &numbering,
                &mut lists,
                None,
                ItemRevision::Live,
            )
            .label
        };
        assert_eq!(label(0), "1."); // First section
        assert_eq!(label(1), "(1)");
        assert_eq!(label(1), "(2)");
        assert_eq!(label(0), "2."); // Second section — lvl1 must NOT reset
        assert_eq!(label(1), "(3)");
        assert_eq!(label(1), "(4)");
    }

    #[test]
    fn test_pstyle_gates_number_to_owning_style() {
        // §17.9.23: lvl0 is owned (pStyle) by "PHeadingA". A paragraph whose
        // effective style is "PHeadingA" auto-numbers ("I."); a "PHeadingB"
        // paragraph resolving to the same lvl0 (its style numPr has no ilvl)
        // gets the lvl0 indent but NO number, and must not advance the counter.
        let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let lvl0_xml = format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="0"><w:numFmt w:val="upperRoman"/><w:pStyle w:val="PHeadingA"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="432"/></w:pPr></w:lvl>"#
        );
        let mut numbering = NumberingInfo::default();
        numbering
            .abstract_nums
            .insert("100".into(), HashMap::from([(0u8, parse_lvl(&lvl0_xml).1)]));
        numbering.num_to_abstract.insert("100".into(), "100".into());

        let mut lists = ListCounters::default();
        let mut label = |style: &str| {
            parse_list_info(
                None,
                Some("100"),
                None,
                Some(style),
                &HashMap::new(),
                &numbering,
                &mut lists,
                None,
                ItemRevision::Live,
            )
        };
        // Owning style numbers.
        assert_eq!(label("PHeadingA").label, "I.");
        // Non-owning style: indent kept, no label, counter not advanced.
        let gated = label("PHeadingB");
        assert_eq!(gated.label, "");
        assert_eq!(gated.indent_left, 36.0);
        assert_eq!(gated.indent_hanging, 21.6);
        // Next owning paragraph is "II.", proving the gated one didn't increment.
        assert_eq!(label("PHeadingA").label, "II.");
    }

    #[test]
    fn test_pstyle_link_covers_derived_styles() {
        // A style basedOn the level's owner inherits the numbering and Word
        // numbers it like its base (e.g. "SH Heading 2 (2nd Style)"). The
        // owner gate must walk the basedOn chain, not match the name only.
        let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let lvl0_xml = format!(
            r#"<w:lvl xmlns:w="{ns}" w:ilvl="0"><w:numFmt w:val="decimal"/><w:pStyle w:val="HeadBase"/><w:lvlText w:val="%1."/></w:lvl>"#
        );
        let mut numbering = NumberingInfo::default();
        numbering
            .abstract_nums
            .insert("0".into(), HashMap::from([(0u8, parse_lvl(&lvl0_xml).1)]));
        numbering.num_to_abstract.insert("1".into(), "0".into());

        let mut styles: HashMap<String, ParagraphStyle> = HashMap::new();
        let derived = ParagraphStyle {
            based_on: Some("HeadBase".into()),
            ..ParagraphStyle::default()
        };
        styles.insert("HeadDerived".into(), derived);

        let mut lists = ListCounters::default();
        // Derived style numbers like its base, advancing the shared counter.
        let d1 = parse_list_info(
            None,
            Some("1"),
            Some(0),
            Some("HeadDerived"),
            &styles,
            &numbering,
            &mut lists,
            None,
            ItemRevision::Live,
        );
        assert_eq!(d1.label, "1.");
        let b2 = parse_list_info(
            None,
            Some("1"),
            Some(0),
            Some("HeadBase"),
            &styles,
            &numbering,
            &mut lists,
            None,
            ItemRevision::Live,
        );
        assert_eq!(b2.label, "2.");
    }

    #[test]
    fn markup_numbers_deleted_items_by_the_original_stream() {
        let mut numbering = NumberingInfo::default();
        let def = LevelDef {
            num_fmt: "decimal".into(),
            lvl_text: "%1.".into(),
            indent_left: 36.0,
            indent_hanging: 18.0,
            start: 1,
            suff: "tab".into(),
            ..Default::default()
        };
        numbering
            .abstract_nums
            .insert("0".into(), HashMap::from([(0u8, def)]));
        numbering.num_to_abstract.insert("1".into(), "0".into());
        let mut lists = ListCounters::default();
        let mut label = |revision| {
            parse_list_info(
                None,
                Some("1"),
                Some(0),
                None,
                &HashMap::new(),
                &numbering,
                &mut lists,
                None,
                revision,
            )
            .label
        };
        use ItemRevision::{Deleted, Inserted, Live};
        let (d, i) = (Deleted([0; 3], false), Inserted([0; 3], false));
        // Word for Mac probe p11b: plain, deleted, deleted, plain, inserted,
        // inserted, deleted, plain.
        let got: Vec<String> = [Live, d, d, Live, i, i, d, Live]
            .into_iter()
            .map(&mut label)
            .collect();
        assert_eq!(got, ["1.", "2.", "3.", "4.2.", "3.", "4.", "5.", "6.5."]);
        // Probe 2026-11-09, continuing the list: plain, plain, two moved
        // away, plain, the two moved here, plain.
        let (from, to) = (Deleted([0; 3], true), Inserted([0; 3], true));
        let got: Vec<String> = [Live, Live, from, from, Live, to, to, Live]
            .into_iter()
            .map(&mut label)
            .collect();
        assert_eq!(
            got,
            [
                "7.6.", "8.7.", "9.1.", "10.1.", "11.8.", "9.", "10.", "12.11."
            ]
        );
    }

    #[test]
    fn moved_items_keep_the_move_on_their_label() {
        let ns = WML_NS;
        let xml = format!(
            r#"<w:body xmlns:w="{ns}">
              <w:p><w:pPr><w:rPr><w:moveFrom w:id="1" w:author="A"/></w:rPr></w:pPr>
                <w:moveFrom w:id="2" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveFrom></w:p>
              <w:p><w:pPr><w:rPr><w:moveTo w:id="3" w:author="A"/></w:rPr></w:pPr>
                <w:moveTo w:id="4" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>
              <w:p><w:pPr><w:rPr><w:del w:id="5" w:author="A"/></w:rPr></w:pPr>
                <w:del w:id="6" w:author="A"><w:r><w:delText>x</w:delText></w:r></w:del></w:p>
            </w:body>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let revisions = super::super::Revisions {
            markup: true,
            ..Default::default()
        };
        let got: Vec<ItemRevision> = doc
            .root_element()
            .children()
            .filter(|n| n.is_element())
            .map(|p| item_revision(p, &revisions))
            .collect();
        let green = [0x2C, 0x62, 0x34];
        assert_eq!(got[0], ItemRevision::Deleted(green, true));
        assert_eq!(got[1], ItemRevision::Inserted(green, true));
        assert!(matches!(got[2], ItemRevision::Deleted(_, false)));
    }
}
