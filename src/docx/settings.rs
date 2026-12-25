use std::io::{Read, Seek};

use super::{WML_NS, read_zip_text, twips_attr, wml, wml_attr, wml_bool};

pub(super) struct DocumentSettings {
    pub even_and_odd_headers: bool,
    pub mirror_margins: bool,
    pub default_tab_stop: f32,
    pub gutter_at_top: bool,
    pub east_asia_lang: Option<String>,
    /// `w:themeFontLang @bidi`: picks the theme's complex-script font.
    pub bidi_lang: Option<String>,
    pub default_lang: Option<String>,
    /// §17.15.1.15 `w:characterSpacingControl` is `compressPunctuation` or
    /// `compressPunctuationAndJapaneseKana`: Word may squeeze full-width East
    /// Asian punctuation to keep one more character on a line.
    pub compress_punctuation: bool,
    /// `w:compat/w:compatSetting[@w:name="compatibilityMode"]`: 15 = Word 2013+
    /// layout, 14 = Word 2010, lower or 0 (absent) = older.
    pub compat_mode: u32,
    /// East Asian text breaks only at spaces: a settings part with a mode
    /// below 14 or none (online probes: modes 11, 12 and absent; a document
    /// without settings breaks between ideographs, cjk_run_boundary_breaks).
    pub cjk_space_breaks: bool,
    /// `w:compat/w:compatSetting[@w:name="enableOpenTypeFeatures"]`, which
    /// Word 2013+ layout (compatibilityMode 15) is with or without it: kerned
    /// text goes through Word's OpenType shaping (fundamentals probe 4;
    /// underlined-space-compat15 rounds its widths unhinted, as that does).
    pub open_type_features: bool,
    /// §17.15.1.57 `w:linkStyles` with no `w:attachedTemplate`: Word refreshes
    /// the styles from its own Normal.dotm when it opens the file. A named
    /// template lives on the author's machine and can't be loaded.
    pub styles_from_normal_template: bool,
    /// `w:compat/w:doNotExpandShiftReturn`: a justified line ending in a
    /// manual break keeps its natural width.
    pub do_not_expand_shift_return: bool,
    /// `w:compat/w:ulTrailSpace`: the underlined spaces a line ends in are
    /// underlined too.
    pub ul_trail_space: bool,
    /// `w:compat/w:adjustLineHeightInTable`: table cell lines snap to the
    /// document grid too (§17.15.3.1).
    pub adjust_line_height_in_table: bool,
    /// `w:doNotUseHTMLParagraphAutoSpacing`: before/afterAutospacing is
    /// ignored and the written before/after values apply.
    pub no_html_auto_spacing: bool,
    /// `w:compat/w:balanceSingleByteDoubleByteWidth`: see
    /// `double_wide_char_spacing`.
    pub balance_sbdb_width: bool,
    /// `w:compat/w:doNotUseIndentAsNumberingTabStop`: a list label's tab runs
    /// to the next default or custom tab stop, never to the hanging indent.
    pub no_indent_as_num_tab: bool,
    /// `w:compat/w:wpJustification`: justified lines may keep a word by
    /// squeezing the whole line (WordPerfect-style justification).
    pub wp_justification: bool,
    pub math: crate::model::MathSettings,
    /// The ids `w:footnotePr` / `w:endnotePr` list as special notes. Word
    /// draws footnotes.xml's separator only when its id is listed here, and
    /// its own standard one otherwise.
    pub footnote_specials: Vec<String>,
    pub endnote_specials: Vec<String>,
}

pub(super) fn parse_settings<R: Read + Seek>(zip: &mut zip::ZipArchive<R>) -> DocumentSettings {
    let xml_text = read_zip_text(zip, "word/settings.xml");
    let doc = xml_text
        .as_deref()
        .and_then(|xml| roxmltree::Document::parse(xml).ok());
    // A missing or unreadable part is an empty one, so each default is
    // spelled once, at its field.
    let (empty_xml, empty_doc);
    let root = match &doc {
        Some(doc) => doc.root_element(),
        None => {
            empty_xml = format!(r#"<w:settings xmlns:w="{WML_NS}"/>"#);
            empty_doc = roxmltree::Document::parse(&empty_xml).expect("constant XML");
            empty_doc.root_element()
        }
    };

    let default_tab_stop = wml(root, "defaultTabStop")
        .and_then(|n| twips_attr(n, "val"))
        .unwrap_or(36.0);

    let theme_font_lang = wml(root, "themeFontLang");
    let lang = |attr| {
        theme_font_lang
            .and_then(|n| n.attribute((WML_NS, attr)))
            .map(str::to_string)
    };
    let east_asia_lang = lang("eastAsia");
    let default_lang = lang("val");
    let bidi_lang = lang("bidi");

    let compat = wml(root, "compat");
    let compat_flag = |name| compat.and_then(|c| wml_bool(c, name)).unwrap_or(false);
    let compat_setting = |name: &str| {
        compat
            .into_iter()
            .flat_map(|c| c.children())
            .find(|n| n.attribute((WML_NS, "name")) == Some(name))
            .and_then(|n| n.attribute((WML_NS, "val")))
    };
    let compat_mode = compat_setting("compatibilityMode")
        .and_then(|v| v.parse().ok())
        .unwrap_or(0);

    let specials = |pr: &str, note: &str| -> Vec<String> {
        wml(root, pr)
            .into_iter()
            .flat_map(|n| n.children())
            .filter(|n| n.has_tag_name((WML_NS, note)))
            .filter_map(|n| n.attribute((WML_NS, "id")).map(str::to_string))
            .collect()
    };

    DocumentSettings {
        even_and_odd_headers: wml_bool(root, "evenAndOddHeaders").unwrap_or(false),
        mirror_margins: wml_bool(root, "mirrorMargins").unwrap_or(false),
        default_tab_stop,
        gutter_at_top: wml_bool(root, "gutterAtTop").unwrap_or(false),
        east_asia_lang,
        bidi_lang,
        default_lang,
        compress_punctuation: wml_attr(root, "characterSpacingControl")
            .is_some_and(|v| v.starts_with("compressPunctuation")),
        compat_mode,
        cjk_space_breaks: doc.is_some() && compat_mode < 14,
        open_type_features: compat_mode >= 15
            || compat_setting("enableOpenTypeFeatures").is_some_and(super::parse_on_off),
        styles_from_normal_template: wml_bool(root, "linkStyles").unwrap_or(false)
            && wml(root, "attachedTemplate").is_none(),
        do_not_expand_shift_return: compat_flag("doNotExpandShiftReturn"),
        ul_trail_space: compat_flag("ulTrailSpace"),
        adjust_line_height_in_table: compat_flag("adjustLineHeightInTable"),
        no_html_auto_spacing: compat_flag("doNotUseHTMLParagraphAutoSpacing"),
        balance_sbdb_width: compat_flag("balanceSingleByteDoubleByteWidth"),
        no_indent_as_num_tab: compat_flag("doNotUseIndentAsNumberingTabStop"),
        wp_justification: compat_flag("wpJustification"),
        math: super::math::parse_math_settings(root),
        footnote_specials: specials("footnotePr", "footnote"),
        endnote_specials: specials("endnotePr", "endnote"),
    }
}
