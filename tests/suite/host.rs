//! Host APIs need no installed fonts, external PDF tools or private fixtures.
use std::io::{Cursor, Write};
use std::sync::{Arc, Barrier};

use docxide_pdf::display::FontSource;
use docxide_pdf::{Compression, Conversion, ConvertOptions, convert};

use crate::common::{convert_bytes_with as run, pdf_contains, pdf_streams};

/// Its family name is "NB Hyphen Fixture native".
const FONT: &[u8] = include_bytes!("../../src/fonts/testdata/nb-hyphen-native.ttf");
const FONT_NAME: &str = "NB Hyphen Fixture native";

/// No system fonts: only what the options supply.
fn host() -> ConvertOptions {
    ConvertOptions::new().font_cache(false).system_fonts(false)
}

fn with_font() -> ConvertOptions {
    host().font(FONT.to_vec())
}

/// A DOCX of `parts`: (ZIP entry name, contents).
fn docx(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// The display list's text, whitespace dropped.
fn page_text(items: &[docxide_pdf::display::Item]) -> String {
    use docxide_pdf::display::Item;
    items
        .iter()
        .map(|item| match item {
            Item::Text(run) => run
                .glyphs
                .iter()
                .flat_map(|glyph| glyph.text.chars())
                .filter(|ch| !ch.is_whitespace())
                .collect(),
            Item::Group(items) => page_text(items),
            _ => String::new(),
        })
        .collect()
}

/// The display list's radial gradient fills, in groups too.
fn radial_gradients(
    items: &[docxide_pdf::display::Item],
) -> Vec<docxide_pdf::display::RadialGradient> {
    use docxide_pdf::display::Item;
    items
        .iter()
        .flat_map(|item| match item {
            Item::FillRadialGradient { gradient, .. } => vec![gradient.clone()],
            Item::Group(items) => radial_gradients(items),
            _ => Vec::new(),
        })
        .collect()
}

#[test]
fn circle_path_gradients_reach_the_display_list_as_radial() {
    let document = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body><w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="Shape 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="0" t="0" r="100000" b="100000"/></a:path></a:gradFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="4000" w:h="4000"/><w:pgMar w:top="400" w:bottom="400" w:left="400" w:right="400"/></w:sectPr></w:body></w:document>"#;
    let input = docx(&[("word/document.xml", document.as_bytes())]);
    let display = run(&input, &host().display_list(true)).display.unwrap();
    let gradients = radial_gradients(&display.pages[0].items);
    assert_eq!(gradients.len(), 1);
    // Centred on the 100 x 50pt box at (20, 20) from the top of a 200pt page,
    // out to its corners, whatever fillToRect says.
    let gradient = &gradients[0];
    assert!((gradient.center[0] - 70.0).abs() < 0.01, "{gradient:?}");
    assert!((gradient.center[1] - 155.0).abs() < 0.01, "{gradient:?}");
    assert!((gradient.radius - 100f32.hypot(50.0) / 2.0).abs() < 0.01);
}

/// One paragraph in `font`, with `rpr` added to its run properties.
fn document(font: &str, rpr: &str) -> Vec<u8> {
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/>{rpr}</w:rPr><w:t>-</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="4000" w:h="4000"/><w:pgMar w:top="400" w:bottom="400" w:left="400" w:right="400"/></w:sectPr></w:body></w:document>"#
    );
    docx(&[("word/document.xml", xml.as_bytes())])
}

#[test]
fn simple_footer_page_fields_are_evaluated_on_each_page() {
    let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let document = format!(
        r#"<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
        <w:p><w:r><w:t>First</w:t><w:br w:type="page"/></w:r></w:p>
        <w:p><w:r><w:t>Second</w:t><w:br w:type="page"/></w:r></w:p>
        <w:p><w:r><w:t>Third</w:t></w:r></w:p>
        <w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>
        </w:body></w:document>"#
    );
    let relationships = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="{r}/footer" Target="footer1.xml"/></Relationships>"#
    );
    let footer = format!(
        r#"<w:ftr xmlns:w="{w}"><w:p>
        <w:r><w:t xml:space="preserve">Page </w:t></w:r>
        <w:fldSimple w:instr=" PAGE "><w:r><w:t>9</w:t></w:r><w:r><w:t>9</w:t></w:r></w:fldSimple>
        <w:r><w:t xml:space="preserve"> of </w:t></w:r>
        <w:fldSimple w:instr="NUMPAGES"/>
        <w:r><w:t xml:space="preserve"> / </w:t></w:r>
        <w:fldSimple w:instr="FILLIN"><w:r><w:t>cached</w:t></w:r></w:fldSimple>
        </w:p></w:ftr>"#
    );
    let input = docx(&[
        ("word/document.xml", document.as_bytes()),
        ("word/_rels/document.xml.rels", relationships.as_bytes()),
        ("word/footer1.xml", footer.as_bytes()),
    ]);
    let display = run(&input, &host().display_list(true)).display.unwrap();
    assert_eq!(display.pages.len(), 3);
    for (index, page) in display.pages.iter().enumerate() {
        let text = page_text(&page.items);
        assert!(
            text.contains(&format!("Page{}of3/cached", index + 1)),
            "{text}"
        );
    }
}

fn requested(out: &Conversion, name: &str) -> bool {
    out.missing_fonts.iter().any(|m| m.name == name)
}

/// A real font subset, not only the standard-14 fallback, reached the PDF.
fn embeds_font(pdf: &[u8]) -> bool {
    pdf_contains(pdf, b"/FontFile2")
}

#[test]
fn host_fonts_can_be_supplied_and_left_out() {
    let doc = document(FONT_NAME, "");
    assert!(!embeds_font(&run(&doc, &host()).pdf));
    assert!(!embeds_font(&run(&doc, &host().font(vec![0, 1, 2])).pdf));
    assert!(embeds_font(&run(&doc, &with_font()).pdf));
    assert!(!embeds_font(&run(&doc, &host()).pdf));
}

#[test]
fn host_fonts_cover_a_missing_style_with_the_supplied_face() {
    assert!(embeds_font(
        &run(&document(FONT_NAME, "<w:b/>"), &with_font()).pdf
    ));
}

#[test]
fn host_fonts_reach_other_threads_with_the_options() {
    // Built on this thread, converted on others: the fonts travel with the options.
    let options = [with_font(), host()];
    let barrier = Arc::new(Barrier::new(2));
    let threads: Vec<_> = options
        .into_iter()
        .enumerate()
        .map(|(i, options)| {
            let barrier = barrier.clone();
            std::thread::spawn(move || {
                barrier.wait();
                let pdf = run(&document(FONT_NAME, ""), &options).pdf;
                assert_eq!(embeds_font(&pdf), i == 0);
            })
        })
        .collect();
    for thread in threads {
        thread.join().unwrap();
    }
}

#[test]
fn host_fonts_match_the_same_font_in_a_directory() {
    let dir = std::env::temp_dir().join(format!("docxide-host-font-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    std::fs::write(dir.join("nb-hyphen-native.ttf"), FONT).unwrap();
    for rpr in ["", "<w:b/>"] {
        let doc = document(FONT_NAME, rpr);
        let supplied = run(&doc, &with_font()).pdf;
        let installed = run(&doc, &host().font_dirs([&dir])).pdf;
        assert!(embeds_font(&supplied));
        assert!(
            supplied == installed,
            "{rpr:?}: supplied and installed differ"
        );
    }
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn host_fonts_reach_the_display_list_as_bytes() {
    let options = with_font().display_list(true);
    let out = run(&document(FONT_NAME, ""), &options);
    let layout = out.display.unwrap();
    assert!(
        layout
            .fonts
            .iter()
            .any(|f| matches!(f.source, FontSource::Data { .. }))
    );
    assert!(
        !layout
            .fonts
            .iter()
            .any(|f| matches!(f.source, FontSource::File { .. }))
    );
}

#[test]
fn host_requests_name_missing_fonts_until_supplied() {
    let name = FONT_NAME.to_string();
    let doc = document(&name, "");
    assert!(requested(&run(&doc, &host()), &name));
    assert!(!requested(&run(&doc, &with_font()), &name));
    assert!(requested(&run(&doc, &host()), &name));
}

#[test]
fn host_requests_leave_out_the_fallbacks_tried_instead() {
    let out = run(&document(FONT_NAME, "<w:i/>"), &host());
    let missing: Vec<_> = out
        .missing_fonts
        .iter()
        .map(|m| (m.name.as_str(), m.bold, m.italic))
        .collect();
    assert_eq!(missing, [(FONT_NAME, false, true)]);
}

#[test]
fn host_requests_exact_style_even_when_regular_is_supplied() {
    let name = FONT_NAME.to_string();
    let out = run(&document(&name, "<w:b/>"), &with_font());
    assert!(out.missing_fonts.iter().any(|m| m.bold && m.name == name));
}

#[test]
fn host_requests_cleared_by_failed_conversion() {
    run(&document(FONT_NAME, ""), &host());
    assert!(convert(b"not a zip", &ConvertOptions::new()).is_err());
    assert!(
        run(&document(FONT_NAME, ""), &with_font())
            .missing_fonts
            .is_empty()
    );
}

#[test]
fn host_requests_belong_to_the_converting_thread() {
    let options = [with_font(), host()];
    let barrier = Arc::new(Barrier::new(2));
    let threads: Vec<_> = options
        .into_iter()
        .enumerate()
        .map(|(i, options)| {
            let barrier = barrier.clone();
            std::thread::spawn(move || {
                barrier.wait();
                let out = run(&document(FONT_NAME, ""), &options);
                barrier.wait();
                assert_eq!(requested(&out, FONT_NAME), i == 1);
            })
        })
        .collect();
    for thread in threads {
        thread.join().unwrap();
    }
}

#[test]
fn display_list_leaves_the_pdf_unchanged() {
    // Pictures, forms and charts: what the recorder captures besides text.
    for case in ["case78", "picture-part-reuse", "case30", "charts_ex"] {
        let docx = std::fs::read(format!("tests/fixtures/cases/{case}/input.docx")).unwrap();
        let options = ConvertOptions::new().font_cache(false);
        let plain = run(&docx, &options);
        let recorded = run(&docx, &options.clone().display_list(true));
        assert!(plain.display.is_none());
        assert!(recorded.display.is_some_and(|d| !d.pages.is_empty()));
        assert!(
            plain.pdf == recorded.pdf,
            "{case}: the display list moved PDF bytes"
        );
    }
}

/// 400 paragraphs in the test font: streams big enough for the zlib level to
/// change their size.
fn long_document() -> Vec<u8> {
    let paragraphs: String = (0..400)
        .map(|i| format!(r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}"/></w:rPr><w:t>- -- --- {i} - -- ---</w:t></w:r></w:p>"#))
        .collect();
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{paragraphs}</w:body></w:document>"#
    );
    docx(&[("word/document.xml", xml.as_bytes())])
}

/// Every stream of `pdf` inflated and sorted, except the cross-reference
/// stream, whose byte offsets follow the file's size.
fn inflated_streams(pdf: &[u8]) -> Vec<Vec<u8>> {
    let mut streams: Vec<Vec<u8>> = pdf_streams(pdf)
        .filter(|&(start, _)| {
            let dictionary = &pdf[start.saturating_sub(300)..start];
            !dictionary.windows(5).any(|w| w == b"/XRef")
        })
        .map(|(_, data)| data)
        .collect();
    streams.sort();
    streams
}

#[test]
fn fast_compression_writes_the_same_pdf_once_inflated() {
    let input = long_document();
    let with = |compression| run(&input, &with_font().compression(compression)).pdf;
    let smallest = with(Compression::Smallest);
    let fast = with(Compression::Fast);
    assert!(fast.len() > smallest.len());
    let streams = inflated_streams(&smallest);
    assert!(streams.len() > 3);
    assert_eq!(inflated_streams(&fast), streams);
}

/// One inline picture: `jpeg` shown at one inch square.
fn picture_document(jpeg: &[u8]) -> Vec<u8> {
    let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="914400" cy="914400"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.jpg"/></Relationships>"#;
    docx(&[
        ("word/document.xml", xml.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/media/p.jpg", jpeg),
    ])
}

#[test]
fn fast_compression_embeds_a_jpeg_as_stored() {
    let pixels =
        image::RgbImage::from_fn(64, 64, |x, y| image::Rgb([x as u8 * 4, y as u8 * 4, 90]));
    let mut jpeg = Vec::new();
    image::codecs::jpeg::JpegEncoder::new_with_quality(&mut jpeg, 95)
        .encode_image(&pixels)
        .unwrap();
    let input = picture_document(&jpeg);
    let with = |compression| run(&input, &host().compression(compression)).pdf;
    assert!(pdf_contains(&with(Compression::Fast), &jpeg));
    // The default re-encodes at Word's quality 75.
    assert!(!pdf_contains(&with(Compression::Smallest), &jpeg));
}

#[test]
fn display_list_keeps_text_after_reusing_line_buffers() {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    zip.start_file(
        "word/document.xml",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    write!(zip, r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#).unwrap();
    for text in ["- --", "--- -- -"] {
        write!(zip, r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}"/></w:rPr><w:t>{text}</w:t></w:r></w:p>"#).unwrap();
    }
    write!(zip, "</w:body></w:document>").unwrap();
    let input = zip.finish().unwrap().into_inner();
    let plain = run(&input, &with_font());
    let recorded = run(&input, &with_font().display_list(true));
    assert_eq!(plain.pdf, recorded.pdf);
    let display = recorded.display.unwrap();
    assert_eq!(
        display
            .pages
            .iter()
            .map(|page| page_text(&page.items).chars().count())
            .sum::<usize>(),
        9
    );
}
