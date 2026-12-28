use std::collections::{BTreeSet, HashMap, HashSet};

use super::canvas::Content;
use pdf_writer::{Filter, Name, Pdf, Rect, Ref, Str, TextStr};

use crate::fonts::FontEntry;
use crate::model::{Document, PageBorderDisplay, PageBorders, ParagraphBorder};

use super::GradientSpec;
use super::comments::{page_zoom, render_comment_pane};
use super::display_list::{self, RecordedPage};
use super::layout::LinkAnnotation;
use super::line_render::quarter_pt;

pub(crate) struct HeadingEntry {
    pub(super) title: String,
    pub(super) level: u8,
    pub(super) page_idx: usize,
    pub(super) y_position: f32,
}

/// How far inside its band's outer edge each line of `b` starts, innermost
/// line first; `top_or_left` is the side of the page box the border is on.
fn line_insets(b: &ParagraphBorder, top_or_left: bool) -> Vec<f32> {
    let mut stripes = b.style.stripes(b.width_pt);
    if !top_or_left {
        stripes.reverse();
    }
    let mut at = 0.0;
    let mut insets = Vec::new();
    for (i, thickness) in stripes.into_iter().enumerate() {
        if i % 2 == 0 && thickness > 0.0 {
            insets.push(at);
        }
        at += thickness;
    }
    insets.reverse();
    insets
}

/// Draw a `w:pgBorders` box for one page of `width` × `height` points into
/// its own content stream (page coordinates, unscaled). `margins` are the
/// section's top, bottom, left and right ones. Each edge is stroked
/// independently so asymmetric borders work; at a corner each line runs to
/// the outer edge of the line it meets, counted from the inside, as Word
/// closes the rings of double and thin-and-thick borders (its online export
/// of persian_health_training_curriculum and of the 2026-12-27 probe, where
/// a thick outer line meets a thin one).
fn render_page_borders(
    pb: &PageBorders,
    (width, height): (f32, f32),
    [margin_top, margin_bottom, margin_left, margin_right]: [f32; 4],
) -> Content {
    let mut content = Content::new();
    // For offsetFrom="page", @space is the gap from the page edge to the band;
    // for "text" it is measured outward from the text margins.
    let near = |b: &ParagraphBorder, margin: f32| {
        if pb.offset_from_page {
            b.space_pt
        } else {
            margin - b.space_pt - b.extent()
        }
    };
    // The right and bottom bands lie a device pixel (0.25pt) further out, on
    // Word's quarter-point grid: 588.25 and 768.25 on Letter, 571.5 and
    // 818.25 on a 595.3 × 841.9 page at 24pt from the page edge, 549.25 and
    // 747.25 at 24pt from 90 and 72pt text margins (case68,
    // persian_thesis_defense_notice, the 2026-12-27 probe).
    let far =
        |b: &ParagraphBorder, size: f32, margin: f32| quarter_pt(size - near(b, margin)) + 0.25;
    let left = pb.left.as_ref().map(|b| near(b, margin_left));
    let right = pb.right.as_ref().map(|b| far(b, width, margin_right));
    let top = pb.top.as_ref().map(|b| height - near(b, margin_top));
    let bottom = pb
        .bottom
        .as_ref()
        .map(|b| height - far(b, height, margin_bottom));

    // Fall back to the page edge so a line still spans the full box when only
    // some edges are present.
    let lx = left.unwrap_or(0.0);
    let rx = right.unwrap_or(width);
    let ty = top.unwrap_or(height);
    let by = bottom.unwrap_or(0.0);
    // How much shorter a line ends where it meets `side`: by the inset of the
    // line it joins there, the outermost one when `side` has fewer lines.
    let joined = |side: &Option<ParagraphBorder>, top_or_left: bool| {
        let insets = side
            .as_ref()
            .map_or(Vec::new(), |b| line_insets(b, top_or_left));
        move |nth: usize| -insets.get(nth).or(insets.last()).copied().unwrap_or(0.0)
    };
    let (at_left, at_right) = (joined(&pb.left, true), joined(&pb.right, false));
    let (at_top, at_bottom) = (joined(&pb.top, true), joined(&pb.bottom, false));
    let across = |nth| (at_left(nth), at_right(nth));
    let down = |nth| (at_top(nth), at_bottom(nth));

    use super::color::stroke_border_joined as stroke;
    if let (Some(b), Some(y)) = (&pb.top, top) {
        let y = y - b.extent() / 2.0;
        stroke(&mut content, b, (lx, y), (rx, y), -1.0, across);
    }
    if let (Some(b), Some(y)) = (&pb.bottom, bottom) {
        let y = y + b.extent() / 2.0;
        stroke(&mut content, b, (lx, y), (rx, y), 1.0, across);
    }
    if let (Some(b), Some(x)) = (&pb.left, left) {
        let x = x + b.extent() / 2.0;
        stroke(&mut content, b, (x, ty), (x, by), 1.0, down);
    }
    if let (Some(b), Some(x)) = (&pb.right, right) {
        let x = x - b.extent() / 2.0;
        stroke(&mut content, b, (x, ty), (x, by), -1.0, down);
    }
    content
}

/// XMP packet for the catalog `/Metadata` stream; PDF/UA wants dc:title here,
/// not only in the Info dictionary.
fn xmp_packet(doc: &Document, lang: &str, claims_ua: bool) -> String {
    let esc = |s: &str| {
        s.replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
            .replace('"', "&quot;")
    };
    let mut props = format!(
        "<pdf:Producer>docxide-pdf</pdf:Producer>\
         <dc:language><rdf:Bag><rdf:li>{}</rdf:li></rdf:Bag></dc:language>",
        esc(lang)
    );
    if let Some(t) = &doc.title {
        props += &format!(
            "<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">{}</rdf:li></rdf:Alt></dc:title>",
            esc(t)
        );
    }
    if let Some(a) = &doc.author {
        props += &format!(
            "<dc:creator><rdf:Seq><rdf:li>{}</rdf:li></rdf:Seq></dc:creator>",
            esc(a)
        );
    }
    if claims_ua {
        props += "<pdfuaid:part>1</pdfuaid:part>";
    }
    format!(
        "<?xpacket begin=\"\u{feff}\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\
         <x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\
         <rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\
         <rdf:Description rdf:about=\"\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" \
         xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\" \
         xmlns:pdfuaid=\"http://www.aiim.org/pdfua/ns/id/\">{props}</rdf:Description>\
         </rdf:RDF></x:xmpmeta><?xpacket end=\"w\"?>"
    )
}

/// `spec`'s shading pattern, extended both ways, in RGB or grey: axial
/// along `GradientSpec::axis`, or radial over `GradientSpec::circle`.
fn shading_pattern(pdf: &mut Pdf, id: Ref, function: Ref, spec: &GradientSpec, grey: bool) {
    use pdf_writer::types::FunctionShadingType;
    let mut pattern = pdf.shading_pattern(id);
    let mut shading = pattern.function_shading();
    if spec.radial {
        let [cx, cy, r] = spec.circle();
        shading.shading_type(FunctionShadingType::Radial);
        shading.coords([cx, cy, 0.0, cx, cy, r]);
    } else {
        shading.shading_type(FunctionShadingType::Axial);
        shading.coords(spec.axis());
    }
    if grey {
        shading.color_space().device_gray();
    } else {
        shading.color_space().device_rgb();
    }
    shading.function(function).extend([true, true]);
}

/// A stitching function of straight segments between `values` (one per
/// stop, any number of components) at the stops' positions.
fn stitched_function(
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    values: &[Vec<f32>],
    stops: &[([u8; 3], f32)],
) -> Ref {
    let sub_refs: Vec<Ref> = values
        .windows(2)
        .map(|pair| {
            let fref = alloc();
            pdf.exponential_function(fref)
                .domain([0.0, 1.0])
                .c0(pair[0].iter().copied())
                .c1(pair[1].iter().copied())
                .n(1.0);
            fref
        })
        .collect();
    let bounds: Vec<f32> = stops[1..stops.len() - 1].iter().map(|s| s.1).collect();
    let encode: Vec<f32> = sub_refs.iter().flat_map(|_| [0.0, 1.0]).collect();
    let stitch_ref = alloc();
    pdf.stitching_function(stitch_ref)
        .domain([0.0, 1.0])
        .functions(sub_refs)
        .bounds(bounds)
        .encode(encode);
    stitch_ref
}

fn srgb_unit(c: [u8; 3]) -> [f32; 3] {
    c.map(|v| f32::from(v) / 255.0)
}

/// A two-stop gradient as Word samples it: a cosine ease between the stops
/// in linear RGB, written back as sRGB (case38's reference: 512 samples of
/// 4472C4 to ED7D31 whose linear channels sit at 0.095, 0.33, 0.65 and 0.90
/// of the way at a fifth, two, three and four fifths).
pub(super) fn eased_gradient_samples(c0: [u8; 3], c1: [u8; 3], n: usize) -> Vec<u8> {
    use crate::docx::color::{linear_to_srgb, srgb_to_linear};
    let (a, b) = (c0.map(srgb_to_linear), c1.map(srgb_to_linear));
    (0..n)
        .flat_map(|i| {
            let t = i as f32 / (n - 1) as f32;
            let e = (1.0 - (std::f32::consts::PI * t).cos()) / 2.0;
            (0..3).map(move |k| linear_to_srgb(a[k] + (b[k] - a[k]) * e))
        })
        .collect()
}

/// An alpha-state key with this bit set also sets the stroking alpha.
pub(super) const STROKE_TOO: u8 = 0x80;

/// The page ExtGState name of an alpha-state key: `GSa{pct}` fills at
/// `pct` percent, `GSb{pct}` fills and strokes.
pub(super) fn alpha_state_name(key: u8) -> String {
    let pct = key & !STROKE_TOO;
    if key & STROKE_TOO != 0 {
        format!("GSb{pct}")
    } else {
        format!("GSa{pct}")
    }
}
#[allow(clippy::too_many_arguments)]
pub(super) fn assemble_pdf_pages(
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    catalog_id: Ref,
    pages_id: Ref,
    // Per-page §17.6.23 vertical-align offset: shift the body block down by this
    // many points (0 = top-aligned, the default).
    valign_offsets: &[f32],
    // Per-page x shift of the text, headers and footers (`gutter_shift`).
    gutter_shifts: &[f32],
    all_contents: Vec<Content>,
    all_deferred_shapes: Vec<Vec<(u32, Content)>>,
    all_behind_shapes: Vec<Vec<(u32, Content)>>,
    all_hf_contents: &mut [Option<Content>],
    all_page_links: &[Vec<LinkAnnotation>],
    all_page_comment_anchors: &[Vec<(u32, f32, f32, f32)>],
    all_page_alpha_states: &[HashSet<u8>],
    all_page_gradient_specs: &[Vec<GradientSpec>],
    page_section_indices: &[(usize, bool, usize)],
    seen_fonts: &HashMap<String, FontEntry>,
    font_order: &[String],
    image_xobjects: &[(String, Ref)],
    doc: &Document,
    bookmark_positions: &HashMap<String, (usize, f32)>,
    heading_entries: &[HeadingEntry],
    tags: &super::tagging::Tags,
) {
    let n = all_contents.len();
    let page_ids: Vec<Ref> = (0..n).map(|_| alloc()).collect();
    let content_ids: Vec<Ref> = (0..n).map(|_| alloc()).collect();

    let has_any_comments = doc.revision_pane
        || !doc.comments.is_empty() && all_page_comment_anchors.iter().any(|p| !p.is_empty());
    let comment_keys = has_any_comments.then(|| super::fonts::comment_pane_keys(doc));

    // (Link element, page, annotation) for the structure tree's OBJR kids; the
    // annotations' /StructParent keys follow the pages' keys.
    let mut tagged_annots: Vec<(usize, usize, Ref)> = Vec::new();
    let page_annot_refs: Vec<Vec<Ref>> = all_page_links
        .iter()
        .enumerate()
        .map(|(page, links)| {
            links
                .iter()
                .filter_map(|link| {
                    // An internal link to a bookmark that doesn't exist gets no annotation.
                    let dest = match link.url.strip_prefix('#') {
                        Some(anchor) => Some(*bookmark_positions.get(anchor)?),
                        None => None,
                    };
                    let annot_ref = alloc();
                    let mut annot = pdf.annotation(annot_ref);
                    let dx = gutter_shifts.get(page).copied().unwrap_or(0.0);
                    let r = link.rect;
                    annot
                        .subtype(pdf_writer::types::AnnotationType::Link)
                        .rect(Rect::new(r.x1 + dx, r.y1, r.x2 + dx, r.y2))
                        .border(0.0, 0.0, 0.0, None);
                    // PDF/UA 7.18.5-2: a description of the link (Word omits it).
                    let text = link.text.trim();
                    if !text.is_empty() {
                        annot.contents(TextStr(text));
                    }
                    if let Some(node) = link.node {
                        annot.struct_parent((n + tagged_annots.len()) as i32);
                        tagged_annots.push((node, page, annot_ref));
                    }
                    if let Some((dest_page_idx, dest_y)) = dest {
                        debug_assert!(
                            dest_page_idx < page_ids.len(),
                            "bookmark '{}' points to page {dest_page_idx} but only {} pages exist",
                            link.url,
                            page_ids.len(),
                        );
                        let safe_idx = dest_page_idx.min(page_ids.len().saturating_sub(1));
                        annot
                            .action()
                            .action_type(pdf_writer::types::ActionType::GoTo)
                            .destination()
                            .page(page_ids[safe_idx])
                            .xyz(0.0, dest_y, None);
                    } else {
                        annot
                            .action()
                            .action_type(pdf_writer::types::ActionType::Uri)
                            .uri(Str(link.url.as_bytes()));
                    }
                    Some(annot_ref)
                })
                .collect()
        })
        .collect();

    // BTreeSet: object numbers must not follow the per-process HashSet order.
    let all_alpha_values: BTreeSet<u8> = all_page_alpha_states
        .iter()
        .flat_map(|s| s.iter().copied())
        .collect();
    let alpha_gs_refs: HashMap<u8, Ref> = all_alpha_values
        .iter()
        .map(|&key| {
            let gs_ref = alloc();
            let alpha = f32::from(key & !STROKE_TOO) / 100.0;
            let mut gs = pdf.ext_graphics(gs_ref);
            gs.non_stroking_alpha(alpha);
            if key & STROKE_TOO != 0 {
                gs.stroking_alpha(alpha);
            }
            (key, gs_ref)
        })
        .collect();

    let all_page_pattern_refs: Vec<Vec<(String, Ref, Option<(String, Ref)>)>> =
        all_page_gradient_specs
            .iter()
            .map(|specs| {
                specs
                    .iter()
                    .map(|spec| {
                        // Word samples a shape's two-stop gradient along an eased
                        // curve but stitches more stops, and text fills, from
                        // straight sRGB segments (case38's reference: red, green
                        // and blue meet in 807E00-like blends).
                        let func_ref = if spec.eased && spec.stops.len() <= 2 {
                            let (c0, c1) = (spec.stops[0].0, spec.stops[spec.stops.len() - 1].0);
                            let fref = alloc();
                            let samples = eased_gradient_samples(c0, c1, 256);
                            pdf.sampled_function(fref, &samples)
                                .domain([0.0, 1.0])
                                .range([0.0, 1.0, 0.0, 1.0, 0.0, 1.0])
                                .size([256])
                                .bits_per_sample(8);
                            fref
                        } else {
                            let colours: Vec<Vec<f32>> =
                                spec.stops.iter().map(|s| srgb_unit(s.0).to_vec()).collect();
                            stitched_function(pdf, alloc, &colours, &spec.stops)
                        };

                        let pat_ref = alloc();
                        shading_pattern(pdf, pat_ref, func_ref, spec, false);

                        // Stop opacity: Word draws the fill through a luminosity
                        // soft mask painting the same ramp in grey (dreher's WordArt).
                        let mask = spec.opacity.as_ref().map(|opacity| {
                            let greys: Vec<Vec<f32>> = opacity.iter().map(|&a| vec![a]).collect();
                            let grey_fn = stitched_function(pdf, alloc, &greys, &spec.stops);
                            let grey_pat = alloc();
                            shading_pattern(pdf, grey_pat, grey_fn, spec, true);
                            let mut stream = pdf_writer::Content::new();
                            stream
                                .set_fill_color_space(pdf_writer::types::ColorSpaceOperand::Pattern)
                                .set_fill_pattern([], Name(b"M"))
                                .rect(spec.x, spec.y, spec.w, spec.h)
                                .fill_nonzero();
                            let bytes = stream.finish();
                            let form = alloc();
                            {
                                let mut xobj = pdf.form_xobject(form, &bytes);
                                xobj.bbox(pdf_writer::Rect::new(
                                    spec.x,
                                    spec.y,
                                    spec.x + spec.w,
                                    spec.y + spec.h,
                                ));
                                xobj.group().transparency().color_space().device_gray();
                                xobj.resources().patterns().pair(Name(b"M"), grey_pat);
                            }
                            let gs = alloc();
                            pdf.ext_graphics(gs)
                                .soft_mask()
                                .subtype(pdf_writer::types::MaskType::Luminosity)
                                .group(form)
                                .backdrop([0.0]);
                            (format!("{}m", spec.pattern_name), gs)
                        });

                        (spec.pattern_name.clone(), pat_ref, mask)
                    })
                    .collect()
            })
            .collect();

    let recording = super::canvas::recording();
    let mut recorded_pages: Vec<RecordedPage> = Vec::new();
    let mut all_deferred_shapes = all_deferred_shapes.into_iter();
    let mut all_behind_shapes = all_behind_shapes.into_iter();
    for (i, mut c) in all_contents.into_iter().enumerate() {
        let mut body_raw = Vec::new();
        let mut body_recorded = Vec::new();
        for (_, mut shape) in all_behind_shapes.next().into_iter().flatten() {
            body_recorded.push(shape.take_recording());
            body_raw.extend_from_slice(&super::tagging::finish_artifact_content(shape));
        }
        body_recorded.push(c.take_recording());
        body_raw.extend_from_slice(&super::tagging::finish_artifact_content(c));
        // Anchored shapes paint above the page's text layer, pre-sorted by
        // relativeHeight at flush time
        // Each buffer opens inside an artifact (tagging::artifact_content) so
        // a textbox's text can be tagged.
        for (_, mut shape) in all_deferred_shapes.next().into_iter().flatten() {
            body_recorded.push(shape.take_recording());
            body_raw.extend_from_slice(&super::tagging::finish_artifact_content(shape));
        }

        // When the document has comments, Word's PDF export renders body
        // content scaled (so glyphs become 9.16pt from 12pt) and shifted down
        // so the first line sits at roughly the pane's top. We replicate that
        // by wrapping the body content stream in a `q s 0 0 s tx ty cm ... Q`
        // transform. The comment pane and connectors stay in unscaled PDF
        // coordinates and are rendered into a separate stream appended after.
        let (_, is_first, si) = page_section_indices[i];
        let sp = &doc.sections[si].properties;
        let (zoom, zoom_tx, zoom_ty) = if has_any_comments {
            page_zoom(sp.page_width, sp.page_height, sp.margin_right)
        } else {
            (1.0, 0.0, 0.0)
        };
        // The gutter shift moves what the zoom wraps: body, headers and
        // footers, not the page borders.
        let gutter_dx = gutter_shifts.get(i).copied().unwrap_or(0.0);
        let zoom_tx = zoom_tx + zoom * gutter_dx;
        let page_moved = has_any_comments || gutter_dx != 0.0;
        let (scale_prefix, scale_suffix) = if page_moved {
            (
                format!("q {zoom} 0 0 {zoom} {zoom_tx} {zoom_ty} cm\n").into_bytes(),
                b"\nQ\n".to_vec(),
            )
        } else {
            (Vec::new(), Vec::new())
        };

        // §17.6.23 vAlign: translate the body block down by the precomputed
        // offset. Wraps the body (and the comment-scale wrapper) but not the
        // header/footer or page-border streams, which stay page-fixed.
        let valign_off = valign_offsets.get(i).copied().unwrap_or(0.0);
        let (valign_prefix, valign_suffix) = if valign_off > 0.01 {
            (
                format!("q 1 0 0 1 0 {:.3} cm\n", -valign_off).into_bytes(),
                b"\nQ\n".to_vec(),
            )
        } else {
            (Vec::new(), Vec::new())
        };

        let mut pane_raw = Vec::new();
        let mut pane_recorded = None;
        if let Some((body_key, label_key)) = &comment_keys {
            let transformed: Vec<(u32, f32, f32, f32)> = all_page_comment_anchors[i]
                .iter()
                .map(|(id, x, y, fs)| (*id, zoom_tx + zoom * x, zoom_ty + zoom * y, zoom * fs))
                .collect();
            let mut pane_content = Content::new();
            render_comment_pane(
                &mut pane_content,
                &doc.comments,
                &transformed,
                sp,
                (zoom, zoom_tx, zoom_ty),
                seen_fonts,
                (body_key, label_key, doc.comment_font_size),
            );
            pane_recorded = Some(pane_content.take_recording());
            pane_raw = pane_content.finish().to_vec();
        }

        let mut combined: Vec<u8> = Vec::new();
        let mut hf_recorded = None;
        let mut borders_recorded = None;
        if let Some(mut hf) = all_hf_contents[i].take() {
            hf_recorded = Some(hf.take_recording());
            // Word zooms headers and footers with the body (door_air_cooling_unit_spec).
            combined.extend_from_slice(&scale_prefix);
            super::tagging::wrap_artifact(&mut combined, hf.finish().as_slice(), true);
            combined.extend_from_slice(&scale_suffix);
        }
        // Page border box (page coords, unscaled — outside the comment-scale
        // wrapper). @display gates which pages get it; is_first = first page of
        // its section, matching ST_PageBorderDisplay firstPage/notFirstPage.
        if let Some(pb) = &sp.page_borders {
            let show = match pb.display {
                PageBorderDisplay::AllPages => true,
                PageBorderDisplay::FirstPage => is_first,
                PageBorderDisplay::NotFirstPage => !is_first,
            };
            if show {
                let mut borders = render_page_borders(
                    pb,
                    (sp.page_width, sp.page_height),
                    [
                        sp.margin_top,
                        sp.margin_bottom,
                        sp.margin_left,
                        sp.margin_right,
                    ],
                );
                borders_recorded = Some(borders.take_recording());
                let borders = borders.finish();
                super::tagging::wrap_artifact(&mut combined, borders.as_slice(), false);
            }
        }
        combined.extend_from_slice(&valign_prefix);
        combined.extend_from_slice(&scale_prefix);
        combined.extend_from_slice(body_raw.as_slice());
        combined.extend_from_slice(&scale_suffix);
        combined.extend_from_slice(&valign_suffix);
        if !pane_raw.is_empty() {
            combined.push(b'\n');
            super::tagging::wrap_artifact(&mut combined, &pane_raw, false);
        }
        let compressed = crate::compression::zlib(&combined, 6);
        pdf.stream(content_ids[i], &compressed)
            .filter(Filter::FlateDecode);
        if recording {
            recorded_pages.push(RecordedPage {
                width: sp.page_width,
                height: sp.page_height,
                header_footer: hf_recorded,
                borders: borders_recorded,
                zoom: page_moved.then_some([zoom, 0.0, 0.0, zoom, zoom_tx, zoom_ty]),
                // As the prefix writes it, to three decimals.
                valign: (valign_off > 0.01).then(|| {
                    [
                        1.0,
                        0.0,
                        0.0,
                        1.0,
                        0.0,
                        (-valign_off * 1000.0).round() / 1000.0,
                    ]
                }),
                body: body_recorded,
                comment_pane: pane_recorded,
            });
        }
    }

    // Build PDF outline (bookmarks panel) from heading entries
    let outline_id = if !heading_entries.is_empty() {
        let oid = alloc();
        let item_refs: Vec<Ref> = heading_entries.iter().map(|_| alloc()).collect();

        // Build parent/first-child/last-child/prev/next relationships using a stack.
        // Each item's parent is the nearest preceding item with a smaller level, or the root.
        // children_of[i] collects indices of direct children of item i.
        // children_of_root collects top-level items.
        let mut parent_idx: Vec<Option<usize>> = vec![None; heading_entries.len()];
        let mut stack: Vec<usize> = Vec::new(); // indices of ancestors
        for (i, entry) in heading_entries.iter().enumerate() {
            while let Some(&top) = stack.last() {
                if heading_entries[top].level < entry.level {
                    break;
                }
                stack.pop();
            }
            parent_idx[i] = stack.last().copied();
            stack.push(i);
        }

        // Group children by parent
        let mut children_of: Vec<Vec<usize>> = vec![Vec::new(); heading_entries.len()];
        let mut root_children: Vec<usize> = Vec::new();
        for (i, parent) in parent_idx.iter().enumerate() {
            match parent {
                Some(p) => children_of[*p].push(i),
                None => root_children.push(i),
            }
        }

        // Count all visible descendants (open by default)
        fn count_descendants(idx: usize, children_of: &[Vec<usize>]) -> i32 {
            let mut total = children_of[idx].len() as i32;
            for &child in &children_of[idx] {
                total += count_descendants(child, children_of);
            }
            total
        }

        let total_visible: i32 = heading_entries.len() as i32;

        // Write outline items
        for (i, entry) in heading_entries.iter().enumerate() {
            let parent_ref = match parent_idx[i] {
                Some(p) => item_refs[p],
                None => oid,
            };
            let siblings = match parent_idx[i] {
                Some(p) => &children_of[p],
                None => &root_children,
            };
            let pos_in_siblings = siblings.iter().position(|&s| s == i).unwrap();

            let mut item = pdf.outline_item(item_refs[i]);
            item.title(TextStr(&entry.title)).parent(parent_ref);

            if pos_in_siblings > 0 {
                item.prev(item_refs[siblings[pos_in_siblings - 1]]);
            }
            if pos_in_siblings + 1 < siblings.len() {
                item.next(item_refs[siblings[pos_in_siblings + 1]]);
            }

            if !children_of[i].is_empty() {
                item.first(item_refs[*children_of[i].first().unwrap()])
                    .last(item_refs[*children_of[i].last().unwrap()])
                    .count(count_descendants(i, &children_of));
            }

            item.dest()
                .page(page_ids[entry.page_idx])
                .xyz(0.0, entry.y_position, None);
        }

        // Write outline root
        pdf.outline(oid)
            .first(item_refs[root_children[0]])
            .last(item_refs[*root_children.last().unwrap()])
            .count(total_visible);

        Some(oid)
    } else {
        None
    };

    // The language most of the text is in (`document_lang`); passages in
    // another one carry their own `/Lang`.
    let lang = tags.lang.as_str();
    // Claim PDF/UA-1 only when every machine check that depends on the
    // document is known to pass: a title, alt on every Figure, heading order,
    // all fonts embedded (no standard-14 fallback) and no .notdef drawn. The
    // accessibility test fails any claiming PDF that veraPDF faults.
    let claims_ua = !tags.is_empty()
        && doc.title.as_deref().is_some_and(|t| !t.trim().is_empty())
        && tags.ua_structure_ok()
        && seen_fonts
            .values()
            .all(|f| f.char_to_gid.is_some() && !f.drew_notdef.get());
    let metadata_id = alloc();
    pdf.metadata(metadata_id, xmp_packet(doc, lang, claims_ua).as_bytes());
    let struct_root = (!tags.is_empty()).then(|| tags.write(pdf, alloc, &page_ids, &tagged_annots));
    {
        let mut catalog = pdf.catalog(catalog_id);
        catalog.pages(pages_id);
        if let Some(oid) = outline_id {
            catalog
                .outlines(oid)
                .page_mode(pdf_writer::types::PageMode::UseOutlines);
        }
        catalog.lang(TextStr(lang)).metadata(metadata_id);
        catalog.viewer_preferences().display_doc_title(true);
        if let Some(root) = struct_root {
            catalog.pair(Name(b"StructTreeRoot"), root);
            catalog.mark_info().marked(true);
        }
    }

    if doc.title.is_some()
        || doc.author.is_some()
        || doc.subject.is_some()
        || doc.keywords.is_some()
    {
        let info_id = alloc();
        let mut info = pdf.document_info(info_id);
        if let Some(ref t) = doc.title {
            info.title(TextStr(t));
        }
        if let Some(ref a) = doc.author {
            info.author(TextStr(a));
        }
        if let Some(ref s) = doc.subject {
            info.subject(TextStr(s));
        }
        if let Some(ref k) = doc.keywords {
            info.keywords(TextStr(k));
        }
        info.producer(TextStr("docxide-pdf"));
    }

    pdf.pages(pages_id)
        .kids(page_ids.iter().copied())
        .count(n as i32);

    let font_pairs: Vec<(String, Ref)> = font_order
        .iter()
        .map(|name| (seen_fonts[name].pdf_name.clone(), seen_fonts[name].font_ref))
        .collect();

    for i in 0..n {
        let (.., si) = page_section_indices[i];
        let sp = &doc.sections[si].properties;
        let mut page = pdf.page(page_ids[i]);
        // Word's page box is on the 0.25pt grid (A4's 595.3 × 841.9 becomes
        // 595.25 × 842). The bottom edge takes the difference: everything on
        // the page is placed from its top, which stays put.
        let bottom = ((sp.page_height - quarter_pt(sp.page_height)) * 100.0).round() / 100.0;
        page.media_box(Rect::new(
            0.0,
            bottom,
            quarter_pt(sp.page_width),
            sp.page_height,
        ))
        .parent(pages_id)
        .contents(content_ids[i])
        .tab_order(pdf_writer::types::TabOrder::StructureOrder);
        if let Some(key) = tags.struct_parents(i) {
            page.struct_parents(key);
        }
        if !page_annot_refs[i].is_empty() {
            page.annotations(page_annot_refs[i].iter().copied());
        }
        {
            let mut resources = page.resources();
            {
                let mut fonts = resources.fonts();
                for (name, font_ref) in &font_pairs {
                    fonts.pair(Name(name.as_bytes()), *font_ref);
                }
            }
            if !image_xobjects.is_empty() {
                let mut xobjects = resources.x_objects();
                for (name, xobj_ref) in image_xobjects {
                    xobjects.pair(Name(name.as_bytes()), *xobj_ref);
                }
            }
            let pat_refs = all_page_pattern_refs.get(i).map_or(&[][..], Vec::as_slice);
            let mut states: Vec<(String, Ref)> = all_page_alpha_states
                .get(i)
                .into_iter()
                .flat_map(|s| s.iter().copied().collect::<BTreeSet<u8>>())
                .map(|key| (alpha_state_name(key), alpha_gs_refs[&key]))
                .collect();
            states.extend(pat_refs.iter().filter_map(|(_, _, mask)| mask.clone()));
            if !states.is_empty() {
                let mut gs_dict = resources.ext_g_states();
                for (name, gs_ref) in &states {
                    gs_dict.pair(Name(name.as_bytes()), *gs_ref);
                }
            }
            if !pat_refs.is_empty() {
                let mut patterns = resources.patterns();
                for (name, pat_ref, _) in pat_refs {
                    patterns.pair(Name(name.as_bytes()), *pat_ref);
                }
            }
        }
    }

    if recording {
        super::canvas::with_session(|session| {
            let mut builder =
                display_list::Builder::new(seen_fonts, image_xobjects, &session.xobjects);
            for (i, page) in recorded_pages.into_iter().enumerate() {
                let links = display_list::links(&all_page_links[i], bookmark_positions, n);
                let gradients = all_page_gradient_specs
                    .get(i)
                    .map_or(&[][..], Vec::as_slice);
                builder.add_page(page, links, gradients);
            }
            // A tagged link's index among its page's links: the display list
            // keeps the links that get an annotation, in the same order.
            let tagged_links: Vec<(usize, usize, usize)> = tagged_annots
                .iter()
                .filter_map(|&(node, page, annot)| {
                    let link = page_annot_refs
                        .get(page)?
                        .iter()
                        .position(|&r| r == annot)?;
                    Some((node, page, link))
                })
                .collect();
            let structure = (!tags.is_empty()).then(|| tags.describe(&tagged_links));
            let outline = heading_entries
                .iter()
                .map(|entry| crate::display::OutlineEntry {
                    level: entry.level,
                    title: entry.title.clone(),
                    page: entry.page_idx,
                    top: entry.y_position,
                })
                .collect();
            let document = builder.finish(doc, lang, structure, outline, claims_ua);
            session.document = Some(document);
        });
    }
}

#[cfg(test)]
mod tests {
    use super::render_page_borders;
    use crate::model::{BorderGap, BorderStyle, PageBorders, ParagraphBorder};

    fn drawn(pb: &PageBorders, size: (f32, f32)) -> String {
        let content = render_page_borders(pb, size, [72.0, 72.0, 90.0, 90.0]);
        String::from_utf8(content.finish().to_vec()).unwrap()
    }

    fn side(style: BorderStyle, sz: f32) -> Option<ParagraphBorder> {
        Some(ParagraphBorder {
            width_pt: sz / 8.0,
            space_pt: 24.0,
            color: [0, 0, 0],
            style,
        })
    }

    #[test]
    fn thin_thick_page_border_lines_keep_their_side_and_meet_at_the_corners() {
        // Probe 2026-12-27, page 27: thinThickMediumGap sz 48 on all four
        // sides of a Letter page, 24pt from the page edge. From the page top
        // the top band is thick 24-30 and thin 33-36, the bottom band thick
        // 756.25-762.25 and thin 765.25-768.25; from the left edge the left
        // band is thick 24-30 and thin 33-36, the right band thick
        // 576.25-582.25 and thin 585.25-588.25.
        let thin_thick = || side(BorderStyle::ThinThick(BorderGap::Medium), 48.0);
        let pb = PageBorders {
            top: thin_thick(),
            bottom: thin_thick(),
            left: thin_thick(),
            right: thin_thick(),
            offset_from_page: true,
            ..Default::default()
        };
        let ops = drawn(&pb, (612.0, 792.0));
        for line in [
            "6 w\n24 765 m\n588.25 765 l",
            "3 w\n33 757.5 m\n582.25 757.5 l",
            "6 w\n33 32.75 m\n582.25 32.75 l",
            "3 w\n24 25.25 m\n588.25 25.25 l",
            "6 w\n27 768 m\n27 23.75 l",
            "3 w\n34.5 759 m\n34.5 29.75 l",
            "6 w\n579.25 759 m\n579.25 29.75 l",
            "3 w\n586.75 768 m\n586.75 23.75 l",
        ] {
            assert!(ops.contains(line), "{line:?} not in {ops}");
        }
    }

    #[test]
    fn right_and_bottom_page_borders_lie_a_pixel_further_out() {
        // persian_classroom_anxiety_questionnaire (595.3 x 841.9pt page,
        // thinThickSmallGap sz 24 on the right): thick 567-570 and thin
        // 570.75-571.5 from the left edge.
        let pb = PageBorders {
            right: side(BorderStyle::ThinThick(BorderGap::Small), 24.0),
            offset_from_page: true,
            ..Default::default()
        };
        let ops = drawn(&pb, (595.3, 841.9));
        assert!(ops.contains("3 w\n568.5 "), "{ops}");
        assert!(ops.contains("0.75 w\n571.125 "), "{ops}");
        // Probe 2026-12-27, page 31: a 3pt line 24pt outside the text margins
        // of a Letter page is 45-48 from the top, 63-66 from the left,
        // 546.25-549.25 from the left and 744.25-747.25 from the top.
        let single = || side(BorderStyle::Single, 24.0);
        let pb = PageBorders {
            top: single(),
            bottom: single(),
            left: single(),
            right: single(),
            ..Default::default()
        };
        let ops = drawn(&pb, (612.0, 792.0));
        for line in [
            "63 745.5 m\n549.25 745.5 l",
            "63 46.25 m\n549.25 46.25 l",
            "64.5 747 m\n64.5 44.75 l",
            "547.75 747 m\n547.75 44.75 l",
        ] {
            assert!(ops.contains(line), "{line:?} not in {ops}");
        }
    }
}
