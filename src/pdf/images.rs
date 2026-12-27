use std::collections::HashMap;
use std::collections::hash_map::DefaultHasher;
use std::hash::{Hash, Hasher};
use std::sync::Arc;

use crate::docx::{CmykUse, decode_cmyk_jpeg};
use crate::fonts::FontEntry;

use super::canvas::{self, Content};
use super::color::{Raster, ShapeLook, ShapeText};
use crate::display::{Image, ImageColorSpace, ImageFilter};
use pdf_writer::{Filter, Name, Pdf, Rect, Ref};

use crate::model::{
    Block, Document, EmbeddedImage, HeaderFooter, ImageFormat, ImageGlow, ImageReflection,
    ImageShadow, Paragraph, SectionProperties, Table, Textbox,
};

/// Per-image effect XObject names (shadow, glow, inner shadow, reflection).
/// Soft edge has no XObject — it modifies the image's own SMask.
#[derive(Default, Clone)]
pub(crate) struct EffectXObjs {
    pub shadow: Option<String>,
    pub glow: Option<String>,
    pub inner_shadow: Option<String>,
    pub reflection: Option<String>,
}

impl EffectXObjs {
    fn has_any(&self) -> bool {
        self.shadow.is_some()
            || self.glow.is_some()
            || self.inner_shadow.is_some()
            || self.reflection.is_some()
    }
}

pub(super) struct EmbeddedImages {
    pub(super) image_pdf_names: HashMap<usize, String>,
    pub(super) inline_image_pdf_names: HashMap<(usize, usize), String>,
    pub(super) floating_image_pdf_names: HashMap<(usize, usize), String>,
    pub(super) image_xobjects: Vec<(String, Ref)>,
    pub(super) hf_image_names: HashMap<(usize, u8, usize), String>,
    pub(super) hf_inline_image_names: HashMap<(usize, u8, usize, usize), String>,
    pub(super) hf_floating_image_names: HashMap<(usize, u8, usize, usize), String>,
    /// Images in table cell paragraphs, keyed by `EmbeddedImage::id`.
    pub(super) table_cell_image_names: HashMap<usize, String>,
    /// Images in textbox paragraphs (any depth), keyed by `EmbeddedImage::id`.
    pub(super) textbox_image_names: HashMap<usize, String>,
    /// SmartArt image fills, keyed by `EmbeddedImage::id`.
    pub(super) smartart_image_names: HashMap<usize, String>,
    // Effect XObject names (parallel to image name maps)
    pub(super) effect_names: HashMap<usize, EffectXObjs>,
    pub(super) effect_floating_names: HashMap<(usize, usize), EffectXObjs>,
    pub(super) effect_inline_names: HashMap<(usize, usize), EffectXObjs>,
    pub(super) effect_hf_names: HashMap<(usize, u8, usize), EffectXObjs>,
    pub(super) effect_table_names: HashMap<usize, EffectXObjs>,
    pub(super) effect_textbox_names: HashMap<usize, EffectXObjs>,
}

#[derive(Default)]
struct ImageXObjects {
    named: Vec<(String, Ref)>,
    shared: HashMap<ImageKey, Ref>,
}

#[derive(Clone, Hash, PartialEq, Eq)]
struct ImageKey {
    format: u8,
    data: Arc<Vec<u8>>,
    target: Option<(u32, u32)>,
    soft_edge: Option<(u32, u32)>,
    lum: Option<(u32, u32)>,
    recolor: Option<([u8; 3], [u8; 3])>,
    alpha: Option<u32>,
    clr_change: Option<crate::model::ClrChange>,
}

// Keep encoded pixels, never PDF object IDs. Every output owns its references.
struct EncodedPixels {
    size: (u32, u32),
    filter: Filter,
    data: Vec<u8>,
    mask: Option<Vec<u8>>,
}

#[derive(Default)]
pub(super) struct Pictures {
    entries: HashMap<ImageKey, Arc<EncodedPixels>>,
    bytes: usize,
}

impl Pictures {
    fn get(&self, key: &ImageKey) -> Option<Arc<EncodedPixels>> {
        self.entries.get(key).cloned()
    }

    // ponytail: fixed caps bound what a single-pass document holds until render returns.
    // Only the encoded copies count: the Document already owns the sources.
    fn remember(&mut self, key: &ImageKey, raster: EncodedPixels) {
        let cost = raster.data.capacity() + raster.mask.as_ref().map_or(0, Vec::capacity);
        if self.entries.len() < 128 && self.bytes + cost <= 12 * 1024 * 1024 {
            self.entries.insert(key.clone(), Arc::new(raster));
            self.bytes += cost;
        }
    }
}

impl ImageKey {
    fn new(
        img: &EmbeddedImage,
        (display_width, display_height): (f32, f32),
        resample_above: Option<f32>,
    ) -> Self {
        Self {
            format: img.format as u8,
            data: Arc::clone(&img.data),
            target: resample_above.and_then(|threshold| {
                downscale_target(
                    img.pixel_width,
                    img.pixel_height,
                    display_width,
                    display_height,
                    threshold,
                )
            }),
            soft_edge: img
                .soft_edge
                .as_ref()
                .map(|se| (se.radius.to_bits(), display_width.to_bits())),
            lum: img.lum.map(|(b, c)| (b.to_bits(), c.to_bits())),
            recolor: img.recolor,
            alpha: img.alpha.map(f32::to_bits),
            clr_change: img.clr_change,
        }
    }
}

// Word's online export resamples any picture shown above ~192 ppi down to
// 192 ppi (measured over the fixture references: 88 of 100 resampled images
// land at 189–192 ppi, the largest kept one is at 184; case27's 1800×1200
// photo becomes 479×320). A desktop export with picture compression off keeps
// the source pixels instead, which is where "never downsample" came from.
// `ConvertOptions::resample_pictures(false)` (CLI `--no-resample`,
// `DOCXIDE_NO_RESAMPLE=1`) selects that desktop behaviour (issue #138).
const DOWNSAMPLE_DPI_THRESHOLD: f32 = 192.0;
const DOWNSAMPLE_DPI_TARGET: f32 = 192.0;
// A fast conversion is a screen preview: a page at 200% zoom on a 2x display
// shows ~288 ppi, so pixels kept up to twice the target are never wasted on
// screen, and only pictures above that pay for a decode.
const FAST_DOWNSAMPLE_DPI_THRESHOLD: f32 = 2.0 * DOWNSAMPLE_DPI_TARGET;
// Word's online export writes every JPEG at libjpeg quality 75 (all 30 across
// six references); at 85 our files outgrew Word's once re-encoding became
// unconditional.
const JPEG_QUALITY: u8 = 75;

/// If the picture is shown above `threshold` ppi, its pixel size at the target
/// ppi. Returns `None` if no downscaling needed.
fn downscale_target(
    pixel_w: u32,
    pixel_h: u32,
    display_w: f32,
    display_h: f32,
    threshold: f32,
) -> Option<(u32, u32)> {
    if display_w <= 0.0 || display_h <= 0.0 {
        return None;
    }
    let eff_dpi_x = pixel_w as f32 / (display_w / 72.0);
    let eff_dpi_y = pixel_h as f32 / (display_h / 72.0);
    let eff_dpi = eff_dpi_x.max(eff_dpi_y);

    if eff_dpi <= threshold {
        return None;
    }

    let target_w = ((display_w / 72.0) * DOWNSAMPLE_DPI_TARGET).round() as u32;
    let target_h = ((display_h / 72.0) * DOWNSAMPLE_DPI_TARGET).round() as u32;

    if target_w >= pixel_w || target_h >= pixel_h || target_w < 4 || target_h < 4 {
        return None;
    }

    Some((target_w, target_h))
}

/// `img` at `w`×`h`: Lanczos as in Word's export, or the much cheaper
/// thumbnail filter for a fast conversion's preview.
fn resize(img: &image::DynamicImage, (w, h): (u32, u32), fast: bool) -> image::DynamicImage {
    if fast {
        img.thumbnail_exact(w, h)
    } else {
        simd_lanczos(img, (w, h))
            .unwrap_or_else(|| img.resize_exact(w, h, image::imageops::FilterType::Lanczos3))
    }
}

/// Lanczos3 through `fast_image_resize` for 8-bit pixels: the `image` crate's
/// scalar filter was ~60% of converting case59 (five 5000-px photos), the SIMD
/// one is several times faster for the same filter. With alpha it weights each
/// colour by its alpha, as Word does: cote_dazur's logo keeps its thin red
/// strokes red where the colour of its white transparent pixels would turn them
/// pink. Other pixel types return `None` and keep the `image` path.
fn simd_lanczos(img: &image::DynamicImage, (w, h): (u32, u32)) -> Option<image::DynamicImage> {
    use fast_image_resize as fr;
    use image::DynamicImage::{ImageLuma8, ImageLumaA8, ImageRgb8, ImageRgba8};
    if !matches!(
        img,
        ImageRgb8(_) | ImageLuma8(_) | ImageRgba8(_) | ImageLumaA8(_)
    ) {
        return None;
    }
    let mut dst = image::DynamicImage::new(w, h, img.color());
    let options =
        fr::ResizeOptions::new().resize_alg(fr::ResizeAlg::Convolution(fr::FilterType::Lanczos3));
    fr::Resizer::new().resize(img, &mut dst, &options).ok()?;
    Some(dst)
}

/// Office picture brightness/contrast (`a:lum`, fractions of ±1.0) on 8-bit
/// samples, as Word exports them (online probe 2026-12-04: grey steps under 30
/// bright × contrast pairs, 263 of 270 samples exact, the rest off by one).
/// Contrast scales about 127.5 by 1 + c below zero and 1 / (1 − c) above;
/// half the brightness offset (b × 127.5) goes in before the scaling and half
/// after, so Washout (+70%/−70%) lifts black to 205 instead of past white.
pub(super) fn apply_lum(samples: &mut [u8], bright: f32, contrast: f32) {
    let c = contrast.clamp(-1.0, 1.0) as f64;
    let scale = if c >= 0.0 {
        1.0 / (1.0 - c).max(1e-6)
    } else {
        1.0 + c
    };
    let half_offset = bright.clamp(-1.0, 1.0) as f64 * 127.5;
    let lut: [u8; 256] = std::array::from_fn(|v| {
        ((v as f64 - 127.5 + half_offset) * scale + 127.5 + half_offset)
            .floor()
            .clamp(0.0, 255.0) as u8
    });
    for s in samples {
        *s = lut[*s as usize];
    }
}

/// `a:clrChange` on a picture's own pixels, before any resampling: the ones
/// equal to `from` become `to`. okay_not_okay_mental_health_flyer keys the
/// white of a 119-px QR code to transparent; Word's PDF holds it at 104 px
/// with an SMask that is 0 where the source was FFFFFF all around and partial
/// along the modules' edges, and opaque over the source's FCFCFC.
fn apply_clr_change(
    img: image::DynamicImage,
    change: crate::model::ClrChange,
) -> image::DynamicImage {
    let mut rgba = img.into_rgba8();
    for p in rgba.pixels_mut() {
        if p.0[..3] == change.from[..3] && (!change.use_alpha || p.0[3] == change.from[3]) {
            p.0 = change.to;
        }
    }
    image::DynamicImage::ImageRgba8(rgba)
}

/// A picture's `lum` and `recolor` on packed RGB samples: the duotone maps
/// each pixel's luminance to a point on the ramp between its two colours.
fn apply_blip_colors(img: &EmbeddedImage, rgb: &mut [u8]) {
    if let Some((bright, contrast)) = img.lum {
        apply_lum(rgb, bright, contrast);
    }
    let Some((dark, light)) = img.recolor else {
        return;
    };
    let ramp: [[u8; 3]; 256] = std::array::from_fn(|l| {
        std::array::from_fn(|i| {
            (dark[i] as f32 + (light[i] as f32 - dark[i] as f32) * l as f32 / 255.0).round() as u8
        })
    });
    for px in rgb.chunks_exact_mut(3) {
        let luma = (299 * px[0] as u32 + 587 * px[1] as u32 + 114 * px[2] as u32 + 500) / 1000;
        px.copy_from_slice(&ramp[luma as usize]);
    }
}

/// Encode an RGB image as JPEG, returning the bytes. Returns `None` on failure.
/// Word's JPEGs are libjpeg q75 with 4:2:0 box-averaged chroma (probes
/// 2026-12-12); the image crate can only write 4:4:4, about 1.3× the bytes.
fn encode_jpeg(rgb: &image::RgbImage) -> Option<Vec<u8>> {
    let (w, h) = (
        u16::try_from(rgb.width()).ok()?,
        u16::try_from(rgb.height()).ok()?,
    );
    let mut buf = Vec::new();
    let mut encoder = jpeg_encoder::Encoder::new(&mut buf, JPEG_QUALITY);
    encoder.set_sampling_factor(jpeg_encoder::SamplingFactor::R_4_2_0);
    encoder.set_chroma_subsampling_method(jpeg_encoder::ChromaSubsamplingMethod::Average);
    match encoder.encode(rgb.as_raw(), w, h, jpeg_encoder::ColorType::Rgb) {
        Ok(()) => Some(buf),
        Err(e) => {
            log::warn!("JPEG encode failed: {e}");
            None
        }
    }
}

/// Word writes a lossless picture as JPEG only when that saves a lot: the
/// choice depends on the pixels alone and fits JPEG + 1000 B < 0.32 × Flate
/// (probes 2026-12-12: 232 of 237 fixture placements; the misses are line art
/// Word made JPEG, which stays lossless here).
fn word_prefers_jpeg(jpeg_len: usize, flate_len: usize) -> bool {
    (jpeg_len + 1000) * 100 < flate_len * 32
}

fn encode_rgb(rgb: &[u8], jpeg: Option<Vec<u8>>) -> (Filter, Vec<u8>) {
    let Some(jpeg) = jpeg else {
        return (Filter::FlateDecode, crate::compression::zlib(rgb, 6));
    };
    // A longer Flate stream can only increase the saving from using JPEG.
    match crate::compression::zlib_until(rgb, 6, |len| word_prefers_jpeg(jpeg.len(), len)) {
        Some(data) => (Filter::FlateDecode, data),
        None => (Filter::DctDecode, jpeg),
    }
}

/// A PNG or BMP stored at 1 bit per pixel. Word keeps the stored depth: such a
/// source stays 1 bit per sample, while an 8-bit RGB source drawn in black and
/// white only stays RGB (french_sexual_health's 132×132 icon).
fn stored_one_bit(data: &[u8]) -> bool {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        return data.get(24) == Some(&1);
    }
    if data.starts_with(b"BM") && data.len() >= 30 {
        // Bit count sits after the 14-byte file header and the info header's
        // size, width and height fields (BITMAPCOREHEADER packs them shorter).
        let core = u32::from_le_bytes([data[14], data[15], data[16], data[17]]) == 12;
        let at = if core { 24 } else { 28 };
        return u16::from_le_bytes([data[at], data[at + 1]]) == 1;
    }
    false
}

/// Every pixel pure black or pure white and opaque: the only content a 1-bit
/// gray sample can carry (a two-colour palette may hold other colours).
fn is_bilevel(img: &image::DynamicImage) -> bool {
    use image::GenericImageView;
    img.pixels()
        .all(|(_, _, p)| p[3] == 255 && p[0] == p[1] && p[1] == p[2] && (p[0] == 0 || p[0] == 255))
}

/// Pack RGB samples into 1-bit DeviceGray rows (MSB first, rows byte-aligned),
/// thresholding resampled greys back to black and white.
fn pack_bilevel(rgb: &[u8], w: u32, h: u32) -> Vec<u8> {
    let stride = (w as usize).div_ceil(8);
    let mut out = vec![0u8; stride * h as usize];
    for (i, px) in rgb.chunks_exact(3).enumerate() {
        if px[0] >= 128 {
            let (x, y) = (i % w as usize, i / w as usize);
            out[y * stride + x / 8] |= 0x80 >> (x % 8);
        }
    }
    out
}

/// Fallback PNG decoder using the `png` crate directly. The `image` crate's
/// format-pinned reader can fail on interlaced or unusual PNGs; this handles
/// those cases by decoding to 8-bit gray or color.
///
/// A non-interlaced PNG whose image data ends early keeps the rows that
/// decode, and the rest of the image stays zero (black, or transparent with
/// alpha), as in Word. An interlaced one keeps the passes that decode: when
/// the last pass ends early, its missing odd rows stay black, as in Word
/// (learning_cultures_dissertation's diagram). An IDAT chunk cut off by the end
/// of the file is decoded only when it is the first one; after whole IDAT
/// chunks Word drops it (probes in tests/output/probes/2026-12-10/pngchunks).
fn decode_png_raw(data: &[u8]) -> Option<image::DynamicImage> {
    use image::{DynamicImage, ImageBuffer};
    let data = &data[..readable_len(data)];
    let mut decoder = png::Decoder::new(std::io::Cursor::new(data));
    decoder.set_transformations(png::Transformations::normalize_to_color8());
    let mut reader = decoder.read_info().ok()?;
    let (w, h) = (reader.info().width, reader.info().height);
    let mut buf = vec![0u8; reader.output_buffer_size()?];
    let _ = reader.next_frame(&mut buf);
    Some(match reader.output_color_type().0 {
        png::ColorType::Rgba => DynamicImage::ImageRgba8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::Rgb => DynamicImage::ImageRgb8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::GrayscaleAlpha => {
            DynamicImage::ImageLumaA8(ImageBuffer::from_raw(w, h, buf)?)
        }
        png::ColorType::Grayscale => DynamicImage::ImageLuma8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::Indexed => return None,
    })
}

/// How much of a PNG Word decodes: all of it, except a cut-off IDAT chunk
/// that follows whole ones.
fn readable_len(data: &[u8]) -> usize {
    let (mut end, mut idat_seen) = (8, false);
    while let Some(len) = data.get(end..end + 4) {
        let next = (u32::from_be_bytes(len.try_into().unwrap()) as usize)
            .checked_add(end + 12)
            .filter(|&n| n <= data.len());
        let idat = data.get(end + 4..end + 8) == Some(b"IDAT".as_slice());
        let Some(next) = next else {
            return if idat && idat_seen { end } else { data.len() };
        };
        idat_seen |= idat;
        end = next;
    }
    data.len()
}

/// An opaque palette PNG of 2 to 8 bits as stored: its RGB palette and its
/// packed index rows (byte-aligned, as PDF reads them).
struct PaletteImage {
    palette: Vec<u8>,
    bits: u8,
    rows: Vec<u8>,
    width: u32,
    height: u32,
}

/// Word keeps an opaque palette PNG it does not resample as an Indexed image
/// at the stored depth (bush_fires' 98×18 strip, learning_cultures' 850×520
/// chart); one with tRNS becomes RGB plus an SMask, and 1-bit black-and-white
/// ones go DeviceGray (`stored_one_bit`).
fn palette_png(data: &[u8]) -> Option<PaletteImage> {
    let mut reader = png::Decoder::new(std::io::Cursor::new(data))
        .read_info()
        .ok()?;
    let info = reader.info();
    if info.color_type != png::ColorType::Indexed
        || info.trns.is_some()
        || info.bit_depth == png::BitDepth::One
    {
        return None;
    }
    let palette = info.palette.as_deref()?.to_vec();
    let bits = info.bit_depth as u8;
    let (width, height) = (info.width, info.height);
    let mut rows = vec![0u8; reader.output_buffer_size()?];
    reader.next_frame(&mut rows).ok()?;
    Some(PaletteImage {
        palette,
        bits,
        rows,
        width,
        height,
    })
}

/// Write an image XObject into the PDF with the given filter and data.
/// Optionally attaches a soft mask (alpha channel) reference.
/// Write an 8-bit image XObject, its color space picked from the component
/// count (1=gray, 4=cmyk, else rgb).
fn write_image_xobject(
    pdf: &mut Pdf,
    xobj_ref: Ref,
    data: &[u8],
    filter: Filter,
    (w, h): (u32, u32),
    components: u8,
    smask: Option<Ref>,
) {
    canvas::capture_image(
        xobj_ref,
        || Image {
            width: w,
            height: h,
            color_space: match components {
                1 => ImageColorSpace::Gray,
                4 => ImageColorSpace::Cmyk,
                _ => ImageColorSpace::Rgb,
            },
            bits_per_component: 8,
            filter: match filter {
                Filter::DctDecode => ImageFilter::Jpeg,
                _ => ImageFilter::Flate,
            },
            data: data.to_vec(),
            soft_mask: None,
            interpolate: matches!(filter, Filter::DctDecode),
        },
        smask,
    );
    let mut xobj = pdf.image_xobject(xobj_ref, data);
    xobj.filter(filter);
    xobj.width(w as i32);
    xobj.height(h as i32);
    match components {
        1 => xobj.color_space().device_gray(),
        4 => xobj.color_space().device_cmyk(),
        _ => xobj.color_space().device_rgb(),
    };
    xobj.bits_per_component(8);
    // Word smooths only its JPEGs: every Flate picture in the fixture
    // references has /Interpolate false (118 against 7 DCT ones).
    if matches!(filter, Filter::DctDecode) {
        xobj.interpolate(true);
    }
    if let Some(mask_ref) = smask {
        xobj.s_mask(mask_ref);
    }
}

/// Embed a DeviceGray SMask image XObject from deflate-compressed pixel data.
/// Caller allocates `mask_ref`. `interpolate` is per-caller: the alpha-channel
/// mask leaves it off (interpolating it measurably lowers fidelity on case12).
fn write_gray_mask_xobject(
    pdf: &mut Pdf,
    mask_ref: Ref,
    compressed: &[u8],
    w: u32,
    h: u32,
    interpolate: bool,
) {
    canvas::capture_image(
        mask_ref,
        || Image {
            width: w,
            height: h,
            color_space: ImageColorSpace::Gray,
            bits_per_component: 8,
            filter: ImageFilter::Flate,
            data: compressed.to_vec(),
            soft_mask: None,
            interpolate,
        },
        None,
    );
    let mut mask = pdf.image_xobject(mask_ref, compressed);
    mask.filter(Filter::FlateDecode);
    mask.width(w as i32);
    mask.height(h as i32);
    mask.color_space().device_gray();
    mask.bits_per_component(8);
    if interpolate {
        mask.interpolate(true);
    }
}

/// Embed a 1×1 solid-color RGB image XObject masked by `mask`, a DeviceGray
/// SMask of `mask_w` × `mask_h` (both built here, mask first). Returns the
/// image's ref.
fn write_masked_color(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    color: [u8; 3],
    (mask, mask_w, mask_h): (&[u8], u32, u32),
) -> Ref {
    let mask_ref = alloc();
    let color_ref = alloc();
    let compressed_mask = crate::compression::zlib(mask, 6);
    write_gray_mask_xobject(pdf, mask_ref, &compressed_mask, mask_w, mask_h, true);
    canvas::capture_image(
        color_ref,
        || Image {
            width: 1,
            height: 1,
            color_space: ImageColorSpace::Rgb,
            bits_per_component: 8,
            filter: ImageFilter::None,
            data: color.to_vec(),
            soft_mask: None,
            interpolate: true,
        },
        Some(mask_ref),
    );
    let mut color_img = pdf.image_xobject(color_ref, &color);
    color_img.width(1);
    color_img.height(1);
    color_img.color_space().device_rgb();
    color_img.bits_per_component(8);
    color_img.interpolate(true);
    color_img.s_mask(mask_ref);
    color_ref
}

/// Matrix mapping the visible crop window of a unit-square image onto the unit square.
/// `src_rect` is (l, t, r, b) as fractions of the source. Image space is y-up, so the
/// bottom crop is the vertical offset.
fn crop_matrix([l, t, r, b]: [f32; 4]) -> [f32; 6] {
    let sx = 1.0 / (1.0 - l - r);
    let sy = 1.0 / (1.0 - t - b);
    [sx, 0.0, 0.0, sy, -l * sx, -b * sy]
}

/// A JPEG whose XObject (and soft-edge mask) refs are handed out at embed time
/// but whose pixels are written by `Embedder::finish_jpegs`: decoding, resizing
/// and re-encoding photos is most of a photo-heavy conversion (case59), and
/// queued they run on several cores.
struct JpegJob {
    key: ImageKey,
    cached: Option<Arc<EncodedPixels>>,
    img: EmbeddedImage,
    xobj_ref: Ref,
    /// The soft-edge mask's ref and radius per pixel of picture width.
    soft_edge: Option<(Ref, f32)>,
    target: Option<(u32, u32)>,
    /// Embed the stored bytes as they are (fast compression, nothing to change).
    keep_stored: bool,
}

/// A queued JPEG's pixel work, done off the writing thread: the stream to
/// embed (re-encoded, or `None` for the stored bytes), its size and channel
/// count, and the compressed soft-edge mask.
struct PreparedJpeg {
    reencoded: Option<Vec<u8>>,
    size: (u32, u32),
    components: u8,
    mask: Option<Vec<u8>>,
}

/// Decode -> resize / recolour -> re-encode, unless the job keeps the stored
/// bytes or the source does not decode.
fn prepare_jpeg(job: &JpegJob, fast: bool) -> PreparedJpeg {
    let img = &job.img;
    let reencoded = (!job.keep_stored)
        .then(|| reencode_jpeg(img, job.target, fast))
        .flatten();
    let (reencoded, size, components) = match reencoded {
        Some((bytes, size)) => (Some(bytes), size, 3),
        None => (
            None,
            (img.pixel_width, img.pixel_height),
            img.jpeg_components,
        ),
    };
    let mask = job.soft_edge.map(|(_, radius_per_px)| {
        let (w, h) = size;
        let mask = super::color::generate_soft_edge_mask(w, h, radius_per_px * w as f32);
        crate::compression::zlib(&mask, 6)
    });
    PreparedJpeg {
        reencoded,
        size,
        components,
        mask,
    }
}

fn reencode_jpeg(
    img: &EmbeddedImage,
    target: Option<(u32, u32)>,
    fast: bool,
) -> Option<(Vec<u8>, (u32, u32))> {
    let decoded = match img.jpeg_components {
        4 => image::DynamicImage::ImageRgb8(decode_cmyk_jpeg(&img.data, CmykUse::Picture)?),
        _ => image::load_from_memory_with_format(&img.data, image::ImageFormat::Jpeg).ok()?,
    };
    let resized = match target {
        Some(size) => resize(&decoded, size, fast),
        None => decoded,
    };
    let mut rgb = resized.into_rgb8();
    // ponytail: a JPEG's alphaModFix is not applied, nor its clrChange (its
    // pixels rarely hold one exact colour).
    apply_blip_colors(img, &mut rgb);
    let bytes = encode_jpeg(&rgb)?;
    log::debug!(
        "Re-encoded JPEG {}x{} -> {:?} ({} -> {} bytes)",
        img.pixel_width,
        img.pixel_height,
        rgb.dimensions(),
        img.data.len(),
        bytes.len()
    );
    Some((bytes, rgb.dimensions()))
}

/// `f` over `items`, results in order, with workers taking the next item as
/// they free up (photos differ in size); on the calling thread alone where
/// threads are unavailable (bare wasm).
// ponytail: at most 4 workers, as each holds a whole decoded photo (~50 MB for
// 5000×3500); a memory budget instead of a count if servers want more cores.
fn parallel_map<T: Sync, R: Send>(items: &[T], f: impl Fn(&T) -> R + Sync) -> Vec<R> {
    use std::sync::atomic::{AtomicUsize, Ordering};
    let workers = std::thread::available_parallelism()
        .map_or(1, |n| n.get())
        .min(4)
        .min(items.len());
    if workers <= 1 {
        return items.iter().map(f).collect();
    }
    let next = AtomicUsize::new(0);
    let work = || {
        let mut done = Vec::new();
        loop {
            let i = next.fetch_add(1, Ordering::Relaxed);
            let Some(item) = items.get(i) else {
                return done;
            };
            done.push((i, f(item)));
        }
    };
    let mut results: Vec<(usize, R)> = std::thread::scope(|scope| {
        // A refused thread (a container's process limit) leaves its share to
        // the workers that did start, the calling thread at least.
        let helpers: Vec<_> = (1..workers)
            .map_while(|_| std::thread::Builder::new().spawn_scoped(scope, work).ok())
            .collect();
        let mut results = work();
        for helper in helpers {
            results.extend(helper.join().expect("picture worker panicked"));
        }
        results
    });
    results.sort_unstable_by_key(|&(i, _)| i);
    results.into_iter().map(|(_, r)| r).collect()
}

/// The embedding pass: the document being written, the handles every XObject
/// needs, and the running registries that hand pictures and effects their names.
struct Embedder<'a, A: FnMut() -> Ref> {
    pdf: &'a mut Pdf,
    alloc: &'a mut A,
    fonts: &'a HashMap<String, FontEntry>,
    resample_above: Option<f32>,
    fast: bool,
    pictures: Option<&'a mut Pictures>,
    xobjects: ImageXObjects,
    effect_count: usize,
    jpeg_jobs: Vec<JpegJob>,
}

impl<A: FnMut() -> Ref> Embedder<'_, A> {
    /// Re-encode the queued JPEGs in parallel and write them in queue order.
    fn finish_jpegs(&mut self) {
        let jobs = std::mem::take(&mut self.jpeg_jobs);
        let fast = self.fast;
        for (job, prepared) in jobs.iter().zip(parallel_map(&jobs, |job| {
            job.cached.is_none().then(|| prepare_jpeg(job, fast))
        })) {
            let Some(prepared) = prepared else {
                let pixels = job.cached.as_ref().expect("cached JPEG");
                self.write_raster(job.xobj_ref, pixels, job.soft_edge.map(|(r, _)| r));
                continue;
            };
            let (w, h) = prepared.size;
            let mask_ref = job.soft_edge.map(|(mask_ref, _)| mask_ref);
            if let (Some(mask_ref), Some(mask)) = (mask_ref, &prepared.mask) {
                write_gray_mask_xobject(self.pdf, mask_ref, mask, w, h, true);
            }
            let data = prepared.reencoded.as_deref().unwrap_or(&job.img.data);
            let (filter, components) = (Filter::DctDecode, prepared.components);
            write_image_xobject(
                self.pdf,
                job.xobj_ref,
                data,
                filter,
                (w, h),
                components,
                mask_ref,
            );
            if let (Some(cache), Some(data)) = (&mut self.pictures, prepared.reencoded) {
                cache.remember(
                    &job.key,
                    EncodedPixels {
                        size: (w, h),
                        filter: Filter::DctDecode,
                        data,
                        mask: prepared.mask,
                    },
                );
            }
        }
    }

    fn write_raster(&mut self, r: Ref, pixels: &EncodedPixels, reserved: Option<Ref>) {
        let (w, h) = pixels.size;
        let mask = pixels.mask.as_ref().map(|bytes| {
            let id = reserved.unwrap_or_else(|| self.next_ref());
            write_gray_mask_xobject(self.pdf, id, bytes, w, h, reserved.is_some());
            id
        });
        let filter = pixels.filter;
        write_image_xobject(self.pdf, r, &pixels.data, filter, pixels.size, 3, mask);
    }

    fn next_ref(&mut self) -> Ref {
        (self.alloc)()
    }

    /// Register a written XObject under the next `Im{n}` page-resource name.
    fn register_xobject(&mut self, xobj_ref: Ref) -> String {
        let pdf_name = format!("Im{}", self.xobjects.named.len() + 1);
        self.xobjects.named.push((pdf_name.clone(), xobj_ref));
        pdf_name
    }

    fn register_effect(&mut self, xobj_ref: Ref) -> String {
        self.effect_count += 1;
        let name = format!("Sh{}", self.effect_count);
        self.xobjects.named.push((name.clone(), xobj_ref));
        name
    }

    /// Embed one image and return its XObject name. A cropped picture (`a:srcRect`) is
    /// wrapped in a Form XObject whose unit-square BBox clips the scaled and offset source,
    /// so every draw site keeps its plain `w 0 0 h x y cm /Im Do` and EMF forms nest as-is.
    fn embed(&mut self, img: &EmbeddedImage) -> String {
        let xobj_ref = self.embed_ref(img);
        self.register_xobject(xobj_ref)
    }

    /// `embed` without a page-resource name: the XObject's ref.
    fn embed_ref(&mut self, img: &EmbeddedImage) -> Ref {
        // The frame shows only the crop window, so the whole source is drawn at
        // frame / visible fraction; downscaling and soft-edge radii must see that extent.
        let display = match img.src_rect {
            Some([l, t, r, b]) => (
                img.display_width / (1.0 - l - r),
                img.display_height / (1.0 - t - b),
            ),
            None => (img.display_width, img.display_height),
        };
        let key = ImageKey::new(img, display, self.resample_above);
        // ponytail: the reflection re-decodes the uncropped source and the soft-edge mask
        // rings the source's edges; crop those too if a fixture ever combines them.
        let inner_ref = match self.xobjects.shared.get(&key) {
            Some(&r) => r,
            None => {
                let r = self.embed_image_xobject(img, display.0, &key);
                self.xobjects.shared.insert(key, r);
                r
            }
        };
        let Some(src_rect) = img.src_rect else {
            return inner_ref;
        };
        let mut content = Content::new();
        content.transform(crop_matrix(src_rect));
        content.x_object(Name(b"Src"));
        let form_ref = self.next_ref();
        canvas::capture_form(
            form_ref,
            [0.0, 0.0, 1.0, 1.0],
            content.take_recording(),
            &[("Src", inner_ref)],
        );
        let bytes = content.finish();
        let mut form = self.pdf.form_xobject(form_ref, &bytes);
        form.bbox(Rect::new(0.0, 0.0, 1.0, 1.0));
        form.resources().x_objects().pair(Name(b"Src"), inner_ref);
        drop(form);
        form_ref
    }

    /// Write the image (or EMF form) XObject, downscaled to `target`, and return its ref.
    /// `display_width` is the width in points the whole source is drawn at; it scales
    /// soft-edge radii.
    fn embed_image_xobject(
        &mut self,
        img: &EmbeddedImage,
        display_width: f32,
        key: &ImageKey,
    ) -> Ref {
        let target = key.target;
        let xobj_ref = self.next_ref();

        match img.format {
            ImageFormat::Jpeg => {
                // Decode -> resize / recolour -> re-encode as JPEG. Word always
                // re-encodes at the picture's own pixel size (a 1706×1279 photo
                // shrinks 1371 KB → 374 KB with no pixel loss), so take this path
                // even when no resize is needed; `target` only decides the size.
                // A decode failure falls through to embedding the original bytes,
                // and so does fast compression when nothing changes the pixels
                // or the size.
                // CMYK still decodes: the stored-bytes path writes no Decode
                // array for Adobe's inverted CMYK JPEGs.
                let keep_stored =
                    self.fast && target.is_none() && !img.recolored() && img.jpeg_components != 4;
                let soft_edge = img.soft_edge.as_ref();
                let job = JpegJob {
                    key: key.clone(),
                    cached: self.pictures.as_ref().and_then(|cache| cache.get(key)),
                    img: img.clone(),
                    xobj_ref,
                    soft_edge: soft_edge.map(|se| (self.next_ref(), se.radius / display_width)),
                    target,
                    keep_stored,
                };
                self.jpeg_jobs.push(job);
            }
            ImageFormat::Png | ImageFormat::Bmp => {
                if let Some(pixels) = self.pictures.as_ref().and_then(|cache| cache.get(key)) {
                    self.write_raster(xobj_ref, &pixels, None);
                    return xobj_ref;
                }
                let untouched = target.is_none()
                    && !img.recolored()
                    && img.alpha.is_none()
                    && img.clr_change.is_none()
                    && img.soft_edge.is_none();
                if let Some(p) = untouched.then(|| palette_png(&img.data)).flatten() {
                    // The palette goes in its own Flate stream, as in Word's
                    // files: inline it costs more than a small image saves.
                    let lookup_ref = self.next_ref();
                    let lookup = crate::compression::zlib(&p.palette, 6);
                    self.pdf
                        .stream(lookup_ref, &lookup)
                        .filter(Filter::FlateDecode);
                    let data = crate::compression::zlib(&p.rows, 6);
                    canvas::capture_image(
                        xobj_ref,
                        || Image {
                            width: p.width,
                            height: p.height,
                            color_space: ImageColorSpace::IndexedRgb {
                                palette: p.palette.clone(),
                            },
                            bits_per_component: p.bits,
                            filter: ImageFilter::Flate,
                            data: data.clone(),
                            soft_mask: None,
                            interpolate: false,
                        },
                        None,
                    );
                    let mut xobj = self.pdf.image_xobject(xobj_ref, &data);
                    xobj.filter(Filter::FlateDecode);
                    xobj.width(p.width as i32);
                    xobj.height(p.height as i32);
                    xobj.insert(Name(b"ColorSpace"))
                        .array()
                        .item(Name(b"Indexed"))
                        .item(Name(b"DeviceRGB"))
                        .item((p.palette.len() / 3) as i32 - 1)
                        .item(lookup_ref);
                    xobj.bits_per_component(p.bits as i32);
                    return xobj_ref;
                }
                let img_fmt = match img.format {
                    ImageFormat::Bmp => image::ImageFormat::Bmp,
                    _ => image::ImageFormat::Png,
                };
                let cursor = std::io::Cursor::new(img.data.as_slice());
                let reader =
                    image::ImageReader::with_format(std::io::BufReader::new(cursor), img_fmt);
                let decoded = match reader.decode() {
                    Ok(d) => d,
                    Err(_) => {
                        // Fallback: use png crate directly for PNGs the image
                        // crate's format-pinned reader can't decode
                        match decode_png_raw(&img.data) {
                            Some(img) => img,
                            None => {
                                log::warn!("PNG decode failed — writing 1x1 placeholder");
                                canvas::capture_image(
                                    xobj_ref,
                                    || Image {
                                        width: 1,
                                        height: 1,
                                        color_space: ImageColorSpace::Rgb,
                                        bits_per_component: 8,
                                        filter: ImageFilter::None,
                                        data: vec![255, 255, 255],
                                        soft_mask: None,
                                        interpolate: false,
                                    },
                                    None,
                                );
                                let mut xobj = self.pdf.image_xobject(xobj_ref, &[255, 255, 255]);
                                xobj.width(1);
                                xobj.height(1);
                                xobj.color_space().device_rgb();
                                xobj.bits_per_component(8);
                                return xobj_ref;
                            }
                        }
                    }
                };

                let bilevel = stored_one_bit(&img.data) && is_bilevel(&decoded);
                let decoded = match img.clr_change {
                    Some(change) => apply_clr_change(decoded, change),
                    None => decoded,
                };
                let decoded = if let Some((tw, th)) = target {
                    log::debug!(
                        "Downscaling PNG/BMP {}x{} -> {}x{}",
                        decoded.width(),
                        decoded.height(),
                        tw,
                        th
                    );
                    resize(&decoded, (tw, th), self.fast)
                } else {
                    decoded
                };

                let rgba: image::RgbaImage = decoded.to_rgba8();
                let (w, h) = (rgba.width(), rgba.height());
                let pixel_count = (w * h) as usize;

                // Single pass: split RGBA into RGB + alpha, detect transparency
                let mut rgb_data = Vec::with_capacity(pixel_count * 3);
                let mut alpha_data = Vec::with_capacity(pixel_count);
                let mut has_alpha = false;
                for p in rgba.pixels() {
                    rgb_data.push(p.0[0]);
                    rgb_data.push(p.0[1]);
                    rgb_data.push(p.0[2]);
                    let a = p.0[3];
                    alpha_data.push(a);
                    if a < 255 {
                        has_alpha = true;
                    }
                }
                apply_blip_colors(img, &mut rgb_data);
                if let Some(opacity) = img.alpha {
                    for a in &mut alpha_data {
                        *a = (*a as f32 * opacity).round() as u8;
                    }
                    has_alpha = true;
                }

                // Apply soft-edge mask: multiply with existing alpha or create new alpha
                if let Some(se) = img.soft_edge.as_ref() {
                    let radius_px = se.radius * w as f32 / display_width;
                    let se_mask = super::color::generate_soft_edge_mask(w, h, radius_px);
                    if has_alpha {
                        for (a, &se) in alpha_data.iter_mut().zip(se_mask.iter()) {
                            *a = ((*a as u16 * se as u16) / 255) as u8;
                        }
                    } else {
                        alpha_data = se_mask;
                        has_alpha = true;
                    }
                }

                // Word keeps a black-and-white source at 1 bit per sample (DeviceGray,
                // Flate, no Interpolate) even after downsampling: geneva_waste's logo
                // is 589 bytes in its export and was 3.7 KB here as an RGB JPEG.
                if bilevel && !has_alpha && !img.recolored() {
                    let packed = pack_bilevel(&rgb_data, w, h);
                    let data = crate::compression::zlib(&packed, 6);
                    canvas::capture_image(
                        xobj_ref,
                        || Image {
                            width: w,
                            height: h,
                            color_space: ImageColorSpace::Gray,
                            bits_per_component: 1,
                            filter: ImageFilter::Flate,
                            data: data.clone(),
                            soft_mask: None,
                            interpolate: false,
                        },
                        None,
                    );
                    let mut xobj = self.pdf.image_xobject(xobj_ref, &data);
                    xobj.filter(Filter::FlateDecode);
                    xobj.width(w as i32);
                    xobj.height(h as i32);
                    xobj.color_space().device_gray();
                    xobj.bits_per_component(1);
                    return xobj_ref;
                }

                let mask = has_alpha.then(|| crate::compression::zlib(&alpha_data, 6));
                let rgb = image::RgbImage::from_raw(w, h, rgb_data)
                    .expect("RGB data size matches dimensions");
                let jpeg = if self.fast { None } else { encode_jpeg(&rgb) };
                let (filter, data) = encode_rgb(rgb.as_raw(), jpeg);
                let pixels = EncodedPixels {
                    size: (w, h),
                    filter,
                    data,
                    mask,
                };
                // Alpha mask: no interpolate (matches Word's output on case12).
                self.write_raster(xobj_ref, &pixels, None);
                if let Some(cache) = &mut self.pictures {
                    cache.remember(key, pixels);
                }
            }
            ImageFormat::Emf | ImageFormat::Svg => {
                // Translate EMF records (or SVG elements) into a PDF Form XObject.
                // The xobj_ref we already allocated is unused — the translator
                // allocates its own — so map the slot to the Form XObject ref instead.
                let form_ref = if img.format == ImageFormat::Emf {
                    super::emf::emf_to_form_xobject(
                        &img.data, self.pdf, self.alloc, self.fonts, img.lum,
                    )
                } else {
                    super::svg::svg_to_form_xobject(&img.data, self.pdf, self.alloc)
                };
                if let Some(form_ref) = form_ref {
                    return form_ref;
                }
                // Conversion failed — register the wasted ref so it still maps to
                // something (an empty form XObject) and the page content stream
                // referencing it won't crash.
                canvas::capture_form(xobj_ref, [0.0, 0.0, 1.0, 1.0], Vec::new(), &[]);
                let mut empty = self.pdf.form_xobject(xobj_ref, b"");
                empty.bbox(pdf_writer::Rect::new(0.0, 0.0, 1.0, 1.0));
                drop(empty);
            }
        }

        xobj_ref
    }

    /// Embed a shadow as a 1x1 solid-color Image XObject whose SMask is a
    /// full-resolution Gaussian-blur grayscale mask. Returns the XObject name.
    fn embed_shadow(
        &mut self,
        shadow: &ImageShadow,
        display_width: f32,
        display_height: f32,
    ) -> String {
        let (mask, w, h) = super::color::generate_shadow_mask(
            display_width,
            display_height,
            shadow.blur_radius,
            shadow.alpha,
        );
        self.embed_masked_color(shadow.color, (&mask, w, h))
    }

    /// `color` through `mask` (see `write_masked_color`), registered as an effect.
    fn embed_masked_color(&mut self, color: [u8; 3], mask: (&[u8], u32, u32)) -> String {
        let image_ref = write_masked_color(self.pdf, self.alloc, color, mask);
        self.register_effect(image_ref)
    }

    /// Embed a shape's `a:glow` as a 1x1 colour image masked by its blurred
    /// outline (see `generate_glow_mask`), drawn over the box grown by the
    /// glow's radius. Returns the XObject name.
    fn embed_shape_glow(
        &mut self,
        shape: &crate::model::ShapeGeometry,
        width: f32,
        height: f32,
        glow: &crate::model::ImageGlow,
    ) -> String {
        let outline = super::shape_path::shape_polygons(shape, width, height);
        let (mask, w, h) =
            super::color::generate_glow_mask(&outline, width, height, glow.radius, glow.alpha);
        self.embed_masked_color(glow.color, (&mask, w, h))
    }

    /// Embed a reflection: re-embed the image data with a vertical gradient SMask.
    /// Returns the XObject name, or None if the image can't be re-embedded.
    fn embed_reflection(
        &mut self,
        img: &EmbeddedImage,
        refl: &crate::model::ImageReflection,
    ) -> Option<String> {
        // Generate vertical gradient mask: 1 pixel wide, image pixel height tall.
        // The rendering flips the image vertically, so image row 0 (top of original)
        // becomes the bottom of the reflection (far from image), and the last row
        // (bottom of original) becomes the top of the reflection (near image).
        // Only the bottom `end_pos` fraction of the image rows are visible; the rest
        // are transparent. Within the visible band, alpha goes from endA at the cutoff
        // edge to stA at the last row (which appears nearest the original image).
        let grad_h = img.pixel_height.max(1);
        let visible_start = ((1.0 - refl.end_pos) * grad_h as f32).round() as u32;
        let visible_span = (grad_h - visible_start).max(1);
        let mut grad_data = Vec::with_capacity(grad_h as usize);
        for y in 0..grad_h {
            if y < visible_start {
                grad_data.push(0);
            } else {
                let t = (y - visible_start) as f32 / (visible_span - 1).max(1) as f32;
                // t=0 at cutoff edge (far from image after flip) → endA
                // t=1 at last row (near image after flip) → stA
                let a = refl.end_alpha * (1.0 - t) + refl.start_alpha * t;
                grad_data.push((a * 255.0).round().min(255.0) as u8);
            }
        }
        let compressed_grad = crate::compression::zlib(&grad_data, 6);
        let grad_ref = self.next_ref();
        write_gray_mask_xobject(self.pdf, grad_ref, &compressed_grad, 1, grad_h, true);

        // Re-embed the same image data as a new XObject with the gradient as SMask.
        let refl_ref = self.next_ref();
        let rgb = match img.format {
            // ponytail: decoded at full size on the writer thread, outside the
            // resampled JpegJob queue; move it there if a fixture ever has a
            // CMYK reflection.
            ImageFormat::Jpeg if img.jpeg_components == 4 => {
                decode_cmyk_jpeg(&img.data, CmykUse::Effect)?
            }
            ImageFormat::Jpeg => {
                write_image_xobject(
                    self.pdf,
                    refl_ref,
                    &img.data,
                    Filter::DctDecode,
                    (img.pixel_width, img.pixel_height),
                    img.jpeg_components,
                    Some(grad_ref),
                );
                return Some(self.register_effect(refl_ref));
            }
            ImageFormat::Emf | ImageFormat::Svg => return None,
            ImageFormat::Png | ImageFormat::Bmp => {
                // Decode and re-encode as RGB (strip any existing alpha — the gradient replaces it)
                let img_fmt = match img.format {
                    ImageFormat::Bmp => image::ImageFormat::Bmp,
                    _ => image::ImageFormat::Png,
                };
                let cursor = std::io::Cursor::new(img.data.as_slice());
                let reader =
                    image::ImageReader::with_format(std::io::BufReader::new(cursor), img_fmt);
                reader.decode().ok()?.to_rgb8()
            }
        };
        let (data, filter) = match encode_jpeg(&rgb) {
            Some(jpeg) => (jpeg, Filter::DctDecode),
            None => (
                crate::compression::zlib(rgb.as_raw(), 6),
                Filter::FlateDecode,
            ),
        };
        write_image_xobject(
            self.pdf,
            refl_ref,
            &data,
            filter,
            rgb.dimensions(),
            3,
            Some(grad_ref),
        );

        Some(self.register_effect(refl_ref))
    }

    /// Build all effect XObjects for one image (shadow, glow, etc.).
    fn embed_effects(&mut self, img: &EmbeddedImage) -> EffectXObjs {
        let mut fx = EffectXObjs::default();
        if let Some(shadow) = img.shadow.as_ref()
            && shadow.blur_radius > 0.0
        {
            fx.shadow = Some(self.embed_shadow(shadow, img.display_width, img.display_height));
        }
        if let Some(glow) = img.glow.as_ref() {
            let shape = img.clip_geometry.clone().unwrap_or_default();
            fx.glow =
                Some(self.embed_shape_glow(&shape, img.display_width, img.display_height, glow));
        }
        if let Some(inner) = img.inner_shadow.as_ref() {
            let (mask, w, h) = super::color::generate_inner_shadow_mask(
                img.display_width,
                img.display_height,
                inner.blur_radius,
                inner.alpha,
            );
            fx.inner_shadow = Some(self.embed_masked_color(inner.color, (&mask, w, h)));
        }
        if let Some(refl) = img.reflection.as_ref() {
            fx.reflection = self.embed_reflection(img, refl);
        }
        fx
    }

    /// The picture and, when it has any, its effect XObjects.
    fn embed_with_effects(&mut self, img: &EmbeddedImage) -> (String, Option<EffectXObjs>) {
        let name = self.embed(img);
        let fx = self.embed_effects(img);
        (name, fx.has_any().then_some(fx))
    }

    /// Embed a picture once per drawing (see `EmbeddedImage::id`).
    fn embed_keyed(&mut self, img: &EmbeddedImage, names: &mut HashMap<usize, String>) {
        names.entry(img.id).or_insert_with(|| self.embed(img));
    }

    /// `embed_keyed` for a table-cell picture, with its effects.
    fn embed_table_image(
        &mut self,
        img: &EmbeddedImage,
        names: &mut HashMap<usize, String>,
        effect_names: &mut HashMap<usize, EffectXObjs>,
    ) {
        if let std::collections::hash_map::Entry::Vacant(e) = names.entry(img.id) {
            let (name, fx) = self.embed_with_effects(img);
            e.insert(name);
            if let Some(fx) = fx {
                effect_names.insert(img.id, fx);
            }
        }
    }

    fn embed_textbox_images(
        &mut self,
        tb: &Textbox,
        names: &mut HashMap<usize, String>,
        effect_names: &mut HashMap<usize, EffectXObjs>,
    ) {
        if let Some(img) = &tb.picture_fill {
            self.embed_keyed(img, names);
        }
        let mut stack: Vec<&[Paragraph]> = vec![tb.content()];
        while let Some(paras) = stack.pop() {
            for para in paras {
                if let Some(img) = &para.image {
                    self.embed_table_image(img, names, effect_names);
                }
                for run in &para.runs {
                    if let Some(img) = &run.inline_image {
                        self.embed_table_image(img, names, effect_names);
                    }
                }
                for fi in &para.floating_images {
                    self.embed_keyed(&fi.image, names);
                }
                for nested in &para.textboxes {
                    if let Some(img) = &nested.picture_fill {
                        self.embed_keyed(img, names);
                    }
                    stack.push(&nested.paragraphs);
                }
            }
        }
    }
}

pub(super) fn embed_all_images(
    doc: &Document,
    pdf: &mut Pdf,
    alloc: &mut impl FnMut() -> Ref,
    fonts: &HashMap<String, FontEntry>,
    resample: bool,
    fast: bool,
    pictures: Option<&mut Pictures>,
) -> EmbeddedImages {
    let threshold = if fast {
        FAST_DOWNSAMPLE_DPI_THRESHOLD
    } else {
        DOWNSAMPLE_DPI_THRESHOLD
    };
    let mut em = Embedder {
        pdf,
        alloc,
        fonts,
        resample_above: resample.then_some(threshold),
        fast,
        pictures,
        xobjects: ImageXObjects::default(),
        effect_count: 0,
        jpeg_jobs: Vec::new(),
    };
    let mut image_pdf_names: HashMap<usize, String> = HashMap::new();
    let mut inline_image_pdf_names: HashMap<(usize, usize), String> = HashMap::new();
    let mut floating_image_pdf_names: HashMap<(usize, usize), String> = HashMap::new();
    let mut effect_names: HashMap<usize, EffectXObjs> = HashMap::new();
    let mut effect_floating_names: HashMap<(usize, usize), EffectXObjs> = HashMap::new();
    let mut effect_inline_names: HashMap<(usize, usize), EffectXObjs> = HashMap::new();

    {
        let mut global_block_idx = 0usize;
        for section in &doc.sections {
            for block in &section.blocks {
                if let Block::Paragraph(para) = block {
                    if let Some(img) = &para.image {
                        let (name, fx) = em.embed_with_effects(img);
                        image_pdf_names.insert(global_block_idx, name);
                        if let Some(fx) = fx {
                            effect_names.insert(global_block_idx, fx);
                        }
                    }
                    for (run_idx, run) in para.runs.iter().enumerate() {
                        if let Some(img) = &run.inline_image {
                            let (name, fx) = em.embed_with_effects(img);
                            inline_image_pdf_names.insert((global_block_idx, run_idx), name);
                            if let Some(fx) = fx {
                                effect_inline_names.insert((global_block_idx, run_idx), fx);
                            }
                        }
                    }
                    for (fi_idx, fi) in para.floating_images.iter().enumerate() {
                        let (name, fx) = em.embed_with_effects(&fi.image);
                        floating_image_pdf_names.insert((global_block_idx, fi_idx), name);
                        if let Some(fx) = fx {
                            effect_floating_names.insert((global_block_idx, fi_idx), fx);
                        }
                    }
                }
                global_block_idx += 1;
            }
        }
    }

    let mut hf_image_names: HashMap<(usize, u8, usize), String> = HashMap::new();
    let mut hf_inline_image_names: HashMap<(usize, u8, usize, usize), String> = HashMap::new();
    let mut hf_floating_image_names: HashMap<(usize, u8, usize, usize), String> = HashMap::new();
    let mut effect_hf_names: HashMap<(usize, u8, usize), EffectXObjs> = HashMap::new();
    // ponytail: the effects of header/footer inline and floating pictures are
    // embedded (keeping the XObject numbering) but never drawn.
    {
        for (si, section) in doc.sections.iter().enumerate() {
            for (hf_type, hf) in section_hfs(&section.properties).into_iter().enumerate() {
                if let Some(hf) = hf {
                    let hf_type = hf_type as u8;
                    let mut pi = 0usize;
                    for block in &hf.blocks {
                        if let Block::Paragraph(para) = block {
                            if let Some(img) = &para.image {
                                let (name, fx) = em.embed_with_effects(img);
                                hf_image_names.insert((si, hf_type, pi), name);
                                if let Some(fx) = fx {
                                    effect_hf_names.insert((si, hf_type, pi), fx);
                                }
                            }
                            for (ri, run) in para.runs.iter().enumerate() {
                                if let Some(img) = &run.inline_image {
                                    let (name, _) = em.embed_with_effects(img);
                                    hf_inline_image_names.insert((si, hf_type, pi, ri), name);
                                }
                            }
                            for (fi, floating) in para.floating_images.iter().enumerate() {
                                let (name, _) = em.embed_with_effects(&floating.image);
                                hf_floating_image_names.insert((si, hf_type, pi, fi), name);
                            }
                            pi += 1;
                        }
                    }
                }
            }
        }
    }

    let mut all_textboxes: Vec<&Textbox> = Vec::new();
    for section in &doc.sections {
        for block in &section.blocks {
            push_block_textboxes(block, &mut all_textboxes);
        }
        for hf in section_hfs(&section.properties).into_iter().flatten() {
            for block in &hf.blocks {
                push_block_textboxes(block, &mut all_textboxes);
            }
        }
    }

    let mut table_cell_image_names: HashMap<usize, String> = HashMap::new();
    let mut effect_table_names: HashMap<usize, EffectXObjs> = HashMap::new();
    {
        let mut tables: Vec<&Table> = Vec::new();
        for section in &doc.sections {
            for block in &section.blocks {
                if let Block::Table(table) = block {
                    tables.push(table);
                }
            }
            for hf in section_hfs(&section.properties).into_iter().flatten() {
                for block in &hf.blocks {
                    if let Block::Table(table) = block {
                        tables.push(table);
                    }
                }
            }
        }
        tables.extend(
            all_textboxes
                .iter()
                .flat_map(|tb| tb.content_tables())
                .map(|(_, t)| t),
        );
        for para in tables.into_iter().flat_map(|t| t.all_paragraphs()) {
            for img in para
                .image
                .iter()
                .chain(para.runs.iter().filter_map(|run| run.inline_image.as_ref()))
                .chain(para.floating_images.iter().map(|fi| &fi.image))
            {
                em.embed_table_image(img, &mut table_cell_image_names, &mut effect_table_names);
            }
        }
    }

    let mut textbox_image_names: HashMap<usize, String> = HashMap::new();
    let mut effect_textbox_names: HashMap<usize, EffectXObjs> = HashMap::new();
    for &tb in &all_textboxes {
        em.embed_textbox_images(tb, &mut textbox_image_names, &mut effect_textbox_names);
    }

    let mut smartart_image_names: HashMap<usize, String> = HashMap::new();
    for section in &doc.sections {
        for block in &section.blocks {
            if let Block::Paragraph(para) = block {
                for diagram in para.smartart.iter().chain(&para.floating_smartart) {
                    for shape in &diagram.shapes {
                        if let Some(ref img) = shape.image_fill {
                            em.embed_keyed(img, &mut smartart_image_names);
                        }
                    }
                }
            }
        }
    }

    for (i, img) in doc.picture_bullets.iter().enumerate() {
        if let Some(img) = img {
            // Under the name the label draws by, not an `Im{n}`.
            let xobj_ref = em.embed_ref(img);
            let name = super::list_label::picture_bullet_name(i);
            em.xobjects.named.push((name, xobj_ref));
        }
    }

    em.finish_jpegs();

    EmbeddedImages {
        image_pdf_names,
        inline_image_pdf_names,
        floating_image_pdf_names,
        image_xobjects: em.xobjects.named,
        hf_image_names,
        hf_inline_image_names,
        hf_floating_image_names,
        table_cell_image_names,
        textbox_image_names,
        smartart_image_names,
        effect_names,
        effect_floating_names,
        effect_inline_names,
        effect_hf_names,
        effect_table_names,
        effect_textbox_names,
    }
}

/// An effect raster written as an RGB image with its alpha as soft mask.
fn write_shape_raster(pdf: &mut Pdf, alloc: &mut dyn FnMut() -> Ref, raster: &Raster) -> Ref {
    let mask_ref = alloc();
    let image_ref = alloc();
    write_gray_mask_xobject(
        pdf,
        mask_ref,
        &crate::compression::zlib(&raster.alpha, 6),
        raster.w,
        raster.h,
        true,
    );
    write_image_xobject(
        pdf,
        image_ref,
        &crate::compression::zlib(&raster.rgb, 6),
        Filter::FlateDecode,
        (raster.w, raster.h),
        3,
        Some(mask_ref),
    );
    image_ref
}

/// Text boxes' effect rasters (glow, soft-edged shape, reflection), made
/// where a box is drawn: its size is only final at layout (`a:spAutoFit`
/// heights) and a reflection mirrors its text, which only layout places.
/// `write` embeds them once the pages are laid out; each is made once per key.
#[derive(Default)]
pub(super) struct ShapeRasters {
    names: HashMap<RasterKey, (String, f32)>,
    pending: Vec<(String, PendingRaster)>,
}

enum PendingRaster {
    /// A colour through a gray mask of `w` × `h` (`write_masked_color`).
    Masked {
        color: [u8; 3],
        mask: Vec<u8>,
        w: u32,
        h: u32,
    },
    Rgba(Raster),
}

/// What each raster is made from, floats as bits.
#[derive(Hash, PartialEq, Eq)]
enum RasterKey {
    Glow {
        outline: u64,
        size: [u32; 2],
        glow: GlowKey,
    },
    SoftShape(LookKey),
    Shadow {
        outline: u64,
        size: [u32; 2],
        /// grow, blurRad, alpha.
        look: [u32; 3],
        color: [u8; 3],
    },
    Reflection {
        look: LookKey,
        text: u64,
        glow: Option<GlowKey>,
        /// stA, endA, endPos and blurRad.
        fade: [u32; 4],
    },
}

#[derive(Hash, PartialEq, Eq)]
struct GlowKey {
    radius: u32,
    alpha: u32,
    color: [u8; 3],
}

impl GlowKey {
    fn new(glow: &ImageGlow) -> Self {
        GlowKey {
            radius: glow.radius.to_bits(),
            alpha: glow.alpha.to_bits(),
            color: glow.color,
        }
    }
}

/// A `ShapeLook`, floats as bits.
#[derive(Hash, PartialEq, Eq)]
struct LookKey {
    outline: u64,
    size: [u32; 2],
    fill: Option<[u8; 3]>,
    line: Option<([u8; 3], u32)>,
    soft_edge: Option<u32>,
}

impl LookKey {
    fn new(look: &ShapeLook) -> Self {
        LookKey {
            outline: polygons_hash(&look.outline),
            size: [look.width.to_bits(), look.height.to_bits()],
            fill: look.fill,
            line: look.line.map(|(color, w)| (color, w.to_bits())),
            soft_edge: look.soft_edge.map(f32::to_bits),
        }
    }
}

impl ShapeRasters {
    /// `tb`'s glow around its `width` × `height` box: the XObject name and the
    /// margin around the box, the glow's radius.
    pub(super) fn glow(
        &mut self,
        tb: &Textbox,
        (width, height): (f32, f32),
        glow: &ImageGlow,
    ) -> (String, f32) {
        let outline = super::shape_path::shape_polygons(&tb.shape_type, width, height);
        let key = RasterKey::Glow {
            outline: polygons_hash(&outline),
            size: [width.to_bits(), height.to_bits()],
            glow: GlowKey::new(glow),
        };
        self.get_or_make(key, || {
            let (mask, w, h) =
                super::color::generate_glow_mask(&outline, width, height, glow.radius, glow.alpha);
            let color = glow.color;
            (PendingRaster::Masked { color, mask, w, h }, glow.radius)
        })
    }

    /// `tb`'s outer shadow under its `width` × `height` box, before the
    /// shadow's offset: the XObject name and the margin around the box.
    pub(super) fn shadow(
        &mut self,
        tb: &Textbox,
        (width, height): (f32, f32),
        shadow: &ImageShadow,
    ) -> (String, f32) {
        let outline = super::shape_path::shape_polygons(&tb.shape_type, width, height);
        let grow = if tb.stroke_color.is_some() {
            tb.stroke_width / 2.0
        } else {
            0.0
        };
        let key = RasterKey::Shadow {
            outline: polygons_hash(&outline),
            size: [width.to_bits(), height.to_bits()],
            look: [grow, shadow.blur_radius, shadow.alpha].map(f32::to_bits),
            color: shadow.color,
        };
        self.get_or_make(key, || {
            let (mask, w, h, pad) = super::color::generate_shape_shadow_mask(
                &outline,
                (width, height),
                grow,
                shadow.blur_radius,
                shadow.alpha,
            );
            let color = shadow.color;
            (PendingRaster::Masked { color, mask, w, h }, pad)
        })
    }

    /// `tb` drawn at `size` with its soft edge (`generate_soft_shape`): the
    /// XObject name and the margin around the box; None when its fill or
    /// outline is one the raster cannot draw.
    pub(super) fn soft_shape(&mut self, tb: &Textbox, size: (f32, f32)) -> Option<(String, f32)> {
        let look = shape_look(tb, size)?;
        let key = RasterKey::SoftShape(LookKey::new(&look));
        Some(self.get_or_make(key, || {
            let raster = super::color::generate_soft_shape(&look);
            let pad = raster.pad;
            (PendingRaster::Rgba(raster), pad)
        }))
    }

    /// `tb`'s reflection drawn at `size` with `text`: the XObject name and the
    /// margin `generate_shape_reflection` reports; None when the shape's fill
    /// or outline is one the raster cannot draw.
    pub(super) fn reflection(
        &mut self,
        tb: &Textbox,
        size: (f32, f32),
        refl: &ImageReflection,
        text: &ShapeText,
    ) -> Option<(String, f32)> {
        let look = shape_look(tb, size).filter(|look| look.fill.is_some())?;
        let key = RasterKey::Reflection {
            look: LookKey::new(&look),
            text: text_hash(text),
            glow: tb.glow.as_ref().map(GlowKey::new),
            fade: [
                refl.start_alpha,
                refl.end_alpha,
                refl.end_pos,
                refl.blur_radius,
            ]
            .map(f32::to_bits),
        };
        Some(self.get_or_make(key, || {
            let raster =
                super::color::generate_shape_reflection(&look, text, tb.glow.as_ref(), refl);
            let pad = raster.pad;
            (PendingRaster::Rgba(raster), pad)
        }))
    }

    fn get_or_make(
        &mut self,
        key: RasterKey,
        make: impl FnOnce() -> (PendingRaster, f32),
    ) -> (String, f32) {
        if let Some(found) = self.names.get(&key) {
            return found.clone();
        }
        let (raster, pad) = make();
        let name = format!("Sr{}", self.pending.len() + 1);
        self.pending.push((name.clone(), raster));
        self.names.insert(key, (name.clone(), pad));
        (name, pad)
    }

    /// Embeds the rasters, in the order they were first drawn, and adds them
    /// to the page resources `named`.
    pub(super) fn write(
        self,
        pdf: &mut Pdf,
        alloc: &mut dyn FnMut() -> Ref,
        named: &mut Vec<(String, Ref)>,
    ) {
        for (name, raster) in self.pending {
            let image_ref = match raster {
                PendingRaster::Masked { color, mask, w, h } => {
                    write_masked_color(pdf, alloc, color, (&mask, w, h))
                }
                PendingRaster::Rgba(raster) => write_shape_raster(pdf, alloc, &raster),
            };
            named.push((name, image_ref));
        }
    }
}

fn hash_polygons(polygons: &[Vec<(f32, f32)>], hasher: &mut impl Hasher) {
    for poly in polygons {
        poly.len().hash(hasher);
        for &(x, y) in poly {
            (x.to_bits(), y.to_bits()).hash(hasher);
        }
    }
}

fn polygons_hash(polygons: &[Vec<(f32, f32)>]) -> u64 {
    let mut hasher = DefaultHasher::new();
    hash_polygons(polygons, &mut hasher);
    hasher.finish()
}

/// A hash of what text a raster paints.
fn text_hash(text: &ShapeText) -> u64 {
    let mut hasher = DefaultHasher::new();
    let bits = |v: f32| v.to_bits();
    text.clip.map(|c| c.map(bits)).hash(&mut hasher);
    for layer in &text.layers {
        (layer.color, bits(layer.alpha), bits(layer.grow)).hash(&mut hasher);
        hash_polygons(&layer.polygons, &mut hasher);
    }
    hasher.finish()
}

/// A box drawn at `width` × `height` as an effect raster draws it, or None
/// for gradient and picture fills and dashed outlines, which only the vector
/// path draws.
fn shape_look(tb: &Textbox, (width, height): (f32, f32)) -> Option<ShapeLook> {
    let fill = match &tb.fill {
        None => None,
        Some(crate::model::ShapeFill::Solid(color)) => Some(*color),
        Some(_) => return None,
    };
    if tb.picture_fill.is_some()
        || !tb.stroke_dash.is_empty()
        // A compound outline's parallel lines are drawn only as vectors.
        || tb.stroke_compound != crate::model::CompoundLine::Single
    {
        return None;
    }
    let line = tb
        .stroke_color
        .filter(|_| tb.stroke_width > 0.0)
        .map(|color| (color, tb.stroke_width));
    Some(ShapeLook {
        outline: super::shape_path::shape_polygons(&tb.shape_type, width, height),
        width,
        height,
        fill,
        line,
        soft_edge: tb.soft_edge.as_ref().map(|se| se.radius),
    })
}

/// A section's header and footer parts, in the order the `hf_type` keys number them.
fn section_hfs(sp: &SectionProperties) -> [Option<&HeaderFooter>; 6] {
    [
        sp.header_default.as_ref(),
        sp.header_first.as_ref(),
        sp.footer_default.as_ref(),
        sp.footer_first.as_ref(),
        sp.header_even.as_ref(),
        sp.footer_even.as_ref(),
    ]
}

fn push_block_textboxes<'a>(block: &'a Block, out: &mut Vec<&'a Textbox>) {
    match block {
        Block::Paragraph(para) => {
            for tb in &para.textboxes {
                push_textbox(tb, out);
            }
        }
        Block::Table(table) => {
            for tb in table.all_paragraphs().flat_map(|p| &p.textboxes) {
                push_textbox(tb, out);
            }
        }
    }
}

/// The box and the boxes in the cells of its tables, at any depth.
fn push_textbox<'a>(tb: &'a Textbox, out: &mut Vec<&'a Textbox>) {
    out.push(tb);
    for para in tb.table_paragraphs() {
        for nested in &para.textboxes {
            push_textbox(nested, out);
        }
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn bounded_flate_matches_full_encoding_around_the_jpeg_cutoff() {
        use super::{Filter, encode_rgb, word_prefers_jpeg};

        let mut seed = 42u32;
        let noise: Vec<u8> = (0..256 * 1024)
            .map(|_| {
                seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
                (seed >> 24) as u8
            })
            .collect();
        for rgb in [&noise[..63], &noise[..], &[42u8; 65536][..]] {
            let full = crate::compression::zlib(rgb, 6);
            let cutoff = (full.len() * 32 / 100).saturating_sub(1000);
            for len in [64, cutoff.saturating_sub(1), cutoff, cutoff + 1] {
                let jpeg = vec![1; len];
                let (filter, bytes) = encode_rgb(rgb, Some(jpeg.clone()));
                if word_prefers_jpeg(len, full.len()) {
                    assert!(matches!(filter, Filter::DctDecode));
                    assert_eq!(bytes, jpeg);
                } else {
                    assert!(matches!(filter, Filter::FlateDecode));
                    assert_eq!(bytes, full);
                }
            }
            let (filter, bytes) = encode_rgb(rgb, None);
            assert!(matches!(filter, Filter::FlateDecode));
            assert_eq!(bytes, full);
        }
    }

    #[test]
    fn word_prefers_jpeg_only_for_large_savings() {
        // Byte counts from the 2026-12-12 re-save probe, with Word's choice.
        assert!(
            !super::word_prefers_jpeg(20983, 41588),
            "logo at half the size stays Flate"
        );
        assert!(
            !super::word_prefers_jpeg(6035, 20949),
            "128 px photo crop stays Flate"
        );
        assert!(
            super::word_prefers_jpeg(9632, 36062),
            "160 px photo crop is JPEG"
        );
    }

    use super::{
        apply_lum, crop_matrix, decode_png_raw, is_bilevel, pack_bilevel, palette_png,
        parallel_map, resize, simd_lanczos, stored_one_bit,
    };

    #[test]
    fn parallel_map_keeps_order() {
        let items: Vec<u32> = (0..37).collect();
        let squares = parallel_map(&items, |x| x * x);
        assert_eq!(squares, items.iter().map(|x| x * x).collect::<Vec<_>>());
    }

    #[test]
    fn a_colour_change_takes_only_the_exact_source_colour() {
        let src = image::RgbImage::from_fn(3, 1, |x, _| match x {
            0 => image::Rgb([255, 255, 255]),
            1 => image::Rgb([252, 252, 252]),
            _ => image::Rgb([17, 17, 17]),
        });
        let change = crate::model::ClrChange {
            from: [255; 4],
            to: [255, 255, 255, 0],
            use_alpha: true,
        };
        let keyed =
            super::apply_clr_change(image::DynamicImage::ImageRgb8(src), change).into_rgba8();
        let alphas: Vec<u8> = keyed.pixels().map(|p| p.0[3]).collect();
        assert_eq!(alphas, [0, 255, 255]);
        // With useA a pixel that is already translucent is another colour.
        let translucent = image::RgbaImage::from_pixel(1, 1, image::Rgba([255, 255, 255, 128]));
        let translucent = image::DynamicImage::ImageRgba8(translucent);
        let kept = super::apply_clr_change(translucent.clone(), change).into_rgba8();
        assert_eq!(kept.get_pixel(0, 0).0[3], 128);
        let any_alpha = crate::model::ClrChange {
            use_alpha: false,
            ..change
        };
        let gone = super::apply_clr_change(translucent, any_alpha).into_rgba8();
        assert_eq!(gone.get_pixel(0, 0).0[3], 0);
    }

    #[test]
    fn transparent_pixels_do_not_tint_a_downscaled_picture() {
        // A 1-px red line every 10 px on transparent white, shrunk 10×.
        let src = image::RgbaImage::from_fn(100, 100, |x, _| {
            if x % 10 == 5 {
                image::Rgba([227, 6, 19, 255])
            } else {
                image::Rgba([255, 255, 255, 0])
            }
        });
        let small = resize(&image::DynamicImage::ImageRgba8(src), (10, 10), false).into_rgba8();
        let p = small.get_pixel(5, 5).0;
        assert!(p[3] > 0 && p[3] < 128, "{p:?}");
        assert!(p[1] < 30 && p[2] < 40, "{p:?}");
    }

    #[test]
    fn simd_lanczos_matches_image_crate() {
        let src = image::RgbImage::from_fn(601, 413, |x, y| {
            // Gradients plus hard-edged 50-px blocks, the content of real pictures.
            let block = if (x / 50 + y / 50) % 2 == 0 { 255 } else { 0 };
            image::Rgb([(x * 255 / 600) as u8, (y * 255 / 412) as u8, block])
        });
        let src = image::DynamicImage::ImageRgb8(src);
        for size in [(211, 224), (600, 412)] {
            let ours = simd_lanczos(&src, size).unwrap().into_rgb8();
            let reference = src
                .resize_exact(size.0, size.1, image::imageops::FilterType::Lanczos3)
                .into_rgb8();
            // Gradients agree to the level; at hard edges a few samples differ
            // by up to 18 levels, so the edges are held to the mean: 0.02 here, against 0.23 for
            // Catmull-Rom, the nearest other filter.
            let diffs: Vec<u8> = ours
                .as_raw()
                .iter()
                .zip(reference.as_raw())
                .map(|(a, b)| a.abs_diff(*b))
                .collect();
            let gradient_max = diffs.chunks(3).map(|px| px[0].max(px[1])).max().unwrap();
            let mean = diffs.iter().map(|&d| d as f64).sum::<f64>() / diffs.len() as f64;
            assert!(
                gradient_max <= 1,
                "{size:?}: gradient difference {gradient_max}"
            );
            assert!(mean < 0.1, "{size:?}: mean difference {mean}");
        }
    }

    #[test]
    fn mixed_cell_paragraph_pictures_are_embedded_in_all_table_stories() {
        let inputs: [&[u8]; 5] = [
            include_bytes!("../../tests/fixtures/cases/cell-inline-body/input.docx"),
            include_bytes!("../../tests/fixtures/cases/cell-inline-header/input.docx"),
            include_bytes!("../../tests/fixtures/cases/cell-inline-nested/input.docx"),
            include_bytes!("../../tests/fixtures/cases/cell-inline-tabbed/input.docx"),
            include_bytes!("../../tests/fixtures/cases/cell-inline-exact/input.docx"),
        ];
        for input in inputs {
            let doc = crate::docx::parse_bytes(input, crate::RevisionView::Final).unwrap();
            let mut pdf = pdf_writer::Pdf::new();
            let mut next = 1;
            let images = super::embed_all_images(
                &doc,
                &mut pdf,
                &mut || {
                    let reference = pdf_writer::Ref::new(next);
                    next += 1;
                    reference
                },
                &std::collections::HashMap::new(),
                true,
                false,
                None,
            );
            assert_eq!(images.table_cell_image_names.len(), 1);
            assert_eq!(images.image_xobjects.len(), 1);
        }
    }

    #[test]
    fn identical_pictures_share_their_image_xobject() {
        use std::io::Cursor;
        let picture = |blip: &str, crop: &str| {
            format!(
                r#"<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg">{blip}</a:blip>{crop}</pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
            )
        };
        let ns = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;
        let para = |runs: &[String]| format!("<w:p>{}</w:p>", runs.concat());
        let cell = |runs: &[String]| format!("<w:tc>{}</w:tc>", para(runs));
        let plain = picture("", "");
        let left = picture("", r#"<a:srcRect r="50000"/>"#);
        let right = picture("", r#"<a:srcRect l="50000"/>"#);
        let document = format!(
            r#"<w:document {ns}><w:body>{}{}<w:tbl><w:tr>{}{}</w:tr></w:tbl><w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/></w:sectPr></w:body></w:document>"#,
            para(&[plain.clone(), plain.clone(), left.clone()]),
            para(&[picture("<a:grayscl/>", "")]),
            cell(&[left]),
            cell(&[right]),
        );
        let header = format!(r#"<w:hdr {ns}>{}</w:hdr>"#, para(&[plain]));
        let rels = |media: &str, extra: &str| {
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{media}"/>{extra}</Relationships>"#
            )
        };
        let mut png = Vec::new();
        image::RgbImage::from_fn(8, 8, |x, y| image::Rgb([x as u8 * 30, y as u8 * 30, 90]))
            .write_to(&mut Cursor::new(&mut png), image::ImageFormat::Png)
            .unwrap();
        let doc = crate::docx::parse_parts(&[
            ("word/document.xml", document.into_bytes()),
            ("word/header1.xml", header.into_bytes()),
            ("word/_rels/document.xml.rels", rels("image1.png", r#"<Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>"#).into_bytes()),
            ("word/_rels/header1.xml.rels", rels("image2.png", "").into_bytes()),
            ("word/media/image1.png", png.clone()),
            ("word/media/image2.png", png),
        ]);
        let mut pdf = pdf_writer::Pdf::new();
        let mut next = 1;
        let images = super::embed_all_images(
            &doc,
            &mut pdf,
            &mut || {
                next += 1;
                pdf_writer::Ref::new(next)
            },
            &std::collections::HashMap::new(),
            true,
            false,
            None,
        );
        let bytes = pdf.finish();
        let image_xobjects = bytes
            .windows(b"/Subtype /Image".len())
            .filter(|w| *w == b"/Subtype /Image")
            .count();
        assert_eq!(
            image_xobjects, 2,
            "the plain and cropped pictures share one source"
        );
        assert_eq!(images.image_xobjects.len(), 7);
        let cells: std::collections::HashSet<_> = images.table_cell_image_names.values().collect();
        assert_eq!(cells.len(), 2, "each cell keeps its own crop");
    }

    #[test]
    fn picture_bullets_in_use_are_named_by_their_index() {
        let ns = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let bullet = |id: u8| {
            format!(
                r#"<w:numPicBullet w:numPicBulletId="{id}"><w:pict><v:shape style="width:6pt;height:6pt"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:numPicBullet>"#
            )
        };
        let numbering = format!(
            r#"<w:numbering {ns}>{}{}<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:lvlPicBulletId w:val="1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
            bullet(0),
            bullet(1),
        );
        let document = format!(
            r#"<w:document {ns}><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        );
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;
        let mut png = Vec::new();
        image::RgbImage::new(8, 8)
            .write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)
            .unwrap();
        let doc = crate::docx::parse_parts(&[
            ("word/document.xml", document.into_bytes()),
            ("word/numbering.xml", numbering.into_bytes()),
            ("word/_rels/numbering.xml.rels", rels.as_bytes().to_vec()),
            ("word/media/image1.png", png),
        ]);
        let mut pdf = pdf_writer::Pdf::new();
        let mut next = 1;
        let images = super::embed_all_images(
            &doc,
            &mut pdf,
            &mut || {
                next += 1;
                pdf_writer::Ref::new(next)
            },
            &std::collections::HashMap::new(),
            true,
            false,
            None,
        );
        // The label draws `/Pb1 Do`; the bullet no paragraph uses is left out.
        let names: Vec<_> = images.image_xobjects.iter().map(|(n, _)| &**n).collect();
        assert_eq!(names, ["Pb1"]);
    }

    #[test]
    fn bilevel_sources_pack_to_one_bit_rows() {
        let luma = |w, h, px: Vec<u8>| {
            image::DynamicImage::ImageLuma8(image::GrayImage::from_raw(w, h, px).unwrap())
        };
        assert!(is_bilevel(&luma(3, 2, vec![0, 255, 0, 255, 255, 0])));
        assert!(!is_bilevel(&luma(1, 1, vec![128])));
        // Three pixels per row: one byte per row, MSB first, zero-padded.
        let rgb: Vec<u8> = [0u8, 255, 0, 255, 255, 0]
            .iter()
            .flat_map(|&v| [v, v, v])
            .collect();
        assert_eq!(pack_bilevel(&rgb, 3, 2), vec![0b0100_0000, 0b1100_0000]);
    }

    #[test]
    fn stored_depth_is_read_from_png_and_bmp_headers() {
        let png = |depth: u8| {
            let mut d = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x03\0\0\0\x02".to_vec();
            d.extend_from_slice(&[depth, 0, 0, 0, 0]);
            d
        };
        assert!(stored_one_bit(&png(1)));
        assert!(!stored_one_bit(&png(8)));
        let bmp = |header_size: u32, bits: u16| {
            let mut d = b"BM".to_vec();
            d.resize(14, 0);
            d.extend_from_slice(&header_size.to_le_bytes());
            d.resize(if header_size == 12 { 24 } else { 28 }, 0);
            d.extend_from_slice(&bits.to_le_bytes());
            d.resize(40, 0);
            d
        };
        assert!(stored_one_bit(&bmp(40, 1)));
        assert!(stored_one_bit(&bmp(12, 1)));
        assert!(!stored_one_bit(&bmp(40, 24)));
        assert!(!stored_one_bit(b"GIF89a"));
    }

    #[test]
    fn opaque_palette_pngs_keep_their_indices() {
        let encode = |depth: png::BitDepth, trns: Option<Vec<u8>>, rows: &[u8]| {
            let mut out = Vec::new();
            let mut enc = png::Encoder::new(&mut out, 3, 2);
            enc.set_color(png::ColorType::Indexed);
            enc.set_depth(depth);
            enc.set_palette(vec![255, 0, 0, 0, 0, 255, 9, 9, 9]);
            if let Some(t) = trns {
                enc.set_trns(t);
            }
            enc.write_header().unwrap().write_image_data(rows).unwrap();
            out
        };
        // Three 4-bit pixels per row pack into two bytes.
        let p = palette_png(&encode(
            png::BitDepth::Four,
            None,
            &[0x01, 0x20, 0x21, 0x00],
        ))
        .unwrap();
        assert_eq!((p.bits, p.width, p.height), (4, 3, 2));
        assert_eq!(p.rows, [0x01, 0x20, 0x21, 0x00]);
        assert_eq!(p.palette.len(), 9);
        assert!(palette_png(&encode(png::BitDepth::Eight, Some(vec![0]), &[0; 6])).is_none());
        assert!(palette_png(&encode(png::BitDepth::One, None, &[0, 0])).is_none());
    }

    #[test]
    fn lum_matches_word_probe() {
        // Rows of the 2026-12-04 online probe: grey steps through a:lum (bright, contrast).
        let steps = [0u8, 32, 64, 96, 128, 160, 192, 224, 255];
        let rows: [(f32, f32, [u8; 9]); 5] = [
            (0.7, -0.7, [205, 214, 224, 234, 243, 253, 255, 255, 255]),
            (0.4, -0.4, [132, 151, 171, 190, 209, 228, 247, 255, 255]),
            (0.0, 0.3, [0, 0, 36, 82, 128, 173, 219, 255, 255]),
            (0.2, 0.3, [7, 53, 98, 144, 190, 235, 255, 255, 255]),
            (-0.5, 0.6, [0, 0, 0, 0, 0, 0, 65, 145, 223]),
        ];
        for (bright, contrast, word) in rows {
            let mut px = steps;
            apply_lum(&mut px, bright, contrast);
            let off = px.iter().zip(word).map(|(&a, b)| a.abs_diff(b)).max();
            assert!(
                off <= Some(1),
                "bright {bright} contrast {contrast}: {px:?} vs {word:?}"
            );
        }
    }

    #[test]
    fn lum_zero_is_identity_and_negative_contrast_flattens() {
        let mut px: Vec<u8> = (0..=255).step_by(51).map(|v| v as u8).collect();
        let orig = px.clone();
        apply_lum(&mut px, 0.0, 0.0);
        assert_eq!(px, orig);
        apply_lum(&mut px, 0.0, -1.0);
        // -100% contrast collapses everything toward mid-grey
        assert!(px.iter().all(|&v| (v as i32 - 128).abs() <= 2), "{px:?}");
    }

    #[test]
    fn truncated_png_drops_a_cut_off_chunk_after_whole_ones() {
        fn crc32(bytes: &[u8]) -> u32 {
            let mut c = !0u32;
            for &b in bytes {
                c ^= b as u32;
                for _ in 0..8 {
                    c = if c & 1 != 0 {
                        0xEDB8_8320 ^ (c >> 1)
                    } else {
                        c >> 1
                    };
                }
            }
            !c
        }
        fn chunk(png: &mut Vec<u8>, kind: &[u8], data: &[u8]) {
            let body = [kind, data].concat();
            png.extend((data.len() as u32).to_be_bytes());
            png.extend(&body);
            png.extend(crc32(&body).to_be_bytes());
        }
        // An 8×8 white RGB Adam7 image: pass 7 is rows 1, 3, 5, 7 at 25 bytes each.
        let passes = [(1, 1), (1, 1), (1, 2), (2, 2), (2, 4), (4, 4), (4, 8)];
        let raw: Vec<u8> = passes
            .iter()
            .flat_map(|&(rows, w)| {
                (0..rows)
                    .flat_map(move |_| std::iter::once(0).chain(std::iter::repeat_n(255, w * 3)))
            })
            .collect();
        let z = miniz_oxide::deflate::compress_to_vec_zlib(&raw, 0);
        // The file ends inside its last IDAT, which would hold pass 7's rows 5
        // and 7 but has only row 5's bytes.
        let (whole, last) = z.split_at(z.len() - 4 - 50);
        let mut head = b"\x89PNG\r\n\x1a\n".to_vec();
        let ihdr = [8u32.to_be_bytes(), 8u32.to_be_bytes()].concat();
        chunk(
            &mut head,
            b"IHDR",
            &[ihdr.as_slice(), &[8, 2, 0, 0, 1]].concat(),
        );
        let cut_off = |png: &mut Vec<u8>, data: &[u8]| {
            png.extend((data.len() as u32 + 29).to_be_bytes());
            png.extend(b"IDAT");
            png.extend(data);
        };
        let rows = |png: &[u8]| {
            let img = decode_png_raw(png).expect("decodes").to_rgb8();
            [3, 5, 7].map(|y| img.get_pixel(0, y).0[0])
        };

        let mut after_whole = head.clone();
        chunk(&mut after_whole, b"IDAT", whole);
        cut_off(&mut after_whole, &last[..25]);
        assert_eq!(rows(&after_whole), [255, 0, 0]);

        let mut only = head;
        cut_off(&mut only, &z[..whole.len() + 25]);
        assert_eq!(rows(&only), [255, 255, 0]);
    }

    #[test]
    fn crop_matrix_maps_visible_window_onto_unit_square() {
        // Image space is y-up: a top crop needs no offset, a bottom crop shifts the
        // source down. A negative crop enlarges the window past the source (blank pad).
        let cases = [
            ([0.25, 0.0, 0.25, 0.0], [2.0, 0.0, 0.0, 1.0, -0.5, 0.0]),
            ([0.0, 0.5, 0.0, 0.0], [1.0, 0.0, 0.0, 2.0, 0.0, 0.0]),
            ([0.0, 0.0, 0.0, 0.5], [1.0, 0.0, 0.0, 2.0, 0.0, -1.0]),
            (
                [-0.2, 0.0, 0.0, 0.0],
                [1.0 / 1.2, 0.0, 0.0, 1.0, 0.2 / 1.2, 0.0],
            ),
        ];
        for (rect, want) in cases {
            let got = crop_matrix(rect);
            for (g, w) in got.iter().zip(want) {
                assert!((g - w).abs() < 1e-5, "{rect:?}: {got:?} != {want:?}");
            }
        }
    }
}

#[test]
fn repeated_embedding_reuses_pixels_but_allocates_fresh_pdf_references() {
    let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:pic><pic:blipFill><a:blip r:embed="img"/></pic:blipFill><pic:spPr/></pic:pic>
        </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
    for ext in ["png", "jpg"] {
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/i.{ext}"/></Relationships>"#
        );
        let mut bytes = std::io::Cursor::new(Vec::new());
        if ext == "png" {
            image::RgbaImage::from_pixel(32, 32, image::Rgba([90, 120, 190, 127]))
                .write_to(&mut bytes, image::ImageFormat::Png)
                .unwrap();
        } else {
            image::RgbImage::from_pixel(32, 32, image::Rgb([90, 120, 190]))
                .write_to(&mut bytes, image::ImageFormat::Jpeg)
                .unwrap();
        }
        let doc = crate::docx::parse_parts(&[
            ("word/document.xml", xml.as_bytes().to_vec()),
            ("word/_rels/document.xml.rels", rels.into_bytes()),
            (&format!("word/media/i.{ext}"), bytes.into_inner()),
        ]);
        let embed = |mut next, cache: Option<&mut Pictures>| {
            let mut pdf = Pdf::new();
            embed_all_images(
                &doc,
                &mut pdf,
                &mut || {
                    next += 1;
                    Ref::new(next)
                },
                &HashMap::new(),
                true,
                false,
                cache,
            );
            pdf.finish()
        };
        let mut pictures = Pictures::default();
        assert_eq!(embed(0, Some(&mut pictures)), embed(0, None));
        assert_eq!(pictures.entries.len(), 1);
        let pixels = Arc::clone(pictures.entries.values().next().unwrap());
        assert_eq!(pixels.mask.is_some(), ext == "png");
        assert_eq!(embed(20, Some(&mut pictures)), embed(20, None));
        assert!(Arc::ptr_eq(
            &pixels,
            pictures.entries.values().next().unwrap()
        ));
    }
}
