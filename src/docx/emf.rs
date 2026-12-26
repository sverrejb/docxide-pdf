//! Minimal EMF (Enhanced Metafile) parsing.
//!
//! Walks the 8-byte-header record stream and decodes the subset of records
//! that real-world DOCX EMF logos use (paths + simple objects + viewport
//! transforms). Unsupported records are reported as `Skip` so the caller can
//! keep walking — never panic on a record we don't know.
//!
//! Binary layout reference: [MS-EMF].

use super::wmf::{le_i16, le_i32, le_u16, le_u32};

const EMF_MAGIC: [u8; 4] = [0x20, 0x45, 0x4D, 0x46]; // " EMF"

/// EMR_HEADER fields (subset relevant to rendering).
#[derive(Debug, Clone, Copy)]
pub(crate) struct EmfHeader {
    /// Inclusive logical bounds of all drawing in device coordinates.
    pub bounds: (i32, i32, i32, i32),
    /// The picture frame (rclFrame, 0.01mm) in device pixels: the rectangle
    /// GDI maps onto the picture box. Ink outside it is clipped, and a frame
    /// larger than the ink leaves margins.
    pub frame: (f64, f64, f64, f64),
}

impl EmfHeader {
    pub(crate) fn bounds_size(&self) -> (i32, i32) {
        (self.bounds.2 - self.bounds.0, self.bounds.3 - self.bounds.1)
    }
}

pub(crate) fn is_emf(data: &[u8]) -> bool {
    data.len() >= 44 && le_u32(data, 0) == Some(1) && data[40..44] == EMF_MAGIC
}

pub(crate) fn parse_header(data: &[u8]) -> Option<EmfHeader> {
    if !is_emf(data) || data.len() < 92 {
        return None;
    }
    let i32_at = |off: usize| le_i32(data, off).unwrap();
    let bounds = (i32_at(8), i32_at(12), i32_at(16), i32_at(20));
    // Device pixels per 0.01mm from szlDevice / szlMillimeters.
    let (px_w, px_h, mm_w, mm_h) = (i32_at(72), i32_at(76), i32_at(80), i32_at(84));
    let frame = if px_w > 0 && px_h > 0 && mm_w > 0 && mm_h > 0 && i32_at(32) > i32_at(24) {
        let sx = px_w as f64 / (mm_w as f64 * 100.0);
        let sy = px_h as f64 / (mm_h as f64 * 100.0);
        (
            i32_at(24) as f64 * sx,
            i32_at(28) as f64 * sy,
            i32_at(32) as f64 * sx,
            i32_at(36) as f64 * sy,
        )
    } else {
        let (l, t, r, b) = bounds;
        (l as f64, t as f64, r as f64, b as f64)
    };
    Some(EmfHeader { bounds, frame })
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum FillRule {
    Alternate, // ALTERNATE = 1
    Winding,   // WINDING = 2
}

/// PS_ENDCAP_* of a geometric pen.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum PenCap {
    Round,
    Square,
    Flat,
}

/// PS_JOIN_* of a geometric pen.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum PenJoin {
    Round,
    Bevel,
    Miter,
}

/// ModifyWorldTransformMode, [MS-EMF] 2.1.24.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum WorldTransformMode {
    Identity,
    /// The record's XFORM applies before the current transform.
    LeftMultiply,
    /// The record's XFORM applies after the current transform.
    RightMultiply,
    Set,
}

/// A subset of EMF records — the ones the translator can render. Other record
/// types come through as `Skip`.
#[derive(Debug, Clone)]
pub(crate) enum EmfRecord {
    Header,
    Eof,
    SaveDc,
    RestoreDc,
    SetMapMode,
    SetBkMode,
    SetPolyFillMode(FillRule),
    SetWindowExtEx(i32, i32),
    SetWindowOrgEx(i32, i32),
    SetViewportExtEx(i32, i32),
    SetViewportOrgEx(i32, i32),
    MoveToEx(i32, i32),
    LineTo(i32, i32),
    /// Cubic Bezier in 16-bit point form, continuing from the current point.
    /// Coordinates are flat triples `(ctl1, ctl2, end)`.
    PolyBezierTo16(Vec<(i16, i16)>),
    PolyLineTo16(Vec<(i16, i16)>),
    /// EMR_POLYGON / POLYLINE / POLYPOLYGON / POLYPOLYLINE, 16- or 32-bit:
    /// figures that do not use or move the current point.
    Poly {
        polys: Vec<Vec<(i32, i32)>>,
        close: bool,
    },
    BeginPath,
    EndPath,
    CloseFigure,
    /// Fill the current path using the current brush + fill rule.
    FillPath,
    StrokePath,
    StrokeAndFillPath,
    /// Make the current path the clip region (EMR_SELECTCLIPPATH).
    SelectClipPath,
    /// Discard the current path (EMR_ABORTPATH).
    AbortPath,
    /// A brush; `color` is `None` for BS_NULL.
    CreateBrushIndirect {
        handle: u32,
        color: Option<[u8; 3]>,
    },
    /// EMR_CREATEPEN or EMR_EXTCREATEPEN; `color` is `None` for PS_NULL.
    CreatePen {
        handle: u32,
        width: i32,
        color: Option<[u8; 3]>,
        /// The end cap and join of a geometric pen; `None` for a cosmetic one.
        shape: Option<(PenCap, PenJoin)>,
    },
    CreateFont {
        handle: u32,
        /// LOGFONT height: negative is the em size, positive the cell height.
        height: i32,
        /// Text angle, tenths of a degree counter-clockwise.
        escapement: i32,
        bold: bool,
        italic: bool,
        face: String,
    },
    SetTextColor([u8; 3]),
    SetTextAlign(u32),
    /// EMR_EXTTEXTOUTW: reference point, text and per-character advances.
    ExtTextOut {
        x: i32,
        y: i32,
        text: String,
        dx: Vec<i32>,
    },
    /// EMR_BITBLT without a source bitmap: fill the rectangle per `rop`.
    PatBlt {
        x: i32,
        y: i32,
        w: i32,
        h: i32,
        rop: u32,
    },
    Rectangle(i32, i32, i32, i32),
    /// EMR_POLYBEZIER, 16- or 32-bit: a start point and control/control/end
    /// triples; like `Poly` it neither uses nor moves the current point.
    PolyBezier(Vec<(i32, i32)>),
    /// EMR_SETWORLDTRANSFORM: the XFORM (eM11, eM12, eM21, eM22, eDx, eDy)
    /// from world to page space.
    SetWorldTransform([f64; 6]),
    /// EMR_MODIFYWORLDTRANSFORM: the XFORM and how it joins the current one.
    ModifyWorldTransform([f64; 6], WorldTransformMode),
    SelectObject(u32),
    DeleteObject(u32),
    /// Any record we don't decode — `(record_type, payload_bytes)`.
    Skip,
}

/// Word wraps pasted bitmaps (scanned signatures, stamps, logos) in an EMF
/// whose only drawing record is one EMR_STRETCHDIBITS, EMR_STRETCHBLT or
/// EMR_BITBLT. Return that bitmap as a BMP so the
/// raster pipeline can embed it; `None` for anything else, including EMFs that
/// mix vector drawing with a bitmap (those keep the vector translator).
// ponytail: the DIB is stretched over the whole picture frame, ignoring its
// destination rectangle; placing it as an image XObject inside the translated
// form is the general fix for inset and mixed bitmaps.
pub(crate) fn emf_to_raster(data: &[u8]) -> Option<Vec<u8>> {
    if !is_emf(data) {
        return None;
    }
    let mut bmp = None;
    let mut vector = false;
    for_each_raw_record(data, |rec_type, payload| {
        match rec_type {
            81 if bmp.is_none() => bmp = decode_dib_at(payload, 40),
            76 | 77 if bmp.is_none() => bmp = decode_dib_at(payload, 76),
            t if paints_vector(t) => vector = true,
            _ => {}
        }
        !vector
    });
    if vector {
        None
    } else {
        bmp.or_else(|| emf_plus_bitmap(data))
    }
}

/// An EMF that only carries EMF+ records ([MS-EMFPLUS]), in comment records,
/// and draws one bitmap with them: that bitmap as a PNG (or the PNG or JPEG
/// it embeds). Word draws it; a reader of the plain records sees an empty
/// picture, as saudi_valuers_board_candidacy_form's footer band was.
// ponytail: like the DIB above, stretched over the picture frame whatever
// DrawImage's rectangles say; EMF+ vector drawing is not translated.
fn emf_plus_bitmap(data: &[u8]) -> Option<Vec<u8>> {
    const OBJECT: u16 = 0x4008;
    const IMAGE: u16 = 5;
    let mut images: std::collections::HashMap<u8, Vec<u8>> = Default::default();
    // The object ids a continued object is still being read for.
    let mut open = std::collections::HashSet::new();
    let mut drawn = None;
    let mut other_drawing = false;
    for_each_raw_record(data, |rec_type, payload| {
        // EMR_COMMENT: its data size, then the data, EMF+ records after "EMF+".
        let Some(records) = (rec_type == 70 && payload.get(4..8) == Some(b"EMF+".as_slice()))
            .then(|| le_u32(payload, 0))
            .flatten()
            .and_then(|len| payload.get(8..4 + len as usize))
        else {
            return true;
        };
        let mut i = 0;
        while let (Some(kind), Some(flags), Some(size), Some(data_size)) = (
            le_u16(records, i),
            le_u16(records, i + 2),
            le_u32(records, i + 4),
            le_u32(records, i + 8),
        ) {
            let Some(body) = records.get(i + 12..i + 12 + data_size as usize) else {
                break;
            };
            let id = flags as u8;
            match kind {
                OBJECT if (flags >> 8) & 0x7f == IMAGE => {
                    // A large object comes in parts: all but the last flagged
                    // as continued and starting with the object's total size.
                    let continued = flags & 0x8000 != 0;
                    let part = body
                        .get(if continued { 4 } else { 0 }..)
                        .unwrap_or_default();
                    let image = images.entry(id).or_default();
                    let goes_on = if continued {
                        !open.insert(id)
                    } else {
                        open.remove(&id)
                    };
                    if !goes_on {
                        image.clear();
                    }
                    image.extend_from_slice(part);
                }
                // DrawImage, DrawImagePoints.
                0x401A | 0x401B if drawn.is_none() => drawn = Some(id),
                // The Fill* and Draw* records, DrawDriverString.
                0x400A..=0x401C | 0x4036 => other_drawing = true,
                _ => {}
            }
            if size < 12 {
                break;
            }
            i += size as usize;
        }
        !other_drawing
    });
    let image = images.remove(&drawn.filter(|_| !other_drawing)?)?;
    // EmfPlusImage: version, type (1: bitmap), then EmfPlusBitmap: width,
    // height, stride, pixel format, type (0: pixels, 1: an image file).
    if le_u32(&image, 4)? != 1 {
        return None;
    }
    let (width, height) = (le_i32(&image, 8)?, le_i32(&image, 12)?);
    let (stride, format) = (le_i32(&image, 16)?, le_u32(&image, 20)?);
    let pixels = image.get(28..)?;
    if le_u32(&image, 24)? == 1 {
        return match image::guess_format(pixels).ok()? {
            image::ImageFormat::Png | image::ImageFormat::Jpeg => Some(pixels.to_vec()),
            _ => super::media::encode_png(image::load_from_memory(pixels).ok()?),
        };
    }
    // PixelFormat32bppRGB, 32bppARGB, 32bppPARGB and 24bppRGB; blue first.
    let (bytes, alpha, premultiplied) = match format {
        0x0002_2009 => (4, false, false),
        0x0026_200A => (4, true, false),
        0x000E_200B => (4, true, true),
        0x0002_1808 => (3, false, false),
        _ => return None,
    };
    let (w, h) = (usize::try_from(width).ok()?, usize::try_from(height).ok()?);
    let stride = usize::try_from(stride).ok()?;
    if w == 0 || h == 0 || stride < w * bytes || pixels.len() < stride * (h - 1) + w * bytes {
        return None;
    }
    let mut rgba = Vec::with_capacity(w * h * 4);
    for row in pixels.chunks(stride).take(h) {
        for px in row[..w * bytes].chunks_exact(bytes) {
            let a = if alpha { px[3] } else { 255 };
            let straight = |c: u8| {
                if premultiplied && a > 0 {
                    (u32::from(c) * 255 / u32::from(a)).min(255) as u8
                } else {
                    c
                }
            };
            rgba.extend([straight(px[2]), straight(px[1]), straight(px[0]), a]);
        }
    }
    let img = image::RgbaImage::from_raw(width as u32, height as u32, rgba)?;
    super::media::encode_png(img.into())
}

/// Records that paint vector geometry: polygon primitives, shapes, LINETO,
/// path painting and text ([MS-EMF] §2.3.5).
fn paints_vector(rec_type: u32) -> bool {
    matches!(rec_type, 2..=8 | 42..=47 | 54 | 62..=64 | 83..=92)
}

/// The text an EMF draws with the font selected for it: `(face, bold, italic, text)`.
pub(crate) fn text_with_fonts(data: &[u8]) -> Vec<(String, bool, bool, String)> {
    let mut fonts = std::collections::HashMap::new();
    let mut current = None;
    let mut out = Vec::new();
    for_each_record(data, |rec| {
        match rec {
            EmfRecord::CreateFont {
                handle,
                bold,
                italic,
                face,
                ..
            } => {
                fonts.insert(*handle, (face.clone(), *bold, *italic));
            }
            EmfRecord::SelectObject(h) => {
                if let Some(f) = fonts.get(h) {
                    current = Some(f.clone());
                }
            }
            EmfRecord::ExtTextOut { text, .. } => {
                if let Some((face, bold, italic)) = &current {
                    out.push((face.clone(), *bold, *italic, text.clone()));
                }
            }
            _ => {}
        }
        true
    });
    out
}

/// Walk all records after the header, calling `f` for each. Stops at EOF, on
/// a malformed record (zero/negative size), or when `f` returns `false`.
pub(crate) fn for_each_record(data: &[u8], mut f: impl FnMut(&EmfRecord) -> bool) {
    for_each_raw_record(data, |rec_type, payload| f(&decode(rec_type, payload)));
}

/// Same walk without decoding: `f(record_type, payload)`.
fn for_each_raw_record(data: &[u8], mut f: impl FnMut(u32, &[u8]) -> bool) {
    let mut i = 0usize;
    while let (Some(rec_type), Some(rec_size)) = (le_u32(data, i), le_u32(data, i + 4)) {
        let rec_size = rec_size as usize;
        if rec_size < 8 || i + rec_size > data.len() {
            return;
        }
        if !f(rec_type, &data[i + 8..i + rec_size]) || rec_type == 14 {
            return;
        }
        i += rec_size;
    }
}

fn decode(rec_type: u32, payload: &[u8]) -> EmfRecord {
    use EmfRecord::*;
    let i32_at = |off: usize| le_i32(payload, off);
    let u32_at = |off: usize| le_u32(payload, off);
    let xy = |v: fn(i32, i32) -> EmfRecord| match (i32_at(0), i32_at(4)) {
        (Some(x), Some(y)) => v(x, y),
        _ => Skip,
    };
    match rec_type {
        1 => Header,
        14 => Eof,
        33 => SaveDc,
        34 => RestoreDc,
        17 => SetMapMode,
        18 => SetBkMode,
        19 => match u32_at(0).unwrap_or(0) {
            1 => SetPolyFillMode(FillRule::Alternate),
            _ => SetPolyFillMode(FillRule::Winding),
        },
        9 => xy(SetWindowExtEx),
        10 => xy(SetWindowOrgEx),
        11 => xy(SetViewportExtEx),
        12 => xy(SetViewportOrgEx),
        27 => xy(MoveToEx),
        54 => xy(LineTo),
        88 => decode_polybezier16(payload)
            .map(PolyBezierTo16)
            .unwrap_or(Skip),
        89 => decode_polybezier16(payload)
            .map(PolyLineTo16)
            .unwrap_or(Skip),
        2 | 85 => decode_poly(payload, false, rec_type == 85)
            .and_then(|mut polys| polys.pop())
            .map_or(Skip, PolyBezier),
        35 => decode_xform(payload).map_or(Skip, SetWorldTransform),
        36 => match (decode_xform(payload), u32_at(24)) {
            (_, Some(1)) => ModifyWorldTransform(IDENTITY_XFORM, WorldTransformMode::Identity),
            (Some(m), Some(2)) => ModifyWorldTransform(m, WorldTransformMode::LeftMultiply),
            (Some(m), Some(3)) => ModifyWorldTransform(m, WorldTransformMode::RightMultiply),
            (Some(m), Some(4)) => ModifyWorldTransform(m, WorldTransformMode::Set),
            _ => Skip,
        },
        3 | 4 | 86 | 87 => decode_poly(payload, false, matches!(rec_type, 86 | 87))
            .map(|polys| Poly {
                polys,
                close: matches!(rec_type, 3 | 86),
            })
            .unwrap_or(Skip),
        7 | 8 | 90 | 91 => decode_poly(payload, true, matches!(rec_type, 90 | 91))
            .map(|polys| Poly {
                polys,
                close: matches!(rec_type, 8 | 91),
            })
            .unwrap_or(Skip),
        59 => BeginPath,
        60 => EndPath,
        61 => CloseFigure,
        62 => FillPath,
        63 => StrokeAndFillPath,
        64 => StrokePath,
        67 => SelectClipPath,
        68 => AbortPath,
        37 => SelectObject(u32_at(0).unwrap_or(0)),
        40 => DeleteObject(u32_at(0).unwrap_or(0)),
        39 => decode_brush(payload).unwrap_or(Skip),
        38 => decode_createpen(payload).unwrap_or(Skip),
        95 => decode_extcreatepen(payload).unwrap_or(Skip),
        82 => decode_font(payload).unwrap_or(Skip),
        84 => decode_exttextoutw(payload).unwrap_or(Skip),
        24 => u32_at(0).map_or(Skip, |c| SetTextColor(colorref(c))),
        22 => u32_at(0).map_or(Skip, SetTextAlign),
        43 => match (i32_at(0), i32_at(4), i32_at(8), i32_at(12)) {
            (Some(l), Some(t), Some(r), Some(b)) => Rectangle(l, t, r, b),
            _ => Skip,
        },
        // cbBitsSrc at 88: a BITBLT with a bitmap source is left out.
        76 if u32_at(88) == Some(0) => match (i32_at(16), i32_at(20), i32_at(24), i32_at(28)) {
            (Some(x), Some(y), Some(w), Some(h)) => PatBlt {
                x,
                y,
                w,
                h,
                rop: u32_at(32).unwrap_or(0),
            },
            _ => Skip,
        },
        _ => Skip,
    }
}

/// The offBmiSrc/cbBmiSrc/offBitsSrc/cbBitsSrc fields of a bitmap record,
/// starting at payload offset `fields`: 40 for STRETCHDIBITS, 76 for
/// EMR_BITBLT / EMR_STRETCHBLT, whose source transform and colour come first
/// ([MS-EMF] 2.3.1.2 and 2.3.1.6). The offsets count from the record start,
/// 8 bytes before the payload. Returns the bitmap as a BMP file.
fn decode_dib_at(payload: &[u8], fields: usize) -> Option<Vec<u8>> {
    let u32_at = |off: usize| le_u32(payload, off).map(|v| v as usize);
    let part = |off: usize, len: usize| -> Option<&[u8]> {
        let start = off.checked_sub(8)?;
        payload.get(start..start.checked_add(len)?)
    };
    let bmi = part(u32_at(fields)?, u32_at(fields + 4)?)?;
    let bits = part(u32_at(fields + 8)?, u32_at(fields + 12)?)?;
    if bmi.len() < 40 || bits.is_empty() {
        return None;
    }
    Some(super::wmf::bmp_from_parts(bmi, bits))
}

/// Bounds RectL, then either a point count and the points, or (`multi`) a
/// figure count, the total point count, each figure's count and the points;
/// points are POINTS (i16 pairs) when `short`, else POINTL.
fn decode_poly(payload: &[u8], multi: bool, short: bool) -> Option<Vec<Vec<(i32, i32)>>> {
    let u32_at = |o: usize| le_u32(payload, o).map(|v| v as usize);
    let (counts, mut at) = if multi {
        let n = u32_at(16)?;
        let counts = (0..n)
            .map(|k| u32_at(24 + 4 * k))
            .collect::<Option<Vec<_>>>()?;
        (counts, 24 + 4 * n)
    } else {
        (vec![u32_at(16)?], 20)
    };
    let size = if short { 2 } else { 4 };
    let coord = |o: usize| {
        if short {
            le_i16(payload, o).map(i32::from)
        } else {
            le_i32(payload, o)
        }
    };
    let mut polys = Vec::with_capacity(counts.len());
    for c in counts {
        let pts = (0..c)
            .map(|k| Some((coord(at + 2 * size * k)?, coord(at + 2 * size * k + size)?)))
            .collect::<Option<Vec<_>>>()?;
        at += 2 * size * c;
        polys.push(pts);
    }
    Some(polys)
}

pub(crate) const IDENTITY_XFORM: [f64; 6] = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

/// An XFORM: six little-endian floats at the payload's start.
fn decode_xform(payload: &[u8]) -> Option<[f64; 6]> {
    let mut m = [0.0; 6];
    for (k, v) in m.iter_mut().enumerate() {
        *v = f64::from(f32::from_bits(le_u32(payload, 4 * k)?));
    }
    Some(m)
}

fn decode_polybezier16(payload: &[u8]) -> Option<Vec<(i16, i16)>> {
    // Payload: bounds RectL (16 bytes), count u32, then `count` POINTS (2x i16 each).
    let count = le_u32(payload, 16)? as usize;
    (0..count)
        .map(|k| Some((le_i16(payload, 20 + 4 * k)?, le_i16(payload, 22 + 4 * k)?)))
        .collect()
}

/// EMF COLORREF packs color as 0x00BBGGRR.
fn colorref(v: u32) -> [u8; 3] {
    [
        (v & 0xFF) as u8,
        ((v >> 8) & 0xFF) as u8,
        ((v >> 16) & 0xFF) as u8,
    ]
}

fn decode_brush(payload: &[u8]) -> Option<EmfRecord> {
    // EMR_CREATEBRUSHINDIRECT: ihBrush u32, LogBrush32 { style u32, color COLORREF, hatch u32 }
    if payload.len() < 16 {
        return None;
    }
    let color = colorref(le_u32(payload, 8)?);
    Some(EmfRecord::CreateBrushIndirect {
        handle: le_u32(payload, 0)?,
        color: (le_u32(payload, 4)? != 1).then_some(color), // BS_NULL
    })
}

/// PS_NULL in the low bits of a pen style draws nothing.
fn pen_color(style: u32, color: u32) -> Option<[u8; 3]> {
    (style & 0xF != 5).then(|| colorref(color))
}

fn decode_createpen(payload: &[u8]) -> Option<EmfRecord> {
    // EMR_CREATEPEN: ihPen u32, LogPen { PenStyle u32, Width PointL (x used), Color }
    if payload.len() < 20 {
        return None;
    }
    Some(EmfRecord::CreatePen {
        handle: le_u32(payload, 0)?,
        width: le_u32(payload, 8)? as i32,
        color: pen_color(le_u32(payload, 4)?, le_u32(payload, 16)?),
        shape: None,
    })
}

fn decode_font(payload: &[u8]) -> Option<EmfRecord> {
    // EMR_EXTCREATEFONTINDIRECTW: ihFont u32, LogFont { Height, Width, Escapement,
    // Orientation, Weight (i32 each), Italic u8, …, FaceName [u16; 32] at 28 }
    if payload.len() < 96 {
        return None;
    }
    let i32_at = |o: usize| le_i32(payload, o).unwrap();
    let face: Vec<u16> = payload[32..96]
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .take_while(|&c| c != 0)
        .collect();
    Some(EmfRecord::CreateFont {
        handle: i32_at(0) as u32,
        height: i32_at(4),
        escapement: i32_at(12),
        bold: i32_at(20) >= 600,
        italic: payload[24] != 0,
        face: String::from_utf16_lossy(&face),
    })
}

fn decode_exttextoutw(payload: &[u8]) -> Option<EmfRecord> {
    // Bounds RectL, iGraphicsMode, exScale, eyScale (28 bytes), then EmrText:
    // Reference PointL, Chars u32, offString u32, Options u32, Rectangle RectL,
    // offDx u32. Offsets count from the record start, 8 bytes before the payload.
    let u32_at = |o: usize| le_u32(payload, o);
    let x = u32_at(28)? as i32;
    let y = u32_at(32)? as i32;
    let chars = u32_at(36)? as usize;
    let off_string = (u32_at(40)? as usize).checked_sub(8)?;
    let options = u32_at(44)?;
    let units: Vec<u16> = payload
        .get(off_string..off_string + chars * 2)?
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .collect();
    // ETO_PDY: the array holds an (x, y) pair per character.
    let stride = if options & 0x2000 != 0 { 2 } else { 1 };
    let dx = match u32_at(64).filter(|&o| o >= 8) {
        Some(off) => (0..chars)
            .map(|k| u32_at(off as usize - 8 + k * stride * 4).map(|v| v as i32))
            .collect::<Option<Vec<_>>>()
            .unwrap_or_default(),
        None => Vec::new(),
    };
    Some(EmfRecord::ExtTextOut {
        x,
        y,
        text: String::from_utf16_lossy(&units),
        dx,
    })
}

fn decode_extcreatepen(payload: &[u8]) -> Option<EmfRecord> {
    // EMR_EXTCREATEPEN: ihPen u32, offBmi u32, cbBmi u32, offBits u32, cbBits u32,
    //                   elp: { PenStyle u32, Width u32, BrushStyle u32, Color COLORREF, ... }
    // elp starts at payload offset 20.
    if payload.len() < 36 {
        return None;
    }
    let style = le_u32(payload, 20)?;
    // PS_GEOMETRIC; a cosmetic pen is a pixel wide and has no ends to shape.
    let shape = (style & 0xF_0000 == 0x1_0000).then(|| {
        let cap = match style & 0xF00 {
            0x100 => PenCap::Square,
            0x200 => PenCap::Flat,
            _ => PenCap::Round,
        };
        let join = match style & 0xF000 {
            0x1000 => PenJoin::Bevel,
            0x2000 => PenJoin::Miter,
            _ => PenJoin::Round,
        };
        (cap, join)
    });
    Some(EmfRecord::CreatePen {
        handle: le_u32(payload, 0)?,
        width: le_u32(payload, 24)? as i32,
        color: pen_color(style, le_u32(payload, 32)?),
        shape,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn polygons_and_polypolygons_decode_their_points() {
        let le = |v: &[u32]| v.iter().flat_map(|w| w.to_le_bytes()).collect::<Vec<u8>>();
        let shorts = |v: &[i16]| v.iter().flat_map(|w| w.to_le_bytes()).collect::<Vec<u8>>();
        // EMR_POLYGON16: bounds, count 3, three POINTS.
        let mut poly16 = le(&[0, 0, 0, 0, 3]);
        poly16.extend(shorts(&[1, 2, 3, 4, 5, 6]));
        match decode(86, &poly16) {
            EmfRecord::Poly { polys, close } => {
                assert!(close);
                assert_eq!(polys, vec![vec![(1, 2), (3, 4), (5, 6)]]);
            }
            _ => panic!("POLYGON16 not decoded"),
        }
        // EMR_POLYPOLYLINE (32-bit): two figures of two points.
        let polypoly = le(&[0, 0, 0, 0, 2, 4, 2, 2, 1, 1, 2, 2, 7, 7, 8, 8]);
        match decode(7, &polypoly) {
            EmfRecord::Poly { polys, close } => {
                assert!(!close);
                assert_eq!(polys, vec![vec![(1, 1), (2, 2)], vec![(7, 7), (8, 8)]]);
            }
            _ => panic!("POLYPOLYLINE not decoded"),
        }
    }

    #[test]
    fn world_transforms_and_bezier_figures_decode() {
        let floats = |v: &[f32]| v.iter().flat_map(|w| w.to_le_bytes()).collect::<Vec<u8>>();
        let scale = [0.0625, 0.0, 0.0, 0.0625, 3.0, 4.0];
        let mut modify = floats(&scale);
        modify.extend(2u32.to_le_bytes());
        match decode(36, &modify) {
            EmfRecord::ModifyWorldTransform(m, mode) => {
                assert_eq!(m, [0.0625, 0.0, 0.0, 0.0625, 3.0, 4.0]);
                assert_eq!(mode, WorldTransformMode::LeftMultiply);
            }
            other => panic!("{other:?}"),
        }
        assert!(matches!(
            decode(35, &floats(&scale)),
            EmfRecord::SetWorldTransform(m) if m[4] == 3.0
        ));
        // EMR_POLYBEZIER16: bounds, count 4, a start point and one triple.
        let mut bezier: Vec<u8> = [0u32, 0, 0, 0, 4]
            .iter()
            .flat_map(|w| w.to_le_bytes())
            .collect();
        bezier.extend(
            [1i16, 2, 3, 4, 5, 6, 7, 8]
                .iter()
                .flat_map(|w| w.to_le_bytes()),
        );
        match decode(85, &bezier) {
            EmfRecord::PolyBezier(pts) => assert_eq!(pts, vec![(1, 2), (3, 4), (5, 6), (7, 8)]),
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn a_geometric_pen_carries_its_cap_and_join() {
        let pen = |style: u32| {
            let words = [1u32, 0, 0, 0, 0, style, 15, 0, 0, 0, 0];
            let payload: Vec<u8> = words.iter().flat_map(|w| w.to_le_bytes()).collect();
            match decode(95, &payload) {
                EmfRecord::CreatePen { shape, width, .. } => (shape, width),
                other => panic!("{other:?}"),
            }
        };
        assert_eq!(pen(0x1_0000), (Some((PenCap::Round, PenJoin::Round)), 15));
        assert_eq!(pen(0x1_2200).0, Some((PenCap::Flat, PenJoin::Miter)));
        assert_eq!(pen(0x1_1100).0, Some((PenCap::Square, PenJoin::Bevel)));
        assert_eq!(pen(0).0, None);
    }

    #[test]
    fn rejects_non_emf() {
        assert!(!is_emf(b"\x89PNG\r\n\x1a\n"));
        assert!(!is_emf(b""));
        assert!(parse_header(b"\x89PNG\r\n\x1a\n").is_none());
    }

    #[test]
    fn parses_header_from_real_emf() {
        let mut hdr = vec![0u8; 92];
        // type=1
        hdr[0..4].copy_from_slice(&1u32.to_le_bytes());
        // size = 92
        hdr[4..8].copy_from_slice(&92u32.to_le_bytes());
        // bounds: 100, 200, 300, 400
        hdr[8..12].copy_from_slice(&100i32.to_le_bytes());
        hdr[12..16].copy_from_slice(&200i32.to_le_bytes());
        hdr[16..20].copy_from_slice(&300i32.to_le_bytes());
        hdr[20..24].copy_from_slice(&400i32.to_le_bytes());
        // frame: 1000..4000
        hdr[24..28].copy_from_slice(&1000i32.to_le_bytes());
        hdr[28..32].copy_from_slice(&2000i32.to_le_bytes());
        hdr[32..36].copy_from_slice(&3000i32.to_le_bytes());
        hdr[36..40].copy_from_slice(&4000i32.to_le_bytes());
        // signature " EMF"
        hdr[40..44].copy_from_slice(&EMF_MAGIC);
        // device
        hdr[72..76].copy_from_slice(&1024i32.to_le_bytes());
        hdr[76..80].copy_from_slice(&768i32.to_le_bytes());
        hdr[80..84].copy_from_slice(&320i32.to_le_bytes());
        hdr[84..88].copy_from_slice(&240i32.to_le_bytes());

        let h = parse_header(&hdr).expect("parses");
        assert_eq!(h.bounds, (100, 200, 300, 400));
        assert_eq!(h.bounds_size(), (200, 200));
        // 1024 px over 320 mm: 0.032 px per 0.01mm.
        assert_eq!(h.frame, (32.0, 64.0, 96.0, 128.0));
    }

    #[test]
    fn decodes_clip_path_records() {
        assert!(matches!(
            decode(67, &5u32.to_le_bytes()),
            EmfRecord::SelectClipPath
        ));
        assert!(matches!(decode(68, &[]), EmfRecord::AbortPath));
    }

    #[test]
    fn bitmap_emf_becomes_bmp() {
        // Header + one STRETCHDIBITS carrying a 1x1 24-bpp DIB.
        let mut data = vec![0u8; 108];
        data[0..4].copy_from_slice(&1u32.to_le_bytes());
        data[4..8].copy_from_slice(&108u32.to_le_bytes());
        data[40..44].copy_from_slice(&EMF_MAGIC);

        let mut bih = vec![0u8; 40];
        bih[0..4].copy_from_slice(&40u32.to_le_bytes());
        bih[4..8].copy_from_slice(&1i32.to_le_bytes()); // width
        bih[8..12].copy_from_slice(&1i32.to_le_bytes()); // height
        bih[14..16].copy_from_slice(&24u16.to_le_bytes()); // bpp
        let bits = [0x10u8, 0x20, 0x30, 0x00];

        data.extend_from_slice(&81u32.to_le_bytes());
        data.extend_from_slice(&(80u32 + 40 + 4).to_le_bytes()); // record size
        data.extend_from_slice(&[0u8; 40]); // bounds, dest/src origin, src size
        for v in [80u32, 40, 120, 4] {
            data.extend_from_slice(&v.to_le_bytes()); // offBmi, cbBmi, offBits, cbBits
        }
        data.extend_from_slice(&[0u8; 16]); // usage, rop, dest size
        data.extend_from_slice(&bih);
        data.extend_from_slice(&bits);

        let bmp = emf_to_raster(&data).expect("bitmap EMF converts");
        assert_eq!(&bmp[54..], &bits);
        let (w, h, fmt, _) = super::super::media::image_dimensions(&bmp).unwrap();
        assert_eq!((w, h, fmt), (1, 1, crate::model::ImageFormat::Bmp));

        // Vector drawing (here FILLPATH) keeps the EMF on the translator path.
        let mut mixed = data.clone();
        mixed.extend_from_slice(&62u32.to_le_bytes());
        mixed.extend_from_slice(&8u32.to_le_bytes());
        assert!(emf_to_raster(&mixed).is_none());
        assert!(emf_to_raster(&data[..108]).is_none());
    }

    /// An EMF+ only metafile like saudi_valuers_board_candidacy_form's
    /// footer band: Header, an image Object holding premultiplied pixels,
    /// DrawImage, EndOfFile, all in one comment record.
    #[test]
    fn emf_plus_bitmap_becomes_png() {
        let record = |kind: u16, flags: u16, body: &[u8]| {
            let mut r = kind.to_le_bytes().to_vec();
            r.extend(flags.to_le_bytes());
            r.extend((12 + body.len() as u32).to_le_bytes());
            r.extend((body.len() as u32).to_le_bytes());
            r.extend(body);
            r
        };
        let mut image = Vec::new();
        for v in [0xDBC0_1002u32, 1] {
            image.extend(v.to_le_bytes()); // version, bitmap
        }
        for v in [2i32, 1, 8] {
            image.extend(v.to_le_bytes()); // width, height, stride
        }
        for v in [0x000E_200Bu32, 0] {
            image.extend(v.to_le_bytes()); // 32bppPARGB, pixels
        }
        // Opaque #1B4680, then half-transparent pure red (premultiplied 0x80).
        image.extend([0x80, 0x46, 0x1B, 0xFF, 0x00, 0x00, 0x80, 0x80]);
        let emf_of = |object: &[u8], extra_plus: &[u8], extra_gdi: &[u8]| {
            let mut plus = b"EMF+".to_vec();
            plus.extend(record(0x4001, 0, &[0; 16]));
            plus.extend(object);
            plus.extend(record(0x401A, 1, &[0; 40]));
            plus.extend(extra_plus);
            plus.extend(record(0x4002, 0, &[]));
            let mut data = vec![0u8; 108];
            data[0..4].copy_from_slice(&1u32.to_le_bytes());
            data[4..8].copy_from_slice(&108u32.to_le_bytes());
            data[40..44].copy_from_slice(&EMF_MAGIC);
            data.extend(70u32.to_le_bytes());
            data.extend((12 + plus.len() as u32).to_le_bytes());
            data.extend((plus.len() as u32).to_le_bytes());
            data.extend(&plus);
            data.extend(extra_gdi);
            for v in [14u32, 20, 0, 0, 20] {
                data.extend(v.to_le_bytes()); // EMR_EOF
            }
            data
        };
        let whole = record(0x4008, 0x0501, &image);
        let emf = |extra_plus: &[u8], extra_gdi: &[u8]| emf_of(&whole, extra_plus, extra_gdi);
        // The same object in two parts, the first continued.
        let mut first = (image.len() as u32).to_le_bytes().to_vec();
        first.extend(&image[..20]);
        let mut parts = record(0x4008, 0x8501, &first);
        parts.extend(record(0x4008, 0x0501, &image[20..]));
        for data in [emf(&[], &[]), emf_of(&parts, &[], &[])] {
            let png = emf_to_raster(&data).expect("an EMF+ bitmap converts");
            let img = image::load_from_memory(&png).unwrap().to_rgba8();
            assert_eq!(img.dimensions(), (2, 1));
            assert_eq!(img.get_pixel(0, 0).0, [0x1B, 0x46, 0x80, 0xFF]);
            assert_eq!(img.get_pixel(1, 0).0, [0xFF, 0x00, 0x00, 0x80]);
        }
        // EMF+ vector drawing (FillRects) or plain vector records keep it off
        // the raster path.
        assert!(emf_to_raster(&emf(&record(0x400A, 0, &[0; 8]), &[])).is_none());
        let mut fill_path = 62u32.to_le_bytes().to_vec();
        fill_path.extend(8u32.to_le_bytes());
        assert!(emf_to_raster(&emf(&[], &fill_path)).is_none());
    }

    #[test]
    fn decodes_exttextoutw() {
        // 28 bytes of bounds/mode/scales, EmrText (40 bytes), then "Ab" and its Dx.
        let mut p = vec![0u8; 68];
        p[28..32].copy_from_slice(&3i32.to_le_bytes()); // reference x
        p[32..36].copy_from_slice(&24i32.to_le_bytes()); // reference y
        p[36..40].copy_from_slice(&2u32.to_le_bytes()); // chars
        p[40..44].copy_from_slice(&(8u32 + 68).to_le_bytes()); // offString
        p[64..68].copy_from_slice(&(8u32 + 72).to_le_bytes()); // offDx
        p.extend_from_slice(&[b'A', 0, b'b', 0]);
        p.extend_from_slice(&7i32.to_le_bytes());
        p.extend_from_slice(&8i32.to_le_bytes());
        match decode(84, &p) {
            EmfRecord::ExtTextOut { x, y, text, dx } => {
                assert_eq!((x, y, text.as_str(), dx), (3, 24, "Ab", vec![7, 8]));
            }
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn for_each_record_stops_at_eof() {
        let mut data = vec![0u8; 92];
        data[0..4].copy_from_slice(&1u32.to_le_bytes()); // header
        data[4..8].copy_from_slice(&92u32.to_le_bytes());
        data[40..44].copy_from_slice(&EMF_MAGIC);
        // EOF record: type=14, size=8 (minimum)
        data.extend_from_slice(&14u32.to_le_bytes());
        data.extend_from_slice(&8u32.to_le_bytes());

        let mut count = 0;
        for_each_record(&data, |_| {
            count += 1;
            true
        });
        assert_eq!(count, 2); // header + eof
    }
}
