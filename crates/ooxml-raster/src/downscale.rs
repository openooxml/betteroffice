//! Pictures past a backend's pixel cap, decoded at a reduced size instead of
//! refused. A JPEG is decoded at a reduced IDCT scale, so its full size is
//! never allocated; a PNG is box filtered row by row as it streams. Either
//! way the result fits the cap, or there is no result.

use std::borrow::Cow;
use std::io::Cursor;

use std::sync::atomic::{AtomicU64, Ordering};

use image::{ExtendedColorType, ImageDecoder as _, ImageEncoder as _, RgbaImage};

/// Pictures decoded through [`decode_reduced`], for tests.
#[doc(hidden)]
pub static REDUCED_DECODE_COUNT: AtomicU64 = AtomicU64::new(0);

/// The longest side a reduced picture is drawn at: the same bound the canvas
/// engine downscales oversized pictures to, so both engines show it at the
/// same resolution.
pub const REDUCED_MAX_SIDE: u32 = 4096;

/// How many times `max_pixels` a source may declare and still be reduced:
/// reducing reads the whole source.
pub const MAX_SOURCE_FACTOR: u64 = 8;

/// What a page keeps of a picture it has no room left for as it is.
pub const FULL_PAGE_PIXELS: u64 = 4_000_000;

/// How far a picture is reduced: the pixels kept of it, the most a JPEG is
/// decoded at before it is filtered down to them, and the most its source may
/// declare.
#[derive(Clone, Copy)]
struct Fit {
    kept: u64,
    decoded: u64,
    source: u64,
}

impl Fit {
    fn within(max_pixels: u64) -> Self {
        Self {
            kept: max_pixels,
            decoded: max_pixels,
            source: max_pixels.saturating_mul(MAX_SOURCE_FACTOR),
        }
    }
}

/// A picture on a page with no room left for it: any source the page may still
/// read, decoded with room for the IDCT scale just above any target.
const FULL_PAGE: Fit = Fit {
    kept: FULL_PAGE_PIXELS,
    decoded: 4 * FULL_PAGE_PIXELS,
    source: MAX_PAGE_REDUCED_PIXELS,
};

/// The source pixels one page reads of the pictures it reduces, beside those
/// of the pictures it decodes whole.
pub const MAX_PAGE_REDUCED_PIXELS: u64 = 268_435_456;

/// The quality a reduced JPEG is encoded with.
const REDUCED_JPEG_QUALITY: u8 = 90;

/// The longest side a reduced source may declare, JPEG's own limit. A PNG
/// row buffer grows with its width, so a wider source is refused.
pub const MAX_SOURCE_SIDE: u32 = 65_535;

/// The bytes per source column a PNG decoder holds beyond its rows.
const PNG_DECODER_COLUMN_BYTES: u64 = 80;

/// The bytes per source column a JPEG decoder holds beyond its coefficients.
const JPEG_DECODER_COLUMN_BYTES: u64 = 112;

/// Straight RGBA of a JPEG or PNG whose declared size is past `max_pixels`,
/// reduced to [`REDUCED_MAX_SIDE`] on its longer side, or less where that
/// still would not fit. `None` when no reduction fits, or the picture is not
/// a kind this can reduce while decoding.
pub fn decode_reduced(bytes: &[u8], max_pixels: u64) -> Option<(Vec<u8>, u32, u32)> {
    reduced(bytes, Fit::within(max_pixels))
}

fn reduced(bytes: &[u8], fit: Fit) -> Option<(Vec<u8>, u32, u32)> {
    REDUCED_DECODE_COUNT.fetch_add(1, Ordering::Relaxed);
    let image = if bytes.starts_with(&[0xFF, 0xD8]) {
        jpeg(bytes, fit)?
    } else if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        png(bytes, fit)?
    } else {
        return None;
    };
    let (width, height) = (image.width(), image.height());
    if u64::from(width) * u64::from(height) > fit.kept {
        return None;
    }
    Some((image.into_raw(), width, height))
}

/// Straight RGBA of a JPEG or PNG at no more than [`FULL_PAGE_PIXELS`], for a
/// page with no room left for it as it is. The page is charged the pixels it
/// reads and the bytes it keeps before it decodes; `None` when either is past
/// its limit, or the decode would hold more than `max_bytes` at a time.
pub fn decode_for_full_page(
    bytes: &[u8],
    max_bytes: u64,
    read: &mut u64,
    kept: &mut u64,
    max_kept: u64,
) -> Option<(Vec<u8>, u32, u32)> {
    let (width, height) = declared_size(bytes)?;
    // Neither a JPEG in four colors nor an interlaced PNG is reduced.
    let reduces = match jpeg_frame(bytes) {
        Some(frame) => matches!(frame.sampling.len(), 1 | 3),
        None => bytes.get(28) == Some(&0),
    };
    if !reduces {
        return None;
    }
    let (target_width, target_height) = target_size(width, height, FULL_PAGE)?;
    let (pixels, held) = cost(bytes, width, height, FULL_PAGE)?;
    let raster = u64::from(target_width) * u64::from(target_height) * 4;
    if held > max_bytes || *read + pixels > MAX_PAGE_REDUCED_PIXELS || *kept + raster > max_kept {
        return None;
    }
    *read += pixels;
    *kept += raster;
    reduced(bytes, FULL_PAGE)
}

/// A JPEG or PNG past `max_pixels` as a smaller one of its kind, a JPEG with
/// its color profile. Any other picture, and one that cannot be reduced within
/// `max_bytes` of memory, as it is.
pub fn within_pixels(bytes: &[u8], max_pixels: u64, max_bytes: u64) -> Cow<'_, [u8]> {
    reduced_picture(bytes, max_pixels, max_bytes).map_or(Cow::Borrowed(bytes), Cow::Owned)
}

fn reduced_picture(bytes: &[u8], max_pixels: u64, max_bytes: u64) -> Option<Vec<u8>> {
    let (width, height) = declared_size(bytes)?;
    if u64::from(width) * u64::from(height) <= max_pixels {
        return None;
    }
    if reduced_cost(bytes, width, height, max_pixels)?.1 > max_bytes {
        return None;
    }
    let (mut pixels, width, height) = decode_reduced(bytes, max_pixels)?;
    let mut reduced = Vec::new();
    if bytes.starts_with(&[0xFF, 0xD8]) {
        let decoder = image::codecs::jpeg::JpegDecoder::new(Cursor::new(bytes)).ok();
        let gray = decoder
            .as_ref()
            .is_some_and(|decoder| decoder.color_type() == image::ColorType::L8);
        let samples = if gray { 1 } else { 3 };
        for at in 0..pixels.len() / 4 {
            pixels.copy_within(at * 4..at * 4 + samples, at * samples);
        }
        pixels.truncate(pixels.len() / 4 * samples);
        let mut encoder =
            image::codecs::jpeg::JpegEncoder::new_with_quality(&mut reduced, REDUCED_JPEG_QUALITY);
        if let Some(profile) = decoder.and_then(|mut decoder| decoder.icc_profile().ok()?) {
            encoder.set_icc_profile(profile).ok()?;
        }
        let color = if gray {
            ExtendedColorType::L8
        } else {
            ExtendedColorType::Rgb8
        };
        encoder.write_image(&pixels, width, height, color).ok()?;
    } else {
        image::codecs::png::PngEncoder::new(&mut reduced)
            .write_image(&pixels, width, height, ExtendedColorType::Rgba8)
            .ok()?;
    }
    Some(reduced)
}

/// The size a JPEG or PNG declares, read from its header.
pub fn declared_size(bytes: &[u8]) -> Option<(u32, u32)> {
    if bytes.starts_with(&[0xFF, 0xD8]) {
        return jpeg_frame(bytes).map(|frame| (frame.width, frame.height));
    }
    if !bytes.starts_with(b"\x89PNG\r\n\x1a\n") || bytes.get(12..16)? != b"IHDR" {
        return None;
    }
    let (width, rest) = bytes.get(16..)?.split_first_chunk()?;
    Some((
        u32::from_be_bytes(*width),
        u32::from_be_bytes(*rest.first_chunk()?),
    ))
}

/// The size a `width` x `height` picture is reduced to: the canvas engine's
/// rule (scale the longer side to [`REDUCED_MAX_SIDE`], flooring each side),
/// shrunk further only where that would not fit `max_pixels`. `None` for a
/// source past [`MAX_SOURCE_FACTOR`] times `max_pixels`.
pub fn reduced_size(width: u32, height: u32, max_pixels: u64) -> Option<(u32, u32)> {
    target_size(width, height, Fit::within(max_pixels))
}

fn target_size(width: u32, height: u32, fit: Fit) -> Option<(u32, u32)> {
    let longer = width.max(height);
    if width == 0
        || height == 0
        || longer > MAX_SOURCE_SIDE
        || fit.kept == 0
        || u64::from(width) * u64::from(height) > fit.source
    {
        return None;
    }
    let size = |factor: f64| {
        (
            ((f64::from(width) * factor).floor() as u32).max(1),
            ((f64::from(height) * factor).floor() as u32).max(1),
        )
    };
    let mut factor = if longer > REDUCED_MAX_SIDE {
        f64::from(REDUCED_MAX_SIDE) / f64::from(longer)
    } else {
        1.0
    };
    let (mut target_width, mut target_height) = size(factor);
    while u64::from(target_width) * u64::from(target_height) > fit.kept {
        factor *= 0.95;
        (target_width, target_height) = size(factor);
    }
    Some((target_width, target_height))
}

/// What [`decode_reduced`] costs for a `width` x `height` source: the source
/// pixels it reads, charged as decode work the way a whole decode is, and the
/// most bytes it holds at a time. A PNG holds its raw, previous and expanded
/// rows beside the reduced raster with the box filter's row of sums and counts.
/// A JPEG first holds its coefficients, all of a progressive one and a row of
/// MCUs of a baseline one, and its pixels at the IDCT scale twice, as planes
/// and as one picture; then that picture beside the raster.
pub fn reduced_cost(bytes: &[u8], width: u32, height: u32, max_pixels: u64) -> Option<(u64, u64)> {
    cost(bytes, width, height, Fit::within(max_pixels))
}

fn cost(bytes: &[u8], width: u32, height: u32, fit: Fit) -> Option<(u64, u64)> {
    let (target_width, target_height) = target_size(width, height, fit)?;
    let raster =
        (u64::from(target_width) * u64::from(target_height) + u64::from(target_width) * 9) * 4;
    let held = if bytes.starts_with(&[0xFF, 0xD8]) {
        let frame = jpeg_frame(bytes)?;
        let mut decoder = jpeg_decoder::Decoder::new(bytes);
        decoder.read_info().ok()?;
        let (width, height) = idct_size(&mut decoder, target_width, target_height, fit.decoded)?;
        let decoded = u64::from(width) * u64::from(height) * frame.sampling.len() as u64;
        let coefficients = if frame.progressive {
            frame.coefficient_bytes()
        } else {
            frame.mcu_row_bytes()
        };
        let columns = u64::from(frame.width) * JPEG_DECODER_COLUMN_BYTES;
        (coefficients + columns + 2 * decoded).max(decoded + raster)
    } else {
        png_row_bytes(bytes, width)? + raster
    };
    Some((u64::from(width) * u64::from(height), held))
}

/// The bytes a streaming PNG decode holds at the source width: the raw row
/// and the previous one it unfilters against, the row expanded to 8-bit RGBA,
/// and the decoder's own buffers. `None` when the header is not a PNG one.
fn png_row_bytes(bytes: &[u8], width: u32) -> Option<u64> {
    if !bytes.starts_with(b"\x89PNG\r\n\x1a\n") || bytes.get(12..16)? != b"IHDR" {
        return None;
    }
    let depth = u64::from(*bytes.get(24)?);
    let channels = match *bytes.get(25)? {
        0 | 3 => 1,
        2 => 3,
        4 => 2,
        6 => 4,
        _ => return None,
    };
    let raw = (u64::from(width) * channels * depth).div_ceil(8) + 1;
    Some(raw * 2 + u64::from(width) * (4 + PNG_DECODER_COLUMN_BYTES))
}

/// A JPEG frame header: its size, whether it is progressive, and each
/// component's sampling factors.
struct JpegFrame {
    width: u32,
    height: u32,
    progressive: bool,
    sampling: Vec<(u32, u32)>,
}

impl JpegFrame {
    /// The bytes of one row of MCUs of 16-bit coefficients for every
    /// component, at the full source width: what a baseline decode holds while
    /// it decodes, whatever scale it outputs.
    fn mcu_row_bytes(&self) -> u64 {
        let horizontal = self
            .sampling
            .iter()
            .map(|(h, _)| *h)
            .max()
            .unwrap_or(1)
            .max(1);
        let across = u64::from(self.width.div_ceil(8 * horizontal));
        self.sampling
            .iter()
            .map(|(h, v)| across * u64::from(*h) * u64::from(*v) * 64 * 2)
            .sum()
    }

    /// The bytes of the 16-bit DCT coefficients a progressive decode holds for
    /// every block of every component, padded to whole MCUs.
    fn coefficient_bytes(&self) -> u64 {
        let horizontal = self
            .sampling
            .iter()
            .map(|(h, _)| *h)
            .max()
            .unwrap_or(1)
            .max(1);
        let vertical = self
            .sampling
            .iter()
            .map(|(_, v)| *v)
            .max()
            .unwrap_or(1)
            .max(1);
        let across = u64::from(self.width.div_ceil(8 * horizontal));
        let down = u64::from(self.height.div_ceil(8 * vertical));
        self.sampling
            .iter()
            .map(|(h, v)| across * u64::from(*h) * down * u64::from(*v) * 64 * 2)
            .sum()
    }
}

fn jpeg_frame(bytes: &[u8]) -> Option<JpegFrame> {
    let mut at = 2;
    while at + 4 <= bytes.len() {
        if bytes[at] != 0xFF {
            return None;
        }
        let marker = bytes[at + 1];
        if marker == 0xFF {
            at += 1;
            continue;
        }
        if marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
            at += 2;
            continue;
        }
        // No marker: the decoder reads on right behind it, so that it may find another frame.
        if marker == 0x00 {
            return None;
        }
        let length = usize::from(u16::from_be_bytes([bytes[at + 2], bytes[at + 3]]));
        if (0xC0..=0xCF).contains(&marker) && !matches!(marker, 0xC4 | 0xC8 | 0xCC) {
            // A lossless picture is decoded whole, whatever scale is asked for.
            if matches!(marker, 0xC3 | 0xC7 | 0xCB | 0xCF) {
                return None;
            }
            let frame = bytes.get(at + 4..at + 2 + length)?;
            let count = usize::from(*frame.get(5)?);
            let sampling = (0..count)
                .map(|index| {
                    let factors = *frame.get(6 + index * 3 + 1)?;
                    Some((
                        u32::from(factors >> 4).max(1),
                        u32::from(factors & 0x0F).max(1),
                    ))
                })
                .collect::<Option<Vec<_>>>()?;
            return Some(JpegFrame {
                height: u32::from(u16::from_be_bytes([*frame.get(1)?, *frame.get(2)?])),
                width: u32::from(u16::from_be_bytes([*frame.get(3)?, *frame.get(4)?])),
                progressive: matches!(marker, 0xC2 | 0xC6 | 0xCA | 0xCE),
                sampling,
            });
        }
        at += 2 + length;
    }
    None
}

/// The size a JPEG is decoded at: the smallest IDCT scale that covers the
/// target, or a smaller one where that is past `max_pixels`.
fn idct_size<R: std::io::Read>(
    decoder: &mut jpeg_decoder::Decoder<R>,
    target_width: u32,
    target_height: u32,
    max_pixels: u64,
) -> Option<(u32, u32)> {
    let mut request = (target_width, target_height);
    loop {
        let (width, height) = decoder
            .scale(
                u16::try_from(request.0).ok()?,
                u16::try_from(request.1).ok()?,
            )
            .ok()?;
        if u64::from(width) * u64::from(height) <= max_pixels {
            return Some((u32::from(width), u32::from(height)));
        }
        if request == (1, 1) {
            return None;
        }
        request = ((request.0 / 2).max(1), (request.1 / 2).max(1));
    }
}

fn jpeg(bytes: &[u8], fit: Fit) -> Option<RgbaImage> {
    let mut decoder = jpeg_decoder::Decoder::new(bytes);
    decoder.read_info().ok()?;
    let info = decoder.info()?;
    let (target_width, target_height) =
        target_size(u32::from(info.width), u32::from(info.height), fit)?;
    let (width, height) = idct_size(&mut decoder, target_width, target_height, fit.decoded)?;
    let samples = match decoder.info()?.pixel_format {
        jpeg_decoder::PixelFormat::RGB24 => 3,
        jpeg_decoder::PixelFormat::L8 => 1,
        _ => return None,
    };
    let pixels = decoder.decode().ok()?;
    drop(decoder);
    let (out_width, out_height) = (target_width.min(width), target_height.min(height));
    let mut reducer = BoxReducer::new(width, height, out_width, out_height);
    let stride = width as usize * samples;
    if pixels.len() < stride * height as usize {
        return None;
    }
    for row in pixels.chunks_exact(stride).take(height as usize) {
        reducer.push_row(row, samples)?;
    }
    drop(pixels);
    reducer.finish()
}

fn png(bytes: &[u8], fit: Fit) -> Option<RgbaImage> {
    let mut decoder = png::Decoder::new(Cursor::new(bytes));
    decoder.set_transformations(png::Transformations::EXPAND | png::Transformations::STRIP_16);
    let mut reader = decoder.read_info().ok()?;
    let info = reader.info();
    if info.interlaced {
        return None;
    }
    let (width, height) = (info.width, info.height);
    let (target_width, target_height) = target_size(width, height, fit)?;
    let (color, depth) = reader.output_color_type();
    if depth != png::BitDepth::Eight {
        return None;
    }
    let samples = color.samples();
    let mut reducer = BoxReducer::new(width, height, target_width, target_height);
    while let Some(row) = reader.next_row().ok()? {
        reducer.push_row(row.data(), samples)?;
    }
    reducer.finish()
}

/// An alpha-weighted box filter fed one source row at a time: it holds one
/// row of sums and the reduced raster, never the source.
struct BoxReducer {
    width: u32,
    height: u32,
    target_width: u32,
    target_height: u32,
    sums: Vec<f64>,
    counts: Vec<u32>,
    output: Vec<u8>,
    current: usize,
    rows: u32,
}

impl BoxReducer {
    fn new(width: u32, height: u32, target_width: u32, target_height: u32) -> Self {
        Self {
            width,
            height,
            target_width,
            target_height,
            sums: vec![0.0; target_width as usize * 4],
            counts: vec![0; target_width as usize],
            output: vec![0; target_width as usize * target_height as usize * 4],
            current: 0,
            rows: 0,
        }
    }

    /// Adds the next source row of 8-bit gray, gray-alpha, RGB or RGBA pixels.
    fn push_row(&mut self, row: &[u8], samples: usize) -> Option<()> {
        let target_row = (u64::from(self.rows) * u64::from(self.target_height)
            / u64::from(self.height))
        .min(u64::from(self.target_height) - 1) as usize;
        if target_row != self.current {
            self.flush();
            self.current = target_row;
        }
        for (x, pixel) in row
            .chunks_exact(samples)
            .take(self.width as usize)
            .enumerate()
        {
            let (red, green, blue, alpha) = match *pixel {
                [gray] => (gray, gray, gray, 255),
                [gray, alpha] => (gray, gray, gray, alpha),
                [red, green, blue] => (red, green, blue, 255),
                [red, green, blue, alpha] => (red, green, blue, alpha),
                _ => return None,
            };
            let column = (x as u64 * u64::from(self.target_width) / u64::from(self.width)) as usize;
            let at = column * 4;
            let weight = f64::from(alpha);
            self.sums[at] += f64::from(red) * weight;
            self.sums[at + 1] += f64::from(green) * weight;
            self.sums[at + 2] += f64::from(blue) * weight;
            self.sums[at + 3] += weight;
            self.counts[column] += 1;
        }
        self.rows += 1;
        Some(())
    }

    /// The reduced raster, or `None` when the source ended early.
    fn finish(mut self) -> Option<RgbaImage> {
        if self.rows != self.height {
            return None;
        }
        self.flush();
        RgbaImage::from_raw(self.target_width, self.target_height, self.output)
    }

    /// Writes the current reduced row from its sums and clears them.
    fn flush(&mut self) {
        let row_bytes = self.target_width as usize * 4;
        let row = &mut self.output[self.current * row_bytes..][..row_bytes];
        for (column, count) in self.counts.iter_mut().enumerate() {
            let at = column * 4;
            let alpha = self.sums[at + 3];
            if *count > 0 && alpha > 0.0 {
                for channel in 0..3 {
                    row[at + channel] = (self.sums[at + channel] / alpha).round() as u8;
                }
                row[at + 3] = (alpha / f64::from(*count)).round() as u8;
            }
            self.sums[at..at + 4].fill(0.0);
            *count = 0;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const CAP: u64 = 33_554_432;

    fn jpeg_of(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = Vec::new();
        image::codecs::jpeg::JpegEncoder::new(&mut bytes)
            .encode_image(&image::RgbImage::from_pixel(
                width,
                height,
                image::Rgb([200, 40, 10]),
            ))
            .expect("jpeg");
        bytes
    }

    fn png_of(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut bytes, width, height);
            encoder.set_color(png::ColorType::Rgba);
            let mut writer = encoder.write_header().expect("png header");
            let mut stream = writer.stream_writer().expect("png stream");
            let row = [0x11_u8, 0x66, 0xcc, 0xff].repeat(width as usize);
            for _ in 0..height {
                std::io::Write::write_all(&mut stream, &row).expect("png row");
            }
            stream.finish().expect("png finish");
        }
        bytes
    }

    #[test]
    fn the_reduced_size_is_the_canvas_engines() {
        for ((width, height), expected) in [
            ((8590, 4613), (4096, 2199)),
            ((5750, 7795), (3021, 4096)),
            ((8022, 7594), (4096, 3877)),
            ((4958, 7017), (2894, 4096)),
        ] {
            assert_eq!(reduced_size(width, height, CAP), Some(expected));
        }
    }

    #[test]
    fn a_jpeg_past_its_budget_decodes_reduced_within_it() {
        let (pixels, width, height) = decode_reduced(&jpeg_of(640, 480), 160_000).expect("reduced");
        assert!(u64::from(width) * u64::from(height) <= 160_000);
        assert_eq!(pixels.len(), width as usize * height as usize * 4);
        assert!(pixels[0] > 150 && pixels[1] < 90 && pixels[3] == 255);
    }

    #[test]
    fn a_jpeg_whose_header_is_past_what_a_reduction_may_read_is_refused() {
        let mut bytes = jpeg_of(16, 16);
        let at = bytes
            .windows(2)
            .position(|marker| marker == [0xFF, 0xC0])
            .expect("frame header");
        bytes[at + 5..at + 9].copy_from_slice(&[0xEA, 0x60, 0xEA, 0x60]);
        assert!(decode_reduced(&bytes, CAP).is_none());
        assert_eq!(reduced_cost(&bytes, 60_000, 60_000, CAP), None);
    }

    #[test]
    fn a_progressive_jpeg_is_charged_its_source_sized_coefficients() {
        let mut bytes = jpeg_of(16, 16);
        let at = bytes
            .windows(2)
            .position(|marker| marker == [0xFF, 0xC0])
            .expect("frame header");
        bytes[at + 1] = 0xC2;
        bytes[at + 5..at + 9].copy_from_slice(&8000u16.to_be_bytes().repeat(2));
        let (pixels, cost) = reduced_cost(&bytes, 8000, 8000, 40_000_000).expect("cost");
        assert_eq!(pixels, 64_000_000);
        let frame = jpeg_frame(&bytes).expect("frame");
        assert!(frame.progressive);
        assert!(cost >= frame.coefficient_bytes());
        assert!(frame.coefficient_bytes() >= 64_000_000 * 2);
    }

    #[test]
    fn a_full_page_keeps_a_picture_smaller_and_pays_for_it_first() {
        let mut png = Vec::new();
        image::codecs::png::PngEncoder::new(&mut png)
            .write_image(&vec![90; 3000 * 2000], 3000, 2000, ExtendedColorType::L8)
            .unwrap();
        let photo = jpeg_of(3000, 2000);
        for picture in [&png, &photo] {
            let (mut read, mut kept) = (0, 100);
            let (pixels, width, height) =
                decode_for_full_page(picture, u64::MAX, &mut read, &mut kept, u64::MAX).unwrap();
            let drawn = u64::from(width) * u64::from(height);
            assert_eq!((width, height), (2443, 1629));
            assert_eq!((read, kept), (6_000_000, 100 + drawn * 4));
            assert_eq!(pixels.len() as u64, drawn * 4);
            for (read, kept, max_bytes) in [
                (MAX_PAGE_REDUCED_PIXELS - 5_999_999, 0, u64::MAX),
                (0, 1, u64::MAX),
                (0, 0, 1_000),
            ] {
                let mut spent = (read, kept);
                let (read, kept) = (&mut spent.0, &mut spent.1);
                assert!(decode_for_full_page(picture, max_bytes, read, kept, drawn * 4).is_none());
            }
        }
        let small = jpeg_of(16, 8);
        let (_, width, height) =
            decode_for_full_page(&small, u64::MAX, &mut 0, &mut 0, u64::MAX).unwrap();
        assert_eq!((width, height), (16, 8));
        let huge = jpeg_of(8000, 4200);
        let (_, width, height) =
            decode_for_full_page(&huge, u64::MAX, &mut 0, &mut 0, u64::MAX).unwrap();
        assert!(u64::from(width) * u64::from(height) <= FULL_PAGE_PIXELS);
    }

    #[test]
    fn a_full_page_does_not_pay_for_a_kind_that_is_not_reduced() {
        let mut interlaced = Vec::new();
        image::codecs::png::PngEncoder::new(&mut interlaced)
            .write_image(&[90; 64], 8, 8, ExtendedColorType::L8)
            .unwrap();
        interlaced[28] = 1;
        let photo = jpeg_of(1600, 1200);
        let frame = photo
            .windows(2)
            .position(|marker| marker == [0xFF, 0xC0])
            .unwrap();
        let mut four_colors = photo[..frame].to_vec();
        four_colors.extend([0xFF, 0xC0, 0, 20, 8, 4, 176, 6, 64, 4]);
        four_colors.extend((1..=4).flat_map(|id| [id, 0x11, 0]));
        four_colors.extend(&photo[frame + 19..]);
        for picture in [&interlaced, &four_colors] {
            assert!(declared_size(picture).is_some());
            let (mut read, mut kept) = (0, 0);
            assert!(
                decode_for_full_page(picture, u64::MAX, &mut read, &mut kept, u64::MAX).is_none()
            );
            assert_eq!((read, kept), (0, 0));
        }
    }

    #[test]
    fn a_lossless_jpeg_is_not_reduced() {
        let photo = jpeg_of(1600, 1200);
        assert!(matches!(
            within_pixels(&photo, 300_000, u64::MAX),
            Cow::Owned(_)
        ));
        let frame = photo.windows(2).position(|pair| pair == [0xFF, 0xC0]);
        for marker in [0xC3, 0xC7, 0xCB, 0xCF] {
            let mut lossless = photo.clone();
            lossless[frame.unwrap() + 1] = marker;
            assert_eq!(reduced_cost(&lossless, 1600, 1200, 300_000), None);
            assert!(matches!(
                within_pixels(&lossless, 300_000, u64::MAX),
                Cow::Borrowed(_)
            ));
        }
    }

    #[test]
    fn a_jpeg_that_hides_a_frame_from_the_estimate_is_not_reduced() {
        let photo = jpeg_of(1600, 1200);
        let frame = [
            0xFF, 0xC3, 0, 17, 8, 0x40, 0, 0x40, 0, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0,
        ];
        let mut hidden = vec![0xFF, 0xD8, 0xFF, 0x00, 0, 2 + frame.len() as u8];
        hidden.extend(frame);
        hidden.extend(&photo[2..]);
        assert!(jpeg_frame(&photo).is_some());
        assert!(jpeg_frame(&hidden).is_none());
        assert!(matches!(
            within_pixels(&hidden, 300_000, u64::MAX),
            Cow::Borrowed(_)
        ));
    }

    #[test]
    fn a_reduced_jpeg_is_charged_what_it_holds_at_a_time() {
        let photo = jpeg_of(1600, 1200);
        let (width, height) = reduced_size(1600, 1200, 300_000).unwrap();
        let raster = u64::from(width) * u64::from(height) * 4 + u64::from(width) * 36;
        let frame = jpeg_frame(&photo).unwrap();
        let decoded = 400 * 300 * 3;
        let decoding = frame.mcu_row_bytes() + 1600 * JPEG_DECODER_COLUMN_BYTES + 2 * decoded;
        assert_eq!(
            reduced_cost(&photo, 1600, 1200, 300_000),
            Some((1_920_000, decoding.max(decoded + raster)))
        );
    }

    #[test]
    fn a_source_wider_than_a_jpeg_may_be_is_refused_from_its_header() {
        assert_eq!(reduced_size(MAX_SOURCE_SIDE + 1, 1, CAP), None);
        assert!(reduced_size(MAX_SOURCE_SIDE, 2, CAP).is_some());
    }

    #[test]
    fn a_png_past_its_budget_streams_into_a_reduced_raster() {
        let (pixels, width, height) = decode_reduced(&png_of(400, 300), 60_000).expect("reduced");
        assert!(u64::from(width) * u64::from(height) <= 60_000);
        let (whole, rest) = pixels.as_chunks::<4>();
        assert!(rest.is_empty());
        assert!(whole.iter().all(|pixel| *pixel == [0x11, 0x66, 0xcc, 0xff]));
    }

    #[test]
    fn a_photo_is_reduced_as_its_pixels_are_stored() {
        let mut photo = include_bytes!("../tests/fixtures/quarters.jpg").to_vec();
        photo[30] = 6;
        let (pixels, width, height) = decode_reduced(&photo, 20_000).expect("reduced");
        assert!(width > height);
        let corner = |x: u32, y: u32| {
            let at = ((y * width + x) * 4) as usize;
            [pixels[at] > 128, pixels[at + 1] > 128, pixels[at + 2] > 128]
        };
        assert_eq!(corner(4, 4), [true, false, false]);
        assert_eq!(corner(width - 5, 4), [false, true, false]);
        assert_eq!(corner(4, height - 5), [false, false, true]);
    }

    const QUARTERS: &[u8] = include_bytes!("../tests/fixtures/quarters.jpg");

    #[test]
    fn a_picture_within_the_cap_and_any_other_kind_stay_as_they_are() {
        for (bytes, cap) in [
            (QUARTERS, CAP),
            (b"GIF89a\x40\x1f\x40\x1f\0\0\0".as_slice(), 1),
            (b"\xff\xd8\xff", 1),
            (b"", 1),
        ] {
            let kept = within_pixels(bytes, cap, u64::MAX);
            assert!(matches!(kept, Cow::Borrowed(same) if same == bytes));
        }
    }

    #[test]
    fn a_photo_past_the_cap_stays_a_photo_of_its_colors() {
        let profile = b"ICC_PROFILE\0\x01\x01the profile of a phone";
        let mut photo = QUARTERS[..2].to_vec();
        photo.extend([0xff, 0xe2, 0, profile.len() as u8 + 2]);
        photo.extend(profile);
        photo.extend(&QUARTERS[2..]);
        let orientation = photo.len() - QUARTERS.len() + 30;
        photo[orientation] = 6;
        let reduced = within_pixels(&photo, 20_000, u64::MAX);
        let frame = jpeg_frame(&reduced).unwrap();
        assert!(frame.width > frame.height && frame.width * frame.height <= 20_000);
        assert!(reduced.windows(profile.len()).any(|part| part == profile));
        assert!(!reduced.windows(4).any(|part| part == b"Exif"));
        let pixels = image::load_from_memory(&reduced).unwrap().into_rgb8();
        let corner = |x: u32, y: u32| pixels.get_pixel(x, y).0.map(|sample| sample > 128);
        let (right, bottom) = (frame.width - 5, frame.height - 5);
        assert_eq!(corner(4, 4), [true, false, false]);
        assert_eq!(corner(right, 4), [false, true, false]);
        assert_eq!(corner(4, bottom), [false, false, true]);
    }

    #[test]
    fn a_gray_photo_past_the_cap_stays_gray() {
        let mut gray = Vec::new();
        image::codecs::jpeg::JpegEncoder::new(&mut gray)
            .encode_image(&image::GrayImage::from_pixel(200, 100, image::Luma([90])))
            .unwrap();
        let reduced = within_pixels(&gray, 5_000, u64::MAX);
        assert_eq!(jpeg_frame(&reduced).unwrap().sampling.len(), 1);
        let reduced = image::load_from_memory(&reduced).unwrap().into_luma8();
        assert!(reduced.pixels().all(|pixel| pixel.0[0].abs_diff(90) < 3));
    }

    #[test]
    fn a_png_past_the_cap_stays_lossless_and_see_through() {
        let mut deep = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut deep, 200, 100);
            encoder.set_color(png::ColorType::Rgba);
            encoder.set_depth(png::BitDepth::Sixteen);
            let pixel = [0x11, 0, 0x66, 0, 0xcc, 0, 0x80, 0];
            let mut writer = encoder.write_header().unwrap();
            writer.write_image_data(&pixel.repeat(20_000)).unwrap();
        }
        let mut see_through = png_of(200, 100);
        for (picture, color) in [
            (deep.as_slice(), [0x11, 0x66, 0xcc, 0x80]),
            (see_through.as_mut_slice(), [0x11, 0x66, 0xcc, 0xff]),
        ] {
            let reduced = within_pixels(picture, 5_000, u64::MAX);
            assert!(reduced.starts_with(b"\x89PNG"));
            let reduced = image::load_from_memory(&reduced).unwrap().into_rgba8();
            assert!(reduced.width() * reduced.height() <= 5_000);
            assert!(reduced.pixels().all(|pixel| pixel.0 == color));
        }
    }

    #[test]
    fn a_picture_past_the_cap_that_cannot_be_reduced_stays_as_it_is() {
        let cmyk = include_bytes!("../tests/fixtures/cmyk.jpg").as_slice();
        for (picture, max_bytes) in [
            (cmyk, u64::MAX),
            (QUARTERS, 1_000),
            (&QUARTERS[..400], u64::MAX),
        ] {
            assert!(declared_size(picture).is_some());
            assert_eq!(&*within_pixels(picture, 20_000, max_bytes), picture);
        }
    }
}
