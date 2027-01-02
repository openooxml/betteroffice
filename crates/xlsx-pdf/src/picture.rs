use std::collections::HashMap;
use std::io::Cursor;

use xlsx_render::ImageTurn;

use crate::geom::Transform;

/// Encoded image bytes keyed by the `asset_id` an image command carries.
pub type ImageMap<'a> = HashMap<&'a str, &'a [u8]>;

const PNG_SIGNATURE: &[u8] = b"\x89PNG\r\n\x1a\n";
const PNG_END: &[u8] = &[0, 0, 0, 0, b'I', b'E', b'N', b'D', 0xae, 0x42, 0x60, 0x82];

const MAX_IMAGE_PIXELS: u64 = 33_554_432;
const MAX_FRAME_IMAGE_PIXELS: u64 = 67_108_864;
const MAX_IMAGE_BYTES: u64 = 268_435_456;
const MAX_FRAME_IMAGE_BYTES: u64 = 536_870_912;
/// The pixels one frame reads of pictures past [`MAX_IMAGE_PIXELS`], beside those of the others.
#[cfg(not(target_arch = "wasm32"))]
const MAX_FRAME_REDUCED_PIXELS: u64 = 8 * MAX_IMAGE_PIXELS;

/// Why a picture is left out.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PictureReason {
    Missing,
    DecodeFailed,
    TooLarge,
    Budget,
}

impl PictureReason {
    /// The stable report name.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Missing => "missing",
            Self::DecodeFailed => "decode-failed",
            Self::TooLarge => "too-large",
            Self::Budget => "budget",
        }
    }
}

/// Appends the missing IEND chunk to a PNG that has image data but was cut off
/// before its terminator.
pub fn png_with_end(bytes: &[u8]) -> std::borrow::Cow<'_, [u8]> {
    let Some(mut rest) = bytes.strip_prefix(PNG_SIGNATURE) else {
        return bytes.into();
    };
    let mut image_data = false;
    while !rest.is_empty() {
        let Some((header, body)) = rest.split_first_chunk::<8>() else {
            return bytes.into();
        };
        let length = u32::from_be_bytes([header[0], header[1], header[2], header[3]]) as usize;
        let kind = &header[4..];
        if kind == b"IEND" {
            return bytes.into();
        }
        image_data |= kind == b"IDAT";
        let Some(next) = length.checked_add(4).and_then(|chunk| body.get(chunk..)) else {
            return bytes.into();
        };
        rest = next;
    }
    if !image_data {
        return bytes.into();
    }
    [bytes, PNG_END].concat().into()
}

/// The rect to paint a picture of `rect` in and the transform that turns it; an unturned one stays
/// where it is.
pub(crate) fn turned(turn: ImageTurn, rect: xlsx_render::Rect) -> (xlsx_render::Rect, Transform) {
    if turn.is_none() {
        return (rect, Transform::identity());
    }
    let (x, y) = (rect.w / 2.0, rect.h / 2.0);
    let [a, b, c, d] = turn.matrix();
    let middle = Transform::from_row(a, b, c, d, rect.x + x, rect.y + y);
    (
        xlsx_render::Rect {
            x: -x,
            y: -y,
            ..rect
        },
        middle,
    )
}

pub(crate) fn decode_rgba(
    bytes: &[u8],
    pixels_used: &mut u64,
    bytes_used: &mut u64,
    reduced_pixels: &mut u64,
    max_dimension: u32,
) -> Result<image::RgbaImage, PictureReason> {
    use image::ImageDecoder as _;

    let refused = |error| match error {
        image::ImageError::Limits(_) => PictureReason::TooLarge,
        _ => PictureReason::DecodeFailed,
    };
    let bytes = png_with_end(bytes);
    let mut reader = image::ImageReader::new(Cursor::new(bytes.as_ref()))
        .with_guessed_format()
        .map_err(|_| PictureReason::DecodeFailed)?;
    let mut header_limits = image::Limits::default();
    header_limits.max_alloc =
        Some(MAX_IMAGE_BYTES.min(MAX_FRAME_IMAGE_BYTES.saturating_sub(*bytes_used)));
    reader.limits(header_limits);
    let mut decoder = reader.into_decoder().map_err(refused)?;
    let (width, height) = decoder.dimensions();
    let pixels = u64::from(width) * u64::from(height);
    if pixels > MAX_IMAGE_PIXELS {
        return decode_reduced(&bytes, width, height, bytes_used, reduced_pixels);
    }
    let cost = decoder
        .total_bytes()
        .saturating_add(pixels.saturating_mul(4));
    if width.max(height) > max_dimension || cost > MAX_IMAGE_BYTES {
        return Err(PictureReason::TooLarge);
    }
    if *pixels_used + pixels > MAX_FRAME_IMAGE_PIXELS || *bytes_used + cost > MAX_FRAME_IMAGE_BYTES
    {
        return Err(PictureReason::Budget);
    }
    *pixels_used += pixels;
    *bytes_used += cost;
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(width);
    limits.max_image_height = Some(height);
    limits.max_alloc = Some(cost);
    decoder.set_limits(limits).map_err(refused)?;
    image::DynamicImage::from_decoder(decoder)
        .map(image::DynamicImage::into_rgba8)
        .map_err(refused)
}

/// What the PDF writer is given of a JPEG or PNG: its bytes, or those of a smaller one where it is
/// past [`MAX_IMAGE_PIXELS`]. The reducer is native only.
pub(crate) fn for_writer(bytes: &[u8]) -> std::borrow::Cow<'_, [u8]> {
    #[cfg(not(target_arch = "wasm32"))]
    {
        ooxml_raster::downscale::within_pixels(bytes, MAX_IMAGE_PIXELS, MAX_IMAGE_BYTES)
    }
    #[cfg(target_arch = "wasm32")]
    {
        std::borrow::Cow::Borrowed(bytes)
    }
}

#[cfg(target_arch = "wasm32")]
fn decode_reduced(
    _bytes: &[u8],
    _width: u32,
    _height: u32,
    _bytes_used: &mut u64,
    _reduced_pixels: &mut u64,
) -> Result<image::RgbaImage, PictureReason> {
    Err(PictureReason::TooLarge)
}

/// A JPEG or PNG past [`MAX_IMAGE_PIXELS`], which charges the frame the bytes it keeps, so that
/// it takes no pixels from the other pictures.
#[cfg(not(target_arch = "wasm32"))]
fn decode_reduced(
    bytes: &[u8],
    width: u32,
    height: u32,
    bytes_used: &mut u64,
    reduced_pixels: &mut u64,
) -> Result<image::RgbaImage, PictureReason> {
    let size = ooxml_raster::downscale::reduced_size(width, height, MAX_IMAGE_PIXELS);
    let cost = ooxml_raster::downscale::reduced_cost(bytes, width, height, MAX_IMAGE_PIXELS);
    let (Some((kept_width, kept_height)), Some((read, cost))) = (size, cost) else {
        return Err(PictureReason::TooLarge);
    };
    if cost > MAX_IMAGE_BYTES {
        return Err(PictureReason::TooLarge);
    }
    let kept = u64::from(kept_width) * u64::from(kept_height) * 4;
    if *reduced_pixels + read > MAX_FRAME_REDUCED_PIXELS
        || *bytes_used + kept > MAX_FRAME_IMAGE_BYTES
    {
        return Err(PictureReason::Budget);
    }
    *reduced_pixels += read;
    *bytes_used += kept;
    ooxml_raster::downscale::decode_reduced(bytes, MAX_IMAGE_PIXELS)
        .and_then(|(data, width, height)| image::RgbaImage::from_raw(width, height, data))
        .ok_or(PictureReason::DecodeFailed)
}
