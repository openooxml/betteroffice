use std::collections::HashMap;
use std::io::Cursor;

/// Encoded image bytes keyed by the `asset_id` an image command carries.
pub type ImageMap<'a> = HashMap<&'a str, &'a [u8]>;

const PNG_SIGNATURE: &[u8] = b"\x89PNG\r\n\x1a\n";
const PNG_END: &[u8] = &[0, 0, 0, 0, b'I', b'E', b'N', b'D', 0xae, 0x42, 0x60, 0x82];

const MAX_IMAGE_PIXELS: u64 = 33_554_432;
const MAX_FRAME_IMAGE_PIXELS: u64 = 67_108_864;
const MAX_IMAGE_BYTES: u64 = 268_435_456;
const MAX_FRAME_IMAGE_BYTES: u64 = 536_870_912;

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

pub(crate) fn decode_rgba(
    bytes: &[u8],
    pixels_used: &mut u64,
    bytes_used: &mut u64,
    max_dimension: u32,
) -> image::ImageResult<image::RgbaImage> {
    use image::ImageDecoder as _;
    use image::error::{LimitError, LimitErrorKind};

    let bytes = png_with_end(bytes);
    let mut reader = image::ImageReader::new(Cursor::new(bytes.as_ref())).with_guessed_format()?;
    let mut header_limits = image::Limits::default();
    header_limits.max_alloc =
        Some(MAX_IMAGE_BYTES.min(MAX_FRAME_IMAGE_BYTES.saturating_sub(*bytes_used)));
    reader.limits(header_limits);
    let mut decoder = reader.into_decoder()?;
    let (width, height) = decoder.dimensions();
    let pixels = u64::from(width) * u64::from(height);
    let cost = decoder
        .total_bytes()
        .saturating_add(pixels.saturating_mul(4));
    if width.max(height) > max_dimension
        || pixels > MAX_IMAGE_PIXELS
        || cost > MAX_IMAGE_BYTES
        || *pixels_used + pixels > MAX_FRAME_IMAGE_PIXELS
        || *bytes_used + cost > MAX_FRAME_IMAGE_BYTES
    {
        return Err(image::ImageError::Limits(LimitError::from_kind(
            LimitErrorKind::InsufficientMemory,
        )));
    }
    *pixels_used += pixels;
    *bytes_used += cost;
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(width);
    limits.max_image_height = Some(height);
    limits.max_alloc = Some(cost);
    decoder.set_limits(limits)?;
    let orientation = decoder.orientation()?;
    let mut decoded = image::DynamicImage::from_decoder(decoder)?;
    decoded.apply_orientation(orientation);
    Ok(decoded.into_rgba8())
}
