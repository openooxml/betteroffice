#[cfg(feature = "pdf")]
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::io::Cursor;

use ooxml_drawingml::camera::QuarterTurn;
#[cfg(not(target_arch = "wasm32"))]
use ooxml_raster::downscale;
use tiny_skia::{
    FilterQuality, IntRect, IntSize, Paint, Pattern, Pixmap, Rect, SpreadMode, Transform,
};
use xlsx_render::{DrawCmd, ImageTurn};

use crate::{ClipSurface, reach};

/// Encoded image bytes keyed by the `asset_id` an image command carries.
pub type ImageMap<'a> = HashMap<&'a str, &'a [u8]>;

/// One decoded image.
pub const MAX_IMAGE_PIXELS: u64 = 33_554_432;
/// Every image one frame decodes.
pub const MAX_FRAME_IMAGE_PIXELS: u64 = 67_108_864;
/// One decode's source buffer plus its pixmap, at [`MAX_IMAGE_PIXELS`] of RGBA8.
const MAX_IMAGE_BYTES: u64 = 268_435_456;
/// The same, summed across one frame.
const MAX_FRAME_IMAGE_BYTES: u64 = 536_870_912;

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

/// A picture that a frame leaves out.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SkippedPicture {
    /// The `asset_id` of its image command.
    pub id: String,
    pub reason: PictureReason,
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

/// The images one frame paints, each decoded once within the frame's budget.
pub(crate) struct Pictures<'a> {
    images: &'a ImageMap<'a>,
    decoded: HashMap<&'a str, Result<Pixmap, PictureReason>>,
    crops: HashMap<(&'a str, [i32; 4]), Option<Pixmap>>,
    /// What the copies in `crops` take of `bytes`.
    crop_bytes: u64,
    skipped: Vec<SkippedPicture>,
    skipped_places: HashSet<(String, [u32; 4])>,
    pixels: u64,
    bytes: u64,
    reduced_pixels: u64,
}

impl<'a> Pictures<'a> {
    pub(crate) fn new(images: &'a ImageMap<'a>) -> Self {
        Self {
            images,
            decoded: HashMap::new(),
            crops: HashMap::new(),
            crop_bytes: 0,
            skipped: Vec::new(),
            skipped_places: HashSet::new(),
            pixels: 0,
            bytes: 0,
            reduced_pixels: 0,
        }
    }

    /// The pictures left out, each place once, in the order of their commands.
    pub(crate) fn into_skipped(self) -> Vec<SkippedPicture> {
        self.skipped
    }

    fn skip(&mut self, id: &str, place: [f32; 4], reason: PictureReason) {
        if self
            .skipped_places
            .insert((id.to_owned(), place.map(f32::to_bits)))
        {
            let id = id.to_owned();
            self.skipped.push(SkippedPicture { id, reason });
        }
    }

    /// Paints an image command; one without bytes, or that will not decode, is left out and noted.
    pub(crate) fn paint(
        &mut self,
        target: &mut Pixmap,
        clip_surface: &mut ClipSurface,
        command: &DrawCmd,
    ) -> Result<(), String> {
        let DrawCmd::Image {
            x,
            y,
            w,
            h,
            asset_id,
            crop,
            turn,
            clip,
        } = command
        else {
            return Ok(());
        };
        let place = [*x, *y, *w, *h];
        let Some((&key, &bytes)) = self.images.get_key_value(&**asset_id) else {
            self.skip(asset_id, place, PictureReason::Missing);
            return Ok(());
        };
        if !self.decoded.contains_key(key) {
            // A part can be painted without its copy, a picture not without its pixels.
            if self.bytes + MAX_IMAGE_BYTES > MAX_FRAME_IMAGE_BYTES {
                self.bytes -= std::mem::take(&mut self.crop_bytes);
                self.crops.clear();
            }
            let decoded = self.decode(bytes);
            self.decoded.insert(key, decoded);
        }
        let image = match &self.decoded[key] {
            Ok(image) => image,
            Err(reason) => {
                let reason = *reason;
                self.skip(asset_id, place, reason);
                return Ok(());
            }
        };
        let around = xlsx_render::Rect {
            x: *x,
            y: *y,
            w: *w,
            h: *h,
        };
        let (rect, placed) = turned(*turn, around);
        let sides = [rect.x, rect.y, rect.w, rect.h];
        let crop = [crop.left, crop.top, crop.right, crop.bottom];
        let upright = QuarterTurn::read(bytes)
            .filter(|_| turn.is_none())
            .and_then(|photo| photo.upright(sides, crop));
        let ([a, b, c, d, e, f], [left, top, shown_w, shown_h], crop) = match upright {
            Some(photo) => (photo.matrix, photo.rect, photo.crop),
            None => ([1.0, 0.0, 0.0, 1.0, 0.0, 0.0], sides, crop),
        };
        let (width, height) = (image.width() as f32, image.height() as f32);
        let kept = IntRect::from_ltrb(
            (crop[0] * width).round() as i32,
            (crop[1] * height).round() as i32,
            ((1.0 - crop[2]) * width).round() as i32,
            ((1.0 - crop[3]) * height).round() as i32,
        );
        let (Some(rect), Some(kept)) = (Rect::from_xywh(rect.x, rect.y, rect.w, rect.h), kept)
        else {
            return Ok(());
        };
        let (source, from) = if kept.width() == image.width() && kept.height() == image.height() {
            (image.as_ref(), (0, 0))
        } else {
            let edges = [kept.left(), kept.top(), kept.right(), kept.bottom()];
            let cost = u64::from(kept.width()) * u64::from(kept.height()) * 4;
            let (bytes, crop_bytes) = (&mut self.bytes, &mut self.crop_bytes);
            let cropped = self.crops.entry((key, edges)).or_insert_with(|| {
                if *bytes + cost > MAX_FRAME_IMAGE_BYTES {
                    return None;
                }
                let pixels = image.clone_rect(kept)?;
                *bytes += cost;
                *crop_bytes += cost;
                Some(pixels)
            });
            // Without room for a copy the part is painted from the whole picture.
            match cropped {
                Some(cropped) => (cropped.as_ref(), (0, 0)),
                None => (image.as_ref(), (kept.left(), kept.top())),
            }
        };
        let (scale_x, scale_y) = (
            shown_w / kept.width() as f32,
            shown_h / kept.height() as f32,
        );
        let paint = Paint {
            shader: Pattern::new(
                source,
                SpreadMode::Pad,
                FilterQuality::Bilinear,
                1.0,
                Transform::from_row(a, b, c, d, e, f).pre_concat(Transform::from_row(
                    scale_x,
                    0.0,
                    0.0,
                    scale_y,
                    left - from.0 as f32 * scale_x,
                    top - from.1 as f32 * scale_y,
                )),
            ),
            anti_alias: true,
            ..Paint::default()
        };
        match clip {
            Some(clip) => {
                let bounds = turn.bounds(around);
                let (right, bottom) = (bounds.x + bounds.w, bounds.y + bounds.h);
                let bounds = reach(bounds.x, bounds.y, right, bottom, 1.0);
                clip_surface.paint(target, *clip, bounds, |surface, transform, mask| {
                    surface.fill_rect(rect, &paint, transform.pre_concat(placed), mask);
                    Ok(())
                })
            }
            None => {
                target.fill_rect(rect, &paint, placed, None);
                Ok(())
            }
        }
    }

    /// Premultiplied pixels, within the image and frame budgets.
    fn decode(&mut self, bytes: &[u8]) -> Result<Pixmap, PictureReason> {
        let decoded = decode_rgba(
            bytes,
            &mut self.pixels,
            &mut self.bytes,
            &mut self.reduced_pixels,
            u32::MAX,
        )?;
        let size = IntSize::from_wh(decoded.width(), decoded.height());
        let mut data = decoded.into_raw();
        ooxml_raster::premultiply_rgba(&mut data);
        size.and_then(|size| Pixmap::from_vec(data, size))
            .ok_or(PictureReason::DecodeFailed)
    }
}

/// The pixels of a picture; a JPEG or PNG past [`MAX_IMAGE_PIXELS`], or one the frame has no room
/// left for as it is, is decoded at a reduced size.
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
    let bytes = ooxml_raster::png_with_end(bytes);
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
        return decode_smaller(&bytes, bytes_used, reduced_pixels);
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
#[cfg(feature = "pdf")]
pub(crate) fn for_writer(bytes: &[u8]) -> Cow<'_, [u8]> {
    #[cfg(not(target_arch = "wasm32"))]
    {
        downscale::within_pixels(bytes, MAX_IMAGE_PIXELS, MAX_IMAGE_BYTES)
    }
    #[cfg(target_arch = "wasm32")]
    {
        Cow::Borrowed(bytes)
    }
}

fn decode_smaller(
    bytes: &[u8],
    bytes_used: &mut u64,
    reduced_pixels: &mut u64,
) -> Result<image::RgbaImage, PictureReason> {
    #[cfg(not(target_arch = "wasm32"))]
    {
        downscale::decode_for_full_page(
            bytes,
            MAX_IMAGE_BYTES,
            reduced_pixels,
            bytes_used,
            MAX_FRAME_IMAGE_BYTES,
        )
        .and_then(|(data, width, height)| image::RgbaImage::from_raw(width, height, data))
        .ok_or(PictureReason::Budget)
    }
    #[cfg(target_arch = "wasm32")]
    {
        let _ = (bytes, bytes_used, reduced_pixels);
        Err(PictureReason::Budget)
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
    let size = downscale::reduced_size(width, height, MAX_IMAGE_PIXELS);
    let cost = downscale::reduced_cost(bytes, width, height, MAX_IMAGE_PIXELS);
    let (Some((kept_width, kept_height)), Some((read, cost))) = (size, cost) else {
        return Err(PictureReason::TooLarge);
    };
    if cost > MAX_IMAGE_BYTES {
        return Err(PictureReason::TooLarge);
    }
    let kept = u64::from(kept_width) * u64::from(kept_height) * 4;
    if *reduced_pixels + read > downscale::MAX_PAGE_REDUCED_PIXELS {
        return Err(PictureReason::Budget);
    }
    if *bytes_used + kept > MAX_FRAME_IMAGE_BYTES {
        return decode_smaller(bytes, bytes_used, reduced_pixels);
    }
    *reduced_pixels += read;
    *bytes_used += kept;
    downscale::decode_reduced(bytes, MAX_IMAGE_PIXELS)
        .and_then(|(data, width, height)| image::RgbaImage::from_raw(width, height, data))
        .ok_or(PictureReason::DecodeFailed)
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use xlsx_render::{DisplayList, ImageCrop};

    fn red_then_blue_png() -> Vec<u8> {
        let image = image::RgbaImage::from_fn(2, 1, |x, _| {
            image::Rgba(if x == 0 {
                [255, 0, 0, 255]
            } else {
                [0, 0, 255, 255]
            })
        });
        let mut bytes = Vec::new();
        image
            .write_to(&mut Cursor::new(&mut bytes), image::ImageFormat::Png)
            .unwrap();
        bytes
    }

    fn crc32(bytes: &[u8]) -> u32 {
        !bytes.iter().fold(!0u32, |crc, &byte| {
            (0..8).fold(crc ^ u32::from(byte), |crc, _| {
                if crc & 1 == 1 {
                    (crc >> 1) ^ 0xEDB8_8320
                } else {
                    crc >> 1
                }
            })
        })
    }

    /// `png` with a chunk of `kind` carrying `data` right after its header chunk.
    fn with_chunk(png: &[u8], kind: &[u8; 4], data: &[u8]) -> Vec<u8> {
        let mut body = kind.to_vec();
        body.extend(data);
        let mut bytes = png[..33].to_vec();
        bytes.extend((data.len() as u32).to_be_bytes());
        bytes.extend(&body);
        bytes.extend(crc32(&body).to_be_bytes());
        bytes.extend(&png[33..]);
        bytes
    }

    fn image_command(crop: ImageCrop) -> DrawCmd {
        DrawCmd::Image {
            x: 0.0,
            y: 0.0,
            w: 40.0,
            h: 20.0,
            asset_id: "xl/media/image1.png".into(),
            crop,
            turn: ImageTurn::default(),
            clip: None,
        }
    }

    /// A red GIF whose one frame starts at the second column of its screen.
    fn red_gif_inset_by_one_column(width: u16, height: u16) -> Vec<u8> {
        let mut bytes = b"GIF89a".to_vec();
        bytes.extend(width.to_le_bytes());
        bytes.extend(height.to_le_bytes());
        bytes.extend([0x80, 0, 0, 255, 0, 0, 255, 0, 0, 0x2C]);
        bytes.extend(1u16.to_le_bytes());
        bytes.extend(0u16.to_le_bytes());
        bytes.extend((width - 1).to_le_bytes());
        bytes.extend(height.to_le_bytes());
        bytes.extend([0, 2]);
        let pairs = (u32::from(width) - 1) * u32::from(height) / 2;
        let (mut data, mut acc, mut bits) = (Vec::new(), 0u32, 0u32);
        for code in (0..pairs).flat_map(|_| [4u32, 0, 0]).chain([5]) {
            acc |= code << bits;
            bits += 3;
            while bits >= 8 {
                data.push(acc as u8);
                acc >>= 8;
                bits -= 8;
            }
        }
        if bits > 0 {
            data.push(acc as u8);
        }
        for block in data.chunks(255) {
            bytes.push(block.len() as u8);
            bytes.extend(block);
        }
        bytes.extend([0, 0x3B]);
        bytes
    }

    fn paint(crop: ImageCrop, clip: Option<xlsx_render::Rect>, images: &ImageMap) -> Pixmap {
        let list = DisplayList {
            truncated: false,
            width: 40.0,
            height: 20.0,
            commands: vec![DrawCmd::Image {
                x: 0.0,
                y: 0.0,
                w: 40.0,
                h: 20.0,
                asset_id: "xl/media/image1.png".into(),
                crop,
                turn: ImageTurn::default(),
                clip,
            }],
            grid: xlsx_render::GridMeta::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            pictures: Vec::new(),
        };
        Pixmap::decode_png(&crate::render_png_with_images(&list, images).unwrap()).unwrap()
    }

    fn rgb(pixmap: &Pixmap, x: u32) -> (u8, u8, u8) {
        let pixel = pixmap.pixel(x, 10).unwrap();
        (pixel.red(), pixel.green(), pixel.blue())
    }

    /// The colors at `points` of a picture of 40 by 20 with a color in each quarter, red and green
    /// above blue and yellow, turned about the middle of a white frame of 60 by 60.
    fn colors_at(
        turn: ImageTurn,
        clip: Option<xlsx_render::Rect>,
        points: [(u32, u32); 4],
    ) -> String {
        let image = image::RgbaImage::from_fn(40, 20, |x, y| {
            image::Rgba(match (x < 20, y < 10) {
                (true, true) => [255, 0, 0, 255],
                (false, true) => [0, 255, 0, 255],
                (true, false) => [0, 0, 255, 255],
                (false, false) => [255, 255, 0, 255],
            })
        });
        let mut png = Vec::new();
        image
            .write_to(&mut Cursor::new(&mut png), image::ImageFormat::Png)
            .unwrap();
        let list = DisplayList {
            truncated: false,
            width: 60.0,
            height: 60.0,
            commands: vec![DrawCmd::Image {
                x: 10.0,
                y: 20.0,
                w: 40.0,
                h: 20.0,
                asset_id: "four".into(),
                crop: ImageCrop::default(),
                turn,
                clip,
            }],
            grid: xlsx_render::GridMeta::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            pictures: Vec::new(),
        };
        let images = ImageMap::from([("four", png.as_slice())]);
        let painted = crate::render_png_with_images(&list, &images).unwrap();
        let painted = Pixmap::decode_png(&painted).unwrap();
        points
            .map(|(x, y)| {
                let pixel = painted.pixel(x, y).unwrap();
                match (pixel.red(), pixel.green(), pixel.blue()) {
                    (255, 0, 0) => 'r',
                    (0, 255, 0) => 'g',
                    (0, 0, 255) => 'b',
                    (255, 255, 0) => 'y',
                    (255, 255, 255) => ' ',
                    other => panic!("{other:?} at {x}, {y}"),
                }
            })
            .iter()
            .collect()
    }

    /// The colors are those of the same pictures drawn by Excel 16.118.
    #[test]
    fn a_picture_is_mirrored_and_then_turned_as_excel_does_it() {
        let lying = [(20, 25), (40, 25), (20, 35), (40, 35)];
        let standing = [(25, 20), (35, 20), (25, 40), (35, 40)];
        let slanting = [(24, 21), (41, 31), (19, 29), (36, 39)];
        let whole = xlsx_render::Rect {
            x: 0.0,
            y: 0.0,
            w: 60.0,
            h: 60.0,
        };
        for (rotation_deg, flip_h, flip_v, points, colors) in [
            (0.0, false, false, lying, "rgby"),
            (0.0, true, false, lying, "gryb"),
            (180.0, false, false, lying, "ybgr"),
            (90.0, false, false, standing, "bryg"),
            (270.0, false, false, standing, "gyrb"),
            (90.0, true, false, standing, "ygbr"),
            (90.0, false, true, standing, "rbgy"),
            (30.0, false, false, slanting, "rgby"),
            (30.0, true, true, slanting, "ybgr"),
        ] {
            let turn = ImageTurn {
                rotation_deg,
                flip_h,
                flip_v,
            };
            let lower = xlsx_render::Rect {
                x: 15.0,
                y: 30.0,
                w: 45.0,
                h: 30.0,
            };
            for clip in [None, Some(whole)] {
                assert_eq!(colors_at(turn, clip, points), colors, "{turn:?}");
            }
            let below = points.map(|(_, y)| y >= 30);
            let expected: String = colors
                .chars()
                .zip(below)
                .map(|(color, below)| if below { color } else { ' ' })
                .collect();
            assert_eq!(colors_at(turn, Some(lower), points), expected, "{turn:?}");
        }
        let quarter = ImageTurn {
            rotation_deg: 90.0,
            ..ImageTurn::default()
        };
        let beside = [(12, 30), (48, 30), (30, 8), (30, 52)];
        assert_eq!(colors_at(quarter, None, beside), "    ");
    }

    #[test]
    fn an_image_stretches_its_kept_crop_over_the_rect_inside_its_clip() {
        let png = red_then_blue_png();
        let images = ImageMap::from([("xl/media/image1.png", png.as_slice())]);
        let whole = paint(ImageCrop::default(), None, &images);
        assert_eq!(
            (rgb(&whole, 2), rgb(&whole, 37)),
            ((255, 0, 0), (0, 0, 255))
        );
        let cropped = paint(
            ImageCrop {
                left: 0.5,
                ..ImageCrop::default()
            },
            None,
            &images,
        );
        assert_eq!(
            (rgb(&cropped, 2), rgb(&cropped, 37)),
            ((0, 0, 255), (0, 0, 255))
        );
        let clipped = paint(
            ImageCrop::default(),
            Some(xlsx_render::Rect {
                x: 20.0,
                y: 0.0,
                w: 20.0,
                h: 20.0,
            }),
            &images,
        );
        assert_eq!(
            (rgb(&clipped, 2), rgb(&clipped, 37)),
            ((255, 255, 255), (0, 0, 255))
        );
    }

    #[test]
    fn an_image_within_the_pixel_cap_decodes_inside_its_own_budget() {
        let gif = red_gif_inset_by_one_column(4800, 4800);
        let images = ImageMap::from([("xl/media/image1.png", gif.as_slice())]);
        let pixmap = paint(ImageCrop::default(), None, &images);
        assert_eq!(rgb(&pixmap, 20), (255, 0, 0));
    }

    #[test]
    fn what_a_decoder_reads_while_it_is_built_stays_inside_the_frame_budget() {
        let mut text = b"a\0".to_vec();
        text.resize(2 << 20, b'a');
        let png = with_chunk(&red_then_blue_png(), b"tEXt", &text);
        let images = ImageMap::from([("xl/media/image1.png", png.as_slice())]);
        let paint = |spent: u64| {
            let mut pictures = Pictures::new(&images);
            pictures.bytes = spent;
            let mut target = Pixmap::new(40, 20).unwrap();
            pictures
                .paint(
                    &mut target,
                    &mut ClipSurface::default(),
                    &image_command(ImageCrop::default()),
                )
                .unwrap();
            rgb(&target, 2)
        };
        assert_eq!(paint(0), (255, 0, 0));
        assert_eq!(paint(MAX_FRAME_IMAGE_BYTES - (1 << 20)), (0, 0, 0));
    }

    #[test]
    fn each_crop_of_an_image_is_copied_once_per_frame_inside_its_budget() {
        let png = red_then_blue_png();
        let images = ImageMap::from([("xl/media/image1.png", png.as_slice())]);
        let mut pictures = Pictures::new(&images);
        let mut clip_surface = ClipSurface::default();
        let mut target = Pixmap::new(40, 20).unwrap();
        pictures
            .paint(
                &mut target,
                &mut clip_surface,
                &image_command(ImageCrop::default()),
            )
            .unwrap();
        let decoded = pictures.bytes;
        let right_half = image_command(ImageCrop {
            left: 0.5,
            ..ImageCrop::default()
        });
        for _ in 0..64 {
            pictures
                .paint(&mut target, &mut clip_surface, &right_half)
                .unwrap();
        }
        assert_eq!(rgb(&target, 2), (0, 0, 255));
        assert_eq!(pictures.bytes, decoded + 4);

        pictures.bytes = MAX_FRAME_IMAGE_BYTES - 3;
        let mut target = Pixmap::new(40, 20).unwrap();
        let left_half = image_command(ImageCrop {
            right: 0.5,
            ..ImageCrop::default()
        });
        pictures
            .paint(&mut target, &mut clip_surface, &left_half)
            .unwrap();
        assert_eq!(rgb(&target, 2), (255, 0, 0));
        assert_eq!(pictures.bytes, MAX_FRAME_IMAGE_BYTES - 3);
        assert_eq!(pictures.into_skipped(), []);
    }

    #[test]
    fn a_part_of_a_picture_shows_the_same_with_and_without_room_for_its_copy() {
        let mut photo = Vec::new();
        image::GrayImage::from_fn(400, 200, |x, y| image::Luma([(x / 4 + y / 2) as u8]))
            .write_to(&mut Cursor::new(&mut photo), image::ImageFormat::Png)
            .unwrap();
        let images = ImageMap::from([("xl/media/image1.png", photo.as_slice())]);
        let crop = ImageCrop {
            left: 0.05,
            top: 0.25,
            right: 0.4,
            bottom: 0.1,
        };
        let paint = |room: bool| {
            let mut pictures = Pictures::new(&images);
            let mut surface = ClipSurface::default();
            let mut target = Pixmap::new(40, 20).unwrap();
            let whole = image_command(ImageCrop::default());
            pictures.paint(&mut target, &mut surface, &whole).unwrap();
            if !room {
                pictures.bytes = MAX_FRAME_IMAGE_BYTES;
            }
            let mut target = Pixmap::new(40, 20).unwrap();
            pictures
                .paint(&mut target, &mut surface, &image_command(crop))
                .unwrap();
            assert_eq!(pictures.into_skipped(), []);
            target
        };
        let (copied, whole) = (paint(true), paint(false));
        for (copied, whole) in copied.data().iter().zip(whole.data()) {
            assert!(copied.abs_diff(*whole) <= 1, "{copied} {whole}");
        }
    }

    #[test]
    fn a_photo_gets_the_room_that_copies_of_parts_took() {
        let (first, second) = (red_then_blue_png(), large_picture(image::ImageFormat::Png));
        let images = ImageMap::from([
            ("xl/media/image1.png", first.as_slice()),
            ("xl/media/image2.png", second.as_slice()),
        ]);
        let mut pictures = Pictures::new(&images);
        let mut surface = ClipSurface::default();
        let mut target = Pixmap::new(40, 20).unwrap();
        let part = image_command(ImageCrop {
            left: 0.5,
            ..ImageCrop::default()
        });
        pictures.paint(&mut target, &mut surface, &part).unwrap();
        assert_eq!((pictures.crops.len(), pictures.crop_bytes), (1, 4));
        let mut photo = image_command(ImageCrop::default());
        if let DrawCmd::Image { asset_id, .. } = &mut photo {
            *asset_id = "xl/media/image2.png".into();
        }
        pictures.bytes = MAX_FRAME_IMAGE_BYTES - 2717 * 1358 * 4 + 4;
        pictures.paint(&mut target, &mut surface, &photo).unwrap();
        assert_eq!((pictures.crops.len(), pictures.crop_bytes), (0, 0));
        assert!(pictures.bytes <= MAX_FRAME_IMAGE_BYTES);
        pictures.paint(&mut target, &mut surface, &part).unwrap();
        assert_eq!(rgb(&target, 37), (0, 0, 255));
        assert_eq!(pictures.into_skipped(), []);
    }

    fn skipped(id: &str, reason: PictureReason) -> SkippedPicture {
        let id = id.to_owned();
        SkippedPicture { id, reason }
    }

    /// A picture past the pixel cap, black on its left half and gray on its right.
    pub(crate) fn large_picture(format: image::ImageFormat) -> Vec<u8> {
        let (width, height) = (8200, 4100);
        let mut row = vec![0; width / 2];
        row.resize(width, 128);
        let picture = image::GrayImage::from_raw(width as u32, height as u32, row.repeat(height));
        let mut bytes = Vec::new();
        picture
            .unwrap()
            .write_to(&mut Cursor::new(&mut bytes), format)
            .unwrap();
        bytes
    }

    /// The header of an interlaced PNG past the pixel cap, which no reduction reads.
    pub(crate) fn large_interlaced_png() -> Vec<u8> {
        let mut png = red_then_blue_png();
        png[16..20].copy_from_slice(&8200u32.to_be_bytes());
        png[20..24].copy_from_slice(&4100u32.to_be_bytes());
        png[28] = 1;
        let crc = crc32(&png[12..29]);
        png[29..33].copy_from_slice(&crc.to_be_bytes());
        png
    }

    #[test]
    fn a_picture_past_the_pixel_cap_is_drawn_smaller() {
        for format in [image::ImageFormat::Png, image::ImageFormat::Jpeg] {
            let bytes = large_picture(format);
            let images = ImageMap::from([("xl/media/image1.png", bytes.as_slice())]);
            let pixmap = paint(ImageCrop::default(), None, &images);
            let (left, right) = (rgb(&pixmap, 2).0, rgb(&pixmap, 37).0);
            assert!(
                left < 8 && right.abs_diff(128) < 8,
                "{format:?}: {left} {right}"
            );
        }
    }

    #[test]
    fn a_picture_past_the_pixel_cap_has_a_budget_beside_the_others() {
        let bytes = large_picture(image::ImageFormat::Png);
        let images = ImageMap::from([("xl/media/image1.png", bytes.as_slice())]);
        let paint = |pixels, reduced_pixels| {
            let mut pictures = Pictures::new(&images);
            (pictures.pixels, pictures.reduced_pixels) = (pixels, reduced_pixels);
            let mut target = Pixmap::new(40, 20).unwrap();
            let command = image_command(ImageCrop::default());
            pictures
                .paint(&mut target, &mut ClipSurface::default(), &command)
                .unwrap();
            assert_eq!(pictures.pixels, pixels);
            pictures.into_skipped()
        };
        assert_eq!(paint(MAX_FRAME_IMAGE_PIXELS, 0), []);
        let mut pictures = Pictures::new(&images);
        pictures.bytes = MAX_FRAME_IMAGE_BYTES - downscale::FULL_PAGE_PIXELS * 4;
        let decoded = pictures.decode(&bytes).unwrap();
        assert!(u64::from(decoded.width() * decoded.height()) <= downscale::FULL_PAGE_PIXELS);
        assert_eq!(
            paint(0, downscale::MAX_PAGE_REDUCED_PIXELS - MAX_IMAGE_PIXELS),
            [skipped("xl/media/image1.png", PictureReason::Budget)]
        );
    }

    #[test]
    fn a_full_frame_shows_a_photo_smaller() {
        let mut photo = Vec::new();
        image::GrayImage::from_pixel(3000, 2000, image::Luma([128]))
            .write_to(&mut Cursor::new(&mut photo), image::ImageFormat::Png)
            .unwrap();
        let images = ImageMap::from([("xl/media/image1.png", photo.as_slice())]);
        let paint = |reduced_pixels| {
            let mut pictures = Pictures::new(&images);
            (pictures.pixels, pictures.reduced_pixels) = (MAX_FRAME_IMAGE_PIXELS, reduced_pixels);
            let mut target = Pixmap::new(40, 20).unwrap();
            let command = image_command(ImageCrop::default());
            pictures
                .paint(&mut target, &mut ClipSurface::default(), &command)
                .unwrap();
            (
                rgb(&target, 2),
                pictures.reduced_pixels - reduced_pixels,
                pictures.into_skipped(),
            )
        };
        assert_eq!(paint(0), ((128, 128, 128), 6_000_000, vec![]));
        let unread = vec![skipped("xl/media/image1.png", PictureReason::Budget)];
        assert_eq!(
            paint(downscale::MAX_PAGE_REDUCED_PIXELS),
            ((0, 0, 0), 0, unread)
        );
    }

    #[test]
    fn a_picture_left_out_is_named_once_for_each_of_its_places() {
        let (png, interlaced) = (red_then_blue_png(), large_interlaced_png());
        let images = ImageMap::from([
            ("drawn.png", png.as_slice()),
            ("interlaced.png", interlaced.as_slice()),
            ("broken.png", b"not an image".as_slice()),
        ]);
        let mut pictures = Pictures::new(&images);
        let mut target = Pixmap::new(40, 20).unwrap();
        for (id, left) in [
            ("drawn.png", 0.0),
            ("broken.png", 0.0),
            ("broken.png", 0.0),
            ("gone.png", 0.0),
            ("interlaced.png", 0.0),
            ("broken.png", 20.0),
        ] {
            let command = DrawCmd::Image {
                x: left,
                y: 0.0,
                w: 20.0,
                h: 20.0,
                asset_id: id.into(),
                crop: ImageCrop::default(),
                turn: ImageTurn::default(),
                clip: None,
            };
            pictures
                .paint(&mut target, &mut ClipSurface::default(), &command)
                .unwrap();
        }
        assert_eq!(
            pictures.into_skipped(),
            [
                skipped("broken.png", PictureReason::DecodeFailed),
                skipped("gone.png", PictureReason::Missing),
                skipped("interlaced.png", PictureReason::DecodeFailed),
                skipped("broken.png", PictureReason::DecodeFailed),
            ]
        );
    }

    #[test]
    fn an_image_without_decodable_bytes_paints_nothing() {
        for images in [
            ImageMap::new(),
            ImageMap::from([("xl/media/image1.png", b"not an image".as_slice())]),
        ] {
            let pixmap = paint(ImageCrop::default(), None, &images);
            assert_eq!(rgb(&pixmap, 2), (255, 255, 255));
        }
    }

    /// A 240 x 120 photo, red, green, blue and yellow by quarters, with the given camera tag.
    fn photo(orientation: u8) -> Vec<u8> {
        let mut bytes = include_bytes!("../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
        bytes[30] = orientation;
        bytes
    }

    /// The quarters of a box around the middle of a 200 x 200 page, read row by row.
    fn quarters(page: &[u8], width: u32, height: u32) -> String {
        let page = image::load_from_memory(page).unwrap().into_rgba8();
        let at = |x: u32, y: u32| {
            let [red, green, blue, _] = page.get_pixel(x, y).0;
            match (red > 128, green > 128, blue > 128) {
                (true, true, false) => 'Y',
                (true, false, false) => 'R',
                (false, true, false) => 'G',
                (false, false, true) => 'B',
                _ => '?',
            }
        };
        let (left, right) = (100 - width / 4, 100 + width / 4);
        let (top, bottom) = (100 - height / 4, 100 + height / 4);
        [
            at(left, top),
            at(right, top),
            at(left, bottom),
            at(right, bottom),
        ]
        .iter()
        .collect()
    }

    fn photo_sheet(orientation: u8, w: u32, h: u32, crop: ImageCrop) -> String {
        turned_photo(orientation, w, h, crop, 0.0)
    }

    fn turned_photo(orientation: u8, w: u32, h: u32, crop: ImageCrop, rotation_deg: f32) -> String {
        let turn = ImageTurn {
            rotation_deg,
            ..ImageTurn::default()
        };
        let bytes = photo(orientation);
        let images = ImageMap::from([("xl/media/photo.jpeg", bytes.as_slice())]);
        let list = DisplayList {
            width: 200.0,
            height: 200.0,
            commands: vec![DrawCmd::Image {
                x: 100.0 - w as f32 / 2.0,
                y: 100.0 - h as f32 / 2.0,
                w: w as f32,
                h: h as f32,
                asset_id: "xl/media/photo.jpeg".into(),
                crop,
                turn,
                clip: None,
            }],
            grid: Default::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            pictures: Vec::new(),
            truncated: false,
        };
        let page = crate::render_png_with_images(&list, &images).unwrap();
        let (w, h) = if rotation_deg % 180.0 == 0.0 {
            (w, h)
        } else {
            (h, w)
        };
        quarters(&page, w, h)
    }

    #[test]
    fn a_photo_is_placed_by_its_box_and_not_by_its_camera_tag() {
        for (orientation, w, h, expected) in [
            (1, 120, 60, "RGBY"),
            (3, 120, 60, "RGBY"),
            (6, 120, 60, "RGBY"),
            (6, 120, 100, "RGBY"),
            (6, 60, 100, "BRYG"),
            (3, 60, 120, "RGBY"),
            (5, 60, 120, "RBGY"),
            (6, 60, 120, "BRYG"),
            (7, 60, 120, "YGBR"),
            (8, 60, 120, "GYRB"),
        ] {
            let shown = photo_sheet(orientation, w, h, ImageCrop::default());
            assert_eq!(shown, expected, "{orientation} {w}x{h}");
        }
        let crop = ImageCrop {
            top: 0.5,
            ..ImageCrop::default()
        };
        assert_eq!(photo_sheet(6, 60, 60, crop), "YGYG");
    }

    #[test]
    fn the_rotation_of_a_box_turns_a_photo_from_where_it_is_stored() {
        let turned = |orientation, w, h, rotation| {
            turned_photo(orientation, w, h, ImageCrop::default(), rotation)
        };
        assert_eq!(turned(6, 120, 60, 90.0), "BRYG");
        assert_eq!(turned(3, 120, 60, 180.0), "YBGR");
        assert_eq!(turned(6, 60, 120, 90.0), "BRYG");
    }
}
