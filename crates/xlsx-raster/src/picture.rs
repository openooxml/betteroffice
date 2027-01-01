use std::collections::HashMap;
use std::io::Cursor;

use ooxml_drawingml::camera::QuarterTurn;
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
    decoded: HashMap<&'a str, Option<Pixmap>>,
    crops: HashMap<(&'a str, [i32; 4]), Option<Pixmap>>,
    pixels: u64,
    bytes: u64,
}

impl<'a> Pictures<'a> {
    pub(crate) fn new(images: &'a ImageMap<'a>) -> Self {
        Self {
            images,
            decoded: HashMap::new(),
            crops: HashMap::new(),
            pixels: 0,
            bytes: 0,
        }
    }

    /// Paints an image command; one without bytes, or that will not decode, paints nothing.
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
        let Some((&key, &bytes)) = self.images.get_key_value(&**asset_id) else {
            return Ok(());
        };
        if !self.decoded.contains_key(key) {
            let decoded = self.decode(bytes);
            self.decoded.insert(key, decoded);
        }
        let Some(Some(image)) = self.decoded.get(key) else {
            return Ok(());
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
        let upright = QuarterTurn::read(bytes).and_then(|photo| photo.upright(sides, crop));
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
        let source = if kept.width() == image.width() && kept.height() == image.height() {
            image.as_ref()
        } else {
            let edges = [kept.left(), kept.top(), kept.right(), kept.bottom()];
            let cost = u64::from(kept.width()) * u64::from(kept.height()) * 4;
            let bytes = &mut self.bytes;
            let cropped = self.crops.entry((key, edges)).or_insert_with(|| {
                if *bytes + cost > MAX_FRAME_IMAGE_BYTES {
                    return None;
                }
                let pixels = image.clone_rect(kept)?;
                *bytes += cost;
                Some(pixels)
            });
            let Some(cropped) = cropped else {
                return Ok(());
            };
            cropped.as_ref()
        };
        let paint = Paint {
            shader: Pattern::new(
                source,
                SpreadMode::Pad,
                FilterQuality::Bilinear,
                1.0,
                Transform::from_row(a, b, c, d, e, f).pre_concat(Transform::from_row(
                    shown_w / source.width() as f32,
                    0.0,
                    0.0,
                    shown_h / source.height() as f32,
                    left,
                    top,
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

    /// Premultiplied pixels, or `None` past the image or frame budget.
    fn decode(&mut self, bytes: &[u8]) -> Option<Pixmap> {
        let decoded = decode_rgba(bytes, &mut self.pixels, &mut self.bytes, u32::MAX).ok()?;
        let size = IntSize::from_wh(decoded.width(), decoded.height())?;
        let mut data = decoded.into_raw();
        ooxml_raster::premultiply_rgba(&mut data);
        Pixmap::from_vec(data, size)
    }
}

pub(crate) fn decode_rgba(
    bytes: &[u8],
    pixels_used: &mut u64,
    bytes_used: &mut u64,
    max_dimension: u32,
) -> image::ImageResult<image::RgbaImage> {
    use image::ImageDecoder as _;
    use image::error::{LimitError, LimitErrorKind};

    let bytes = ooxml_raster::png_with_end(bytes);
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
    Ok(image::DynamicImage::from_decoder(decoder)?.into_rgba8())
}

#[cfg(test)]
mod tests {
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
        assert_eq!(rgb(&target, 2), (0, 0, 0));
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
    fn the_rotation_of_a_box_turns_a_photo_from_where_it_shows() {
        let turned = |orientation, w, h, rotation| {
            turned_photo(orientation, w, h, ImageCrop::default(), rotation)
        };
        assert_eq!(turned(6, 120, 60, 90.0), "BRYG");
        assert_eq!(turned(3, 120, 60, 180.0), "YBGR");
        assert_eq!(turned(6, 60, 120, 90.0), "YBGR");
    }
}
