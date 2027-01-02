use std::collections::HashMap;
use std::hash::{Hash, Hasher};
use std::io::Cursor;
use std::sync::{Arc, OnceLock};

use image::ImageDecoder as _;
use image::codecs::jpeg::JpegDecoder;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_raster::downscale::within_pixels;
use ooxml_text::FontStore;
use pptx_render::pdf::{ImageSource, SlidePictures};
use pptx_render::{ImageCrop, ImageEffect, Primitive};
use tiny_skia::{IntSize, PathBuilder, Pixmap, Transform};

use crate::{
    ImageBudget, ImageCache, MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS, MAX_SHADOW_PIXELS,
    MAX_TILED_PIXELS, ShadowPainter, Silhouette, decoded_image, frame_rect, geometry_path,
    is_connector, is_opaque, photo_fit, svg, tile_size, tiled_fill,
};

const SCALE: f32 = 2.0;
const MAX_DIMENSION: u32 = 65_535;

#[derive(Default)]
pub struct PdfPictures {
    images: ImageCache,
    budget: ImageBudget,
    shadows: ShadowPainter,
    sources: HashMap<SourceKey, Silhouette>,
}

#[derive(Eq)]
struct SourceKey {
    bytes: Arc<[u8]>,
    size: Option<[u32; 2]>,
    opacity: u32,
}

impl PartialEq for SourceKey {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.bytes, &other.bytes)
            && self.size == other.size
            && self.opacity == other.opacity
    }
}

impl Hash for SourceKey {
    fn hash<H: Hasher>(&self, state: &mut H) {
        std::ptr::hash(Arc::as_ptr(&self.bytes), state);
        self.size.hash(state);
        self.opacity.hash(state);
    }
}

/// The decoder of a JPEG within [`MAX_IMAGE_PIXELS`], which has no alpha.
fn photo(bytes: &[u8]) -> Option<JpegDecoder<Cursor<&[u8]>>> {
    // The decoder takes a copy of whatever it is given.
    bytes.starts_with(b"\xff\xd8").then_some(())?;
    let decoder = JpegDecoder::new(Cursor::new(bytes)).ok()?;
    let (width, height) = decoder.dimensions();
    (u64::from(width) * u64::from(height) <= MAX_IMAGE_PIXELS).then_some(decoder)
}

fn rgba(surface: Pixmap, bytes_left: u64) -> Option<ImageSource> {
    if surface.data().len() as u64 > bytes_left
        || surface.width().max(surface.height()) > MAX_DIMENSION
    {
        return None;
    }
    Some(ImageSource::Rgba8 {
        width: surface.width(),
        height: surface.height(),
        pixels: surface.take_demultiplied().into(),
    })
}

impl PdfPictures {
    /// The silhouette of a picture, in the place of its own pixels.
    fn shadow_source(&mut self, source: &ImageSource, opacity: f32) -> Option<Silhouette> {
        let (bytes, size) = match source {
            ImageSource::Encoded(bytes) => (bytes, None),
            ImageSource::Rgba8 {
                width,
                height,
                pixels,
            } => (pixels, Some([*width, *height])),
            _ => return None,
        };
        let key = SourceKey {
            bytes: Arc::clone(bytes),
            size,
            opacity: opacity.to_bits(),
        };
        if let Some(source) = self.sources.get(&key) {
            return Some(source.clone());
        }
        self.budget.output_limit = None;
        let faded = opacity < 1.0;
        let alpha = [ImageEffect::Alpha { amount: opacity }];
        let effects = if faded { &alpha[..] } else { &[] };
        let (size, surface, opaque) = if let Some([width, height]) = size {
            let size = IntSize::from_wh(width, height)?;
            self.budget
                .charge(u64::from(width) * u64::from(height), bytes.len() as u64)?;
            let transparent = if faded || !is_opaque(bytes) {
                let intrinsic = (width as f32, height as f32);
                Some(decoded_image(bytes.to_vec(), size, intrinsic, effects)?.pixmap)
            } else {
                None
            };
            let opaque = OnceLock::from(transparent.is_none());
            ((width, height), transparent, opaque)
        } else if let Some(mut photo) = (!faded).then(|| photo(bytes)).flatten() {
            self.budget.admit(&mut photo)?;
            (photo.dimensions(), None, OnceLock::from(true))
        } else {
            let surface = self.budget.decode(bytes, effects)?.pixmap;
            let size = (surface.width(), surface.height());
            (size, Some(surface), OnceLock::new())
        };
        let source = Silhouette {
            size,
            surface,
            opaque: Arc::new(opaque),
            fit: Transform::identity(),
        };
        self.sources.insert(key, source.clone());
        Some(source)
    }
}

impl SlidePictures for PdfPictures {
    fn begin_slide(&mut self, width: f32, height: f32) {
        self.sources.clear();
        self.budget = ImageBudget::default();
        self.shadows = ShadowPainter {
            scale: SCALE,
            surface: [(width * SCALE).ceil(), (height * SCALE).ceil()],
            shadow_pixels: 0,
            max_shadow_pixels: MAX_SHADOW_PIXELS,
            max_dimension: MAX_DIMENSION,
        };
    }

    fn is_svg(&self, bytes: &[u8]) -> bool {
        svg::looks_like_svg(bytes)
    }

    fn encoded(&mut self, bytes: &[u8]) -> ImageSource {
        let picture = within_pixels(bytes, MAX_IMAGE_PIXELS, MAX_IMAGE_BYTES);
        ImageSource::Encoded(picture.into())
    }

    fn picture(
        &mut self,
        primitive: &Primitive,
        bytes: &[u8],
        effects: &[ImageEffect],
        fonts: &FontStore,
        bytes_left: u64,
    ) -> Option<ImageSource> {
        let Primitive::Image {
            asset_id: Some(id),
            w,
            h,
            tile,
            crop,
            destination,
            ..
        } = primitive
        else {
            return None;
        };
        if bytes_left < 4 {
            return None;
        }
        let tile = if let Some(tile) = tile {
            let (w, h) = destination.map_or((*w, *h), |d| (d.w, d.h));
            let mut size = tile_size(w, h, SCALE)?;
            if size.width * size.height > MAX_TILED_PIXELS {
                size.width = (w * size.resolution).floor().max(1.0);
                size.height = (h * size.resolution).floor().max(1.0);
            }
            if size.width.max(size.height) > MAX_DIMENSION as f32 {
                return None;
            }
            let pixels = u64::from(size.width as u32) * u64::from(size.height as u32);
            if pixels > MAX_TILED_PIXELS as u64 || pixels > bytes_left / 4 {
                return None;
            }
            Some((*tile, size))
        } else {
            None
        };
        self.budget.output_limit = tile.is_none().then_some(bytes_left / 4);
        let (mut data, size, intrinsic) = if ooxml_metafile::is_metafile(bytes) {
            self.images
                .metafile_pixels(id, bytes, &mut self.budget, Some(fonts))?
        } else {
            self.budget.source_pixels(bytes)?
        };
        let Some((tile, target)) = tile else {
            if size.width().max(size.height()) > MAX_DIMENSION || data.len() as u64 > bytes_left {
                return None;
            }
            pptx_render::apply_image_effects(&mut data, effects);
            return Some(ImageSource::Rgba8 {
                width: size.width(),
                height: size.height(),
                pixels: data.into(),
            });
        };
        let image = decoded_image(data, size, intrinsic, effects)?;
        let surface = tiled_fill(&image.pixmap, image.intrinsic, *crop, tile, target)?;
        rgba(surface, bytes_left)
    }

    fn shadow(
        &mut self,
        primitive: &Primitive,
        image: Option<(&ImageSource, f32, Option<QuarterTurn>)>,
        [a, b, c, d, x, y]: [f32; 6],
        bytes_left: u64,
    ) -> Option<(ImageSource, [f32; 4])> {
        let remaining = (bytes_left / 4).min(MAX_IMAGE_PIXELS);
        if remaining == 0 || self.shadows.shadow_pixels >= MAX_SHADOW_PIXELS {
            return None;
        }
        self.shadows.max_shadow_pixels =
            MAX_SHADOW_PIXELS.min(self.shadows.shadow_pixels + remaining);
        let transform =
            Transform::from_scale(SCALE, SCALE).pre_concat(Transform::from_row(a, b, c, d, x, y));
        let layer = match primitive {
            Primitive::Shape {
                x,
                y,
                w,
                h,
                geometry,
                path,
                fill,
                stroke,
                shadow: Some(shadow),
                ..
            } => {
                let outline = geometry_path(path, *x, *y, *w, *h)?;
                self.shadows.paint_shadow(
                    *x,
                    *y,
                    *w,
                    *h,
                    &outline,
                    path,
                    fill.as_ref(),
                    stroke.as_ref(),
                    shadow,
                    is_connector(geometry),
                    transform,
                )
            }
            Primitive::Image {
                x,
                y,
                w,
                h,
                crop,
                tile,
                destination,
                path,
                stroke,
                shadow: Some(shadow),
                ..
            } => {
                let bounds = frame_rect(*x, *y, *w, *h).ok()?;
                let outline = match path {
                    Some(commands) => geometry_path(commands, *x, *y, *w, *h)?,
                    None => PathBuilder::from_rect(bounds),
                };
                let silhouette = if let Some((source, opacity, quarter_turn)) = image {
                    let silhouette = self.shadow_source(source, opacity)?;
                    let rect = destination
                        .map_or(Some(bounds), |d| frame_rect(d.x, d.y, d.w, d.h).ok())?;
                    let crop = if tile.is_some() {
                        ImageCrop::default()
                    } else {
                        *crop
                    };
                    let quarter_turn = quarter_turn.filter(|_| tile.is_none());
                    Some(Silhouette {
                        fit: photo_fit(silhouette.size, quarter_turn, crop, rect),
                        ..silhouette
                    })
                } else {
                    None
                };
                self.shadows.paint_image_shadow(
                    [*x, *y, *w, *h],
                    &outline,
                    silhouette.as_ref(),
                    !crop.is_whole() || path.is_some(),
                    stroke.as_ref(),
                    shadow,
                    transform,
                )
            }
            _ => return None,
        }
        .ok()??;
        let rect = [
            layer.left / SCALE,
            layer.top / SCALE,
            layer.scratch.width() as f32 / SCALE,
            layer.scratch.height() as f32 / SCALE,
        ];
        Some((rgba(layer.scratch, bytes_left)?, rect))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::MAX_SLIDE_IMAGE_PIXELS;

    #[test]
    fn the_shadow_of_a_photo_stands_as_the_photo_does() {
        let mut photo = include_bytes!("../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
        photo[30] = 6;
        let quarter_turn = QuarterTurn::read(&photo);
        assert!(quarter_turn.is_some());
        let left_half = ImageSource::Rgba8 {
            width: 2,
            height: 1,
            pixels: vec![0, 0, 0, 255, 0, 0, 0, 0].into(),
        };
        let primitive = Primitive::Image {
            destination: None,
            tile: None,
            geometry_fallback: false,
            object_id: 1,
            shape_id: None,
            name: "photo".into(),
            x: 10.0,
            y: 10.0,
            w: 20.0,
            h: 40.0,
            asset_id: Some("photo".into()),
            effects: Vec::new(),
            crop: ImageCrop::default(),
            path: None,
            stroke: None,
            shadow: Some(pptx_render::Shadow {
                paths: Vec::new(),
                color: "#000000".into(),
                blur: 0.0,
                dx: 0.0,
                dy: 0.0,
                scale_x: 1.0,
                scale_y: 1.0,
            }),
            transform: pptx_render::Transform::default(),
        };
        let shown = |quarter_turn| {
            let mut pictures = PdfPictures::default();
            pictures.begin_slide(100.0, 100.0);
            let image = Some((&left_half, 1.0, quarter_turn));
            let (layer, [left, top, ..]) = pictures
                .shadow(&primitive, image, [1.0, 0.0, 0.0, 1.0, 0.0, 0.0], 1 << 30)
                .unwrap();
            let ImageSource::Rgba8 { width, pixels, .. } = layer else {
                unreachable!()
            };
            [(15.0, 20.0), (25.0, 20.0), (15.0, 40.0), (25.0, 40.0)].map(|(x, y): (f32, f32)| {
                let (x, y) = (((x - left) * SCALE) as usize, ((y - top) * SCALE) as usize);
                pixels[(y * width as usize + x) * 4 + 3] > 128
            })
        };
        assert_eq!(shown(quarter_turn), [true, true, false, false]);
        assert_eq!(shown(None), [true, false, true, false]);
    }

    #[test]
    fn shadow_decodes_are_shared_per_slide_and_opacity() {
        let jpeg = include_bytes!("../../ooxml-raster/tests/fixtures/progressive-444.jpg");
        let mut pictures = PdfPictures::default();
        for source in [
            ImageSource::Encoded(jpeg.as_slice().into()),
            ImageSource::Rgba8 {
                width: 1,
                height: 1,
                pixels: vec![255; 4].into(),
            },
        ] {
            let decoded = |pictures: &mut PdfPictures, opacity| {
                let silhouette = pictures.shadow_source(&source, opacity).unwrap();
                silhouette.surface.unwrap()
            };
            pictures.begin_slide(100.0, 100.0);
            let first = decoded(&mut pictures, 0.75);
            let pixels = pictures.budget.pixels;
            let faded = decoded(&mut pictures, 0.5);
            assert_ne!(first.data(), faded.data());
            for _ in 0..40 {
                let copy = decoded(&mut pictures, 0.75);
                assert!(Arc::ptr_eq(&copy, &first));
            }
            assert_eq!(pictures.budget.pixels, 2 * pixels);
            pictures.begin_slide(100.0, 100.0);
            decoded(&mut pictures, 0.75);
            assert_eq!(pictures.budget.pixels, pixels);
        }
    }

    fn png(image: impl Into<image::DynamicImage>) -> Vec<u8> {
        let mut bytes = std::io::Cursor::new(Vec::new());
        image
            .into()
            .write_to(&mut bytes, image::ImageFormat::Png)
            .unwrap();
        bytes.into_inner()
    }

    /// `png` with a `tRNS` chunk that makes the color black transparent.
    fn black_transparent(png: &[u8]) -> Vec<u8> {
        let chunk = [b"tRNS".as_slice(), &[0; 6]].concat();
        let crc = !chunk.iter().fold(!0u32, |crc, &byte| {
            (0..8).fold(crc ^ u32::from(byte), |crc, _| {
                (crc >> 1) ^ (0xedb8_8320 & (crc & 1).wrapping_neg())
            })
        });
        let header = 33;
        let chunk = [&6u32.to_be_bytes(), chunk.as_slice(), &crc.to_be_bytes()].concat();
        [&png[..header], &chunk, &png[header..]].concat()
    }

    #[test]
    fn a_shadow_costs_what_its_picture_decoded_costs() {
        let jpeg = include_bytes!("../../ooxml-raster/tests/fixtures/progressive-444.jpg");
        let (width, height) = image::load_from_memory(jpeg)
            .unwrap()
            .into_rgb8()
            .dimensions();
        let rgb = png(image::RgbImage::from_pixel(6, 4, image::Rgb([9, 9, 9])));
        let mut rgba = image::RgbaImage::from_pixel(6, 4, image::Rgba([9, 9, 9, 255]));
        let solid = png(rgba.clone());
        let pixels = |image: &image::RgbaImage| ImageSource::Rgba8 {
            width: 6,
            height: 4,
            pixels: image.as_raw().as_slice().into(),
        };
        let solid_pixels = pixels(&rgba);
        rgba.put_pixel(5, 0, image::Rgba([9, 9, 9, 254]));
        let mut keyed = image::RgbImage::from_pixel(6, 4, image::Rgb([9, 9, 9]));
        keyed.put_pixel(5, 0, image::Rgb([0; 3]));
        let keyed = black_transparent(&png(keyed));
        let encoded = |bytes: Vec<u8>| ImageSource::Encoded(bytes.into());
        // What is found: no pixels to keep, all of them opaque, or some that are not.
        for (name, source, size, found) in [
            ("a photo", encoded(jpeg.to_vec()), (width, height), None),
            ("without alpha", encoded(rgb), (6, 4), Some(true)),
            ("with full alpha", encoded(solid), (6, 4), Some(true)),
            ("one pixel", encoded(png(rgba.clone())), (6, 4), Some(false)),
            ("a transparent color", encoded(keyed), (6, 4), Some(false)),
            ("opaque pixels", solid_pixels, (6, 4), None),
            ("pixels but one", pixels(&rgba), (6, 4), Some(false)),
        ] {
            let mut judge = ImageBudget::default();
            match &source {
                ImageSource::Encoded(bytes) => drop(judge.decode(bytes, &[]).unwrap()),
                _ => judge.charge(6 * 4, 6 * 4 * 4).unwrap(),
            }
            let mut pictures = PdfPictures::default();
            pictures.begin_slide(100.0, 100.0);
            let silhouette = pictures.shadow_source(&source, 1.0).unwrap();
            assert_eq!(silhouette.size, size, "{name}");
            let opaque = silhouette
                .surface
                .as_ref()
                .map(|surface| is_opaque(surface.data()));
            assert_eq!(opaque, found, "{name}");
            let known = silhouette.opaque.get().copied();
            let decoded = name != "a photo" && matches!(source, ImageSource::Encoded(_));
            assert_eq!(known, (!decoded).then(|| found.is_none()), "{name}");
            let spent = (pictures.budget.pixels, pictures.budget.bytes);
            assert_eq!(spent, (judge.pixels, judge.bytes), "{name}");

            pictures.begin_slide(100.0, 100.0);
            pictures.budget.pixels = MAX_SLIDE_IMAGE_PIXELS - 1;
            assert!(pictures.shadow_source(&source, 1.0).is_none(), "{name}");
        }
    }
}
