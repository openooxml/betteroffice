use std::borrow::Cow;
use std::collections::HashMap;
use std::io::Cursor;

use base64::{Engine as _, engine::general_purpose::STANDARD};
use docx_layout::display_list::{ImagePrimitive, RevisionKind};
use image::ImageDecoder as _;
use ooxml_pdf::{FillRule, ImageData, ImageId, ImageSource, Op, Path};
use sha2::{Digest, Sha256};

use super::PdfWarningKind;
use super::adapter::{Painter, Scope};
use super::budget::{
    MAX_DATA_URL_BYTES, MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS, MAX_PAGE_IMAGE_BYTES,
    MAX_PAGE_IMAGE_PIXELS,
};
use super::geometry::{
    BoxPx, clip, dash_array, ellipse, fill, finite, line, number, paint, property, shape_dash,
    stroke, transform, transformed_bounds, visual,
};
use crate::{Error, Result};

#[cfg(feature = "raster")]
use docx_raster::MAX_PAGE_SVG_WORK;

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub(super) enum PictureKey {
    Inline([u8; 32]),
    Registered([u8; 32]),
}

#[derive(Clone, Copy)]
pub(super) struct Picture {
    id: ImageId,
    rasterized: bool,
    charge: ImageCharge,
}

#[derive(Clone, Copy, Default)]
struct ImageCharge {
    pixels: u64,
    bytes: u64,
    encoded_bytes: u64,
    #[cfg(feature = "raster")]
    work: u64,
}

#[derive(Default)]
pub(super) struct PagePictures {
    resolved: HashMap<PictureKey, Option<Picture>>,
    spent: ImageCharge,
    #[cfg(feature = "raster")]
    replay: ooxml_metafile::ReplayBudget,
}

impl PagePictures {
    fn charge(&mut self, cost: ImageCharge) -> Option<()> {
        MAX_PAGE_IMAGE_PIXELS
            .checked_sub(self.spent.pixels)?
            .checked_sub(cost.pixels)?;
        MAX_PAGE_IMAGE_BYTES
            .checked_sub(self.spent.bytes)?
            .checked_sub(cost.bytes)?;
        MAX_PAGE_IMAGE_BYTES
            .checked_sub(self.spent.encoded_bytes)?
            .checked_sub(cost.encoded_bytes)?;
        #[cfg(feature = "raster")]
        {
            MAX_PAGE_SVG_WORK
                .checked_sub(self.spent.work)?
                .checked_sub(cost.work)?;
            self.spent.work += cost.work;
        }
        self.spent.pixels += cost.pixels;
        self.spent.bytes += cost.bytes;
        self.spent.encoded_bytes += cost.encoded_bytes;
        Some(())
    }

    fn charge_decode(&mut self, cost: ImageCharge) -> Option<()> {
        if cost.pixels > MAX_IMAGE_PIXELS
            || cost.bytes > MAX_IMAGE_BYTES
            || cost.encoded_bytes > MAX_IMAGE_BYTES
        {
            return None;
        }
        self.charge(cost)
    }
}

impl Painter<'_, '_> {
    pub(super) fn image(
        &mut self,
        image: &ImagePrimitive,
        scope: Scope<'_>,
        opacity: f32,
    ) -> Result<Option<BoxPx>> {
        if image.filter.is_some() || !image.attrs.effects.is_empty() {
            self.warn(PdfWarningKind::EffectDropped);
        }
        let content = image.attrs.content_frame.as_deref();
        let frame = BoxPx::new(
            number(
                content
                    .and_then(|frame| frame.x.as_ref())
                    .unwrap_or(&image.x),
            )?,
            number(
                content
                    .and_then(|frame| frame.y.as_ref())
                    .unwrap_or(&image.y),
            )?,
            number(
                content
                    .and_then(|frame| frame.w.as_ref())
                    .unwrap_or(&image.w),
            )?
            .max(0.0),
            number(
                content
                    .and_then(|frame| frame.h.as_ref())
                    .unwrap_or(&image.h),
            )?
            .max(0.0),
        )?;
        if frame.w == 0.0 || frame.h == 0.0 {
            return Ok(None);
        }
        let sx = if image.attrs.image_flip_h == Some(true) {
            -1.0
        } else {
            1.0
        };
        let sy = if image.attrs.image_flip_v == Some(true) {
            -1.0
        } else {
            1.0
        };
        let placement = visual(
            frame,
            image.rotation_deg.as_ref(),
            sx,
            sy,
            frame.x + frame.w / 2.0,
        )?;
        transform(&mut self.ops, placement);
        let oval = image.attrs.image_shape_type.as_deref() == Some("ellipse");
        let outline = if oval { ellipse(frame) } else { frame.path() };
        if let Some(id) = self.picture(&image.rel_id, scope)? {
            let crop = image
                .crop
                .as_ref()
                .map(|crop| -> Result<_> {
                    Ok([
                        number(&crop.left)?,
                        number(&crop.top)?,
                        number(&crop.right)?,
                        number(&crop.bottom)?,
                    ])
                })
                .transpose()?;
            if let Some(rect) = cropped_rect(frame, crop.unwrap_or([0.0; 4]))? {
                self.ops.push(Op::PushState);
                if oval || crop.is_some() {
                    self.ops.push(clip(outline.clone()));
                }
                self.ops.push(Op::Image {
                    image: id,
                    rect: rect.rect(),
                    opacity,
                    alt: image.alt_text.clone(),
                });
                self.ops.push(Op::PopState);
            } else {
                return Ok(None);
            }
        } else {
            let inset = if oval { 0.5 } else { 1.0 };
            let inner = (frame.w > 2.0 * inset && frame.h > 2.0 * inset)
                .then(|| {
                    BoxPx::new(
                        frame.x + inset,
                        frame.y + inset,
                        frame.w - 2.0 * inset,
                        frame.h - 2.0 * inset,
                    )
                })
                .transpose()?;
            match (oval, inner) {
                (true, Some(inner)) => {
                    self.ops
                        .push(fill(outline.clone(), paint("#f2f2f2", opacity)?));
                    self.ops.push(Op::PushState);
                    self.ops.push(clip(outline.clone()));
                    self.ops.push(Op::StrokePath {
                        path: ellipse(inner),
                        stroke: stroke(1.0, None)?,
                        paint: paint("#bfbfbf", opacity)?,
                    });
                    self.ops.push(Op::PopState);
                }
                (true, None) => self
                    .ops
                    .push(fill(outline.clone(), paint("#bfbfbf", opacity)?)),
                (false, _) => self.placeholder(outline.clone(), inner, false, opacity)?,
            }
        }
        self.image_overlays(image, frame, outline, opacity)?;
        Ok(Some(transformed_bounds(frame, placement)?))
    }

    fn image_overlays(
        &mut self,
        image: &ImagePrimitive,
        frame: BoxPx,
        outline: Path,
        opacity: f32,
    ) -> Result<()> {
        if let Some(border) = image.attrs.border.as_deref() {
            let width = property(border, "width", 0.0)?;
            if width > 0.0 {
                let color = border
                    .get("color")
                    .and_then(serde_json::Value::as_str)
                    .unwrap_or("#000000");
                let dash = if let Some(value) = border.get("dash") {
                    Some(dash_array(value)?)
                } else {
                    shape_dash(
                        border.get("style").and_then(serde_json::Value::as_str),
                        width,
                    )?
                };
                self.ops.push(Op::StrokePath {
                    path: outline,
                    stroke: stroke(width, dash)?,
                    paint: paint(color, opacity)?,
                });
            }
        }
        if let Some(revision) = &image.attrs.revision {
            if let Some(color) = revision.revision_color.as_deref() {
                let (y, width) = match revision.kind {
                    RevisionKind::Ins => (frame.y + frame.h + 3.0, 1.0),
                    RevisionKind::Del => (frame.y + frame.h / 2.0, 2.0),
                    RevisionKind::Format => return Ok(()),
                };
                self.ops.push(Op::StrokePath {
                    path: line((frame.x, y), (frame.x + frame.w, y)),
                    stroke: stroke(width, None)?,
                    paint: paint(color, opacity)?,
                });
                return Ok(());
            }
            let color = match revision.kind {
                RevisionKind::Ins => "#2e7d32",
                RevisionKind::Del => "#c62828",
                RevisionKind::Format => "#6a1b9a",
            };
            let paint = paint(color, opacity)?;
            let stroke = stroke(2.0, None)?;
            self.ops.push(Op::StrokePath {
                path: frame.path(),
                stroke: stroke.clone(),
                paint: paint.clone(),
            });
            if revision.kind == RevisionKind::Del {
                self.ops.push(Op::StrokePath {
                    path: line((frame.x, frame.y + frame.h), (frame.x + frame.w, frame.y)),
                    stroke,
                    paint,
                });
            }
        }
        Ok(())
    }

    pub(super) fn placeholder(
        &mut self,
        outline: Path,
        inner: Option<BoxPx>,
        stroked: bool,
        opacity: f32,
    ) -> Result<()> {
        self.ops
            .push(fill(outline.clone(), paint("#f2f2f2", opacity)?));
        let paint = paint("#bfbfbf", opacity)?;
        if let Some(inner) = inner {
            let mut ring = outline;
            ring.0.extend(inner.path().0);
            self.ops.push(Op::FillPath {
                path: ring,
                rule: FillRule::EvenOdd,
                paint,
            });
        } else if stroked {
            self.ops.push(Op::StrokePath {
                path: outline,
                stroke: stroke(1.0, None)?,
                paint,
            });
        } else {
            self.ops.push(fill(outline, paint));
        }
        Ok(())
    }

    pub(super) fn picture(&mut self, reference: &str, scope: Scope<'_>) -> Result<Option<ImageId>> {
        let input = PictureInput::new(self.resources.registered_images, reference, scope);
        let picture = match input {
            Some(input) => self.resolve_picture(input)?,
            None => None,
        };
        match picture {
            Some(Picture {
                rasterized: true, ..
            }) => self.warn(PdfWarningKind::PictureRasterized),
            None => self.warn(PdfWarningKind::ImageUndecodable),
            Some(_) => {}
        }
        Ok(picture.map(|picture| picture.id))
    }

    fn resolve_picture(&mut self, input: PictureInput<'_>) -> Result<Option<Picture>> {
        let key = input.key();
        if let Some(&known) = self.pictures.resolved.get(&key) {
            return Ok(known);
        }
        if self
            .pictures
            .charge(ImageCharge {
                bytes: input.inline_bytes(),
                ..Default::default()
            })
            .is_none()
        {
            self.pictures.resolved.insert(key, None);
            return Ok(None);
        }
        let picture = if let Some(&cached) = self.resources.pictures.get(&key) {
            self.pictures.charge(cached.charge).map(|()| cached)
        } else {
            let source = input
                .materialize()
                .and_then(|bytes| self.picture_source(bytes))
                .and_then(|(source, charge)| {
                    let len = match &source {
                        ImageSource::Encoded(bytes) => bytes.len(),
                        ImageSource::Rgba8 { pixels, .. } => pixels.len(),
                        _ => return None,
                    };
                    let bytes_left = self.resources.image_bytes_left.checked_sub(len as u64)?;
                    Some((source, charge, bytes_left))
                });
            if let Some((source, charge, bytes_left)) = source {
                let id = u32::try_from(self.resources.document.images.len())
                    .map_err(|_| Error::ResourceLimit("too many PDF images".into()))?;
                let picture = Picture {
                    id: ImageId(id),
                    rasterized: matches!(source, ImageSource::Rgba8 { .. }),
                    charge,
                };
                self.resources.image_bytes_left = bytes_left;
                self.resources.document.images.push(ImageData { source });
                self.resources.pictures.insert(key, picture);
                Some(picture)
            } else {
                None
            }
        };
        self.pictures.resolved.insert(key, picture);
        Ok(picture)
    }

    fn picture_source(&mut self, bytes: Cow<'_, [u8]>) -> Option<(ImageSource, ImageCharge)> {
        #[cfg(feature = "raster")]
        let mut bytes = bytes;
        #[cfg(feature = "raster")]
        {
            use ooxml_raster::svg;

            if ooxml_metafile::is_placeholder_svg(&bytes) {
                return None;
            }
            if ooxml_metafile::is_metafile(&bytes) || svg::looks_like_svg(&bytes) {
                return self.raster_picture(&bytes);
            }
            let with_end = match ooxml_raster::png_with_end(&bytes) {
                Cow::Borrowed(_) => None,
                Cow::Owned(with_end) => Some(with_end),
            };
            if let Some(with_end) = with_end {
                bytes = Cow::Owned(with_end);
            }
        }

        let ((width, height), decoded_bytes) = {
            let mut reader = image::ImageReader::new(Cursor::new(bytes.as_ref()))
                .with_guessed_format()
                .ok()?;
            if reader.format() == Some(image::ImageFormat::Tiff) {
                ooxml_drawingml::media::tiff_bounded_pixels(&bytes)?;
            }
            let mut limits = image::Limits::default();
            let page_left = MAX_PAGE_IMAGE_BYTES.checked_sub(self.pictures.spent.bytes)?;
            limits.max_alloc = Some(MAX_IMAGE_BYTES.min(page_left));
            reader.limits(limits);
            let decoder = reader.into_decoder().ok()?;
            (decoder.dimensions(), decoder.total_bytes())
        };
        let pixels = u64::from(width) * u64::from(height);
        if pixels == 0 {
            return None;
        }
        #[cfg(feature = "raster")]
        if pixels > MAX_IMAGE_PIXELS {
            return self.reduced_picture(&bytes, width, height);
        }
        let charge = ImageCharge {
            pixels,
            bytes: decoded_bytes.saturating_add(pixels.saturating_mul(4)),
            encoded_bytes: bytes.len() as u64,
            #[cfg(feature = "raster")]
            work: 0,
        };
        self.pictures.charge_decode(charge)?;
        Some((ImageSource::Encoded(bytes.into_owned().into()), charge))
    }

    #[cfg(feature = "raster")]
    fn reduced_picture(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
    ) -> Option<(ImageSource, ImageCharge)> {
        use ooxml_raster::downscale;

        let (pixels, cost) = downscale::reduced_cost(bytes, width, height, MAX_IMAGE_PIXELS)?;
        if cost > MAX_IMAGE_BYTES {
            return None;
        }
        let charge = ImageCharge {
            pixels,
            bytes: cost,
            ..Default::default()
        };
        self.pictures.charge(charge)?;
        let (pixels, width, height) = downscale::decode_reduced(bytes, MAX_IMAGE_PIXELS)?;
        Some((
            ImageSource::Rgba8 {
                width,
                height,
                pixels: pixels.into(),
            },
            charge,
        ))
    }

    #[cfg(feature = "raster")]
    fn raster_picture(&mut self, bytes: &[u8]) -> Option<(ImageSource, ImageCharge)> {
        use ooxml_raster::svg;

        let pixels = MAX_PAGE_IMAGE_PIXELS
            .checked_sub(self.pictures.spent.pixels)?
            .min(MAX_PAGE_IMAGE_BYTES.checked_sub(self.pictures.spent.bytes)? / 8)
            .min(MAX_IMAGE_PIXELS);
        let work = MAX_PAGE_SVG_WORK
            .checked_sub(self.pictures.spent.work)?
            .min(svg::MAX_SVG_RENDER_WORK);
        if pixels == 0 || work == 0 {
            return None;
        }
        let image = if ooxml_metafile::is_metafile(bytes) {
            let markup =
                ooxml_metafile::to_svg_with_budget(bytes, &mut self.pictures.replay).ok()?;
            let markup = markup.markup.as_bytes();
            let fonts = svg::has_text_element(markup).then(|| svg::metafile_fontdb(self.fonts));
            svg::parse_metafile_within(markup, pixels, work, fonts).ok()?
        } else {
            svg::parse_within_work(bytes, pixels, work).ok()?
        };
        let pixels = image.pixels();
        let charge = ImageCharge {
            pixels,
            bytes: pixels.saturating_mul(8),
            work: image.work(),
            ..Default::default()
        };
        self.pictures.charge_decode(charge)?;
        let (pixels, size) = image.render().ok()?;
        Some((
            ImageSource::Rgba8 {
                width: size.width(),
                height: size.height(),
                pixels: pixels.into(),
            },
            charge,
        ))
    }
}

enum PictureInput<'a> {
    Inline { payload: &'a str, declared: u64 },
    Registered(&'a [u8]),
}

impl<'a> PictureInput<'a> {
    fn new(
        images: Option<&'a HashMap<String, Vec<u8>>>,
        reference: &'a str,
        scope: Scope<'_>,
    ) -> Option<Self> {
        if let Some(data) = reference.strip_prefix("data:") {
            let (metadata, payload) = data.split_once(',')?;
            if !metadata.ends_with(";base64")
                || payload.len() as u64 > MAX_DATA_URL_BYTES.div_ceil(3) * 4
            {
                return None;
            }
            let padding = payload
                .as_bytes()
                .iter()
                .rev()
                .take(2)
                .take_while(|byte| **byte == b'=')
                .count() as u64;
            let declared = (payload.len() as u64 / 4 * 3).saturating_sub(padding);
            return (declared <= MAX_DATA_URL_BYTES).then_some(Self::Inline { payload, declared });
        }
        let images = images?;
        let bytes = images.get(&scoped_key(scope, reference)).or_else(|| {
            if matches!(scope, Scope::Body) && !reference.contains('\u{1f}') {
                images.get(reference)
            } else {
                None
            }
        })?;
        (bytes.len() as u64 <= MAX_IMAGE_BYTES).then_some(Self::Registered(bytes))
    }

    fn key(&self) -> PictureKey {
        match self {
            Self::Inline { payload, .. } => {
                PictureKey::Inline(Sha256::digest(payload.as_bytes()).into())
            }
            Self::Registered(bytes) => PictureKey::Registered(Sha256::digest(bytes).into()),
        }
    }

    fn inline_bytes(&self) -> u64 {
        match self {
            Self::Inline { declared, .. } => *declared,
            Self::Registered(_) => 0,
        }
    }

    fn materialize(self) -> Option<Cow<'a, [u8]>> {
        match self {
            Self::Inline { payload, .. } => {
                let bytes = STANDARD.decode(payload).ok()?;
                (bytes.len() as u64 <= MAX_DATA_URL_BYTES).then_some(Cow::Owned(bytes))
            }
            Self::Registered(bytes) => Some(Cow::Borrowed(bytes)),
        }
    }
}

pub(super) fn cropped_rect(
    frame: BoxPx,
    [left, top, right, bottom]: [f32; 4],
) -> Result<Option<BoxPx>> {
    let (width, height) = (finite(1.0 - left - right)?, finite(1.0 - top - bottom)?);
    if width <= 0.0 || height <= 0.0 {
        return Ok(None);
    }
    let (w, h) = (frame.w / width, frame.h / height);
    BoxPx::new(frame.x - left * w, frame.y - top * h, w, h).map(Some)
}

fn scoped_key(scope: Scope<'_>, reference: &str) -> String {
    #[cfg(feature = "raster")]
    {
        let scope = match scope {
            Scope::Body => docx_raster::ImageScope::Body,
            Scope::HeaderFooter(part) => docx_raster::ImageScope::HeaderFooter(part),
            Scope::Notes(true) => docx_raster::ImageScope::Notes(docx_raster::NoteKind::Endnote),
            Scope::Notes(false) => docx_raster::ImageScope::Notes(docx_raster::NoteKind::Footnote),
        };
        docx_raster::scoped_image_key(scope, reference)
    }
    #[cfg(not(feature = "raster"))]
    match scope {
        Scope::Body => format!("\u{1f}{reference}"),
        Scope::HeaderFooter(part) => format!("hf:{part}\u{1f}{reference}"),
        Scope::Notes(endnote) => format!(
            "{}notes\u{1f}{reference}",
            if endnote { "end" } else { "foot" }
        ),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::pdf::adapter::Resources;
    use crate::pdf::tests::{inline_picture, png_pixel};

    #[test]
    fn cached_encoded_images_pay_each_pages_decode_budget() {
        let reference = inline_picture("image/png", &png_pixel());
        let mut resources = Resources::new(None, None, None);
        let fonts = Default::default();
        let chains = Default::default();
        let bounds = BoxPx::new(0.0, 0.0, 96.0, 96.0).unwrap();
        let mut first = Painter::new(bounds, 0, &fonts, &chains, &mut resources);
        first.pictures.spent.pixels = MAX_PAGE_IMAGE_PIXELS;
        assert!(first.picture(&reference, Scope::Body).unwrap().is_none());
        assert_eq!(
            first.resources.warnings[0].kind,
            PdfWarningKind::ImageUndecodable
        );

        let mut second = Painter::new(bounds, 1, &fonts, &chains, &mut resources);
        let image = second.picture(&reference, Scope::Body).unwrap().unwrap();
        let spent = second.pictures.spent;
        assert_eq!(spent.pixels, 1);
        assert!(spent.bytes > png_pixel().len() as u64);
        assert_eq!(
            second.picture(&reference, Scope::Body).unwrap(),
            Some(image)
        );
        assert_eq!(second.pictures.spent.bytes, spent.bytes);

        let mut third = Painter::new(bounds, 2, &fonts, &chains, &mut resources);
        third.pictures.spent.bytes = MAX_PAGE_IMAGE_BYTES - spent.bytes + 1;
        assert!(third.picture(&reference, Scope::Body).unwrap().is_none());
        assert_eq!(third.resources.document.images.len(), 1);
        assert_eq!(third.resources.warnings[1].page, Some(2));
    }

    #[test]
    fn registered_encoded_images_pay_for_retained_bytes() {
        let png = png_pixel();
        let len = png.len() as u64;
        let images = HashMap::from([("rId1".to_owned(), png)]);
        let mut resources = Resources::new(None, None, Some(&images));
        let fonts = Default::default();
        let chains = Default::default();
        let bounds = BoxPx::new(0.0, 0.0, 96.0, 96.0).unwrap();
        let mut first = Painter::new(bounds, 0, &fonts, &chains, &mut resources);
        assert!(first.picture("rId1", Scope::Body).unwrap().is_some());
        assert_eq!(first.pictures.spent.encoded_bytes, len);

        let mut second = Painter::new(bounds, 1, &fonts, &chains, &mut resources);
        second.pictures.spent.encoded_bytes = MAX_PAGE_IMAGE_BYTES - len + 1;
        assert!(second.picture("rId1", Scope::Body).unwrap().is_none());
        assert_eq!(second.resources.document.images.len(), 1);
        assert_eq!(second.pictures.spent.pixels, 0);
        assert_eq!(
            second.resources.warnings[0].kind,
            PdfWarningKind::ImageUndecodable
        );
    }

    #[cfg(feature = "raster")]
    #[test]
    fn vector_refusals_do_not_poison_later_pages() {
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4"/></svg>"#;
        let reference = inline_picture("image/svg+xml", svg);
        let metafile = inline_picture(
            "image/emf",
            include_bytes!("../../../ooxml-metafile/tests/fixtures/shapes.emf"),
        );
        let mut resources = Resources::new(None, None, None);
        let fonts = Default::default();
        let chains = Default::default();
        let bounds = BoxPx::new(0.0, 0.0, 96.0, 96.0).unwrap();
        let mut first = Painter::new(bounds, 0, &fonts, &chains, &mut resources);
        let oversized = inline_picture(
            "image/svg+xml",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><circle cx="2" cy="2" r="2"/></svg>"#,
        );
        first.pictures.spent.pixels = MAX_PAGE_IMAGE_PIXELS - 1;
        assert!(first.picture(&oversized, Scope::Body).unwrap().is_none());
        assert_eq!(first.pictures.spent.pixels, MAX_PAGE_IMAGE_PIXELS - 1);
        first.pictures.spent.pixels = 0;
        first.pictures.spent.work = MAX_PAGE_SVG_WORK;
        assert!(first.picture(&reference, Scope::Body).unwrap().is_none());
        first.pictures.spent.work = 0;
        first.pictures.replay.work = 0;
        assert!(first.picture(&metafile, Scope::Body).unwrap().is_none());
        assert_eq!(first.resources.warnings.len(), 3);
        assert!(
            first
                .resources
                .warnings
                .iter()
                .all(|warning| warning.kind == PdfWarningKind::ImageUndecodable)
        );

        let mut second = Painter::new(bounds, 1, &fonts, &chains, &mut resources);
        assert!(second.picture(&oversized, Scope::Body).unwrap().is_some());
        assert!(second.picture(&reference, Scope::Body).unwrap().is_some());
        assert!(second.picture(&metafile, Scope::Body).unwrap().is_some());
        assert!(
            second.resources.warnings[3..]
                .iter()
                .all(|warning| warning.kind == PdfWarningKind::PictureRasterized)
        );
    }
}
