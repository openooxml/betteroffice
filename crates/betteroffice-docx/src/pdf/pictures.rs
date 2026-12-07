use std::borrow::Cow;

use base64::{Engine as _, engine::general_purpose::STANDARD};
use docx_layout::display_list::{ImagePrimitive, RevisionKind};
use ooxml_pdf::{FillRule, ImageData, ImageId, ImageSource, Op, Path};
use sha2::{Digest, Sha256};

use super::PdfWarningKind;
use super::adapter::{Painter, Scope};
use super::geometry::{
    BoxPx, clip, dash_array, ellipse, fill, finite, line, number, paint, property, shape_dash,
    stroke, transform, transformed_bounds, visual,
};
use crate::{Error, Result};

const MAX_ENCODED_BYTES: usize = 32 * 1024 * 1024;

#[derive(PartialEq, Eq, Hash)]
pub(super) enum PictureKey {
    Inline([u8; 32]),
    Registered(String),
}

#[derive(Clone, Copy)]
pub(super) struct Picture {
    id: Option<ImageId>,
    vector: bool,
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
            let inner = (!oval && frame.w > 2.0 && frame.h > 2.0)
                .then(|| BoxPx::new(frame.x + 1.0, frame.y + 1.0, frame.w - 2.0, frame.h - 2.0))
                .transpose()?;
            self.placeholder(outline.clone(), inner, oval, opacity)?;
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
        let data = reference
            .strip_prefix("data:")
            .and_then(|value| value.split_once(','));
        let key = if data.is_some() {
            PictureKey::Inline(Sha256::digest(reference.as_bytes()).into())
        } else {
            PictureKey::Registered(scoped_key(scope, reference))
        };
        let picture = if let Some(&known) = self.resources.pictures.get(&key) {
            known
        } else {
            let registered = match &key {
                PictureKey::Registered(key) => self.registered_image(key, reference, scope),
                PictureKey::Inline(_) => None,
            };
            let bytes = if let Some((metadata, payload)) = data {
                if metadata.ends_with(";base64")
                    && payload.len() <= MAX_ENCODED_BYTES.div_ceil(3) * 4
                {
                    STANDARD.decode(payload).ok().map(Cow::Owned)
                } else {
                    None
                }
            } else {
                registered.map(Cow::Borrowed)
            };
            let mime = data.and_then(|(metadata, _)| metadata.strip_suffix(";base64"));
            let vector = matches!(
                mime,
                Some("image/svg+xml" | "image/emf" | "image/wmf" | "image/x-emf" | "image/x-wmf")
            ) || bytes.as_deref().is_some_and(looks_vector);
            let source = if let Some(bytes) = bytes.filter(|bytes| bytes.len() <= MAX_ENCODED_BYTES)
            {
                if vector {
                    #[cfg(feature = "raster")]
                    {
                        let bytes = bytes.into_owned();
                        self.raster_picture(&bytes)
                    }
                    #[cfg(not(feature = "raster"))]
                    {
                        None
                    }
                } else if looks_encoded(&bytes) {
                    Some(ImageSource::Encoded(bytes.into_owned().into()))
                } else {
                    None
                }
            } else {
                None
            };
            let id = if let Some(source) = source {
                let id = u32::try_from(self.resources.document.images.len())
                    .map_err(|_| Error::ResourceLimit("too many PDF images".into()))?;
                self.resources.document.images.push(ImageData { source });
                Some(ImageId(id))
            } else {
                None
            };
            let picture = Picture { id, vector };
            self.resources.pictures.insert(key, picture);
            picture
        };
        if picture.vector {
            self.warn(PdfWarningKind::PictureRasterized);
        }
        if picture.id.is_none() {
            self.warn(PdfWarningKind::ImageUndecodable);
        }
        Ok(picture.id)
    }

    fn registered_image(&self, key: &str, reference: &str, scope: Scope<'_>) -> Option<&[u8]> {
        let images = self.resources.registered_images?;
        images
            .get(key)
            .or_else(|| {
                if matches!(scope, Scope::Body) && !reference.contains('\u{1f}') {
                    images.get(reference)
                } else {
                    None
                }
            })
            .map(Vec::as_slice)
    }

    #[cfg(feature = "raster")]
    fn raster_picture(&mut self, bytes: &[u8]) -> Option<ImageSource> {
        use ooxml_raster::svg;
        let pixels = self
            .resources
            .vector_pixels
            .min(docx_raster::MAX_IMAGE_PIXELS);
        let work = self.resources.vector_work;
        let image = if ooxml_metafile::is_metafile(bytes) {
            let markup =
                ooxml_metafile::to_svg_with_budget(bytes, &mut self.resources.vector_budget)
                    .ok()?;
            let markup = markup.markup.as_bytes();
            let fonts = svg::has_text_element(markup).then(|| svg::metafile_fontdb(self.fonts));
            svg::parse_metafile_within(markup, pixels, work, fonts).ok()?
        } else {
            svg::parse_within_work(bytes, pixels, work).ok()?
        };
        self.resources.vector_pixels -= image.pixels();
        self.resources.vector_work -= image.work();
        let (pixels, size) = image.render().ok()?;
        Some(ImageSource::Rgba8 {
            width: size.width(),
            height: size.height(),
            pixels: pixels.into(),
        })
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

fn looks_vector(bytes: &[u8]) -> bool {
    #[cfg(feature = "raster")]
    {
        ooxml_raster::svg::looks_like_svg(bytes) || ooxml_metafile::is_metafile(bytes)
    }
    #[cfg(not(feature = "raster"))]
    {
        let head = &bytes[..bytes.len().min(1024)];
        let head = head.strip_prefix(&[0xef, 0xbb, 0xbf]).unwrap_or(head);
        let svg = head.iter().find(|byte| !byte.is_ascii_whitespace()) == Some(&b'<')
            && head.windows(4).any(|window| window == b"<svg");
        svg || (bytes.starts_with(&[1, 0, 0, 0]) && bytes.get(40..44) == Some(b" EMF"))
            || bytes.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a])
            || bytes.starts_with(&[1, 0, 9, 0])
            || bytes.starts_with(&[2, 0, 9, 0])
    }
}

fn looks_encoded(bytes: &[u8]) -> bool {
    bytes.starts_with(b"\x89PNG\r\n\x1a\n")
        || bytes.starts_with(&[0xff, 0xd8, 0xff])
        || bytes.starts_with(b"GIF87a")
        || bytes.starts_with(b"GIF89a")
        || bytes.starts_with(b"BM")
        || bytes.starts_with(b"II*\0")
        || bytes.starts_with(b"MM\0*")
        || (bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP"))
}
