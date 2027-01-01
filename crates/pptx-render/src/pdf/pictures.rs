use std::borrow::Cow;
use std::collections::HashMap;

use ooxml_drawingml::GeometryPathCommand;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_text::FontStore;

use super::{
    ImageData, ImageId, ImageSource, Op, PT, PdfAffine, PdfRect, PdfWarningKind, SlidePaint,
};
use crate::{
    ImageCrop, ImageDestination, ImageEffect, ImageTile, Paint, Primitive, Shadow, Stroke,
};

const MAX_DECK_IMAGE_BYTES: u64 = 256 * 1024 * 1024;
/// Shadows of one frame and place that are compared before a new one is painted.
const MAX_SHADOW_VARIANTS: usize = 64;

#[doc(hidden)]
pub trait SlidePictures {
    fn begin_slide(&mut self, width: f32, height: f32);

    fn is_svg(&self, bytes: &[u8]) -> bool;

    /// A picture the writer takes as it is, or a smaller one where it is too large for it.
    fn encoded(&mut self, bytes: &[u8]) -> ImageSource {
        ImageSource::Encoded(bytes.into())
    }

    fn picture(
        &mut self,
        primitive: &Primitive,
        bytes: &[u8],
        effects: &[ImageEffect],
        fonts: &FontStore,
        bytes_left: u64,
    ) -> Option<ImageSource>;

    fn shadow(
        &mut self,
        primitive: &Primitive,
        image: Option<(&ImageSource, f32, Option<QuarterTurn>)>,
        placement: [f32; 6],
        bytes_left: u64,
    ) -> Option<(ImageSource, [f32; 4])>;
}

pub(super) const IDENTITY: PdfAffine = PdfAffine([1.0, 0.0, 0.0, 1.0, 0.0, 0.0]);

pub(super) fn compose(parent: PdfAffine, local: PdfAffine) -> PdfAffine {
    let [a, b, c, d, x, y] = parent.0;
    let [e, f, g, h, u, v] = local.0;
    PdfAffine([
        a * e + c * f,
        b * e + d * f,
        a * g + c * h,
        b * g + d * h,
        a * u + c * v + x,
        b * u + d * v + y,
    ])
}

#[derive(Hash, Eq, PartialEq)]
struct PictureKey {
    asset: String,
    effects: Vec<u8>,
    tile: Option<[u32; 8]>,
    fonts: Option<(u64, usize)>,
}

#[derive(Hash, Eq, PartialEq)]
struct ShadowKey {
    slide: [u32; 2],
    placement: [u32; 6],
    frame: [u32; 4],
    image: Option<(ImageId, u32)>,
}

#[derive(PartialEq)]
enum ShadowInk<'a> {
    Shape {
        shadow: &'a Shadow,
        geometry: &'a str,
        fill: Option<&'a Paint>,
        stroke: Option<&'a Stroke>,
        path: &'a [GeometryPathCommand],
    },
    Image {
        shadow: &'a Shadow,
        crop: ImageCrop,
        tile: Option<ImageTile>,
        destination: Option<ImageDestination>,
        stroke: Option<&'a Stroke>,
        path: Option<&'a [GeometryPathCommand]>,
    },
}

fn shadow_inputs(primitive: &Primitive) -> Option<([f32; 4], ShadowInk<'_>)> {
    Some(match primitive {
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
        } => (
            [*x, *y, *w, *h],
            ShadowInk::Shape {
                shadow,
                geometry,
                fill: fill.as_ref(),
                stroke: stroke.as_ref(),
                path,
            },
        ),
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
        } => (
            [*x, *y, *w, *h],
            ShadowInk::Image {
                shadow,
                crop: *crop,
                tile: *tile,
                destination: *destination,
                stroke: stroke.as_ref(),
                path: path.as_deref(),
            },
        ),
        _ => return None,
    })
}

struct CachedShadow {
    primitive: Primitive,
    layer: (ImageId, [f32; 4]),
}

#[derive(Default)]
pub(super) struct Pictures {
    ids: HashMap<PictureKey, ImageId>,
    pub(super) quarter_turns: HashMap<ImageId, QuarterTurn>,
    shadows: HashMap<ShadowKey, Vec<CachedShadow>>,
    retained: u64,
}

impl SlidePaint<'_> {
    pub(super) fn shadow(
        &mut self,
        primitive: &Primitive,
        image: Option<(ImageId, f32)>,
        placement: PdfAffine,
    ) {
        let [a, b, c, d, x, y] = placement.0;
        let Some((image, [left, top, width, height])) =
            self.shadow_layer(primitive, image, placement)
        else {
            self.warn(PdfWarningKind::EffectDropped);
            return;
        };
        self.ops.push(Op::PushState);
        if placement != IDENTITY {
            let det = a * d - b * c;
            let inverse = [d, -b, -c, a, c * y - d * x, b * x - a * y].map(|v| v / det);
            self.ops.push(Op::Transform(PdfAffine(inverse)));
        }
        self.ops.push(Op::Image {
            image,
            rect: PdfRect {
                x: left * PT,
                y: top * PT,
                width: width * PT,
                height: height * PT,
            },
            opacity: 1.0,
            alt: None,
        });
        self.ops.push(Op::PopState);
    }

    fn shadow_layer(
        &mut self,
        primitive: &Primitive,
        image: Option<(ImageId, f32)>,
        placement: PdfAffine,
    ) -> Option<(ImageId, [f32; 4])> {
        let pictures = self.pictures.as_deref_mut()?;
        let (frame, ink) = shadow_inputs(primitive)?;
        let key = ShadowKey {
            slide: self.slide_size.map(f32::to_bits),
            placement: placement.0.map(f32::to_bits),
            frame: frame.map(f32::to_bits),
            image: image.map(|(id, opacity)| (id, opacity.to_bits())),
        };
        if let Some(entries) = self.builder.pictures.shadows.get(&key)
            && let Some(entry) = entries
                .iter()
                .rev()
                .take(MAX_SHADOW_VARIANTS)
                .find(|entry| shadow_inputs(&entry.primitive).is_some_and(|known| known.1 == ink))
        {
            return Some(entry.layer);
        }
        let image = image.map(|(id, opacity)| {
            (
                &self.builder.document.images[id.0 as usize].source,
                opacity,
                self.builder.pictures.quarter_turns.get(&id).copied(),
            )
        });
        let [a, b, c, d, x, y] = placement.0;
        let (source, rect) = pictures.shadow(
            primitive,
            image,
            [a, b, c, d, x / PT, y / PT],
            MAX_DECK_IMAGE_BYTES - self.builder.pictures.retained,
        )?;
        let layer = (self.register_picture(source)?, rect);
        self.builder
            .pictures
            .shadows
            .entry(key)
            .or_insert_with(|| Vec::with_capacity(1))
            .push(CachedShadow {
                primitive: primitive.clone(),
                layer,
            });
        Some(layer)
    }

    fn register_picture(&mut self, source: ImageSource) -> Option<ImageId> {
        let bytes = match &source {
            ImageSource::Encoded(_) => 0,
            ImageSource::Rgba8 { pixels, .. } => pixels.len(),
            _ => return None,
        };
        let images = &mut self.builder.document.images;
        let id = ImageId(u32::try_from(images.len()).ok()?);
        let retained = &mut self.builder.pictures.retained;
        if bytes as u64 > MAX_DECK_IMAGE_BYTES - *retained {
            return None;
        }
        *retained += bytes as u64;
        images.push(ImageData { source });
        Some(id)
    }

    pub(super) fn picture(
        &mut self,
        primitive: &Primitive,
        asset: &str,
        dest: ImageDestination,
    ) -> Option<(ImageId, f32)> {
        let Some(pictures) = self.pictures.as_deref_mut() else {
            return self.pdf_image(asset).map(|id| (id, 1.0));
        };
        let Primitive::Image {
            effects,
            tile,
            crop,
            ..
        } = primitive
        else {
            return None;
        };
        let opacity = effects
            .iter()
            .try_fold(1.0, |opacity, effect| match effect {
                ImageEffect::Alpha { amount } => Some(opacity * amount.clamp(0.0, 1.0)),
                _ => None,
            });
        let effects = if opacity.is_some() {
            &[][..]
        } else {
            effects.as_slice()
        };
        let opacity = opacity.unwrap_or(1.0);
        let bytes = match self.assets.and_then(|assets| assets.get(asset)) {
            Some(bytes) => Cow::Borrowed(*bytes),
            None => Cow::Owned((self.media)(asset)?),
        };
        let metafile = ooxml_metafile::is_metafile(&bytes);
        let vector = metafile || pictures.is_svg(&bytes);
        let key = PictureKey {
            asset: asset.to_owned(),
            effects: serde_json::to_vec(effects).ok()?,
            tile: tile.map(|tile| {
                [
                    dest.w,
                    dest.h,
                    tile.scale_x,
                    tile.scale_y,
                    crop.left,
                    crop.top,
                    crop.right,
                    crop.bottom,
                ]
                .map(f32::to_bits)
            }),
            fonts: metafile.then(|| (self.fonts.id(), self.fonts.font_count())),
        };
        let id = if let Some(&id) = self.builder.pictures.ids.get(&key) {
            id
        } else {
            let source = if vector || !effects.is_empty() || tile.is_some() {
                let left = MAX_DECK_IMAGE_BYTES - self.builder.pictures.retained;
                pictures.picture(primitive, &bytes, effects, self.fonts, left)?
            } else {
                pictures.encoded(&bytes)
            };
            let id = self.register_picture(source)?;
            if let Some(turn) = QuarterTurn::read(&bytes) {
                self.builder.pictures.quarter_turns.insert(id, turn);
            }
            self.builder.pictures.ids.insert(key, id);
            id
        };
        if vector {
            self.warn(PdfWarningKind::PictureRasterized);
        }
        Some((id, opacity))
    }
}

#[cfg(test)]
mod tests {
    use pptx_edit::{DeckSession, EditCtx};

    use super::*;
    use crate::SlideRenderer;
    use crate::pdf::{PdfBuilder, PdfSlide};

    #[allow(dead_code)]
    mod support {
        include!("../../../pptx-parse/tests/support/header_footer.rs");
    }

    const JPEG: &[u8] = include_bytes!("../../../ooxml-raster/tests/fixtures/progressive-444.jpg");

    #[derive(Default)]
    struct Probe(usize);

    impl SlidePictures for Probe {
        fn begin_slide(&mut self, _: f32, _: f32) {}

        fn is_svg(&self, _: &[u8]) -> bool {
            false
        }

        fn picture(
            &mut self,
            _: &Primitive,
            _: &[u8],
            _: &[ImageEffect],
            _: &FontStore,
            bytes_left: u64,
        ) -> Option<ImageSource> {
            self.0 += 1;
            (bytes_left >= 4).then(|| ImageSource::Rgba8 {
                width: 1,
                height: 1,
                pixels: vec![0; 4].into(),
            })
        }

        fn shadow(
            &mut self,
            _: &Primitive,
            _: Option<(&ImageSource, f32, Option<QuarterTurn>)>,
            _: [f32; 6],
            bytes_left: u64,
        ) -> Option<(ImageSource, [f32; 4])> {
            self.0 += 1;
            (bytes_left >= 4).then(|| {
                let source = ImageSource::Rgba8 {
                    width: 1,
                    height: 1,
                    pixels: vec![255; 4].into(),
                };
                (source, [1.0, 2.0, 3.0, 4.0])
            })
        }
    }

    #[test]
    fn one_master_shadow_survives_an_edit_and_leaves_the_last_jpeg_intact() {
        let card = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill>
            <a:effectLst><a:outerShdw blurRad="38100" dist="38100"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>
            </p:spPr></p:sp>"#;
        let other = r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="Dot"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm>
            <a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp>"#;
        let mut slides = [("", false); 40];
        slides[20].0 = other;
        let bytes = support::deck(&slides, "", "", "", None);
        let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
        let (_, master) = parts
            .iter_mut()
            .find(|(p, _)| p == support::MASTER)
            .unwrap();
        *master = std::str::from_utf8(master)
            .unwrap()
            .replace("</p:spTree>", &format!("{card}</p:spTree>"))
            .into_bytes();
        let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 1).unwrap();
        let mut snapshot = session.snapshot().unwrap();
        let renderer = SlideRenderer::new();
        let mut builder = PdfBuilder::new();
        builder.pictures.retained = MAX_DECK_IMAGE_BYTES - 4;
        let mut pictures = Probe::default();
        for index in 0..40 {
            if index == 20 {
                let slide = &snapshot.slides[index];
                session
                    .move_shape(
                        &EditCtx::local("pdf"),
                        &slide.id,
                        &slide.shapes[0].id,
                        100,
                        200,
                    )
                    .unwrap();
                snapshot = session.snapshot().unwrap();
            }
            let mut list = renderer
                .layout_slide(session.package(), &snapshot, index)
                .unwrap()
                .display_list;
            if index == 39 {
                let jpeg = serde_json::from_value(serde_json::json!({
                    "kind": "image", "objectId": 4, "name": "", "assetId": "last.jpg",
                    "x": 0, "y": 0, "w": 10, "h": 10
                }))
                .unwrap();
                list.primitives.push(jpeg);
            }
            let slide = PdfSlide {
                list: &list,
                fonts: renderer.fonts(),
                media: &|_| Some(JPEG.to_vec()),
                index: index as u32,
                destination: &|_| None,
            };
            builder
                .add_slide_with_pictures(slide, Some(&mut pictures), None)
                .unwrap();
        }
        let (doc, warnings) = builder.finish();
        assert!(warnings.is_empty(), "{warnings:?}");
        assert_eq!(pictures.0, 1);
        assert_eq!(doc.images.len(), 2);
        for page in &doc.pages {
            assert!(
                page.ops
                    .iter()
                    .any(|op| matches!(op, Op::Image { image, .. } if image.0 == 0))
            );
        }
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert!(output.bytes.windows(JPEG.len()).any(|bytes| bytes == JPEG));
    }

    #[test]
    fn a_full_deck_keeps_cached_pictures_and_warns_for_new_variants() {
        let mut builder = PdfBuilder::new();
        builder.pictures.retained = MAX_DECK_IMAGE_BYTES - 4;
        let fonts = FontStore::new();
        let mut pictures = Probe::default();
        for index in 0..101 {
            let mut image = serde_json::json!({
                "kind": "image", "objectId": 1, "name": "", "assetId": "a",
                "x": 0, "y": 0, "w": 10, "h": 10
            });
            if index == 99 {
                image["shadow"] = serde_json::json!({"color":"#00000080", "blur":2});
            } else {
                let threshold = if index == 100 { 0.1 } else { 0.5 };
                image["effects"] = serde_json::json!([{"kind":"biLevel","threshold":threshold}]);
            }
            let list = serde_json::from_value(serde_json::json!({
                "contractVersion": 1, "width": 10, "height": 10, "primitives": [image]
            }))
            .unwrap();
            let slide = PdfSlide {
                list: &list,
                fonts: &fonts,
                media: &|_| Some(JPEG.to_vec()),
                index,
                destination: &|_| None,
            };
            builder
                .add_slide_with_pictures(slide, Some(&mut pictures), None)
                .unwrap();
        }
        let (doc, warnings) = builder.finish();
        assert_eq!(doc.pages.len(), 101);
        assert_eq!(doc.images.len(), 2);
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert!(output.bytes.windows(JPEG.len()).any(|bytes| bytes == JPEG));
        assert_eq!(pictures.0, 3);
        assert_eq!(warnings.len(), 2);
        assert_eq!(warnings[0].page, Some(99));
        assert_eq!(warnings[0].kind, PdfWarningKind::EffectDropped);
        assert_eq!(warnings[1].page, Some(100));
        assert_eq!(warnings[1].kind, PdfWarningKind::ImageUndecodable);
    }
}
