use std::borrow::Cow;

use docx_layout::pdf::PictureRaster;
use ooxml_pdf::ImageSource;
use ooxml_text::FontStore;

pub(super) struct PdfPictureRaster {
    replay: ooxml_metafile::ReplayBudget,
    pending: Option<ooxml_raster::svg::SvgImage>,
}

impl PdfPictureRaster {
    pub(super) fn new() -> Self {
        Self {
            replay: ooxml_metafile::ReplayBudget::default(),
            pending: None,
        }
    }
}

impl PictureRaster for PdfPictureRaster {
    fn begin_page(&mut self) {
        self.replay = ooxml_metafile::ReplayBudget::default();
        self.pending = None;
    }

    fn is_placeholder_svg(&mut self, bytes: &[u8]) -> bool {
        ooxml_metafile::is_placeholder_svg(bytes)
    }

    fn is_vector(&mut self, bytes: &[u8]) -> bool {
        ooxml_metafile::is_metafile(bytes) || ooxml_raster::svg::looks_like_svg(bytes)
    }

    fn png_with_end<'a>(&mut self, bytes: &'a [u8]) -> Cow<'a, [u8]> {
        ooxml_raster::png_with_end(bytes)
    }

    fn prepare_reduced_picture(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
        max_pixels: u64,
        max_bytes: u64,
    ) -> Option<(u64, u64)> {
        let (pixels, cost) =
            ooxml_raster::downscale::reduced_cost(bytes, width, height, max_pixels)?;
        if cost > max_bytes {
            return None;
        }
        Some((pixels, cost))
    }

    fn decode_reduced_picture(
        &mut self,
        bytes: &[u8],
        max_pixels: u64,
    ) -> Option<ImageSource> {
        ooxml_raster::downscale::decode_reduced(bytes, max_pixels).map(
            |(pixels, width, height)| ImageSource::Rgba8 {
                width,
                height,
                pixels: pixels.into(),
            },
        )
    }

    fn prepare_raster_picture(
        &mut self,
        bytes: &[u8],
        fonts: &FontStore,
        pixels: u64,
        work: u64,
    ) -> Option<(u64, u64, u64)> {
        use ooxml_raster::svg;

        self.pending = None;
        let work = work.min(svg::MAX_SVG_RENDER_WORK);
        if pixels == 0 || work == 0 {
            return None;
        }
        let image = if ooxml_metafile::is_metafile(bytes) {
            let markup = ooxml_metafile::to_svg_with_budget(bytes, &mut self.replay).ok()?;
            let markup = markup.markup.as_bytes();
            let fonts = svg::has_text_element(markup).then(|| svg::metafile_fontdb(fonts));
            svg::parse_metafile_within(markup, pixels, work, fonts).ok()?
        } else {
            svg::parse_within_work(bytes, pixels, work).ok()?
        };
        let pixels = image.pixels();
        let charge = (pixels, pixels.saturating_mul(8), image.work());
        self.pending = Some(image);
        Some(charge)
    }

    fn render_raster_picture(&mut self) -> Option<ImageSource> {
        let image = self.pending.take()?;
        let (pixels, size) = image.render().ok()?;
        Some(ImageSource::Rgba8 {
            width: size.width(),
            height: size.height(),
            pixels: pixels.into(),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::pdf::tests::{display_page, image, inline_picture};

    #[test]
    fn vector_refusals_do_not_poison_later_pages() {
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4"/></svg>"#;
        let reference = inline_picture("image/svg+xml", svg);
        let metafile = inline_picture(
            "image/emf",
            include_bytes!("../../../ooxml-metafile/tests/fixtures/shapes.emf"),
        );
        let oversized = inline_picture(
            "image/svg+xml",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><circle cx="2" cy="2" r="2"/></svg>"#,
        );
        let fonts = FontStore::default();
        let mut exhausted = PdfPictureRaster::new();
        exhausted.replay.work = 0;
        assert!(
            exhausted
                .prepare_raster_picture(
                    include_bytes!("../../../ooxml-metafile/tests/fixtures/shapes.emf"),
                    &fonts,
                    1_000_000,
                    docx_raster::MAX_PAGE_SVG_WORK,
                )
                .is_none()
        );
        assert!(exhausted.render_raster_picture().is_none());

        let mut raster = PdfPictureRaster::new();
        let raster_ref: &mut dyn PictureRaster = &mut raster;
        let mut painter = docx_layout::pdf::PdfPainter::new(None, None, Some(raster_ref));
        painter
            .set_next_picture_spent(docx_layout::pdf::MAX_PAGE_IMAGE_PIXELS - 1, 0, 0);
        painter
            .paint_page(
                &display_page(vec![image(&oversized, 10.0, 10.0)]),
                0,
                &fonts,
                &Default::default(),
            )
            .unwrap();
        assert_eq!(
            painter.picture_spent().0,
            docx_layout::pdf::MAX_PAGE_IMAGE_PIXELS - 1
        );
        painter.set_next_picture_spent(
            0,
            0,
            docx_layout::pdf::MAX_PAGE_SVG_WORK,
        );
        painter
            .paint_page(
                &display_page(vec![image(&reference, 10.0, 10.0)]),
                0,
                &fonts,
                &Default::default(),
            )
            .unwrap();
        painter.set_next_picture_spent(
            0,
            0,
            docx_layout::pdf::MAX_PAGE_SVG_WORK,
        );
        painter
            .paint_page(
                &display_page(vec![image(&metafile, 10.0, 10.0)]),
                0,
                &fonts,
                &Default::default(),
            )
            .unwrap();
        let (_, warnings) = painter.finish();
        assert_eq!(warnings.len(), 3);
        assert!(
            warnings
                .iter()
                .all(|warning| warning.kind == crate::PdfWarningKind::ImageUndecodable)
        );

        let mut raster = PdfPictureRaster::new();
        let raster_ref: &mut dyn PictureRaster = &mut raster;
        let mut painter = docx_layout::pdf::PdfPainter::new(None, None, Some(raster_ref));
        painter
            .paint_page(
                &display_page(vec![
                    image(&oversized, 10.0, 10.0),
                    image(&reference, 10.0, 10.0),
                    image(&metafile, 10.0, 10.0),
                ]),
                1,
                &fonts,
                &Default::default(),
            )
            .unwrap();
        let (document, warnings) = painter.finish();
        assert!(
            document.pages[0]
                .ops
                .iter()
                .filter(|op| matches!(op, ooxml_pdf::Op::Image { .. }))
                .count()
                == 3
        );
        assert!(
            warnings
                .iter()
                .all(|warning| warning.kind == crate::PdfWarningKind::PictureRasterized)
        );
    }
}
