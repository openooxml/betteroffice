use std::borrow::Cow;

use docx_layout::pdf::PictureRaster;
use ooxml_pdf::ImageSource;
use ooxml_text::FontStore;

pub(super) struct PdfPictureRaster {
    replay: ooxml_metafile::ReplayBudget,
}

impl PdfPictureRaster {
    pub(super) fn new() -> Self {
        Self {
            replay: ooxml_metafile::ReplayBudget::default(),
        }
    }
}

impl PictureRaster for PdfPictureRaster {
    fn begin_page(&mut self) {
        self.replay = ooxml_metafile::ReplayBudget::default();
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

    fn reduced_picture(
        &mut self,
        bytes: &[u8],
        width: u32,
        height: u32,
        max_pixels: u64,
        max_bytes: u64,
    ) -> (Option<ImageSource>, Option<(u64, u64)>) {
        use ooxml_raster::downscale;

        let Some((pixels, cost)) = downscale::reduced_cost(bytes, width, height, max_pixels) else {
            return (None, None);
        };
        if cost > max_bytes {
            return (None, None);
        }
        let charge = (pixels, cost);
        let source = downscale::decode_reduced(bytes, max_pixels).map(|(pixels, width, height)| {
            ImageSource::Rgba8 {
                width,
                height,
                pixels: pixels.into(),
            }
        });
        (source, Some(charge))
    }

    fn raster_picture(
        &mut self,
        bytes: &[u8],
        fonts: &FontStore,
        pixels: u64,
        work: u64,
    ) -> (Option<ImageSource>, Option<(u64, u64, u64)>) {
        use ooxml_raster::svg;

        let work = work.min(svg::MAX_SVG_RENDER_WORK);
        if pixels == 0 || work == 0 {
            return (None, None);
        }
        let image = if ooxml_metafile::is_metafile(bytes) {
            let Some(markup) =
                ooxml_metafile::to_svg_with_budget(bytes, &mut self.replay).ok()
            else {
                return (None, None);
            };
            let markup = markup.markup.as_bytes();
            let fonts = svg::has_text_element(markup).then(|| svg::metafile_fontdb(fonts));
            svg::parse_metafile_within(markup, pixels, work, fonts).ok()
        } else {
            svg::parse_within_work(bytes, pixels, work).ok()
        };
        let Some(image) = image else {
            return (None, None);
        };
        let pixels = image.pixels();
        let charge = (pixels, pixels.saturating_mul(8), image.work());
        let source = image.render().ok().map(|(pixels, size)| ImageSource::Rgba8 {
            width: size.width(),
            height: size.height(),
            pixels: pixels.into(),
        });
        (source, Some(charge))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vector_refusals_do_not_poison_later_pages() {
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4"/></svg>"#;
        let metafile = include_bytes!("../../../ooxml-metafile/tests/fixtures/shapes.emf");
        let fonts = FontStore::default();
        let mut raster = PdfPictureRaster::new();
        assert!(raster.is_vector(svg));
        assert!(raster.is_vector(metafile));
        let (source, charge) = raster.raster_picture(svg, &fonts, 0, docx_raster::MAX_PAGE_SVG_WORK);
        assert!(source.is_none());
        assert!(charge.is_none());
        let (source, _) = raster.raster_picture(svg, &fonts, 16, 0);
        assert!(source.is_none());
        raster.begin_page();
        let (source, _) = raster.raster_picture(svg, &fonts, 16, docx_raster::MAX_PAGE_SVG_WORK);
        assert!(source.is_some());
        let (source, _) =
            raster.raster_picture(metafile, &fonts, 1_000_000, docx_raster::MAX_PAGE_SVG_WORK);
        assert!(source.is_some());
    }
}
