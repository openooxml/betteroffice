use std::borrow::Cow;

use docx_layout::pdf::PictureRaster;
use ooxml_pdf::ImageSource;
use ooxml_text::FontStore;

#[doc(hidden)]
pub struct PdfPictureRaster {
    replay: ooxml_metafile::ReplayBudget,
    pending: Option<ooxml_raster::svg::SvgImage>,
}

impl PdfPictureRaster {
    pub fn new() -> Self {
        Self {
            replay: ooxml_metafile::ReplayBudget::default(),
            pending: None,
        }
    }
}

impl Default for PdfPictureRaster {
    fn default() -> Self {
        Self::new()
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

    fn decode_reduced_picture(&mut self, bytes: &[u8], max_pixels: u64) -> Option<ImageSource> {
        match ooxml_raster::downscale::within_pixels(bytes, max_pixels, u64::MAX) {
            Cow::Borrowed(_) => None,
            Cow::Owned(smaller) => Some(ImageSource::Encoded(smaller.into())),
        }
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

    #[test]
    fn a_photo_past_the_cap_stays_a_file_of_its_kind() {
        let photo = image::RgbImage::from_fn(80, 60, |x, y| image::Rgb([x as u8, y as u8, 90]));
        for (format, mark) in [
            (image::ImageFormat::Jpeg, &[0xFF, 0xD8][..]),
            (image::ImageFormat::Png, b"\x89PNG"),
        ] {
            let mut bytes = std::io::Cursor::new(Vec::new());
            photo.write_to(&mut bytes, format).unwrap();
            let bytes = bytes.into_inner();
            let mut raster = PdfPictureRaster::new();
            let Some(ImageSource::Encoded(smaller)) = raster.decode_reduced_picture(&bytes, 1_200)
            else {
                panic!("{format:?} is not handed on as a file");
            };
            assert!(smaller.starts_with(mark));
            let smaller = image::load_from_memory(&smaller).unwrap();
            assert!(smaller.width() * smaller.height() <= 1_200);
            assert!(raster.decode_reduced_picture(&bytes, 4_800).is_none());
        }
    }

    #[test]
    fn begin_page_restores_an_exhausted_replay_budget() {
        let emf = include_bytes!("../../ooxml-metafile/tests/fixtures/shapes.emf");
        let fonts = FontStore::default();
        let mut raster = PdfPictureRaster {
            replay: ooxml_metafile::ReplayBudget { work: 0, pixels: 0 },
            pending: None,
        };
        assert!(
            raster
                .prepare_raster_picture(emf, &fonts, 1_000_000, 1_000_000)
                .is_none()
        );
        assert!(raster.render_raster_picture().is_none());
        raster.begin_page();
        assert!(
            raster
                .prepare_raster_picture(emf, &fonts, 1_000_000, 1_000_000)
                .is_some()
        );
        assert!(raster.render_raster_picture().is_some());
    }
}
