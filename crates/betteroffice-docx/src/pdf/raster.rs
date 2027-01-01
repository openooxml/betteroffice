pub(super) use docx_raster::PdfPictureRaster;

#[cfg(test)]
mod tests {
    use super::*;
    use crate::pdf::tests::{display_page, image, inline_picture};
    use docx_layout::pdf::PictureRaster;
    use ooxml_text::FontStore;

    #[test]
    fn every_photo_past_the_pixel_cap_of_a_page_is_written_smaller() {
        let (width, height) = (8200_u32, 4100_u32);
        let photos = [60_u8, 120, 180].map(|shade| {
            let mut bytes = Vec::new();
            let mut encoder = png::Encoder::new(&mut bytes, width, height);
            encoder.set_color(png::ColorType::Grayscale);
            encoder
                .write_header()
                .unwrap()
                .write_image_data(&vec![shade; (width * height) as usize])
                .unwrap();
            image(&inline_picture("image/png", &bytes), 10.0, 10.0)
        });
        let mut raster = PdfPictureRaster::new();
        let raster: &mut dyn PictureRaster = &mut raster;
        let mut painter = docx_layout::pdf::PdfPainter::new(None, None, Some(raster)).untagged();
        let page = display_page(photos.to_vec());
        painter
            .paint_page(&page, 0, &FontStore::default(), &Default::default())
            .unwrap();
        let (document, warnings) = painter.finish();
        assert!(warnings.is_empty(), "{warnings:?}");
        let output = ooxml_pdf::write(&document, &Default::default()).unwrap();
        assert!(output.warnings.is_empty(), "{:?}", output.warnings);
        let size = b"/Width 4096";
        let written = output.bytes.windows(size.len());
        assert_eq!(written.filter(|window| window == size).count(), 3);
    }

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
        let emf = include_bytes!("../../../ooxml-metafile/tests/fixtures/shapes.emf");
        let mut raster = PdfPictureRaster::new();
        for _ in 0..100_000 {
            let _ = raster.prepare_raster_picture(emf, &fonts, 1_000_000, 1);
        }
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

        let raster_ref: &mut dyn PictureRaster = &mut raster;
        let mut painter =
            docx_layout::pdf::PdfPainter::new(None, None, Some(raster_ref)).untagged();
        painter.set_next_picture_spent(docx_layout::pdf::MAX_PAGE_IMAGE_PIXELS - 1, 0, 0);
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
        painter.set_next_picture_spent(0, 0, docx_layout::pdf::MAX_PAGE_SVG_WORK);
        painter
            .paint_page(
                &display_page(vec![image(&reference, 10.0, 10.0)]),
                0,
                &fonts,
                &Default::default(),
            )
            .unwrap();
        painter.set_next_picture_spent(0, 0, docx_layout::pdf::MAX_PAGE_SVG_WORK);
        painter
            .paint_page(
                &display_page(vec![image(&metafile, 10.0, 10.0)]),
                0,
                &fonts,
                &Default::default(),
            )
            .unwrap();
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
        assert_eq!(warnings.len(), 6);
        assert!(
            warnings[..3]
                .iter()
                .all(|warning| warning.kind == crate::PdfWarningKind::ImageUndecodable)
        );
        assert!(
            warnings[3..]
                .iter()
                .all(|warning| warning.kind == crate::PdfWarningKind::PictureRasterized)
        );
        assert!(document.pages[..3].iter().all(|page| {
            !page
                .ops
                .iter()
                .any(|op| matches!(op, ooxml_pdf::Op::Image { .. }))
        }));
        assert_eq!(
            document.pages[3]
                .ops
                .iter()
                .filter(|op| matches!(op, ooxml_pdf::Op::Image { .. }))
                .count(),
            3
        );
    }
}
