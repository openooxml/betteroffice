use docx_layout::display_list::Primitive;
#[cfg(feature = "raster")]
use docx_layout::pdf::PdfPainter;
#[cfg(feature = "raster")]
use docx_layout::text_placement::{
    FontSpecCache, PlacementEvent, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};
#[cfg(feature = "raster")]
use ooxml_pdf::{ArtifactKind, GlyphRun};
#[cfg(feature = "raster")]
use ooxml_pdf::{LinkTarget, Op};
#[cfg(feature = "raster")]
use serde_json::json;

use super::PdfOptions;
use crate::{DisplayList, Document, Error};

#[cfg(feature = "raster")]
const PT: f32 = 72.0 / 96.0;
const TEXT: &str = "Latin text";
const LINK: &str = "https://example.com/docx";
const LINES: &str = "mailto:a@example.com?body=1&#10;2";

fn document(with_header_and_link: bool, two_pages: bool) -> Document {
    let run = format!("<w:r><w:t>{TEXT}</w:t></w:r>");
    let (body, header) = if with_header_and_link {
        (
            format!(r#"<w:p><w:hyperlink r:id="link">{run}</w:hyperlink></w:p>"#),
            r#"<w:headerReference w:type="default" r:id="head"/>"#,
        )
    } else {
        (format!("<w:p>{run}</w:p>"), "")
    };
    let second = if two_pages {
        r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>"#
    } else {
        ""
    };
    document_with_body(&format!("{body}{second}"), header)
}

fn document_with_body(body: &str, header: &str) -> Document {
    document_with_styles(body, header, "")
}

fn document_with_styles(body: &str, header: &str, styles: &str) -> Document {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{LINK}" TargetMode="External"/><Relationship Id="lines" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{LINES}" TargetMode="External"/><Relationship Id="head" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}<w:sectPr>{header}<w:pgSz w:w="10080" w:h="12960"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>"#)),
        ("word/header1.xml", r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#.to_owned()),
    ];
    let mut parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    if !styles.is_empty() {
        for (name, end, entry) in [
            (
                "[Content_Types].xml",
                "</Types>",
                r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                "</Relationships>",
                r#"<Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
            ),
        ] {
            let (_, xml) = parts.iter_mut().find(|(part, _)| part == name).unwrap();
            let text = String::from_utf8(std::mem::take(xml)).unwrap();
            *xml = text.replace(end, &format!("{entry}{end}")).into_bytes();
        }
        let xml = format!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{styles}</w:styles>"#
        );
        parts.push(("word/styles.xml".into(), xml.into_bytes()));
    }
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        &bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(&bytes).unwrap();
    #[cfg(feature = "raster")]
    let mut document = document;
    #[cfg(feature = "raster")]
    document
        .register_font(
            "Calibri",
            false,
            false,
            ooxml_text::base_latin_face(false, false),
        )
        .unwrap();
    document
}

fn justified_document(spacing: &str) -> Document {
    let body = format!(
        r#"<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr>
        <w:rFonts w:ascii="Noto Sans JP" w:eastAsia="Noto Sans JP" w:hAnsi="Noto Sans JP"/>
        <w:sz w:val="30"/><w:szCs w:val="30"/>{spacing}</w:rPr><w:t>{}</w:t></w:r></w:p>
        <w:p><w:r><w:t>Edit here</w:t></w:r></w:p>"#,
        "中文日本".repeat(10)
    );
    let mut document = document_with_body(&body, "");
    let bytes = include_bytes!("../../../../packages/fonts-cjk/assets/NotoSansJP-Regular.otf.zst");
    let face = betteroffice_fonts::decode(bytes, None, 64 << 20).unwrap();
    document
        .register_font("Noto Sans JP", false, false, &face)
        .unwrap();
    document
}

fn first_line_positions(list: &DisplayList) -> Vec<f64> {
    list.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run)
                if run.attrs.line_index == Some(0)
                    && run.text.chars().all(|c| "中文日本".contains(c)) =>
            {
                Some(&run.glyphs)
            }
            _ => None,
        })
        .flatten()
        .map(|glyph| glyph.x)
        .collect()
}

fn pdf_positions(document: &Document) -> Vec<f64> {
    document
        .with_pdf_display_list(&PdfOptions::default(), |list, _, _| {
            Ok(first_line_positions(list))
        })
        .unwrap()
}

fn saved_positions(document: &Document) -> Vec<f64> {
    document
        .with_saved_display_list(Default::default(), |list, _, _| {
            Ok(first_line_positions(list))
        })
        .unwrap()
}

#[test]
fn pdf_justifies_clean_body_lines_and_uses_saved_positions_after_an_edit() {
    let mut document = justified_document("");
    assert!(document.renders_from_model());
    let clean = pdf_positions(&document);
    let saved = saved_positions(&document);
    assert_eq!(clean.len(), 26);
    assert_eq!(clean[25], 580.0);
    assert_eq!(
        saved,
        (0..26).map(|i| 72.0 + 20.0 * i as f64).collect::<Vec<_>>()
    );
    document.replace_paragraph_text_at(1, "Edited").unwrap();
    assert!(!document.renders_from_model());
    assert_eq!(pdf_positions(&document), saved);
}

#[test]
fn negative_run_spacing_keeps_the_pdf_line_at_measured_positions() {
    let document = justified_document(r#"<w:spacing w:val="-3"/>"#);
    let positions = pdf_positions(&document);
    assert_eq!(positions.len(), 26);
    assert!(positions[1] - positions[0] < 20.0);
    assert_eq!(positions, saved_positions(&document));
}

#[cfg(feature = "raster")]
fn model(document: &Document, options: &PdfOptions) -> ooxml_pdf::Document {
    document
        .with_pdf_display_list(options, |list, aliases, report| {
            document
                .pdf_model(list, options, aliases, report, false)
                .map(|(model, ..)| model)
        })
        .unwrap()
}

#[cfg(feature = "raster")]
fn runs(ops: &[Op]) -> impl Iterator<Item = &GlyphRun> {
    ops.iter().filter_map(|op| match op {
        Op::GlyphRun(run) => Some(run),
        _ => None,
    })
}

#[cfg(feature = "raster")]
#[test]
fn page_count_and_dimensions_match_png() {
    let document = document(false, true);
    let model = model(&document, &PdfOptions::default());
    let options = crate::RenderOptions::default();
    assert_eq!(model.pages.len(), 2);
    for (index, page) in model.pages.iter().enumerate() {
        let png = document
            .render_png(crate::PngTarget { page: index }, &options)
            .unwrap();
        let width = u32::from_be_bytes(png.bytes[16..20].try_into().unwrap());
        let height = u32::from_be_bytes(png.bytes[20..24].try_into().unwrap());
        assert_eq!(
            (page.width, page.height),
            (width as f32 * PT, height as f32 * PT)
        );
    }
    assert!(matches!(
        document.render_png(crate::PngTarget { page: 2 }, &options),
        Err(Error::Render(error)) if error == "page ordinal 2 is out of range"
    ));
}

#[cfg(feature = "raster")]
#[test]
fn latin_text_preserves_glyph_positions_and_reading_order() {
    let document = document(false, false);
    let options = PdfOptions::default();
    document
        .with_pdf_display_list(&options, |list, mut aliases, _| {
            let mut registry = document.fonts.lock().unwrap();
            document.prepare_display_fonts(
                &mut registry,
                list,
                0,
                Default::default(),
                false,
                &mut aliases,
            )?;
            let chains = crate::render_layout::display_font_chains(&registry.chains, aliases);
            let mut page = list.pages[0].clone();
            let mut painter = PdfPainter::new(None, None, None);
            painter
                .paint_page(&page, 0, &registry.store, &chains)
                .map_err(|error| Error::Render(error.to_string()))?;
            let (produced, _) = painter.finish();
            let produced = produced.pages.into_iter().next().unwrap();
            let mut ordered: Vec<_> = runs(&produced.ops).collect();
            ordered.sort_by_key(|run| run.reading_index);
            assert_eq!(
                ordered
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>(),
                TEXT
            );
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);

            for primitive in &mut page.primitives {
                if let Primitive::GlyphRun(run) = primitive {
                    let first = &run.glyphs[0];
                    *primitive = serde_json::from_value(json!({
                    "kind": "text", "text": run.text, "color": run.color,
                    "x": first.x, "baselineY": first.y, "font": format!("{}px Calibri", run.size),
                    "width": run.glyphs.iter().map(|glyph| glyph.advance).sum::<f64>(),
                })).unwrap();
                }
            }
            assert!(
                page.primitives
                    .iter()
                    .any(|primitive| matches!(primitive, Primitive::Text(_)))
            );
            let mut painter = PdfPainter::new(None, None, None);
            painter
                .paint_page(&page, 0, &registry.store, &chains)
                .map_err(|error| Error::Render(error.to_string()))?;
            let (produced, _) = painter.finish();
            let produced = produced.pages.into_iter().next().unwrap();
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);
            Ok(())
        })
        .unwrap();
}

#[cfg(feature = "raster")]
fn assert_positions(
    primitives: &[Primitive],
    ops: &[Op],
    fonts: &ooxml_text::FontStore,
    chains: &docx_layout::text_placement::FontChains,
) {
    let mut expected = Vec::new();
    let mut specs = FontSpecCache::default();
    for primitive in primitives {
        let mut collect = |event: PlacementEvent<'_>| {
            if let PlacementEvent::Glyph(glyph) = event {
                expected.push((glyph.id, glyph.x * PT, glyph.y * PT));
            }
            Ok(())
        };
        match primitive {
            Primitive::Text(run) => {
                let font = specs.font(&run.font).unwrap();
                let prepared = PreparedText::new(run, &font, |_| Ok(())).unwrap();
                place_text(&prepared, fonts, chains, &mut collect).unwrap();
            }
            Primitive::GlyphRun(run) => {
                let prepared = PreparedGlyphRun::new(run, |_| Ok(())).unwrap().unwrap();
                place_glyph_run(&prepared, &mut collect).unwrap();
            }
            _ => {}
        }
    }
    let actual: Vec<_> = runs(ops)
        .flat_map(|run| {
            run.glyphs.iter().map(|glyph| {
                (
                    u32::from(glyph.id),
                    run.origin.x + glyph.x,
                    run.origin.y + glyph.y,
                )
            })
        })
        .collect();
    assert_eq!(actual.len(), expected.len());
    assert!(!actual.is_empty());
    for ((id, x, y), (expected_id, expected_x, expected_y)) in actual.into_iter().zip(expected) {
        assert_eq!(id, expected_id);
        assert!((x - expected_x).abs() < 0.0001);
        assert!((y - expected_y).abs() < 0.0001);
    }
}

#[cfg(feature = "raster")]
#[test]
fn hyperlink_has_a_run_box_and_header_has_an_artifact() {
    let document = document(true, false);
    let model = model(&document, &PdfOptions::default());
    let page = &model.pages[0];
    let mut linked = String::new();
    for (index, op) in page.ops.iter().enumerate() {
        let Op::Link {
            rects,
            target: LinkTarget::Uri(uri),
        } = op
        else {
            continue;
        };
        assert_eq!(uri, LINK);
        let start = page.ops[..index]
            .iter()
            .rposition(|op| matches!(op, Op::PushState))
            .unwrap();
        for run in runs(&page.ops[start..index]) {
            linked.push_str(&run.text);
            assert!(rects.iter().any(|rect| run.glyphs.iter().all(|glyph| {
                let x = run.origin.x + glyph.x;
                let y = run.origin.y + glyph.y;
                x >= rect.x && x <= rect.x + rect.width && y >= rect.y && y <= rect.y + rect.height
            })));
        }
    }
    assert_eq!(linked, TEXT);
    let header = page
        .artifacts
        .iter()
        .filter(|artifact| artifact.kind == ArtifactKind::Header)
        .flat_map(|artifact| runs(&page.ops[artifact.ops.clone()]))
        .map(|run| run.text.as_str())
        .collect::<String>();
    assert_eq!(header, "Header text");
}

#[cfg(feature = "raster")]
#[test]
fn a_link_over_two_lines_stays_text_beside_a_working_one() {
    let link = |id: &str| {
        format!(r#"<w:p><w:hyperlink r:id="{id}"><w:r><w:t>{TEXT}</w:t></w:r></w:hyperlink></w:p>"#)
    };
    let document = document_with_body(&(link("lines") + &link("link")), "");
    let export = document.export_pdf(&PdfOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert!(pdf.contains(&format!("/URI ({LINK})")));
    assert!(!pdf.contains("mailto:"));
    let rejected = |w: &&super::PdfWarning| w.kind == super::PdfWarningKind::LinkSchemeRejected;
    assert_eq!(export.warnings.iter().filter(rejected).count(), 1);
}

#[cfg(feature = "raster")]
#[test]
fn export_names_the_language_and_accepts_a_language_code() {
    for (lang, written) in [("de-CH", true), ("0409", false), ("x-none", false)] {
        let defaults = format!(
            r#"<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="{lang}"/></w:rPr></w:rPrDefault></w:docDefaults>"#
        );
        let body = format!("<w:p><w:r><w:t>{TEXT}</w:t></w:r></w:p>");
        let document = document_with_styles(&body, "", &defaults);
        let export = document.export_pdf(&PdfOptions::default()).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.contains(&format!("/Lang ({lang})")), written, "{lang}");
        assert_eq!(pdf.contains("/Lang "), written, "{lang}");
    }
}

#[cfg(feature = "raster")]
#[test]
fn export_writes_pdf_and_can_select_one_page() {
    let document = document(false, true);
    let all = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(all.bytes.starts_with(b"%PDF-"));
    let options = PdfOptions::default().pages([1]);
    let selected = document.export_pdf(&options).unwrap();
    assert!(selected.bytes.starts_with(b"%PDF-"));
    assert!(
        selected
            .bytes
            .windows(b"/Count 1".len())
            .any(|bytes| bytes == b"/Count 1")
    );
    document
        .with_pdf_display_list(&options, |list, _, _| {
            assert!(list.pages[0].unbuilt);
            assert!(!list.pages[1].unbuilt);
            Ok(())
        })
        .unwrap();
    let model = model(&document, &options);
    assert_eq!(model.pages.len(), 1);
    assert_eq!(
        runs(&model.pages[0].ops)
            .map(|run| run.text.as_str())
            .collect::<String>(),
        "Second page"
    );
}

#[cfg(feature = "raster")]
#[test]
fn non_finite_supplied_glyph_is_a_render_error() {
    let document = document(false, false);
    let mut list: DisplayList = serde_json::from_value(json!({
        "pages": [{
            "pageIndex": 0, "width": 96, "height": 96,
            "primitives": [{
                "kind": "glyphRun", "fontId": 0, "size": 12, "color": "#000000", "text": "a",
                "glyphs": [{"id": 1, "x": 1, "y": 2, "cluster": 0, "advance": 3}]
            }]
        }]
    }))
    .unwrap();
    let Primitive::GlyphRun(run) = &mut list.pages[0].primitives[0] else {
        panic!("expected glyph run")
    };
    run.glyphs[0].y = f64::INFINITY;
    assert!(matches!(
        document.pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            false,
        ),
        Err(Error::Render(message)) if message.contains("non-finite")
    ));
}

#[cfg(feature = "raster")]
pub(super) fn display_page(primitives: Vec<serde_json::Value>) -> crate::DisplayPage {
    serde_json::from_value(json!({
        "pageIndex": 0, "width": 96, "height": 96, "primitives": primitives,
    }))
    .unwrap()
}

#[cfg(feature = "raster")]
pub(super) fn inline_picture(mime: &str, bytes: &[u8]) -> String {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    format!("data:{mime};base64,{}", STANDARD.encode(bytes))
}

#[cfg(feature = "raster")]
pub(super) fn image(reference: &str, width: f32, height: f32) -> serde_json::Value {
    json!({
        "kind": "image", "relId": reference, "x": 10, "y": 10, "w": width, "h": height,
    })
}

#[test]
fn empty_page_selection_is_invalid() {
    let document = document(false, false);
    assert!(matches!(
        document.export_pdf(&PdfOptions::default().pages([])),
        Err(Error::Export(failure)) if failure.code == crate::structured::ExportFailureCode::InvalidOptions
    ));
    assert!(matches!(
        PdfOptions::default().pages([1]).validate(1),
        Err(Error::Export(failure))
            if failure.code == crate::structured::ExportFailureCode::InvalidOptions
                && failure.message == "page 1 is out of range for 1 pages"
    ));
}

#[test]
fn writer_receives_the_memory_and_output_limits() {
    let options = PdfOptions::default().max_bytes(4096).write_options();
    assert_eq!(
        options.max_memory,
        Some(docx_layout::pdf::MAX_WRITER_MEMORY)
    );
    assert_eq!(options.max_bytes, Some(4096));
}

#[cfg(all(feature = "pdf", feature = "raster"))]
#[test]
fn pdf_limits_match_docx_raster() {
    assert_eq!(
        docx_layout::pdf::MAX_DATA_URL_BYTES,
        docx_raster::MAX_DATA_URL_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_BYTES,
        docx_raster::MAX_IMAGE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_CACHE_BYTES,
        docx_raster::MAX_IMAGE_CACHE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_PIXELS,
        docx_raster::MAX_IMAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_GLYPHS,
        docx_raster::MAX_PAGE_GLYPHS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_IMAGE_BYTES,
        docx_raster::MAX_PAGE_IMAGE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_IMAGE_PIXELS,
        docx_raster::MAX_PAGE_IMAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_PIXELS,
        docx_raster::MAX_PAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_SCRATCH_BYTES_PER_PIXEL,
        docx_raster::MAX_PAGE_SCRATCH_BYTES_PER_PIXEL
    );
    assert_eq!(
        docx_layout::pdf::MIN_PAGE_SCRATCH_BYTES,
        docx_raster::MIN_PAGE_SCRATCH_BYTES
    );
    assert_eq!(
        docx_layout::pdf::PATH_SEGMENT_BYTES,
        docx_raster::PATH_SEGMENT_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_SVG_WORK,
        docx_raster::MAX_PAGE_SVG_WORK
    );
}

#[cfg(feature = "raster")]
#[test]
fn metafile_placeholder_is_not_rasterized() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    let markup = ooxml_metafile::placeholder_svg(30.0, 40.0);
    let reference = format!("data:image/svg+xml;base64,{}", STANDARD.encode(markup));
    let mut raster = super::raster::PdfPictureRaster::new();
    let raster_ref: &mut dyn docx_layout::pdf::PictureRaster = &mut raster;
    let mut painter = PdfPainter::new(None, None, Some(raster_ref));
    painter
        .paint_page(
            &display_page(vec![image(&reference, 10.0, 10.0)]),
            0,
            &Default::default(),
            &Default::default(),
        )
        .unwrap();
    let (document, warnings) = painter.finish();
    let output = &document.pages[0];
    assert!(!output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].kind, super::PdfWarningKind::ImageUndecodable);
}

#[cfg(feature = "raster")]
fn glyph(text: &str, cluster: u32) -> serde_json::Value {
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text,
        "glyphs": [{"id": 1, "x": 1, "y": 10, "cluster": cluster, "advance": 3}],
    })
}

#[cfg(feature = "raster")]
fn glyph_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let glyphs: Vec<_> = text
        .char_indices()
        .map(|(index, _)| {
            json!({"id": 1, "x": x + index as f64 * 3.0, "y": 10, "cluster": index, "advance": 3})
        })
        .collect();
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text, "docStart": doc_start,
        "docEnd": doc_start + text.len() as i64, "lineIndex": 0, "glyphs": glyphs,
    })
}

#[cfg(feature = "raster")]
fn agreement_text(primitives: Vec<serde_json::Value>) -> String {
    let page = display_page(primitives);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            true,
        )
        .unwrap();
    agreement[0].0.clone()
}

#[cfg(feature = "raster")]
#[test]
fn agreement_expected_text_drops_object_replacement_and_soft_hyphen() {
    let page = display_page(vec![glyph("a\u{fffc}\u{ad}b", 0)]);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            true,
        )
        .unwrap();
    assert_eq!(agreement[0].0, "ab");
}

#[cfg(feature = "raster")]
#[test]
fn tracked_fixture_document_exports_pdf() {
    let bytes = include_bytes!("../../../ooxml-opc/tests/fixtures/betteroffice-demo.docx");
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(bytes).unwrap();
    let export = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
}

#[cfg(feature = "raster")]
#[test]
fn display_only_font_substitutions_match_the_raster_report() {
    let mut page = display_page(vec![json!({
        "kind": "text", "text": "watermark", "font": "12px Missing Example Face", "width": 60,
        "x": 1, "baselineY": 10, "color": "#000000",
    })]);
    page.watermark_primitive_count = Some(1);
    let list = DisplayList {
        contract_version: None,
        pages: vec![page],
    };
    let document = document(false, false);
    let raster = document.render_display_list_png(&list, 0).unwrap();
    assert!(!raster.substitutions.is_empty());
    let (_, warnings, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            false,
        )
        .unwrap();
    assert!(warnings.contains(&docx_layout::pdf::warning(
        Some(0),
        super::PdfWarningKind::FontSubstituted,
    )));
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_adjacent_table_cells() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("Left", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Right", 4, 30.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "Left Right");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_cells_whose_text_touches() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("ID 001", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Row", 6, 19.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "ID 001Row");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_list_marker_from_paragraph_text_after_its_tab() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 20.0);
    assert_eq!(agreement_text(vec![marker, text]), "1. Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_a_list_marker_without_suffix() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 7.0);
    assert_eq!(agreement_text(vec![marker, text]), "1.Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_a_note_reference_from_text_after_a_tab() {
    let item = glyph_word("Item", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let value = glyph_word("Value", 5, 60.0);
    assert_eq!(agreement_text(vec![item, mark, value]), "Item1 Value");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_breaks_before_a_note_mark_on_its_own_line() {
    let aside = glyph_word("aside", 0, 1.0);
    let mut mark = glyph_word("1", 5, 1.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    let mut body = glyph_word(" Note", 6, 4.0);
    for glyph in body["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    assert_eq!(agreement_text(vec![aside, mark, body]), "aside\n1 Note");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_keeps_note_reference_attached() {
    let note = glyph_word("note", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let aside = glyph_word(" and an aside", 5, 16.0);
    assert_eq!(
        agreement_text(vec![note, mark, aside]),
        "note1 and an aside"
    );
}
