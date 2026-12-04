#![cfg(feature = "raster")]

mod common;

use std::sync::Arc;

use betteroffice_docx::{BlockContent, CheckError, CheckScope, Document, Error, ProblemKind};
use docx_edit::structured::Anchor;
use docx_parse::formatting::TableMeasurement;

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");

fn open(bytes: &[u8]) -> Document {
    let mut document = Document::open(bytes).unwrap();
    for bold in [false, true] {
        document
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    document
}

fn widen_first_table(document: &mut Document, twips: f64) {
    for block in &mut document.model_mut().body.content {
        let BlockContent::Table(table) = block else {
            continue;
        };
        let table = Arc::make_mut(table);
        table.column_widths = Some(vec![twips]);
        for cell in table.rows.iter_mut().flat_map(|row| row.cells.iter_mut()) {
            if let Some(formatting) = cell.formatting.as_mut() {
                formatting.width = Some(TableMeasurement {
                    value: twips,
                    kind: "dxa".to_owned(),
                });
            }
        }
    }
}

#[test]
fn a_table_widened_past_the_margin_is_reported() {
    let mut document = open(&common::sample_docx());
    let before = document.version();
    assert!(
        !document
            .check(CheckScope::All)
            .unwrap()
            .iter()
            .any(|problem| problem.kind == ProblemKind::TableWiderThanPage)
    );

    widen_first_table(&mut document, 12_000.0);
    assert_ne!(document.version(), before);
    let found = document.check(CheckScope::ChangedSince(before)).unwrap();
    let wide: Vec<_> = found
        .iter()
        .filter(|problem| problem.kind == ProblemKind::TableWiderThanPage)
        .collect();
    assert_eq!(wide.len(), 1, "{found:?}");
    assert_eq!(wide[0].page, Some(1));
    assert!(
        wide[0].detail.contains("text area is 468 pt"),
        "{}",
        wide[0].detail
    );
}

#[test]
fn checking_does_not_change_the_version_and_unknown_versions_are_refused() {
    let document = open(&common::sample_docx());
    let version = document.version();
    document.check(CheckScope::All).unwrap();
    assert_eq!(document.version(), version);
    let error = document
        .check(CheckScope::ChangedSince("nope".into()))
        .unwrap_err();
    assert!(matches!(
        error,
        Error::Check(CheckError::UnknownVersion { .. })
    ));
}

#[test]
fn a_document_that_grows_a_page_reports_the_page_count() {
    let bytes = common::with_document_xml(&common::sample_docx(), |xml| {
        xml.replace(
            "<w:sectPr>",
            "<w:p w14:paraId=\"55555555\"><w:r><w:t>plain</w:t></w:r></w:p><w:sectPr>",
        )
    });
    let mut document = open(&bytes);
    let before = document.version();
    document.check(CheckScope::All).unwrap();
    document
        .replace_paragraph_text("55555555", &"word ".repeat(6_000))
        .unwrap();
    let found = document.check(CheckScope::ChangedSince(before)).unwrap();
    let changed = found
        .iter()
        .find_map(|problem| match problem.kind {
            ProblemKind::PageCountChanged { before, after } => Some((before, after)),
            _ => None,
        })
        .expect("page count change");
    assert_eq!(changed.0, 1);
    assert!(changed.1 > 1);
}

fn png_bytes() -> Vec<u8> {
    let mut out = Vec::new();
    let mut encoder = png::Encoder::new(&mut out, 2, 2);
    encoder.set_color(png::ColorType::Rgb);
    encoder.set_depth(png::BitDepth::Eight);
    encoder
        .write_header()
        .unwrap()
        .write_image_data(&[200; 12])
        .unwrap();
    out
}

fn with_inline_picture(width_emu: u32) -> Vec<u8> {
    with_picture_at(width_emu, false)
}

fn with_picture_at(width_emu: u32, in_cell: bool) -> Vec<u8> {
    let package = common::with_part(
        &common::sample_docx(),
        "word/_rels/document.xml.rels",
        |xml| {
            xml.replace(
            "</Relationships>",
            "<Relationship Id=\"rIdImage\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/image1.png\"/></Relationships>",
        )
        },
    );
    let mut parts = ooxml_opc::unzip_parts(&package).unwrap();
    for (name, bytes) in &mut parts {
        if name == "word/media/image1.png" {
            *bytes = png_bytes();
        }
    }
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    common::with_document_xml(&package, |xml| {
        let picture = format!(
            "<w:p w14:paraId=\"66666666\"><w:r><w:drawing><wp:inline><wp:extent cx=\"{width_emu}\" cy=\"914400\"/><wp:docPr id=\"7\" name=\"Picture 7\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"7\" name=\"p\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rIdImage\"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr>"
        );
        let xml = if in_cell {
            let cell_picture = picture.replace("<w:sectPr>", "");
            xml.replace(
                "<w:p w14:paraId=\"22222222\"><w:r><w:t>Cell text</w:t></w:r></w:p>",
                &cell_picture,
            )
            .replace("w:w=\"2400\"", "w:w=\"12000\"")
        } else {
            xml.replace("<w:sectPr>", &picture)
        };
        xml.replacen(
            "xmlns:r=",
            "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" xmlns:r=",
            1,
        )
    })
}

fn wide_pictures(bytes: &[u8]) -> Vec<betteroffice_docx::Problem> {
    open(bytes)
        .check(CheckScope::All)
        .unwrap()
        .into_iter()
        .filter(|problem| problem.kind == ProblemKind::ImageWiderThanPage)
        .collect()
}

#[test]
fn an_inline_picture_wider_than_the_text_area_is_reported_on_its_paragraph() {
    let found = wide_pictures(&with_inline_picture(7 * 914_400));
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(
        found[0].anchor,
        Anchor::Paragraph {
            story: "body".to_owned(),
            para_id: "66666666".to_owned(),
        }
    );
    assert_eq!(found[0].page, Some(1));
    assert!(
        found[0].detail.contains("text area is 468 pt"),
        "{}",
        found[0].detail
    );
}

#[test]
fn an_inline_picture_inside_the_text_area_is_not_reported() {
    assert!(wide_pictures(&with_inline_picture(914_400)).is_empty());
}

#[test]
fn a_picture_inside_a_table_cell_is_anchored_to_the_story_of_its_cell() {
    let document = open(&with_picture_at(7 * 914_400, true));
    let found = document.check(CheckScope::All).unwrap();
    let wide: Vec<_> = found
        .iter()
        .filter(|problem| problem.kind == ProblemKind::ImageWiderThanPage)
        .collect();
    assert_eq!(wide.len(), 1, "{found:?}");
    let anchor = Anchor::Paragraph {
        story: "body:t0:r0c0".to_owned(),
        para_id: "66666666".to_owned(),
    };
    assert_eq!(wide[0].anchor, anchor);
    let scoped = document.check(CheckScope::Anchors(vec![anchor])).unwrap();
    assert_eq!(scoped.len(), 1, "{scoped:?}");
    assert_eq!(scoped[0].kind, ProblemKind::ImageWiderThanPage);
}
