#![cfg(feature = "raster")]

mod common;

use std::sync::Arc;

use betteroffice_docx::{BlockContent, CheckError, CheckScope, Document, Error, ProblemKind};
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
