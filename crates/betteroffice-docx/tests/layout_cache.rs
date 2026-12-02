#![cfg(all(
    feature = "raster",
    feature = "fonts-latin",
    feature = "fonts-intl",
    feature = "fonts-cjk"
))]

mod common;

use std::path::PathBuf;
use std::sync::Arc;

use betteroffice_docx::{
    BlockContent, CheckScope, Document, EditRequest, Error, PngTarget, RenderOptions, RenderedPage,
    get_paragraph_text,
};
use docx_parse::formatting::TableMeasurement;
use serde_json::json;

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");

fn fixtures() -> Vec<(&'static str, Vec<u8>)> {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    [
        (
            "comprehensive",
            "tests/corpus/fixtures/wordprocessingml-comprehensive.docx",
        ),
        ("demo", "tests/corpus/fixtures/betteroffice-demo.docx"),
        (
            "theme-accent",
            "../docx-edit/tests/fixtures/layout-request/theme-accent.docx",
        ),
        (
            "principal",
            "../docx-edit/tests/fixtures/structured-export/principal.docx",
        ),
    ]
    .into_iter()
    .map(|(name, path)| (name, std::fs::read(root.join(path)).unwrap()))
    .collect()
}

fn docx_with_body(body: &str) -> Vec<u8> {
    let namespaces = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14""#;
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {namespaces}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#
    );
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// One page per paragraph, each after the first behind a page break.
fn three_pages_docx() -> Vec<u8> {
    let body: String = (0..3)
        .map(|page| {
            let page_break = if page == 0 {
                ""
            } else {
                r#"<w:r><w:br w:type="page"/></w:r>"#
            };
            format!(
                r#"<w:p w14:paraId="{:08X}" w14:textId="77777777">{page_break}<w:r><w:t>Page {page}</w:t></w:r></w:p>"#,
                page + 1
            )
        })
        .collect();
    docx_with_body(&body)
}

#[cfg(feature = "render-path-counter")]
fn plain_docx() -> Vec<u8> {
    let body: String = (1..=3)
        .map(|n| {
            format!(
                r#"<w:p w14:paraId="{n:08X}" w14:textId="77777777"><w:r><w:t>Paragraph {n}</w:t></w:r></w:p>"#
            )
        })
        .collect();
    docx_with_body(&body)
}

fn with_fonts(mut document: Document) -> Document {
    for bold in [false, true] {
        document
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    document
}

fn open(bytes: &[u8]) -> Document {
    with_fonts(Document::open(bytes).unwrap())
}

fn open_collaborative(bytes: &[u8]) -> Document {
    with_fonts(Document::open_collaborative(bytes, 7).unwrap())
}

fn first_editable(document: &Document) -> Vec<String> {
    document
        .paragraphs()
        .into_iter()
        .filter(|paragraph| !get_paragraph_text(paragraph).is_empty())
        .filter_map(|paragraph| paragraph.para_id.clone())
        .collect()
}

fn edit_a_paragraph(document: &mut Document) {
    for para_id in first_editable(document) {
        if document
            .replace_paragraph_text(&para_id, "Edited text")
            .is_ok()
        {
            return;
        }
    }
    panic!("no paragraph takes an edit");
}

fn center_the_first_paragraph(document: &mut Document) {
    let body = &mut document.model_mut().body;
    let Some(BlockContent::Paragraph(first)) = body
        .content
        .iter_mut()
        .find(|block| matches!(block, BlockContent::Paragraph(_)))
    else {
        panic!("no body paragraph");
    };
    let paragraph = Arc::make_mut(first);
    paragraph
        .formatting
        .get_or_insert_with(Default::default)
        .alignment = Some("center".to_owned());
    let centered = paragraph.clone();
    for section in body.sections.iter_mut().flatten() {
        for block in &mut section.content {
            if let BlockContent::Paragraph(paragraph) = block
                && paragraph.para_id == centered.para_id
            {
                *paragraph = Arc::new(centered.clone());
            }
        }
    }
}

fn apply_replace(document: &mut Document, para_id: &str, text: &str) -> bool {
    let request = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "replaceText",
            "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
            "text": text,
        }],
    });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    matches!(document.apply_edits(&request), Ok(Ok(application)) if application.applied)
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

/// A document in each state a save distinguishes, with its name.
fn states(bytes: &[u8]) -> Vec<(&'static str, Document)> {
    let mut states = vec![("unedited", open(bytes))];
    let mut logged = open(bytes);
    if !first_editable(&logged).is_empty() {
        edit_a_paragraph(&mut logged);
        states.push(("logged edit", logged));
    }
    let mut changed = open(bytes);
    center_the_first_paragraph(&mut changed);
    states.push(("model change", changed));
    let mut session = open_collaborative(bytes);
    if let Some(id) = first_editable(&session).first().cloned()
        && apply_replace(&mut session, &id, "Session text")
    {
        states.push(("session edit", session));
    }
    states
}

fn all_documents() -> Vec<(&'static str, Vec<u8>)> {
    let mut all = fixtures();
    all.push(("three pages", three_pages_docx()));
    all
}

fn page_count(document: &Document) -> usize {
    document.layout_saved().unwrap().0.pages.len()
}

fn sampled(count: usize) -> Vec<usize> {
    let mut pages = vec![0, count / 2, count.saturating_sub(1)];
    pages.dedup();
    pages
}

fn png(document: &Document, page: usize) -> RenderedPage {
    document
        .render_png(PngTarget { page }, &RenderOptions::default())
        .unwrap()
}

fn saved_png(document: &Document, page: usize) -> RenderedPage {
    document
        .render_png_saved(PngTarget { page }, &RenderOptions::default())
        .unwrap()
}

#[test]
fn a_document_is_send_and_sync() {
    fn send_sync<T: Send + Sync>() {}
    send_sync::<Document>();
}

#[test]
fn an_unedited_document_lays_out_the_same_from_the_model_as_from_the_save() {
    for (name, bytes) in all_documents() {
        let document = open(&bytes);
        let (saved_list, saved_pages) = document.layout_saved().unwrap();
        let (model_list, model_pages) = document.layout_model().unwrap();
        assert!(saved_list == model_list, "{name}: display lists differ");
        assert_eq!(saved_pages, model_pages, "{name}: layout pages differ");
    }
}

#[test]
fn render_png_is_byte_identical_with_the_cache_in_every_state() {
    for (name, bytes) in all_documents() {
        for (state, document) in states(&bytes) {
            let pages = page_count(&document);
            let cold: Vec<_> = sampled(pages)
                .into_iter()
                .map(|p| png(&document, p))
                .collect();
            document.check(CheckScope::All).unwrap();
            for (page, cold) in sampled(pages).into_iter().zip(cold) {
                let label = format!("{name} {state} page {page}");
                let warm = png(&document, page);
                assert!(
                    warm == cold,
                    "{label}: the cached PNG differs from the uncached"
                );
                assert!(
                    warm == saved_png(&document, page),
                    "{label}: the cached PNG differs from the saved render"
                );
            }
        }
    }
}

#[test]
fn check_reports_the_same_problems_with_and_without_the_cache() {
    let mut document = open(&common::sample_docx());
    widen_first_table(&mut document, 12_000.0);
    let first = document.check(CheckScope::All).unwrap();
    assert!(!first.is_empty());
    assert_eq!(document.check(CheckScope::All).unwrap(), first);
    document
        .register_font("Calibri", false, true, CARLITO)
        .unwrap();
    assert_eq!(document.check(CheckScope::All).unwrap(), first);
}

#[test]
fn a_cached_check_matches_a_fresh_check_of_every_state() {
    for (name, bytes) in all_documents() {
        for (state, document) in states(&bytes) {
            let first = document.check(CheckScope::All).unwrap();
            let again = document.check(CheckScope::All).unwrap();
            assert_eq!(first, again, "{name} {state}: the second check differs");
            let (_, fresh) = states(&bytes)
                .into_iter()
                .find(|(other, _)| *other == state)
                .unwrap();
            assert_eq!(
                fresh.check(CheckScope::All).unwrap(),
                first,
                "{name} {state}: a fresh document checks differently"
            );
        }
    }
}

#[test]
fn an_unreadable_paragraph_checks_as_the_saved_layout_does() {
    let bytes = docx_with_body(concat!(
        r#"<w:p w14:paraId="00000001" w14:textId="77777777"><w:r><w:t>Before</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="00000002" w14:textId="77777777"><w:ins w:id="100000000000000000000" w:author="Author" w:date="2024-01-01T00:00:00Z"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p>"#,
    ));
    let document = open(&bytes);
    let saved = document.layout_saved();
    let checked = document.check(CheckScope::All);
    match (saved, checked) {
        (Err(Error::Render(saved)), Err(Error::Render(checked))) => assert_eq!(saved, checked),
        (saved, checked) => panic!(
            "saved {:?}, checked {:?}",
            saved.map(|_| ()),
            checked.map(|_| ())
        ),
    }
}

#[cfg(feature = "render-path-counter")]
mod counted {
    use super::*;
    use betteroffice_docx::{ImageScope, ProposalRequest};

    fn check_all(document: &Document) {
        document.check(CheckScope::All).unwrap();
    }

    #[test]
    fn two_checks_without_an_edit_lay_out_once() {
        for (name, bytes) in all_documents() {
            let document = open(&bytes);
            check_all(&document);
            check_all(&document);
            assert_eq!(
                document.layout_passes(),
                (1, 1),
                "{name}: one layout, from the model"
            );
        }
    }

    #[test]
    fn a_logged_edit_lays_out_again_from_the_save() {
        let mut document = open(&three_pages_docx());
        check_all(&document);
        edit_a_paragraph(&mut document);
        check_all(&document);
        check_all(&document);
        assert_eq!(document.layout_passes(), (2, 1));
    }

    #[test]
    fn every_way_to_change_a_document_invalidates_the_layout() {
        let bytes = plain_docx();
        let mut document = open(&bytes);
        let step = |document: &mut Document, label: &str, change: &dyn Fn(&mut Document)| {
            check_all(document);
            let before = document.layout_passes().0;
            change(document);
            for page in 0..page_count(document).min(2) {
                assert!(
                    png(document, page) == saved_png(document, page),
                    "{label}: page {page} is not the changed state"
                );
            }
            check_all(document);
            assert_eq!(
                document.layout_passes().0,
                before + 1,
                "{label}: one layout for the changed state"
            );
        };
        step(&mut document, "replace_paragraph_text", &|document| {
            document
                .replace_paragraph_text("00000001", "Replaced")
                .unwrap();
        });
        step(&mut document, "model_mut", &center_the_first_paragraph);
        let mut session = open(&bytes);
        step(&mut session, "apply_edits", &|document| {
            let _ = apply_replace(document, "00000001", "Applied");
        });
        let mut proposed = open(&bytes);
        step(&mut proposed, "accept_proposal", &|document| {
            let edits = serde_json::from_value(json!([{
                "op": "replaceText",
                "target": { "kind": "paragraph", "story": "body", "paraId": "00000002" },
                "text": "Proposed",
            }]))
            .unwrap();
            let id = document
                .propose(ProposalRequest {
                    agent_id: "agent".to_owned(),
                    note: None,
                    edits,
                })
                .unwrap()
                .id;
            document.accept_proposal(&id, false).unwrap();
        });
        let mut local = open_collaborative(&bytes);
        let mut peer = Document::open_collaborative(&bytes, 8).unwrap();
        peer.replace_paragraph_text("00000003", "From the peer")
            .unwrap();
        let update = peer
            .encode_diff_v1(&local.encode_state_vector_v1().unwrap())
            .unwrap();
        step(&mut local, "apply_update_v1", &|document| {
            assert!(document.apply_update_v1(&update).unwrap());
        });
    }

    #[test]
    fn registering_a_font_or_an_image_invalidates_the_layout() {
        let mut document = open(&three_pages_docx());
        check_all(&document);
        document
            .register_font("Calibri", false, true, CARLITO)
            .unwrap();
        check_all(&document);
        document
            .register_image(ImageScope::Body, "rIdNew", b"not an image")
            .unwrap();
        check_all(&document);
        assert_eq!(document.layout_passes().0, 3);
    }

    #[test]
    fn a_check_and_a_render_of_an_edited_document_share_one_layout() {
        let mut document = open(&three_pages_docx());
        edit_a_paragraph(&mut document);
        check_all(&document);
        png(&document, 0);
        png(&document, 1);
        check_all(&document);
        assert_eq!(document.layout_passes(), (1, 0));
    }

    #[test]
    fn a_render_after_a_check_of_an_unedited_document_reuses_the_layout() {
        let document = open(&three_pages_docx());
        check_all(&document);
        let rendered = png(&document, 1);
        assert_eq!(document.layout_passes(), (1, 1));
        assert!(rendered == saved_png(&document, 1));
    }

    #[test]
    fn renders_of_an_unedited_document_without_a_check_lay_out_once() {
        let document = open(&three_pages_docx());
        let before = Document::model_renders();
        let rendered: Vec<_> = (0..3).map(|page| png(&document, page)).collect();
        assert_eq!(document.layout_passes(), (1, 1));
        assert_eq!(Document::model_renders() - before, 3);
        check_all(&document);
        assert_eq!(document.layout_passes(), (1, 1));
        for (page, rendered) in rendered.iter().enumerate() {
            assert!(*rendered == saved_png(&document, page), "page {page}");
        }
    }
}
