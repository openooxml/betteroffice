use std::sync::Arc;

use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, seed_from_docx};
use docx_parse::paragraph_patch::{LegacyParagraphV1, PatchErrorCode};
use docx_parse::serializer::{SectionEdit, SectionEdits, write_docx_s13};
use docx_parse::{BlockContent, S13SaveRequest};
use serde_json::json;

include!("support/section_package.rs");

const MODEL_SECTION: &str = concat!(
    "<w:sectPr>",
    r#"<w:headerReference w:type="default" r:id="rId7"/>"#,
    r#"<w:footerReference w:type="default" r:id="rId8"/>"#,
    r#"<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>"#,
    r#"<w:pgMar w:top="1000" w:right="1100" w:bottom="1200" w:left="1300"/>"#,
    r#"<w:cols w:num="2" w:space="720"></w:cols>"#,
    "</w:sectPr>"
);

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn insert(source: &[u8], index: u32) -> S13SaveRequest {
    let doc = open(source);
    doc.prime_save_seed_states(4096, 16 * 1024 * 1024);
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-02T00:00:00.000Z"),
        Position::new("body", index),
        "!",
        FormatPolicy::Inherit,
    )
    .unwrap();
    doc.save_docx_request(&SessionSaveOptions::default())
        .unwrap()
        .unwrap()
}

fn check_saved(saved: &[u8], expected: &str, text: &str) {
    let again = write_docx_s13(insert(saved, 0), saved).unwrap();
    for bytes in [saved, again.as_slice()] {
        assert_section(bytes, expected);
        let doc = open(bytes);
        assert_eq!(doc.list_sections().unwrap().len(), 2);
        assert_eq!(doc.paragraphs("body").unwrap()[1].text, text);
    }
}

fn change_width(request: &mut S13SaveRequest) {
    let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
        panic!()
    };
    let properties = Arc::make_mut(p).section_properties.as_mut().unwrap();
    properties.page_width = Some(17000.0);
}

#[test]
fn typing_in_the_last_paragraph_of_a_section_keeps_margin_order_and_history() {
    for extra in [TAB, ""] {
        let source = package(extra, |p| p);
        let saved = write_docx_s13(insert(&source, 18), &source).unwrap();
        check_saved(&saved, FIRST, "Section end!");
        if extra.is_empty() {
            let original = part(&source, "word/document.xml");
            assert_eq!(
                part(&saved, "word/document.xml"),
                original.replace("Section end", "Section end!")
            );
        }
    }
}

#[test]
fn typing_at_the_start_of_a_permission_range_keeps_the_section() {
    let source = package("", |p| {
        p.replace(
            "<w:r>",
            r#"<w:permStart w:id="7" w:edGrp="everyone"/><w:r>"#,
        )
        .replace("</w:r>", r#"</w:r><w:permEnd w:id="7"/>"#)
    });
    let saved = write_docx_s13(insert(&source, 7), &source).unwrap();
    check_saved(&saved, FIRST, "!Section end");
}

#[test]
fn writing_a_whole_paragraph_keeps_the_section() {
    let source = package("", |p| p);
    let mut request = insert(&source, 18);
    let body = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    body.paragraph_patches.clear();
    body.legacy_paragraphs = vec![LegacyParagraphV1 {
        ordinal: 1,
        code: PatchErrorCode::UnsupportedStructure,
        detail: "restyle: paragraph".to_owned(),
    }];
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, FIRST, "Section end!");
}

#[test]
fn typing_elsewhere_leaves_the_section_alone() {
    let source = package(TAB, |p| p);
    let saved = write_docx_s13(insert(&source, 0), &source).unwrap();
    assert_eq!(open(&saved).paragraphs("body").unwrap()[0].text, "!Before");
    check_saved(&saved, FIRST, "Section end");
}

#[test]
fn typing_elsewhere_keeps_a_section_on_a_paragraph_without_an_id() {
    let source = package(TAB, |p| p.replace(r#" w14:paraId="1A000002""#, ""));
    let saved = write_docx_s13(insert(&source, 0), &source).unwrap();
    let again = write_docx_s13(insert(&saved, 0), &saved).unwrap();
    for (bytes, text) in [(&saved, "!Before"), (&again, "!!Before")] {
        assert_eq!(open(bytes).paragraphs("body").unwrap()[0].text, text);
        assert_eq!(part(bytes, "word/document.xml").matches(FIRST).count(), 1);
    }
}

#[test]
fn typing_and_changing_page_width_keeps_the_rest_of_the_section() {
    let source = package(TAB, |p| p);
    let mut request = insert(&source, 18);
    change_width(&mut request);
    let plan = request.paragraph_ids.as_mut().unwrap();
    plan.section_edits = Some(SectionEdits {
        only_sections: false,
        sha256: plan.spliced_parts[0].sha256.clone(),
        edits: vec![SectionEdit {
            paragraph: Some(1),
            body_paragraphs: Some(3),
            donor: Some(1),
            properties: json!({"pageWidth": 17000}),
        }],
    });
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, &FIRST.replacen("16838", "17000", 1), "Section end!");
}

#[test]
fn adding_a_header_part_keeps_the_first_header_and_footer() {
    let source = package(TAB, |p| p);
    let mut request = insert(&source, 18);
    let mut header = request.header_entries[0].1.clone();
    let BlockContent::Paragraph(p) = &request.document.content[0] else {
        panic!()
    };
    let mut paragraph = p.clone();
    Arc::make_mut(&mut paragraph).para_id = Some("1A000010".into());
    header.content = vec![BlockContent::Paragraph(paragraph)];
    request.header_entries.push(("rId9".into(), header));
    let mut rel = request
        .relationship_entries
        .iter()
        .find(|(id, _)| id == "rId7")
        .unwrap()
        .1
        .clone();
    rel.id = "rId9".into();
    rel.target = "header2.xml".into();
    request.relationship_entries.push((rel.id.clone(), rel));
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, FIRST, "Section end!");
    assert!(part(&saved, "word/header2.xml").contains("Before"));
    let rels = part(&saved, "word/_rels/document.xml.rels");
    for (id, kind, file) in [
        (7, "header", "header1"),
        (8, "footer", "footer1"),
        (9, "header", "header2"),
    ] {
        let row = format!(r#"Id="rId{id}" Type="{OFFICE}/{kind}" Target="{file}.xml""#);
        assert!(rels.contains(&row), "{rels}");
    }
}

#[test]
fn known_limit_changing_page_width_without_a_section_edit_loses_unmodelled_details() {
    let source = package(TAB, |p| p);
    let mut request = insert(&source, 18);
    change_width(&mut request);
    let saved = write_docx_s13(request, &source).unwrap();
    let expected = MODEL_SECTION.replace("16838", "17000");
    check_saved(&saved, &expected, "Section end!");
    let xml = part(&saved, "word/document.xml");
    for lost in [
        "w:sectPrChange",
        "w:code=",
        "w:probeExtra",
        "w:rsidR=",
        "w:rsidSect=",
    ] {
        assert!(!xml.contains(lost), "{xml}");
    }
}

#[test]
fn copying_a_section_break_writes_both_sections_from_the_model() {
    let source = package(TAB, |p| p);
    let mut request = insert(&source, 18);
    request.paragraph_ids = None;
    let copy = request.document.content[1].clone();
    request.document.content.push(copy);
    let saved = write_docx_s13(request, &source).unwrap();
    let xml = part(&saved, "word/document.xml");
    assert_eq!(xml.matches(MODEL_SECTION).count(), 2, "{xml}");
    let paragraphs = open(&saved).paragraphs("body").unwrap();
    assert_eq!(paragraphs[1].text, "Section end!");
    assert_eq!(paragraphs[3].text, "Section end!");
}

#[test]
fn the_section_keeps_a_namespace_declared_on_the_paragraph_properties() {
    let declaration = r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml""#;
    let source = package(TAB, |p| {
        p.replace("<w:pPr>", &format!("<w:pPr {declaration}>"))
            .replace("w:probeExtra", "w15:probeExtra")
    });
    let saved = write_docx_s13(insert(&source, 18), &source).unwrap();
    let expected = FIRST
        .replacen("<w:sectPr ", &format!("<w:sectPr {declaration} "), 1)
        .replace("w:probeExtra", "w15:probeExtra");
    check_saved(&saved, &expected, "Section end!");
}
