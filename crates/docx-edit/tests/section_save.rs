use std::sync::Arc;

use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, seed_from_docx};
use docx_parse::paragraph_patch::{LegacyParagraphV1, PatchErrorCode};
use docx_parse::serializer::{S13TablePatch, SectionEdit, SectionEdits, write_docx_s13};
use docx_parse::{BlockContent, S9ParseOptions, S13SaveRequest, parse_docx_s9_wire};
use serde_json::json;
use sha2::{Digest, Sha256};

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
    insert_at(source, "body", index)
}

fn insert_at(source: &[u8], story: &str, index: u32) -> S13SaveRequest {
    let doc = open(source);
    doc.prime_save_seed_states(4096, 16 * 1024 * 1024);
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-02T00:00:00.000Z"),
        Position::new(story, index),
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

fn permitted(p: String) -> String {
    p.replace(
        "<w:r>",
        r#"<w:permStart w:id="7" w:edGrp="everyone"/><w:r>"#,
    )
    .replace("</w:r>", r#"</w:r><w:permEnd w:id="7"/>"#)
}

#[test]
fn typing_at_the_start_of_a_permission_range_keeps_the_section() {
    let source = package("", permitted);
    let saved = write_docx_s13(insert(&source, 7), &source).unwrap();
    check_saved(&saved, FIRST, "!Section end");
}

fn rewrite(request: &mut S13SaveRequest) {
    let body = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    body.paragraph_patches.clear();
    body.legacy_paragraphs = vec![LegacyParagraphV1 {
        ordinal: 1,
        code: PatchErrorCode::UnsupportedStructure,
        detail: "restyle: paragraph".to_owned(),
    }];
}

#[test]
fn writing_a_whole_paragraph_keeps_the_section() {
    let source = package("", |p| p);
    let mut request = insert(&source, 18);
    rewrite(&mut request);
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, FIRST, "Section end!");
}

fn rewrite_closer(source: &[u8], text: &str) -> Vec<u8> {
    let options = S9ParseOptions {
        source_ordinals: true,
        ..Default::default()
    };
    let parsed = parse_docx_s9_wire(source, options).unwrap();
    let mut package = parsed.document.package;
    package.document.sections = None;
    let BlockContent::Paragraph(p) = &mut package.document.content[1] else {
        panic!()
    };
    Arc::make_mut(p).content = serde_json::from_value(json!([{
        "type": "run", "content": [{"type": "text", "text": text}]
    }]))
    .unwrap();
    let xml = part(source, "word/document.xml");
    let mut request = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2026-01-02T00:00:00.000Z"},
        "document": package.document,
        "headerEntries": package.header_entries,
        "footerEntries": package.footer_entries,
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml", "sha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
            "paragraphs": [0, 1, 2], "changed": [1]
        }]}
    }))
    .unwrap();
    rewrite(&mut request);
    write_docx_s13(request, source).unwrap()
}

#[test]
fn rewriting_the_same_closer_twice_keeps_the_section() {
    let source = package(TAB, |p| p);
    let first = write_docx_s13(insert(&source, 18), &source).unwrap();
    assert_section(&first, FIRST);
    assert_eq!(
        open(&first).paragraphs("body").unwrap()[1].text,
        "Section end!"
    );
    let second = rewrite_closer(&first, "Section end!!");
    assert_section(&second, FIRST);
    assert_eq!(
        open(&second).paragraphs("body").unwrap()[1].text,
        "Section end!!"
    );
}

#[test]
fn a_section_without_modelled_properties_keeps_its_markup() {
    for section in [
        r#"<w:sectPr w:rsidSect="00AA0004"/>"#,
        "<w:sectPr><w:formProt/></w:sectPr>",
    ] {
        let source = package(TAB, |p| p.replace(FIRST, section));
        let saved = write_docx_s13(insert(&source, 18), &source).unwrap();
        check_saved(&saved, section, "Section end!");
    }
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
fn strict_save_edits_the_final_section_while_rewriting_the_first_closer() {
    let source = package(TAB, |p| p);
    let mut request = insert(&source, 18);
    let last = request.document.final_section_properties.as_mut().unwrap();
    last.page_width = Some(17000.0);
    let plan = request.paragraph_ids.as_mut().unwrap();
    plan.section_edits = Some(SectionEdits {
        only_sections: false,
        sha256: plan.spliced_parts[0].sha256.clone(),
        edits: vec![SectionEdit {
            paragraph: None,
            body_paragraphs: None,
            donor: None,
            properties: json!({"pageWidth": 17000}),
        }],
    });
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, FIRST, "Section end!");
    assert!(part(&saved, "word/document.xml").contains(&LAST.replace("11906", "17000")));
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
    let saved = write_docx_s13(request.clone(), &source).unwrap();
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
    let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
        panic!()
    };
    let section = Arc::make_mut(p).section_properties.as_mut().unwrap();
    section.header_references.as_mut().unwrap()[0].relationship_id = "rId9".into();
    let changed = write_docx_s13(request, &source).unwrap();
    let expected = MODEL_SECTION.replace("rId7", "rId9");
    check_saved(&changed, &expected, "Section end!");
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
    let plan = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    plan.paragraphs.push(1);
    let copy = request.document.content[1].clone();
    assert!(matches!(&copy, BlockContent::Paragraph(p) if p.source_ordinal == Some(1)));
    request.document.content.push(copy);
    let saved = write_docx_s13(request, &source).unwrap();
    let xml = part(&saved, "word/document.xml");
    assert_eq!(xml.matches(MODEL_SECTION).count(), 2, "{xml}");
    let paragraphs = open(&saved).paragraphs("body").unwrap();
    assert_eq!(paragraphs[1].text, "Section end!");
    assert_eq!(paragraphs[3].text, "Section end!");
}

const NS: &str = r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml""#;

fn check_ppr_limit(attribute: &str, probe: &str) {
    let source = package(TAB, |p| {
        p.replace("<w:pPr>", &format!("<w:pPr {attribute}>"))
            .replace("w:probeExtra", probe)
    });
    let saved = write_docx_s13(insert(&source, 18), &source).unwrap();
    check_saved(&saved, MODEL_SECTION, "Section end!");
    assert!(!part(&saved, "word/document.xml").contains("<w:pPr "));
}

#[test]
fn known_limit_prefix_on_ppr() {
    check_ppr_limit(NS, "w15:probeExtra");
}

#[test]
fn known_limit_default_namespace_on_ppr() {
    let source = package(TAB, |p| {
        p.replace("<w:pPr>", r#"<w:pPr xmlns="urn:section">"#)
            .replace("w:probeExtra", "probeExtra")
    });
    let saved = rewrite_closer(&source, "Section end!");
    assert_section(&saved, MODEL_SECTION);
    assert!(!part(&saved, "word/document.xml").contains("<w:pPr "));
    let doc = open(&saved);
    assert_eq!(doc.list_sections().unwrap().len(), 2);
    assert_eq!(doc.paragraphs("body").unwrap()[1].text, "Section end!");
}

#[test]
fn known_limit_ignorable_on_ppr() {
    check_ppr_limit(r#"mc:Ignorable="w14""#, "w14:probeExtra");
}

#[test]
fn a_declaration_on_the_paragraph_or_section_keeps_the_section() {
    for on_paragraph in [true, false] {
        let mut section = FIRST.replace("w:probeExtra", "w15:probeExtra");
        if !on_paragraph {
            section = section.replacen("<w:sectPr ", &format!("<w:sectPr {NS} "), 1);
        }
        let source = package(TAB, |p| {
            let p = p.replace(FIRST, &section);
            if on_paragraph {
                p.replace("<w:p ", &format!("<w:p {NS} "))
            } else {
                p
            }
        });
        let saved = write_docx_s13(insert(&source, 18), &source).unwrap();
        check_saved(&saved, &section, "Section end!");
        assert!(part(&saved, "word/document.xml").contains(NS));
    }
}

#[test]
fn a_changed_paragraph_binding_used_only_in_a_value_prevents_carry() {
    let source = package(TAB, |p| {
        p.replace("<w:p ", &format!("<w:p {NS} ")).replacen(
            "<w:sectPr ",
            r#"<w:sectPr mc:Ignorable="w15" "#,
            1,
        )
    });
    let mut request = insert(&source, 18);
    let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
        panic!()
    };
    Arc::make_mut(p).extra_attributes.clear();
    let saved = write_docx_s13(request, &source).unwrap();
    check_saved(&saved, MODEL_SECTION, "Section end!");
}

fn table(p: &str) -> String {
    format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl>"#
    )
}

#[test]
fn known_limit_section_in_a_table_cell() {
    let source = package("", |p| table(&p));
    let mut request = insert_at(&source, "body:t0:r0c0", 11);
    rewrite(&mut request);
    let saved = write_docx_s13(request, &source).unwrap();
    assert_section(&saved, MODEL_SECTION);
    assert_eq!(
        open(&saved).paragraphs("body:t0:r0c0").unwrap()[0].text,
        "Section end!"
    );
}

fn edit_grid(request: &mut S13SaveRequest) {
    let BlockContent::Table(table) = &mut request.document.content[2] else {
        panic!()
    };
    Arc::make_mut(table).column_widths = Some(vec![5000.0]);
    let state = |width| json!({"grid": [width], "tblPr": {}, "rows": [{"cells": [{"story": "body:t0:r0c0"}]}]});
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.table_patches.push(S13TablePatch {
        ordinal: 2,
        before: state(4000),
        after: state(5000),
    });
}

const CELL: &str = r#"<w:p w14:paraId="1A000004"><w:r><w:t>Cell</w:t></w:r></w:p>"#;
const BEFORE: &str =
    r#"<w:p w14:paraId="1A000001"><w:r w:rsidR='12345678'><w:t>Before</w:t></w:r></w:p>"#;
const FINAL: &str =
    r#"<w:sectPr w:rsidSect='00BB0001'><w:pgSz w:h='16838' w:w='11906'/></w:sectPr>"#;

fn with_sentinels(xml: String) -> String {
    xml.replacen("<w:r><w:t>Before", "<w:r w:rsidR='12345678'><w:t>Before", 1)
        .replace(&format!("{LAST}</w:body>"), &format!("{FINAL}</w:body>"))
}

#[test]
fn known_limit_body_or_control_namespace_at_a_permission_start() {
    for control in [false, true] {
        for grid in [false, true] {
            let source = section_package(
                "",
                |p| {
                    let mut p = permitted(p).replace("w:probeExtra", "w15:probeExtra");
                    if control {
                        p = format!(
                            r#"<w:sdt {NS}><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>{p}</w:sdtContent></w:sdt>"#
                        );
                    }
                    p + &table(CELL)
                },
                |xml| {
                    let xml = with_sentinels(xml);
                    if control {
                        xml
                    } else {
                        xml.replace("<w:body>", &format!("<w:body {NS}>"))
                    }
                },
            );
            let mut request = if control {
                insert_at(&source, "body:sdt0", 0)
            } else {
                insert(&source, 7)
            };
            rewrite(&mut request);
            if grid {
                edit_grid(&mut request);
            }
            let saved = write_docx_s13(request, &source).unwrap();
            let xml = part(&saved, "word/document.xml");
            assert_section(&saved, MODEL_SECTION);
            for kept in [BEFORE, FINAL, NS, "<w:permStart", "<w:permEnd"] {
                assert!(xml.contains(kept), "{xml}");
            }
            let width = if grid { 5000 } else { 4000 };
            assert!(xml.contains(&format!(r#"<w:gridCol w:w="{width}"/>"#)));
            let (story, index) = if control {
                ("body:sdt0", 0)
            } else {
                ("body", 1)
            };
            assert_eq!(
                open(&saved).paragraphs(story).unwrap()[index].text,
                "!Section end"
            );
        }
    }
}

#[test]
fn editing_a_table_and_a_closer_keeps_the_section() {
    let source = package(TAB, |p| p + &table(CELL));
    let mut request = insert(&source, 18);
    rewrite(&mut request);
    edit_grid(&mut request);
    let saved = write_docx_s13(request, &source).unwrap();
    assert!(part(&saved, "word/document.xml").contains(r#"<w:gridCol w:w="5000"/>"#));
    check_saved(&saved, FIRST, "Section end!");
}

#[test]
fn replace_story_part_keeps_the_section_when_siblings_rebind_a_prefix() {
    for (body, expected) in [
        ("<w:body>", FIRST),
        (r#"<w:body xmlns="urn:other">"#, MODEL_SECTION),
        (r#"<w:body mc:Ignorable="w14">"#, MODEL_SECTION),
    ] {
        let source = section_package(
            "",
            |p| p,
            |xml| {
                with_sentinels(xml)
                    .replace("<w:body>", body)
                    .replace("<w:r w:rsidR=", "<w:r xmlns:x='urn:a' w:rsidR=")
                    .replace("<w:r><w:t>After", "<w:r xmlns:x='urn:b'><w:t>After")
            },
        );
        let mut request = insert(&source, 18);
        rewrite(&mut request);
        let saved = write_docx_s13(request, &source).unwrap();
        let xml = part(&saved, "word/document.xml");
        assert!(xml.contains("xmlns:x='urn:a'") && xml.contains("xmlns:x='urn:b'"));
        assert!(xml.contains(FINAL));
        assert_section(&saved, expected);
        assert_eq!(
            open(&saved).paragraphs("body").unwrap()[1].text,
            "Section end!"
        );
    }
}
