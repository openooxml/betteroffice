use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, StoryRange, seed_from_docx};
use docx_parse::paragraph_patch::{LegacyParagraphV1, PatchErrorCode};
use docx_parse::serializer::{S13TablePatch, SectionEdit, SectionEdits, write_docx_s13};
use docx_parse::xml::namespaces;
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

#[test]
fn a_native_save_keeps_the_section_when_another_paragraph_is_rewritten() {
    let source = package("", |p| p);
    let doc = open(&source);
    for (index, text) in [(9, "X"), (2, "f")] {
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", index),
            text,
            FormatPolicy::Inherit,
        )
        .unwrap();
    }
    let saved = doc.save_docx().unwrap().bytes;
    check_saved(&saved, FIRST, "SeXction end");
    assert_eq!(open(&saved).paragraphs("body").unwrap()[0].text, "Beffore");
}

#[test]
fn a_native_save_keeps_the_whole_section_or_refuses() {
    let foreign = r#"<w14:probe w14:val="1"/>"#;
    let custom = r#"</w:r><w:customXml w:element="probe"/><w:r><w:t>tail</w:t>"#;
    for extra in ["", TAB, "<w:pgNum/>", foreign, custom] {
        let source = package(extra, |p| p);
        let doc = open(&source);
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 9),
            "X",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let saved = doc.save_docx();
        if extra.is_empty() {
            let original = part(&source, "word/document.xml");
            assert_eq!(
                part(&saved.unwrap().bytes, "word/document.xml"),
                original.replace("Section end", "SeXction end")
            );
        } else {
            assert!(
                matches!(
                    saved,
                    Err(SessionSaveError::Unsupported(Unsupported::Sections))
                ),
                "{extra}"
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
fn a_native_save_keeps_what_another_paragraph_holds_beside_a_section_or_refuses() {
    for lost in ["<w:pgNum/>", TAB] {
        let held = format!("Before</w:t>{lost}");
        let source = section_package("", |p| p, |xml| xml.replace("Before</w:t>", &held));
        let doc = open(&source);
        for index in [10, 2] {
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", index),
                "X",
                FormatPolicy::Inherit,
            )
            .unwrap();
        }
        let saved = doc.save_docx();
        assert!(
            matches!(
                saved,
                Err(SessionSaveError::Unsupported(Unsupported::Sections))
            ),
            "{lost}: {saved:?}"
        );
    }
}

#[test]
fn a_native_save_refuses_a_change_of_a_closing_paragraph_that_is_not_one_plain_text() {
    type Row = (fn(String) -> String, fn(&EditingDoc));
    fn delete(doc: &EditingDoc, start: u32, end: u32) {
        doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", start, end))
            .unwrap();
    }
    fn insert(doc: &EditingDoc, at: u32, format: FormatPolicy) {
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", at),
            "X",
            format,
        )
        .unwrap();
    }
    let rows: [Row; 7] = [
        // Plain text between a bold run with a border and a plain one.
        (
            |p| {
                p.replace(
                    "<w:r><w:t>Section end",
                    r#"<w:r><w:rPr><w:b/><w:bdr w:val="single" w:sz="4" w:space="0" w:color="FF0000"/></w:rPr><w:t>Copper</w:t></w:r><w:r><w:t>Section end"#,
                )
            },
            |doc| insert(doc, 13, FormatPolicy::Plain),
        ),
        // Into a run without text that raises its letters.
        (
            |p| {
                p.replace(
                    "<w:t>Section end</w:t>",
                    r#"<w:rPr><w:position w:val="20"/></w:rPr><w:t></w:t>"#,
                )
            },
            |doc| insert(doc, 7, FormatPolicy::Plain),
        ),
        // Over the start of a range that says who may edit.
        (
            |p| {
                p.replace(
                    "Section end</w:t></w:r>",
                    r#"Sect</w:t></w:r><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:t>ion end</w:t></w:r><w:permEnd w:id="7"/>"#,
                )
            },
            |doc| delete(doc, 10, 12),
        ),
        // Beside such a range, in a paragraph with a colour of the theme.
        (
            |p| {
                permitted(p).replace(
                    "<w:pPr>",
                    r#"<w:pPr><w:shd w:val="solid" w:color="FF0000" w:themeColor="accent1"/>"#,
                )
            },
            |doc| insert(doc, 7, FormatPolicy::Inherit),
        ),
        // The next paragraph joined to it.
        (|p| p, |doc| delete(doc, 18, 19)),
        (
            |p| p,
            |doc| {
                let bold = BTreeMap::from([("bold".to_owned(), yrs::Any::Bool(true))]);
                insert(doc, 9, FormatPolicy::Explicit(bold));
            },
        ),
        (
            |p| p,
            |doc| {
                insert(doc, 9, FormatPolicy::Inherit);
                insert(doc, 15, FormatPolicy::Inherit);
            },
        ),
    ];
    for (at, (wrap, edit)) in rows.into_iter().enumerate() {
        let doc = open(&package("", wrap));
        edit(&doc);
        let saved = doc.save_docx();
        assert!(
            matches!(
                saved,
                Err(SessionSaveError::Unsupported(Unsupported::Sections))
            ),
            "row {at}: {saved:?}"
        );
    }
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

fn closer_request(source: &[u8], text: &str) -> S13SaveRequest {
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
    request
}

fn rewrite_closer(source: &[u8], text: &str) -> Vec<u8> {
    write_docx_s13(closer_request(source, text), source).unwrap()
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
fn a_page_setup_change_beside_a_comment_over_paragraphs_keeps_the_other_paragraphs() {
    let place =
        r#"<w:smartTag w:uri="urn:x" w:element="place"><w:r><w:t>After</w:t></w:r></w:smartTag>"#;
    let start = r#"<w:body><w:commentRangeStart w:id="9"/>"#;
    let end = r#"<w:commentRangeEnd w:id="9"/><w:p w14:paraId="1A000003">"#;
    let source = section_package(
        TAB,
        |p| p,
        |xml| {
            xml.replace("<w:body>", start)
                .replace("<w:r><w:t>After</w:t></w:r>", place)
                .replace(r#"<w:p w14:paraId="1A000003">"#, end)
        },
    );
    let save = |takes_the_first_break_away: bool| {
        let mut request = insert(&source, 0);
        if takes_the_first_break_away {
            let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
                panic!("section paragraph")
            };
            Arc::make_mut(p).section_properties = None;
        }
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
        write_docx_s13(request, &source)
    };
    assert!(save(true).is_err());
    let saved = save(false).unwrap();
    let body = |bytes: &[u8]| part(bytes, "word/document.xml");
    assert_eq!(
        body(&saved),
        body(&source).replace("Before", "!Before").replace(
            &format!("{LAST}</w:body>"),
            &format!("{}</w:body>", LAST.replace("11906", "17000"))
        )
    );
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
fn writing_one_source_ordinal_twice_disables_section_carry_on_a_splice() {
    let source = section_package("", |p| p, with_sentinels);
    let mut request = closer_request(&source, "Section end!");
    let copy = request.document.content[1].clone();
    assert!(matches!(&copy, BlockContent::Paragraph(p) if p.source_ordinal == Some(1)));
    request.document.content.push(copy);
    let saved = write_docx_s13(request, &source).unwrap();
    let xml = part(&saved, "word/document.xml");
    assert!(xml.contains(BEFORE) && xml.contains(FINAL), "{xml}");
    assert_section(&saved, MODEL_SECTION);
    assert_eq!(xml.matches("Section end!").count(), 1, "{xml}");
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
fn known_limit_declaration_on_the_paragraph_or_section() {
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
        check_saved(&saved, MODEL_SECTION, "Section end!");
        assert_eq!(part(&saved, "word/document.xml").contains(NS), on_paragraph);
    }
}

#[test]
fn known_limit_ignorable_only_on_the_paragraph() {
    for prefix in ["mc", "互換"] {
        let attr = format!(r#"{prefix}:Ignorable="w14""#);
        let source = section_package(
            "",
            |p| p.replace("<w:p ", &format!("<w:p {attr} ")),
            |xml| {
                xml.replacen(r#" mc:Ignorable="w14""#, "", 1)
                    .replace("xmlns:mc=", &format!("xmlns:{prefix}="))
            },
        );
        let mut request = closer_request(&source, "Section end!");
        let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
            panic!()
        };
        assert_eq!(p.extra_attributes[0].name, format!("{prefix}:Ignorable"));
        Arc::make_mut(p).extra_attributes.clear();
        let saved = write_docx_s13(request, &source).unwrap();
        assert_section(&saved, MODEL_SECTION);
        assert!(!part(&saved, "word/document.xml").contains(&attr));
    }
}

#[test]
fn known_limit_local_scope_inside_the_section() {
    let root = format!(r#"<w:document xmlns:互換="{}" "#, namespaces::MC);
    for attr in [NS, r#"互換:Ignorable="w14""#] {
        let source = section_package(
            "",
            |p| p.replace("<w:sectPr><w:pgSz", &format!("<w:sectPr {attr}><w:pgSz")),
            |xml| xml.replace("<w:document ", &root),
        );
        let saved = rewrite_closer(&source, "Section end!");
        assert_section(&saved, MODEL_SECTION);
    }
}

fn word_alias(prefix: &str, local: &str) -> Vec<u8> {
    section_package(
        "",
        |p| p.replacen(&format!("<w:{local} "), &format!("<{prefix}:{local} "), 1),
        |xml| {
            let binding = format!(r#"xmlns:{prefix}="{}""#, namespaces::W);
            xml.replace("<w:document ", &format!("<w:document {binding} "))
        },
    )
}

#[test]
fn a_removed_header_reference_under_a_rebound_pic_prefix_stays_removed() {
    let source = word_alias("pic", "headerReference");
    let mut request = closer_request(&source, "Section end!");
    let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
        panic!()
    };
    let section = Arc::make_mut(p).section_properties.as_mut().unwrap();
    let headers = section.header_references.take().unwrap();
    assert_eq!(headers[0].relationship_id, "rId7");
    let saved = write_docx_s13(request, &source).unwrap();
    let expected =
        MODEL_SECTION.replace(r#"<w:headerReference w:type="default" r:id="rId7"/>"#, "");
    assert_section(&saved, &expected);
    assert!(!part(&saved, "word/document.xml").contains("headerReference"));
}

#[test]
fn a_cleared_page_size_under_a_rebound_v_prefix_stays_cleared() {
    let source = word_alias("v", "pgSz");
    let mut request = closer_request(&source, "Section end!");
    let BlockContent::Paragraph(p) = &mut request.document.content[1] else {
        panic!()
    };
    let section = Arc::make_mut(p).section_properties.as_mut().unwrap();
    assert_eq!(section.page_width.take(), Some(16838.0));
    assert_eq!(section.page_height.take(), Some(11906.0));
    assert_eq!(section.orientation.take().as_deref(), Some("landscape"));
    let saved = write_docx_s13(request, &source).unwrap();
    let size = r#"<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>"#;
    let expected = MODEL_SECTION.replace(size, "");
    assert_section(&saved, &expected);
    assert!(!part(&saved, "word/document.xml").contains("<v:pgSz"));
}

#[test]
fn known_limit_word_alias_or_rebound_standard_prefix_at_the_root() {
    let rebound = section_package(
        "",
        |p| p,
        |xml| xml.replace("<w:document ", r#"<w:document xmlns:a="urn:other" "#),
    );
    for source in [word_alias("alias", "pgSz"), rebound] {
        let saved = rewrite_closer(&source, "Section end!");
        assert_section(&saved, MODEL_SECTION);
    }
}

fn check_section_range(kind: &str) {
    for boundary in ["Start", "End"] {
        let tag = format!(r#"<w:{kind}{boundary} w:id="7"/>"#);
        let source = package("", |p| {
            p.replace("<w:sectPr><w:pgSz", &format!("<w:sectPr>{tag}<w:pgSz"))
        });
        let saved = rewrite_closer(&source, "Section end!");
        assert_section(&saved, MODEL_SECTION);
        let xml = part(&saved, "word/document.xml");
        let expected = usize::from(kind == "perm");
        assert_eq!(xml.matches(&tag).count(), expected, "{xml}");
    }
}

#[test]
fn permission_markers_in_section_history_are_written_once_outside_the_section() {
    check_section_range("perm");
}

#[test]
fn bookmarks_in_section_history_prevent_carry() {
    check_section_range("bookmark");
}

#[test]
fn comment_ranges_in_section_history_prevent_carry() {
    check_section_range("commentRange");
}

#[test]
fn move_ranges_in_section_history_prevent_carry() {
    check_section_range("moveFromRange");
    check_section_range("moveToRange");
}

#[test]
fn custom_xml_ranges_in_section_history_prevent_carry() {
    check_section_range("customXmlInsRange");
    check_section_range("customXmlDelRange");
    check_section_range("customXmlMoveFromRange");
    check_section_range("customXmlMoveToRange");
}

#[test]
fn a_root_ignorable_extension_in_the_section_keeps_its_bytes() {
    let section = FIRST.replace("w:probeExtra", "ext:probeExtra");
    let binding = r#"xmlns:ext="urn:extension" mc:Ignorable="w14 ext""#;
    let source = section_package(
        "",
        |p| p.replace(FIRST, &section),
        |xml| xml.replace(r#"mc:Ignorable="w14""#, binding),
    );
    let saved = rewrite_closer(&source, "Section end!");
    assert_section(&saved, &section);
    assert!(part(&saved, "word/document.xml").contains(binding));
    assert_eq!(
        open(&saved).paragraphs("body").unwrap()[1].text,
        "Section end!"
    );
}

#[test]
fn rewriting_a_closer_in_two_nested_block_controls_keeps_the_section() {
    let source = package("", |p| {
        [2, 1].into_iter().fold(p, |inner, id| {
            format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>"#
            )
        })
    });
    let story = "body:sdt0:sdt0";
    let mut request = insert_at(&source, story, 11);
    rewrite(&mut request);
    let saved = write_docx_s13(request, &source).unwrap();
    assert_section(&saved, FIRST);
    assert_eq!(
        open(&saved).paragraphs(story).unwrap()[0].text,
        "Section end!"
    );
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
