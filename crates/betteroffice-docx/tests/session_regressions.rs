mod common;

use std::sync::Arc;

use betteroffice_docx::{
    BlockContent, ChangeTarget, Document, EditCtx, EditFailureCode, EditOperation, EditRequest,
    EditTarget, EditingDoc, Error, InlineNode, OpError, ParagraphContent, ParseLimits, RunContent,
    SaveOptions, SessionSaveError, StoryRange, TextRun, Unsupported, get_paragraph_text,
};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

use common::{parts_of, sample_docx, with_document_xml, with_part};

const PRIMARY: &str = r#"<w:p w14:paraId="1A000001"><w:r><w:t>Alpha</w:t></w:r></w:p>"#;
const AFTER_TABLE: &str = r#"<w:p w14:paraId="1A000004"><w:r><w:t>Delta</w:t></w:r></w:p>"#;
const DUPLICATE_IDS: &str = concat!(
    r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>First</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>Second</w:t></w:r></w:p>"#,
);
const TRACKED_REVISIONS: &str = concat!(
    r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r>"#,
    r#"<w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
    r#"<w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>"#,
    r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#,
);
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";

fn with_body(edit: impl Fn(&str) -> String) -> Vec<u8> {
    with_document_xml(&sample_docx(), |mut xml| {
        let start = xml.find("<w:body>").unwrap() + "<w:body>".len();
        let end = xml.rfind("<w:sectPr>").unwrap();
        let body = edit(&xml[start..end]);
        xml.replace_range(start..end, &body);
        xml
    })
}

fn package(body: &str) -> Vec<u8> {
    with_body(|_| body.to_owned())
}

fn table_package(before: &str, after: &str, cell_text: &str) -> Vec<u8> {
    with_body(|source| {
        let start = source.find("<w:tbl>").unwrap();
        let end = source.find("</w:tbl>").unwrap() + "</w:tbl>".len();
        let table = source[start..end]
            .replace("22222222", "1A000040")
            .replace("<w:r><w:t>Cell text</w:t></w:r>", cell_text);
        format!("{before}{table}{after}")
    })
}

fn request(document: &Document, operation: &str, para_id: &str, text: &str) -> EditRequest {
    let mut step = json!({
        "op": operation,
        "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
        "text": text,
    });
    if operation == "insertText" {
        step["at"] = Value::String("end".to_owned());
    }
    let request = json!({ "expectVersion": document.version().as_str(), "steps": [step] });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn append_request(document: &Document) -> EditRequest {
    request(document, "insertText", "1A000001", " appended")
}

fn insert_paragraph_request(document: &Document) -> EditRequest {
    let request = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000001" },
            "at": "end",
            "paragraphs": [{ "text": "Bravo" }],
        }],
    });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn append(document: &mut Document) {
    let batch = append_request(document);
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
}

#[test]
fn m1_resolve_one_of_two_source_revisions() {
    let source = package(&format!("{PRIMARY}{TRACKED_REVISIONS}"));
    for (resolved, surviving) in [("11", "12"), ("12", "11")] {
        for accept in [true, false] {
            let mut document = Document::open(&source).unwrap();
            let target = ChangeTarget::Revision(resolved.to_owned());
            let receipt = if accept {
                document.accept_change(&target).unwrap()
            } else {
                document.reject_change(&target).unwrap()
            };
            assert_eq!(receipt.revision_ids, [resolved]);
            let saved = document.save().unwrap();
            let body = parts_of(&saved)
                .into_iter()
                .find(|(part, _)| part == "word/document.xml")
                .unwrap()
                .1;
            let xml = std::str::from_utf8(&body).unwrap();
            assert!(xml.contains(PRIMARY));
            let paragraph = xml.split_once(r#"w14:paraId="1A000030""#).unwrap().1;
            let paragraph = paragraph.split_once("</w:p>").unwrap().0;
            assert!(!paragraph.contains(&format!(r#"w:id="{resolved}""#)));
            assert!(paragraph.contains(&format!(r#"w:id="{surviving}""#)));
            let text: String = paragraph
                .split("<w:t")
                .skip(1)
                .map(|run| &run[run.find('>').unwrap() + 1..run.find("</w:t>").unwrap()])
                .collect();
            let expected = match (resolved, accept) {
                ("11", false) => "Zeta  tail",
                ("12", false) => "Zeta addedremoved tail",
                _ => "Zeta added tail",
            };
            assert_eq!(text, expected);
        }
    }
}

#[test]
fn m1_refuses_range_resolution_of_duplicate_source_revision_ids() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A000030">"#,
        r#"<w:ins w:id="12" w:author="Ada"><w:r><w:t>A</w:t></w:r></w:ins>"#,
        r#"<w:ins w:id="12" w:author="Bob"><w:r><w:t>B</w:t></w:r></w:ins></w:p>"#,
    ));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let bob = ChangeTarget::Range(StoryRange::new("body", 1, 2));
    assert!(matches!(
        document.accept_change(&bob),
        Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part })))
            if part == "word/document.xml"
    ));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn m1_refuses_accepting_a_source_move() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A000030">"#,
        r#"<w:moveFromRangeStart w:id="1" w:name="move" w:author="Ada"/>"#,
        r#"<w:moveFrom w:id="2" w:author="Ada"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom>"#,
        r#"<w:moveFromRangeEnd w:id="1"/>"#,
        r#"<w:moveToRangeStart w:id="3" w:name="move" w:author="Ada"/>"#,
        r#"<w:moveTo w:id="4" w:author="Ada"><w:r><w:t>Moved</w:t></w:r></w:moveTo>"#,
        r#"<w:moveToRangeEnd w:id="3"/></w:p>"#,
    ));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    assert!(matches!(
        document.accept_change(&ChangeTarget::Revision("4".to_owned())),
        Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
    ));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn m1_keep_surviving_revision_attributes() {
    let tracked = TRACKED_REVISIONS.replace(
        r#"<w:del w:id="12""#,
        r#"<w:del w:id="12" w16du:dateUtc="2025-01-02T03:04:05Z""#,
    );
    let source = with_document_xml(&package(&format!("{PRIMARY}{tracked}")), |xml| {
        xml.replacen(
            "<w:document ",
            r#"<w:document xmlns:w16du="http://schemas.microsoft.com/office/word/2023/word16du" "#,
            1,
        )
    });
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    assert!(matches!(
        document.accept_change(&ChangeTarget::Revision("11".to_owned())),
        Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part })))
            if part == "word/document.xml"
    ));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
    let removed = document
        .accept_change(&ChangeTarget::Revision("12".to_owned()))
        .unwrap();
    assert_eq!(removed.revision_ids, ["12"]);
}

#[test]
fn m1_unknown_revision_attribute_is_never_dropped() {
    let tracked =
        TRACKED_REVISIONS.replace(r#"<w:del w:id="12""#, r#"<w:del w:id="12" zz:mark="7""#);
    let source = with_document_xml(&package(&format!("{PRIMARY}{tracked}")), |xml| {
        xml.replacen(
            "<w:document ",
            r#"<w:document xmlns:zz="urn:example:unknown" "#,
            1,
        )
    });
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    match document.accept_change(&ChangeTarget::Revision("11".to_owned())) {
        Ok(receipt) => {
            assert_eq!(receipt.revision_ids, ["11"]);
            let body = parts_of(&document.save().unwrap())
                .into_iter()
                .find(|(part, _)| part == "word/document.xml")
                .unwrap()
                .1;
            let xml = std::str::from_utf8(&body).unwrap();
            assert!(xml.contains(r#"xmlns:zz="urn:example:unknown""#));
            let mut deletions = xml
                .split("<w:del ")
                .skip(1)
                .map(|tail| tail.split_once('>').unwrap().0)
                .filter(|attributes| attributes.contains(r#"w:id="12""#));
            assert!(deletions.next().unwrap().contains(r#"zz:mark="7""#));
            assert!(deletions.next().is_none());
        }
        Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart { part }))) => {
            assert_eq!(part, "word/document.xml");
            assert_eq!(document.version(), version);
            assert_eq!(document.save().unwrap(), source);
        }
        Err(error) => panic!("unexpected refusal: {error:?}"),
    }
}

#[test]
fn m1_keeps_unknown_attributes_on_surviving_header_revisions() {
    let header = concat!(
        r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:zz="urn:example:unknown" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
        r#"<w:p w14:paraId="44444444"><w:ins w:id="11" w:author="Source"><w:r><w:t>First</w:t></w:r></w:ins>"#,
        r#"<w:ins w:id="12" w:author="Source" zz:mark="7"><w:r><w:t>Second</w:t></w:r></w:ins></w:p></w:hdr>"#,
    );
    let source = with_part(&package(PRIMARY), "word/header1.xml", |_| header.to_owned());
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let batch = append_request(&document);
    match document.apply_edits(&batch) {
        Ok(Ok(application)) => assert!(application.applied),
        Err(Error::SessionSave(SessionSaveError::Unsupported(
            Unsupported::Part { part } | Unsupported::WholePart { part },
        ))) => {
            assert_eq!(part, "word/header1.xml");
            assert_eq!(document.version(), version);
            assert_eq!(document.save().unwrap(), source);
            return;
        }
        other => panic!("unexpected body edit result: {other:?}"),
    }
    let version = document.version();
    let before = document.save().unwrap();
    let header_before = parts_of(&before)
        .into_iter()
        .find(|(name, _)| name == "word/header1.xml")
        .unwrap()
        .1;
    assert!(
        std::str::from_utf8(&header_before)
            .unwrap()
            .contains(r#"zz:mark="7""#)
    );
    match document.accept_change(&ChangeTarget::Revision("11".to_owned())) {
        Ok(_) => {
            let header = parts_of(&document.save().unwrap())
                .into_iter()
                .find(|(name, _)| name == "word/header1.xml")
                .unwrap()
                .1;
            let xml = std::str::from_utf8(&header).unwrap();
            assert!(!xml.contains(r#"w:id="11""#));
            assert!(xml.contains(r#"xmlns:zz="urn:example:unknown""#));
            assert!(xml.contains(r#"<w:ins w:id="12" w:author="Source" zz:mark="7">"#));
        }
        Err(Error::SessionSave(SessionSaveError::Unsupported(
            Unsupported::Part { part } | Unsupported::WholePart { part },
        ))) => {
            assert_eq!(part, "word/header1.xml");
            assert_eq!(document.version(), version);
            assert_eq!(document.save().unwrap(), before);
        }
        Err(error) => panic!("unexpected refusal: {error:?}"),
    }
}

#[test]
fn m1_saves_a_session_suggestion_and_resolves_a_source_revision() {
    let source = package(&format!("{PRIMARY}{TRACKED_REVISIONS}{AFTER_TABLE}"));
    let mut document = Document::open(&source).unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    document
        .replace_paragraph_text_with("1A000001", "Proposed", 1, &context)
        .unwrap();
    document
        .accept_change(&ChangeTarget::Revision("11".to_owned()))
        .unwrap();
    let batch = request(&document, "insertText", "1A000004", "!");
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);

    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let revisions = |id| {
        reopened
            .paragraph(id)
            .unwrap()
            .content
            .iter()
            .filter_map(|content| match content {
                ParagraphContent::Tracked(change) => {
                    Some((change.info.id, change.info.author.as_str()))
                }
                _ => None,
            })
            .collect::<Vec<_>>()
    };
    let suggestion = revisions("1A000001");
    assert_eq!(suggestion.len(), 2);
    assert!(
        suggestion
            .iter()
            .all(|(id, author)| *id > 12.0 && *author == REVIEWER)
    );
    assert_eq!(revisions("1A000030"), [(12.0, "Source")]);
}

#[test]
fn m1_refuse_author_stamp_without_core_properties() {
    let mut document = Document::open(&package(PRIMARY)).unwrap();
    append(&mut document);
    let options = SaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..SaveOptions::default()
    };
    assert!(matches!(
        document.save_with_options(options),
        Err(Error::SessionSave(SessionSaveError::Unsupported(
            Unsupported::PackageMetadata
        )))
    ));
}

#[test]
fn m1_keep_cell_text_space_preserve() {
    let source = table_package(
        PRIMARY,
        "",
        r#"<w:r><w:t xml:space="preserve">Cell</w:t></w:r>"#,
    );
    let mut document = Document::open(&source).unwrap();
    let batch = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "insertText", "at": "end", "text": "!",
            "target": { "kind": "paragraph", "story": "body:t0:r0c0", "paraId": "1A000040" },
        }],
    });
    let batch = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let adopted = document.paragraph("1A000040").unwrap();
    assert_eq!(
        adopted.content,
        reopened.paragraph("1A000040").unwrap().content
    );
    let [ParagraphContent::Inline(InlineNode::Run(run))] = adopted.content.as_slice() else {
        panic!("expected a single run");
    };
    assert!(matches!(
        run.content.as_slice(),
        [RunContent::Text {
            text,
            preserve_space: Some(true),
        }] if text == "Cell!"
    ));
}

fn checkpoint_base(doc: &EditingDoc) -> Vec<u8> {
    let mut base = Sha256::digest(doc.encode_state_as_update_v1()).to_vec();
    base.extend(doc.encode_state_vector_v1());
    base
}

fn section_blocks(document: &Document) -> Vec<Vec<BlockContent>> {
    document
        .sections()
        .iter()
        .map(|section| {
            let mut blocks = section.content.clone();
            for block in &mut blocks {
                if let BlockContent::Paragraph(paragraph) = block {
                    let paragraph = Arc::make_mut(paragraph);
                    paragraph.source_ordinal = None;
                    if paragraph.formatting == Some(Default::default()) {
                        paragraph.formatting = None;
                    }
                }
            }
            blocks
        })
        .collect()
}

#[test]
fn mf01_batch_revert_survives_a_model_save() {
    let mut document = Document::open(&package(PRIMARY)).unwrap();
    document.replace_paragraph_text("1A000001", "X").unwrap();
    let batch = request(&document, "replaceText", "1A000001", "Alpha");
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_eq!(
        get_paragraph_text(document.paragraph("1A000001").unwrap()),
        "Alpha"
    );
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
        "Alpha",
    );

    document.model_mut();
    let fresh = append_request(&document);
    let version = document.version();
    let saved = document.save().unwrap();
    assert!(matches!(
        document.validate_edits(&fresh),
        Err(Error::SessionConflict)
    ));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), saved);

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
        "Alpha",
    );
}

#[test]
fn mf02_replacement_after_a_table_preserves_the_table() {
    let control = concat!(
        r#"<w:sdt><w:sdtPr><w:id w:val="20"/><w:text/></w:sdtPr><w:sdtContent>"#,
        r#"<w:p w14:paraId="1A000041"><w:r><w:t>Control</w:t></w:r></w:p>"#,
        "</w:sdtContent></w:sdt>",
    );
    let page_break = concat!(
        r#"<w:p w14:paraId="1A000005">"#,
        r#"<w:r><w:t>Break owner</w:t><w:br w:type="page"/></w:r></w:p>"#,
    );
    for (case, source) in [
        (
            "table",
            table_package(PRIMARY, AFTER_TABLE, "<w:r><w:t>Cell text</w:t></w:r>"),
        ),
        (
            "block SDT",
            package(&format!("{PRIMARY}{control}{AFTER_TABLE}")),
        ),
        (
            "page break",
            package(&format!("{PRIMARY}{page_break}{AFTER_TABLE}")),
        ),
    ] {
        let original = Document::open(&source).unwrap();
        for (suggesting, after_batch) in [(true, false), (false, true), (false, false)] {
            let mut document = Document::open(&source).unwrap();
            if after_batch {
                append(&mut document);
            }
            let context = EditCtx::local(REVIEWER, DATE);
            let context = if suggesting {
                context.suggesting()
            } else {
                context
            };
            let result = document.replace_paragraph_text_with("1A000004", "Omega", 1, &context);
            assert!(
                result.is_ok(),
                "{case} {suggesting} {after_batch}: {result:?}"
            );
            if !suggesting && !after_batch {
                append(&mut document);
            }
            let reopened = Document::open(&document.save().unwrap()).unwrap();
            assert_eq!(reopened.tables(), original.tables());
            assert_eq!(
                reopened.body().content[1],
                original.body().content[1],
                "{case}"
            );
            if !suggesting {
                assert_eq!(
                    get_paragraph_text(reopened.paragraph("1A000004").unwrap()),
                    "Omega",
                );
            }
        }
    }
}

#[test]
fn mf03_session_edits_preserve_fresh_ids_for_duplicate_source_ids() {
    let source = package(&format!("{DUPLICATE_IDS}{PRIMARY}"));
    let mut suggesting = Document::open(&source).unwrap();
    let fresh_id = suggesting.paragraphs()[1].para_id.clone().unwrap();
    assert_ne!(fresh_id, "1A2B3C4D");
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    suggesting
        .replace_paragraph_text_with(&fresh_id, "Omega", 1, &context)
        .unwrap();
    let unique_after_suggestion =
        suggesting.paragraph(&fresh_id).is_some() && suggesting.paragraph("1A2B3C4D").is_some();

    let mut batching = Document::open(&source).unwrap();
    append(&mut batching);
    let batch = request(&batching, "replaceText", &fresh_id, "Omega");
    let result = batching.apply_edits(&batch);
    assert!(
        unique_after_suggestion && matches!(&result, Ok(Ok(application)) if application.applied),
        "unique IDs after suggestion: {unique_after_suggestion}, fresh-ID batch: {result:?}",
    );
    for edited in [&suggesting, &batching] {
        let reopened = Document::open(&edited.save().unwrap()).unwrap();
        assert!(reopened.paragraph(&fresh_id).is_some());
        assert!(reopened.paragraph("1A2B3C4D").is_some());
    }
}

#[test]
fn mf04_section_blocks_match_the_reopened_document() {
    let idless_page_break = concat!(
        "<w:p><w:r><w:t>Before</w:t></w:r>",
        r#"<w:r><w:br w:type="page"/></w:r>"#,
        "<w:r><w:t>After</w:t></w:r></w:p>",
    );
    let source = table_package(PRIMARY, "", "<w:r><w:t>Cell text</w:t></w:r>");
    let mut document = Document::open(&source).unwrap();
    append(&mut document);
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(section_blocks(&document), section_blocks(&reopened));

    let source = package(&format!("{idless_page_break}{PRIMARY}"));
    let mut document = Document::open(&source).unwrap();
    append(&mut document);
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(section_blocks(&document), section_blocks(&reopened));

    let source = package(&format!("{PRIMARY}{idless_page_break}"));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let application = document.apply_edits(&append_request(&document));
    assert!(
        matches!(
            &application,
            Ok(Err(refusal)) if matches!(refusal.failure.code, EditFailureCode::Unsupported)
        ),
        "{application:?}",
    );
    assert_eq!(document.version(), version);
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(reopened.body(), Document::open(&source).unwrap().body());

    let text_box = concat!(
        r#"<w:p w14:paraId="1A000060"><w:r><w:drawing>"#,
        r#"<wp:inline distT="0" distB="0" distL="0" distR="0">"#,
        r#"<wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/>"#,
        r#"<a:graphic><a:graphicData "#,
        r#"uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
        r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>"#,
        r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>"#,
        r#"<wps:txbx><w:txbxContent><w:p w14:paraId="1A000050">"#,
        "<w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>",
        "</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
    );
    let source = table_package(
        &format!("{PRIMARY}{text_box}"),
        "",
        "<w:r><w:t>Cell text</w:t></w:r>",
    );
    let source = with_document_xml(&source, |xml| {
        xml.replacen(
            "<w:document ",
            concat!(
                "<w:document ",
                "xmlns:wp=",
                r#""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
                r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
                r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
            ),
            1,
        )
    });
    let mut document = Document::open(&source).unwrap();
    append(&mut document);
    let BlockContent::Paragraph(before) = &document.body().content[0] else {
        unreachable!();
    };
    let before = Arc::clone(before);
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let BlockContent::Paragraph(after) = &document.body().content[0] else {
        unreachable!();
    };
    assert!(Arc::ptr_eq(&before, after));
    let xml = parts_of(&document.save().unwrap())
        .into_iter()
        .find_map(|(name, bytes)| (name == "word/document.xml").then_some(bytes))
        .unwrap();
    assert!(
        std::str::from_utf8(&xml)
            .unwrap()
            .contains("<w:t>Edited</w:t>")
    );
}

#[test]
fn mf05_session_key_cannot_use_another_paragraphs_plain_text_guard() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>Rich</w:t></w:r>"#,
        "<w:r><w:rPr><w:b/></w:rPr><w:t> bold</w:t></w:r></w:p>",
    ));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let result = document.replace_paragraph_text_with("body:p1", "Omega", 1, &context);
    assert!(
        matches!(
            result,
            Err(Error::UnsupportedParagraphEdit(ref id)) if id == "body:p1"
        ),
        "{result:?}"
    );
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn mf06_session_projection_respects_raised_parse_limits() {
    let limit = ParseLimits::default().max_attributes_per_element;
    let attributes: String = (0..limit)
        .map(|index| format!(r#" w14:a{index}="""#))
        .collect();
    let body = PRIMARY.replacen("<w:p ", &format!("<w:p{attributes} "), 1);
    let source = package(&body);
    assert!(matches!(Document::open(&source), Err(Error::Parse(_))));
    let limits = ParseLimits {
        max_attributes_per_element: limit + 1,
        ..ParseLimits::default()
    };
    let mut document = Document::open_with_limits(&source, &limits).unwrap();
    let batch = append_request(&document);
    let validation = document.validate_edits(&batch);
    let application = document.apply_edits(&batch);
    assert!(
        matches!(&validation, Ok(Ok(result)) if result.would_apply)
            && matches!(&application, Ok(Ok(result)) if result.applied),
        "validation: {validation:?}, application: {application:?}",
    );
    let reopened = Document::open_with_limits(&document.save().unwrap(), &limits).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
        "Alpha appended",
    );
}

#[test]
fn mf08_resolves_a_suggestion_using_its_model_revision_id() {
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    for (accept, expected) in [(true, "Omega"), (false, "Alpha")] {
        let mut document = Document::open(&package(PRIMARY)).unwrap();
        document
            .replace_paragraph_text_with("1A000001", "Omega", 1, &context)
            .unwrap();
        let BlockContent::Paragraph(paragraph) = &document.body().content[0] else {
            panic!("expected the suggested paragraph");
        };
        let id = paragraph
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Tracked(change) if change.node_type == "insertion" => {
                    Some(change.info.id.to_string())
                }
                _ => None,
            })
            .unwrap();
        let target = ChangeTarget::Revision(id);
        let result = if accept {
            document.accept_change(&target)
        } else {
            document.reject_change(&target)
        };
        assert!(result.is_ok(), "{accept}: {result:?}");
        let reopened = Document::open(&document.save().unwrap()).unwrap();
        assert_eq!(
            get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
            expected,
        );
    }

    let source = table_package(
        PRIMARY,
        "",
        concat!(
            r#"<w:ins w:id="11" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">"#,
            "<w:r><w:t>Cell text</w:t></w:r></w:ins>",
        ),
    );
    let mut document = Document::open(&source).unwrap();
    let target = ChangeTarget::Revision("11".to_owned());
    let version = document.version();
    for accept in [true, false] {
        let result = if accept {
            document.accept_change(&target)
        } else {
            document.reject_change(&target)
        };
        assert!(
            matches!(result, Err(Error::SessionSave(_))),
            "{accept}: {result:?}"
        );
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);
    }
}

#[test]
fn mf09_starting_a_session_preserves_supported_direct_replacements() {
    let control = concat!(
        r#"<w:sdt><w:sdtPr><w:id w:val="20"/><w:text/></w:sdtPr><w:sdtContent>"#,
        r#"<w:p w14:paraId="1A000041"><w:r><w:t>Control</w:t></w:r></w:p>"#,
        "</w:sdtContent></w:sdt>",
    );
    let section_end = concat!(
        r#"<w:p w14:paraId="1A000042"><w:pPr><w:sectPr>"#,
        r#"<w:type w:val="nextPage"/></w:sectPr></w:pPr>"#,
        "<w:r><w:t>Section end</w:t></w:r></w:p>",
    );
    for (id, source) in [
        (
            "1A000040",
            table_package(PRIMARY, "", "<w:r><w:t>Cell text</w:t></w:r>"),
        ),
        ("1A000041", package(&format!("{PRIMARY}{control}"))),
        (
            "1A000042",
            package(&format!("{PRIMARY}{section_end}{AFTER_TABLE}")),
        ),
    ] {
        let mut direct = Document::open(&source).unwrap();
        direct.replace_paragraph_text(id, "Updated").unwrap();
        let mut session = Document::open(&source).unwrap();
        append(&mut session);
        let result = session.replace_paragraph_text(id, "Updated");
        assert!(result.is_ok(), "{id}: {result:?}");
        let reopened = Document::open(&session.save().unwrap()).unwrap();
        assert_eq!(
            get_paragraph_text(reopened.paragraph(id).unwrap()),
            "Updated"
        );
        assert_eq!(
            get_paragraph_text(session.paragraph(id).unwrap()),
            "Updated"
        );
    }

    let source = package(&format!("<w:p><w:r><w:t>No ID</w:t></w:r></w:p>{PRIMARY}"));
    let mut document = Document::open(&source).unwrap();
    for after_batch in [false, true] {
        if after_batch {
            append(&mut document);
        }
        let version = document.version();
        let saved = document.save().unwrap();
        let result = document.replace_paragraph_text("body:p0", "Updated");
        assert!(
            matches!(
                result,
                Err(Error::ParagraphNotFound(ref id)) if id == "body:p0"
            ),
            "{after_batch}: {result:?}"
        );
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), saved);
    }
}

#[test]
fn mf10_suggesting_replacement_uses_the_requested_client_id() {
    for client_id in [7, 42] {
        let mut document = Document::open(&package(PRIMARY)).unwrap();
        let context = EditCtx::local(REVIEWER, DATE).suggesting();
        let receipt = document
            .replace_paragraph_text_with("1A000001", "Omega", client_id, &context)
            .unwrap();
        assert_eq!(receipt.revision_ids.len(), 1);
        let expected = client_id.to_string();
        let author = receipt.revision_ids[0]
            .split_once(':')
            .map(|(client, _)| client);
        assert_eq!(author, Some(expected.as_str()));
        document
            .accept_change(&ChangeTarget::Revision(receipt.revision_ids[0].clone()))
            .unwrap();
    }
}

#[test]
fn mf11_batch_refuses_text_over_the_utf16_budget() {
    let source = package(PRIMARY);
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let mut batch = append_request(&document);
    let EditOperation::InsertText { text, .. } = &mut batch.steps[0].operation else {
        unreachable!();
    };
    *text = "😀".repeat((1 << 19) + 1);
    let validation = document.validate_edits(&batch).unwrap().unwrap_err();
    assert_eq!(validation.version, version);
    assert_eq!(validation.failure.code, EditFailureCode::LimitExceeded);
    assert_eq!(
        document.apply_edits(&batch).unwrap().unwrap_err(),
        validation
    );
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn mf12_checkpoint_refuses_a_different_base_with_the_same_state_vector() {
    let original = EditingDoc::new(1);
    original
        .create_story("body", "A", "Normal", "left")
        .unwrap();
    let base = original.encode_state_vector_v1();
    let bound_base = checkpoint_base(&original);
    original
        .replace_range(
            &EditCtx::local(REVIEWER, DATE),
            StoryRange::new("body", 1, 1),
            "!",
        )
        .unwrap();
    let checkpoint = original.checkpoint(&bound_base).unwrap();

    let different = EditingDoc::new(1);
    different
        .create_story("body", "B", "Normal", "left")
        .unwrap();
    assert_eq!(different.encode_state_vector_v1(), base);
    let result = different.restore_checkpoint(&checkpoint);
    assert!(result.is_err(), "{result:?}");
    assert_eq!(different.paragraphs("body").unwrap()[0].text, "B");

    let same = EditingDoc::new(1);
    same.create_story("body", "A", "Normal", "left").unwrap();
    same.restore_checkpoint(&checkpoint).unwrap();
    assert_eq!(same.paragraphs("body").unwrap()[0].text, "A!");
}

fn locked_block_control(lock: &str) -> Document {
    let control = format!(
        concat!(
            r#"<w:sdt><w:sdtPr><w:id w:val="20"/><w:lock w:val="{}"/><w:text/>"#,
            r#"</w:sdtPr><w:sdtContent><w:p w14:paraId="1A000041">"#,
            "<w:r><w:t>Control</w:t></w:r></w:p></w:sdtContent></w:sdt>",
        ),
        lock,
    );
    let mut document = Document::open(&package(&format!("{PRIMARY}{control}"))).unwrap();
    append(&mut document);
    document
}

#[test]
fn r2_locked_block_control_refuses_retained_text_edits() {
    for lock in ["contentLocked", "sdtContentLocked"] {
        let mut document = locked_block_control(lock);
        let version = document.version();
        let saved = document.save().unwrap();
        let result = document.replace_paragraph_text("1A000041", "Updated");
        assert!(
            matches!(result, Err(Error::SessionSave(_))),
            "{lock}: {result:?}"
        );
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), saved);
    }
}

#[test]
fn r3_sdt_locked_allows_retained_text_edits() {
    let mut document = locked_block_control("sdtLocked");
    document
        .replace_paragraph_text("1A000041", "Updated")
        .unwrap();
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    for document in [&document, &reopened] {
        let BlockContent::BlockSdt(control) = &document.body().content[1] else {
            panic!("expected a block content control");
        };
        assert_eq!(control.properties.lock.as_deref(), Some("sdtLocked"));
        assert_eq!(
            get_paragraph_text(document.paragraph("1A000041").unwrap()),
            "Updated"
        );
    }
}

#[test]
fn r2_model_revision_ids_survive_resolving_another_suggestion() {
    let second = PRIMARY
        .replace("1A000001", "1A000002")
        .replace("Alpha", "Bravo");
    let third = PRIMARY
        .replace("1A000001", "1A000003")
        .replace("Alpha", "Charlie");
    let mut document = Document::open(&package(&format!("{PRIMARY}{second}{third}"))).unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let model_id = |document: &Document, paragraph| {
        document
            .paragraph(paragraph)
            .unwrap()
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Tracked(change) if change.node_type == "insertion" => {
                    Some(change.info.id.to_string())
                }
                _ => None,
            })
    };
    for (id, text) in [
        ("1A000001", "First"),
        ("1A000002", "Second"),
        ("1A000003", "Third"),
    ] {
        document
            .replace_paragraph_text_with(id, text, 1, &context)
            .unwrap();
    }
    let first = ChangeTarget::Revision(model_id(&document, "1A000001").unwrap());
    let second = ChangeTarget::Revision(model_id(&document, "1A000002").unwrap());
    let third = model_id(&document, "1A000003").unwrap();
    document.accept_change(&first).unwrap();
    document.reject_change(&second).unwrap();
    assert_eq!(model_id(&document, "1A000002"), None);
    assert_eq!(model_id(&document, "1A000003"), Some(third.clone()));
    assert!(matches!(
        document.reject_change(&first),
        Err(Error::Operation(OpError::UnknownChange(_)))
    ));

    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph("1A000001").unwrap()),
        "First"
    );
    assert_eq!(
        get_paragraph_text(reopened.paragraph("1A000002").unwrap()),
        "Bravo"
    );
    assert_eq!(model_id(&reopened, "1A000003"), Some(third));
}

#[test]
fn r2_retained_cell_text_projects_tabs_as_run_content() {
    let source = table_package(PRIMARY, "", "<w:r><w:t>Cell text</w:t></w:r>");
    let mut document = Document::open(&source).unwrap();
    append(&mut document);
    document.replace_paragraph_text("1A000040", "a\tb").unwrap();
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let adopted = document.paragraph("1A000040").unwrap();
    let saved = reopened.paragraph("1A000040").unwrap();
    assert_eq!(adopted.content, saved.content);
    let [ParagraphContent::Inline(InlineNode::Run(run))] = adopted.content.as_slice() else {
        panic!("expected a single run");
    };
    assert!(matches!(
        run.content.as_slice(),
        [
            RunContent::Text { .. },
            RunContent::Tab,
            RunContent::Text { .. }
        ]
    ));
}

#[test]
fn r3_retained_cell_text_uses_xml_whitespace() {
    let source = table_package(PRIMARY, "", "<w:r><w:t>Cell text</w:t></w:r>");
    let mut document = Document::open(&source).unwrap();
    append(&mut document);
    let text = "\u{a0}XYZ\u{a0}";
    document.replace_paragraph_text("1A000040", text).unwrap();
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let adopted = document.paragraph("1A000040").unwrap();
    let saved = reopened.paragraph("1A000040").unwrap();
    assert_eq!(adopted.content, saved.content);
    assert_eq!(get_paragraph_text(adopted), text);
    let [ParagraphContent::Inline(InlineNode::Run(run))] = adopted.content.as_slice() else {
        panic!("expected a single run");
    };
    assert!(matches!(
        run.content.as_slice(),
        [RunContent::Text {
            preserve_space: None,
            ..
        }]
    ));
}

#[test]
fn r2_batch_budget_counts_both_typed_text_and_runs() {
    let source = package(PRIMARY);
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let mut batch = append_request(&document);
    let EditOperation::InsertText { text, runs, .. } = &mut batch.steps[0].operation else {
        unreachable!();
    };
    *text = "😀".repeat(1 << 19);
    *runs = Some(vec![TextRun {
        text: "a".to_owned(),
        marks: None,
    }]);
    let validation = document.validate_edits(&batch).unwrap().unwrap_err();
    assert_eq!(validation.version, version);
    assert_eq!(validation.failure.code, EditFailureCode::LimitExceeded);
    assert_eq!(
        document.apply_edits(&batch).unwrap().unwrap_err(),
        validation
    );
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn r2_intermediate_vector_preserves_the_checkpoint_base() {
    let doc = EditingDoc::new(1);
    doc.create_story("body", "Alpha", "Normal", "left").unwrap();
    let vector = doc.encode_state_vector_v1();
    let base = checkpoint_base(&doc);
    doc.replace_range(
        &EditCtx::local(REVIEWER, DATE),
        StoryRange::new("body", 5, 5),
        "!",
    )
    .unwrap();
    assert_ne!(doc.encode_state_vector_v1(), vector);
    let checkpoint = doc.checkpoint(&base).unwrap();

    let restored = EditingDoc::new(1);
    restored
        .create_story("body", "Alpha", "Normal", "left")
        .unwrap();
    restored.restore_checkpoint(&checkpoint).unwrap();
    assert_eq!(restored.paragraphs("body").unwrap()[0].text, "Alpha!");
}

#[test]
fn r2_delete_only_checkpoint_preserves_the_base() {
    let doc = EditingDoc::new(1);
    doc.create_story("body", "Alpha", "Normal", "left").unwrap();
    let vector = doc.encode_state_vector_v1();
    let base = checkpoint_base(&doc);
    doc.replace_range(
        &EditCtx::local(REVIEWER, DATE),
        StoryRange::new("body", 4, 5),
        "",
    )
    .unwrap();
    assert_eq!(doc.encode_state_vector_v1(), vector);
    let checkpoint = doc.checkpoint(&base).unwrap();
    assert!(doc.restore_checkpoint(&checkpoint).is_err());

    let restored = EditingDoc::new(1);
    restored
        .create_story("body", "Alpha", "Normal", "left")
        .unwrap();
    restored.restore_checkpoint(&checkpoint).unwrap();
    assert_eq!(restored.paragraphs("body").unwrap()[0].text, "Alph");
}

#[test]
fn r3_batch_reports_idless_paragraph_key() {
    let source = package("<w:p><w:r><w:t>Alpha</w:t></w:r></w:p>");
    let mut document = Document::open(&source).unwrap();
    assert_eq!(document.paragraphs()[0].para_id, None);
    let version = document.version();
    let batch = json!({
        "expectVersion": version.as_str(),
        "steps": [{
            "op": "replaceText",
            "target": {
                "kind": "search", "text": "Alpha", "view": "accepted",
                "within": { "kind": "story", "story": "body" },
            },
            "text": "Alpha",
        }],
    });
    let batch = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
    let validation = document.validate_edits(&batch).unwrap().unwrap();
    assert!(!validation.would_apply);
    let EditTarget::Range(preview) = &validation.previews[0].target else {
        panic!("expected a range preview: {validation:?}");
    };
    let application = document.apply_edits(&batch).unwrap().unwrap();
    assert!(!application.applied);
    assert_eq!(application.version, version);
    let receipt = application.receipts[0].range.as_ref().unwrap();
    assert_eq!(preview, receipt);
    assert_eq!(receipt.start.para_id, "body:p0");
    assert_eq!(receipt.end.para_id, "body:p0");
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn r2_batch_targets_use_inserted_model_paragraph_ids() {
    let mut document = Document::open(&package(PRIMARY)).unwrap();
    let batch = insert_paragraph_request(&document);
    let inserted = document.apply_edits(&batch).unwrap().unwrap();
    let id = document.paragraphs()[1].para_id.clone().unwrap();

    let batch = request(&document, "insertText", &id, "!");
    let validation = document.validate_edits(&batch).unwrap().unwrap();
    let EditTarget::Range(preview) = &validation.previews[0].target else {
        panic!("expected a range preview: {validation:?}");
    };
    assert_eq!(preview.start.para_id, id);
    assert_eq!(preview.end.para_id, id);
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    for range in [
        inserted.receipts[0].range.as_ref().unwrap(),
        applied.receipts[0].range.as_ref().unwrap(),
    ] {
        assert_eq!(range.start.para_id, id);
        assert_eq!(range.end.para_id, id);
    }
    assert_eq!(inserted.receipts[0].new_paragraphs[0].para_id, id);

    let invalid_range = json!({
        "kind": "range", "story": "body", "view": "accepted",
        "start": { "paraId": id, "offset": 100 },
        "end": { "paraId": id, "offset": 100 },
    });
    let batch = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{ "op": "replaceText", "target": invalid_range, "text": "X" }],
    });
    let batch = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
    let refusal = document.validate_edits(&batch).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
    assert_eq!(document.apply_edits(&batch).unwrap().unwrap_err(), refusal);
    assert_eq!(
        serde_json::to_value(refusal.failure.target).unwrap(),
        invalid_range
    );

    let saved = document.save().unwrap();
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph(&id).unwrap()),
        "Bravo!"
    );

    let batch = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "deleteParagraphs", "story": "body", "firstParaId": id, "lastParaId": id,
        }],
    });
    let batch = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
    let deleted = document.apply_edits(&batch).unwrap().unwrap();
    assert_eq!(deleted.receipts[0].removed_paragraphs[0].para_id, id);
    assert!(document.paragraph(&id).is_none());
}

#[test]
fn r2_pinned_raised_relationship_attribute_limit() {
    let limit = ParseLimits::default().max_attributes_per_element;
    let attributes: String = (0..limit).map(|index| format!(r#" a{index}="""#)).collect();
    let source = with_part(&package(PRIMARY), "_rels/.rels", |xml| {
        xml.replacen(
            "<Relationships ",
            &format!("<Relationships{attributes} "),
            1,
        )
    });
    let limits = ParseLimits {
        max_attributes_per_element: limit + 1,
        ..ParseLimits::default()
    };
    let mut direct = Document::open_with_limits(&source, &limits).unwrap();
    direct
        .replace_paragraph_text("1A000001", "Changed")
        .unwrap();
    assert!(matches!(
        direct.save(),
        Err(Error::Parse(docx_parse::ParseError::ResourceLimit {
            kind: "attributesPerElement",
            part,
        })) if part == "_rels/.rels"
    ));

    let mut session = Document::open_with_limits(&source, &limits).unwrap();
    let batch = append_request(&session);
    assert!(matches!(
        session.validate_edits(&batch),
        Err(Error::SessionSave(_))
    ));
    assert!(matches!(
        session.apply_edits(&batch),
        Err(Error::SessionSave(_))
    ));
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn r2_pinned_save_can_exceed_the_open_paragraph_limit() {
    let source = with_part(&package(PRIMARY), "word/header1.xml", |_| {
        r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
            .to_owned()
    });
    let limits = ParseLimits {
        max_paragraphs: 1,
        ..ParseLimits::default()
    };
    let mut direct = Document::open_with_limits(&source, &limits).unwrap();
    let mut added = direct.paragraph("1A000001").unwrap().clone();
    added.para_id = Some("1A000002".to_owned());
    added.source_ordinal = None;
    direct
        .model_mut()
        .body
        .content
        .push(BlockContent::Paragraph(Arc::new(added)));

    let mut session = Document::open_with_limits(&source, &limits).unwrap();
    let batch = insert_paragraph_request(&session);
    assert!(session.apply_edits(&batch).unwrap().unwrap().applied);
    for document in [&direct, &session] {
        let saved = document.save().unwrap();
        assert_eq!(Document::open(&saved).unwrap().paragraphs().len(), 2);
        assert!(matches!(
            Document::open_with_limits(&saved, &limits),
            Err(Error::Parse(docx_parse::ParseError::ResourceLimit {
                kind: "paragraphs",
                ..
            }))
        ));
    }
}
