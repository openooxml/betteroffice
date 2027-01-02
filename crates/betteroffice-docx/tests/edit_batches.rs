use std::collections::{BTreeMap, BTreeSet};

use betteroffice_docx::{
    BlockContent, ChangeTarget, Document, EditCtx, EditFailureCode, EditRequest, Error,
    ParseLimits, SessionSaveError, StoryRange, Unsupported, get_paragraph_text,
};
use ooxml_fidelity::{element_census, losses};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15""#
);
const UNTOUCHED: &str = r#"<w:p w14:paraId="1A000004" w14:textId="2B000004"><w:r><w:t>Delta untouched</w:t></w:r></w:p>"#;
const TRACKED: &str = r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#;
const CELL: &str = r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000040"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
const HEADER: &str = r#"<w:p w14:paraId="1A000009"><w:r><w:t>Header text</w:t></w:r></w:p>"#;
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";

fn body() -> String {
    [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:r><w:rPr><w:b/></w:rPr><w:t>Alpha bold</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#,
        CELL,
        UNTOUCHED,
        TRACKED,
    ]
    .concat()
}

fn package() -> Vec<u8> {
    package_with(&body())
}

fn package_with(body: &str) -> Vec<u8> {
    package_with_styles(body, None)
}

fn package_with_styles(body: &str, styles: Option<&str>) -> Vec<u8> {
    let (styles_type, styles_relationship) = if styles.is_some() {
        (
            r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>"#,
            r#"<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
        )
    } else {
        ("", "")
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>{styles_type}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>{styles_relationship}</Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{HEADER}</w:hdr>"#),
        ),
    ];
    if let Some(styles) = styles {
        parts.push((
            "word/styles.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}>{styles}</w:styles>"#),
        ));
    }
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn request(document: &Document, steps: Value) -> EditRequest {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn insert_text(para_id: &str, text: &str) -> Value {
    json!({
        "op": "insertText",
        "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
        "at": "end",
        "text": text,
    })
}

fn suggested_replace(para_id: &str, text: &str) -> Value {
    json!({
        "op": "replaceText",
        "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
        "text": text,
        "suggest": { "author": REVIEWER, "date": DATE },
    })
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove("word/document.xml").unwrap()).unwrap()
}

fn revision_ids(xml: &str) -> Vec<(&'static str, u32)> {
    let mut ids = Vec::new();
    for tag in ["<w:ins ", "<w:del "] {
        for (start, _) in xml.match_indices(tag) {
            let element = &xml[start..start + xml[start..].find('>').unwrap()];
            let id = element.split(r#"w:id=""#).nth(1).unwrap();
            ids.push((tag, id[..id.find('"').unwrap()].parse().unwrap()));
        }
    }
    ids
}

/// Asserts that only the body part changed, that the census lost nothing but `resolved`, and
/// that no two revisions of one kind share an id.
fn assert_save_losing(source: &[u8], saved: &[u8], resolved: &[&str]) {
    let (before, after) = (parts(source), parts(saved));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    let lost: Vec<_> = losses(&census(&before), &census(&after))
        .into_iter()
        .filter(|loss| !resolved.contains(&loss.local.as_str()))
        .collect();
    assert_eq!(lost, vec![]);
    let ids = revision_ids(&document_xml(saved));
    let unique: BTreeSet<_> = ids.iter().collect();
    assert_eq!(unique.len(), ids.len(), "{ids:?}");
}

fn assert_paragraph_survives_reopen(document: &Document, saved: &[u8], label: &str) {
    let reopened = Document::open(saved).unwrap();
    assert_eq!(
        reopened
            .paragraph("1A000070")
            .map(|paragraph| &paragraph.content),
        document
            .paragraph("1A000070")
            .map(|paragraph| &paragraph.content),
        "{label}"
    );
}

fn texts(document: &Document) -> Vec<String> {
    document
        .paragraphs()
        .into_iter()
        .map(get_paragraph_text)
        .collect()
}

#[test]
fn a_batch_keeps_an_untouched_paragraph_with_a_missing_comment() {
    let untouched = UNTOUCHED.replace(
        "<w:r><w:t>Delta untouched</w:t></w:r>",
        r#"<w:commentRangeStart w:id="07"/><w:r><w:t>Delta untouched</w:t></w:r><w:commentRangeEnd w:id="07"/><w:r><w:commentReference w:id="07"/></w:r>"#,
    );
    let source = package_with(&body().replace(UNTOUCHED, &untouched));
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([insert_text("1A000005", " typed")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("typed"), "{xml}");
    assert!(xml.contains(&untouched), "{xml}");
}

#[test]
fn a_batch_built_against_an_older_version_is_refused() {
    let mut document = Document::open(&package()).unwrap();
    let stale = request(&document, json!([insert_text("1A000005", " second")]));
    let first = request(&document, json!([insert_text("1A000005", " first")]));
    let applied = document.apply_edits(&first).unwrap().unwrap();
    assert!(applied.applied);
    assert_eq!(applied.base_version, stale.expect_version);
    assert_eq!(applied.version, document.version());
    let saved = document.save().unwrap();

    let refusal = document.apply_edits(&stale).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(refusal.version, document.version());
    let refusal = document.validate_edits(&stale).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(document.save().unwrap(), saved);
}

#[test]
fn every_edit_changes_the_version() {
    let mut document = Document::open(&package()).unwrap();
    let opened = document.version();
    assert_eq!(document.version(), opened);
    assert_ne!(Document::open(&package()).unwrap().version(), opened);
    document
        .replace_paragraph_text("1A000005", "Epsilon edited")
        .unwrap();
    let replaced = document.version();
    assert_ne!(replaced, opened);
    document.model_mut();
    assert_ne!(document.version(), replaced);
}

#[test]
fn validating_changes_nothing() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let batch = request(&document, json!([insert_text("1A000005", " typed")]));
    let validation = document.validate_edits(&batch).unwrap().unwrap();
    assert!(validation.would_apply);
    assert_eq!(validation.base_version, version);
    assert_eq!(validation.previews.len(), 1);
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);

    let missing = request(&document, json!([insert_text("0F0F0F0F", " typed")]));
    let refusal = document.validate_edits(&missing).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::MissingTarget);
    assert_eq!(refusal.failure.step_index, Some(0));

    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_ne!(document.version(), version);
}

#[test]
fn edit_batches_refuse_live_bookmarks_before_adoption() {
    let start = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
    let end = r#"<w:bookmarkEnd w:id="9"/>"#;
    let run = r#"<w:r w:rsidR="00001234"><w:t>Beta</w:t></w:r>"#;
    for content in [format!("{start}{run}{end}"), format!("{start}{end}{run}")] {
        let source = package_with(&format!(r#"<w:p w14:paraId="1A000070">{content}</w:p>"#));
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        let mut prepend = insert_text("1A000070", "X");
        prepend["at"] = json!("start");
        let delete = json!({
            "op": "deleteText",
            "target": {"kind": "paragraph", "story": "body", "paraId": "1A000070"}
        });
        for step in [prepend, delete] {
            let batch = request(&document, json!([step]));
            for result in [
                document.validate_edits(&batch).map(|_| ()),
                document.apply_edits(&batch).map(|_| ()),
            ] {
                assert!(
                    matches!(
                        &result,
                        Err(Error::SessionSave(SessionSaveError::Unsupported(
                            Unsupported::Paragraph {
                                family: docx_edit::projection::ProjectionFamily::Markers,
                                kind,
                                paragraph: 0,
                            }
                        ))) if kind == "bookmarks"
                    ),
                    "{result:?}"
                );
            }
            assert_eq!(document.version(), version);
            assert_eq!(document.save().unwrap(), source);
        }
    }
}

#[test]
fn an_applied_batch_saves_and_reopens_with_untouched_parts_kept() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let batch = request(
        &document,
        json!([
            insert_text("1A000005", " typed"),
            {
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000005" },
                "at": "end",
                "paragraphs": [{ "text": "Inserted paragraph" }],
            },
        ]),
    );
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    assert_eq!(applied.changed_stories, ["body"]);
    assert_eq!(applied.receipts[1].new_paragraphs.len(), 1);
    let report = document.save_report().unwrap();
    assert!(!report.whole_model_write);
    assert!(report.structure_dropped.is_none());

    let xml = document_xml(&report.bytes);
    assert!(xml.contains(UNTOUCHED), "{xml}");
    assert!(xml.contains(TRACKED), "{xml}");
    assert!(xml.contains("Epsilon plain typed"), "{xml}");
    assert_save_losing(&source, &report.bytes, &[]);
    let reopened = Document::open(&report.bytes).unwrap();
    assert_eq!(texts(&reopened), texts(&document));
    assert!(texts(&document).contains(&"Inserted paragraph".to_owned()));

    let inserted = &applied.receipts[1].new_paragraphs[0].para_id;
    let follow_up = request(&document, json!([insert_text(inserted, " again")]));
    document.apply_edits(&follow_up).unwrap().unwrap();
    assert!(document_xml(&document.save().unwrap()).contains("Inserted paragraph again"));
}

#[test]
fn a_suggested_batch_saves_attributed_insertions_and_deletions() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([suggested_replace("1A000005", "Omega")]));
    let validation = document.validate_edits(&batch).unwrap().unwrap();
    assert!(validation.previews[0].would_create_revisions);
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    assert_eq!(applied.receipts[0].revision_ids.len(), 1);
    let saved = document.save().unwrap();

    let xml = document_xml(&saved);
    assert!(xml.contains(&format!(
        r#"<w:del w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText>Epsilon plain</w:delText></w:r></w:del><w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t>Omega</w:t></w:r></w:ins>"#
    )), "{xml}");
    assert!(xml.contains(TRACKED), "{xml}");
    assert_save_losing(&source, &saved, &[]);
    assert_eq!(document_xml(&document.save().unwrap()), xml);
}

#[test]
fn a_suggesting_context_replaces_paragraph_text_as_tracked_changes() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let receipt = document
        .replace_paragraph_text_with("1A000005", "Omega", 1, &context)
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let saved = document.save().unwrap();

    let xml = document_xml(&saved);
    assert!(
        xml.contains(r#"<w:delText>Epsilon plain</w:delText>"#),
        "{xml}"
    );
    assert!(xml.contains(&format!(
        r#"<w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t>Omega</w:t></w:r></w:ins>"#
    )), "{xml}");
    assert_save_losing(&source, &saved, &[]);

    document
        .replace_paragraph_text("1A000001", "Alpha direct")
        .unwrap();
    let xml = document_xml(&document.save().unwrap());
    assert!(
        xml.contains("<w:b/></w:rPr><w:t>Alpha direct</w:t>"),
        "{xml}"
    );
    assert!(xml.contains("<w:t>Omega</w:t>"), "{xml}");
    assert!(xml.contains(UNTOUCHED), "{xml}");
}

fn tracked_text(xml: &str) -> String {
    let paragraph = &xml[xml.find(r#"w14:paraId="1A000030""#).unwrap()..];
    let paragraph = &paragraph[..paragraph.find("</w:p>").unwrap()];
    paragraph
        .split("<w:t")
        .skip(1)
        .map(|run| &run[run.find('>').unwrap() + 1..run.find("</w:t>").unwrap()])
        .collect()
}

#[test]
fn accepts_and_rejects_source_revisions() {
    for (accept, id, tag, text_tag, marked, expected) in [
        (true, "11", "ins", "t", "added", "Zeta added tail"),
        (false, "11", "ins", "t", "added", "Zeta  tail"),
        (true, "12", "del", "delText", "removed", "Zeta  tail"),
        (
            false,
            "12",
            "del",
            "delText",
            "removed",
            "Zeta removed tail",
        ),
    ] {
        let source = package();
        let mut document = Document::open(&source).unwrap();
        let target = ChangeTarget::Revision(id.to_owned());
        let version = document.version();
        let result = if accept {
            document.accept_change(&target)
        } else {
            document.reject_change(&target)
        };
        assert!(
            matches!(
                result,
                Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
            ),
            "{accept} {id}: {result:?}"
        );
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);

        let revision = format!(
            r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:{tag} w:id="{id}" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:{text_tag}>{marked}</w:{text_tag}></w:r></w:{tag}><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#
        );
        let source = package_with(&body().replace(TRACKED, &revision));
        let mut document = Document::open(&source).unwrap();
        let receipt = if accept {
            document.accept_change(&target).unwrap()
        } else {
            document.reject_change(&target).unwrap()
        };
        assert_eq!(receipt.revision_ids, [id], "{accept} {id}");
        let saved = document.save().unwrap();

        let xml = document_xml(&saved);
        assert_eq!(tracked_text(&xml), expected, "{accept} {id}: {xml}");
        assert!(revision_ids(&xml).is_empty(), "{accept} {id}: {xml}");
        assert!(xml.contains(UNTOUCHED));
        assert_save_losing(&source, &saved, &["ins", "del", "r", "t", "delText"]);
    }
}

#[test]
fn pinned_empty_source_deletion_document_save() {
    let tracked = concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r>"#,
        r#"<w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
        r#"<w:del w:id="12" w:author="Source"/>"#,
        r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#,
    );
    let source = package_with(&body().replace(TRACKED, tracked));
    assert_eq!(
        revision_ids(&document_xml(&source)),
        [("<w:ins ", 11), ("<w:del ", 12)]
    );
    let mut document = Document::open(&source).unwrap();
    let receipt = document
        .accept_change(&ChangeTarget::Revision("11".to_owned()))
        .unwrap();
    assert_eq!(receipt.revision_ids, ["11"]);

    let saved = document.save().unwrap();
    let xml = document_xml(&saved);
    assert!(revision_ids(&xml).is_empty(), "{xml}");
    assert_eq!(tracked_text(&xml), "Zeta added tail");
    assert!(xml.contains(UNTOUCHED), "{xml}");
    assert_save_losing(&source, &saved, &["ins", "del", "r", "t"]);
}

#[test]
fn accepts_and_rejects_a_session_suggestion() {
    for accept in [true, false] {
        let source = package();
        let mut document = Document::open(&source).unwrap();
        let batch = request(&document, json!([suggested_replace("1A000005", "Omega")]));
        let applied = document.apply_edits(&batch).unwrap().unwrap();
        let target = ChangeTarget::Revision(applied.receipts[0].revision_ids[0].clone());
        let version = document.version();
        if accept {
            document.accept_change(&target).unwrap();
        } else {
            document.reject_change(&target).unwrap();
        }
        assert_ne!(document.version(), version);
        let saved = document.save().unwrap();

        let xml = document_xml(&saved);
        let expected = if accept {
            "<w:t>Omega</w:t>"
        } else {
            "<w:t>Epsilon plain</w:t>"
        };
        assert!(xml.contains(expected), "{accept}: {xml}");
        assert_eq!(
            revision_ids(&xml),
            [("<w:ins ", 11), ("<w:del ", 12)],
            "{accept}: {xml}"
        );
        assert!(xml.contains(TRACKED), "{accept}: {xml}");
        assert_save_losing(&source, &saved, &[]);
        let reopened = Document::open(&saved).unwrap();
        assert_eq!(texts(&reopened), texts(&document));
    }
}

#[test]
fn accepts_the_changes_in_a_range() {
    let mut document = Document::open(&package()).unwrap();
    let batch = request(&document, json!([suggested_replace("1A000001", "Omega")]));
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    let suggested = "Alpha bold".len() + "Omega".len();
    let receipt = document
        .accept_change(&ChangeTarget::Range(StoryRange::new(
            "body",
            0,
            suggested as u32,
        )))
        .unwrap();
    assert_eq!(receipt.revision_ids, applied.receipts[0].revision_ids);

    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("<w:b/></w:rPr><w:t>Omega</w:t>"), "{xml}");
    assert_eq!(
        revision_ids(&xml),
        [("<w:ins ", 11), ("<w:del ", 12)],
        "{xml}"
    );
}

#[test]
fn accepts_words_and_an_equation_in_a_range() {
    let by = r#"w:author="Ada" w:date="2026-01-01T00:00:00Z""#;
    let equation = format!(
        r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:ins w:id="42" {by}><m:t>x</m:t></w:ins></m:r></m:oMath>"#
    );
    let text = |words: &str| format!(r#"<w:r><w:t xml:space="preserve">{words}</w:t></w:r>"#);
    let line = |id: u32, content: &str| format!(r#"<w:p w14:paraId="1A00004{id}">{content}</w:p>"#);
    let words = format!(
        r#"{}<w:ins w:id="41" {by}>{}</w:ins>"#,
        text("One "),
        text("two")
    );
    let range = ChangeTarget::Range(StoryRange::new("body", 0, 17));
    let both = [text("See "), equation.clone(), text(" too")].concat();
    let mut document =
        Document::open(&package_with(&[line(1, &words), line(2, &both)].concat())).unwrap();
    let receipt = document.accept_change(&range).unwrap();
    assert_eq!(receipt.revision_ids.len(), 2, "{receipt:?}");
    let xml = document_xml(&document.save().unwrap());
    assert!(!xml.contains("<w:ins"), "{xml}");
    assert!(xml.contains("<m:r><m:t>x</m:t></m:r></m:oMath>"), "{xml}");
    assert!(xml.contains("See ") && xml.contains(" too"), "{xml}");

    let link = [
        text("See "),
        format!(r#"<w:hyperlink w:anchor="a">{equation}</w:hyperlink>"#),
        text(" too"),
    ]
    .concat();
    let mut document =
        Document::open(&package_with(&[line(1, &words), line(2, &link)].concat())).unwrap();
    let _ = document.accept_change(&range);
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("<m:t>x</m:t>"), "{xml}");
}

#[test]
fn a_batch_the_save_cannot_write_changes_nothing() {
    let source = package_with(&body().replace(TRACKED, ""));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let batch = request(
        &document,
        json!([{
            "op": "insertSectionBreakAfter",
            "target": { "story": "body", "paraId": "1A000001" },
            "kind": "nextPage",
        }]),
    );
    let refused = |result: &Result<(), Error>| {
        matches!(
            result,
            Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
        )
    };
    let validated = document.validate_edits(&batch).map(|_| ());
    assert!(refused(&validated), "{validated:?}");
    let applied = document.apply_edits(&batch).map(|_| ());
    assert!(refused(&applied), "{applied:?}");
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn a_batch_that_would_drop_what_unusual_xml_holds_changes_nothing() {
    let refused = |result: Result<(), Error>, case: &str| {
        assert!(
            matches!(
                &result,
                Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::WholePart {
                    part
                }))) if part == "word/document.xml"
            ),
            "{case}: {result:?}"
        );
    };
    let plain = r#"<w:p w14:paraId="1A000001"><w:r><w:t>Alpha</w:t></w:r></w:p>"#;
    for content in [
        "<!-- note --><w:r><w:t>Spot</w:t></w:r>",
        "<?note text?><w:r><w:t>Spot</w:t></w:r>",
        r#"<w:r><w:t>Spot</w:t><x:mark xmlns:x="urn:x">data</x:mark></w:r>"#,
    ] {
        let holder = format!(r#"<w:p w14:paraId="1A000002">{content}</w:p>"#);
        let source = package_with(&format!("{plain}{holder}{UNTOUCHED}"));
        for joined in [false, true] {
            let case = format!("{content}, joined: {joined}");
            let mut document = open_as(&source, joined);
            let version = document.version();
            let batch = request(
                &document,
                json!([{
                    "op": "deleteParagraphs",
                    "story": "body",
                    "firstParaId": "1A000002",
                    "lastParaId": "1A000002",
                }]),
            );
            refused(document.validate_edits(&batch).map(|_| ()), &case);
            refused(document.apply_edits(&batch).map(|_| ()), &case);
            assert_eq!(document.version(), version, "{case}");
            assert_eq!(document.save().unwrap(), source, "{case}");
        }
    }
    let holder = r#"<w:p w14:paraId="1A000002"><!-- note --><w:r><w:t>Spot</w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins></w:p>"#;
    let source = package_with(&format!("{plain}{holder}{UNTOUCHED}"));
    let target = ChangeTarget::Revision("11".to_owned());
    let mut document = Document::open(&source).unwrap();
    refused(document.accept_change(&target).map(|_| ()), "accept");
    refused(document.reject_change(&target).map(|_| ()), "reject");
    assert_eq!(document.save().unwrap(), source);
}

fn open_as(source: &[u8], joined: bool) -> Document {
    if joined {
        Document::open_collaborative(source, 42).unwrap()
    } else {
        Document::open(source).unwrap()
    }
}

#[test]
fn a_batch_keeps_what_unusual_xml_in_its_paragraph_holds() {
    let mark = r#"<x:mark xmlns:x="urn:x">data</x:mark>"#;
    for (content, typed, replaced) in [
        (
            "<!-- note --><w:r><w:t>Spot</w:t></w:r>",
            "<!-- note --><w:r><w:t>SpotQ</w:t></w:r>",
            "<!-- note --><w:r><w:t>New</w:t></w:r>",
        ),
        (
            "<w:r><w:t>Sp<?note text?>ot</w:t></w:r>",
            "<w:r><w:t>Sp<?note text?>otQ</w:t></w:r>",
            "<w:r><w:t>New<?note text?></w:t></w:r>",
        ),
        (
            "<w:r><w:t>Spot</w:t></w:r><w:r><w:t><![CDATA[data]]></w:t></w:r>",
            "<w:r><w:t>Spot</w:t></w:r><w:r><w:t>dataQ</w:t></w:r>",
            "<w:r><w:t>New</w:t></w:r>",
        ),
        (
            &format!("<w:r><w:t>Spot</w:t>{mark}</w:r>"),
            &format!("<w:r><w:t>SpotQ</w:t>{mark}</w:r>"),
            &format!("<w:r><w:t>New</w:t>{mark}</w:r>"),
        ),
    ] {
        let source = package_with(&format!(
            r#"<w:p w14:paraId="1A000002">{content}</w:p>{UNTOUCHED}"#
        ));
        for joined in [false, true] {
            for (step, expected) in [
                (insert_text("1A000002", "Q"), typed),
                (
                    json!({
                        "op": "replaceText",
                        "target": { "kind": "paragraph", "story": "body", "paraId": "1A000002" },
                        "text": "New",
                    }),
                    replaced,
                ),
            ] {
                let mut document = open_as(&source, joined);
                let batch = request(&document, json!([step]));
                assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
                assert_eq!(
                    document_xml(&document.save().unwrap()),
                    document_xml(&source).replace(content, expected),
                    "joined: {joined}"
                );
            }
        }
    }
}

#[test]
fn a_batch_edits_a_paragraph_whose_unusual_xml_holds_nothing() {
    for holder in [
        r#"<w:p w14:paraId="1A000002" kind="a"><w:r><w:t>Spot</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000002"><w:r><w:t> Spot</w:t></w:r></w:p>"#,
    ] {
        let source = package_with(&format!("{holder}{UNTOUCHED}"));
        let mut document = Document::open(&source).unwrap();
        let batch = request(&document, json!([insert_text("1A000002", "Q")]));
        assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
        let xml = document_xml(&document.save().unwrap());
        assert!(xml.contains("SpotQ") && xml.contains(UNTOUCHED), "{xml}");
    }
}

#[test]
fn a_page_break_batch_returns_the_save_error_without_changing_the_document() {
    let source = package_with(concat!(
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000002"><w:r><w:t>Last</w:t></w:r></w:p>"#,
    ));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let batch = request(
        &document,
        json!([{
            "op": "insertPageBreakAfter",
            "target": { "story": "body", "paraId": "1A000001" },
        }]),
    );
    let refused = |result: Result<(), Error>| {
        assert!(
            matches!(
                &result,
                Err(Error::SessionSave(SessionSaveError::Unsupported(Unsupported::Paragraph {
                    kind, paragraph: 1, ..
                }))) if kind == "pageBreak"
            ),
            "{result:?}"
        );
    };
    refused(document.validate_edits(&batch).map(|_| ()));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);

    refused(document.apply_edits(&batch).map(|_| ()));
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn session_edits_are_refused_once_the_model_changed() {
    let mut document = Document::open(&package()).unwrap();
    document.model_mut();
    let batch = request(&document, json!([insert_text("1A000005", " typed")]));
    assert!(matches!(
        document.apply_edits(&batch),
        Err(Error::SessionConflict)
    ));
    assert!(matches!(
        document.accept_change(&ChangeTarget::Revision("11".to_owned())),
        Err(Error::SessionConflict)
    ));
}

#[test]
fn a_model_change_after_session_edits_saves_what_the_model_holds() {
    let mut document = Document::open(&package()).unwrap();
    let batch = request(&document, json!([suggested_replace("1A000005", "Omega")]));
    document.apply_edits(&batch).unwrap().unwrap();
    let session_xml = document_xml(&document.save().unwrap());
    document.model_mut();
    let report = document.save_report().unwrap();
    assert!(report.whole_model_write);
    let xml = document_xml(&report.bytes);
    assert!(xml.contains(r#"w:author="Reviewer""#), "{xml}");
    assert_eq!(revision_ids(&xml), revision_ids(&session_xml));
}

const MARK: &str = r#"<w:pPr><w:rPr><w:i/><w:rPrChange w:id="6" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr></w:pPr>"#;

fn marked_paragraph() -> String {
    format!(r#"<w:p w14:paraId="1A000070">{MARK}<w:r><w:t>Zeta</w:t></w:r></w:p>"#)
}

fn text_box(mark: &str) -> String {
    let text_box = r#"<w:p w14:paraId="1A000060"><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p w14:paraId="1A000050"><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#;
    text_box.replace("<w:r><w:t>Boxed", &format!("{mark}<w:r><w:t>Boxed"))
}

fn other_text_box(mark: &str) -> String {
    text_box(mark)
        .replace(r#"id="31""#, r#"id="32""#)
        .replace("1A000050", "1A000051")
        .replace("1A000060", "1A000061")
}

fn text_box_package(mark: &str, outside: &str) -> Vec<u8> {
    let text_box = text_box(mark);
    {
        let mut parts = parts(&package_with(&format!("{}{outside}{text_box}", body())));
        let xml = String::from_utf8(parts.remove("word/document.xml").unwrap()).unwrap();
        let xml = xml.replacen(
            "<w:document ",
            r#"<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
            1,
        );
        parts.insert("word/document.xml".to_owned(), xml.into_bytes());
        ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
    }
}

#[test]
fn text_box_replacement_refuses_tracked_mark_formatting_before_mutation() {
    let outside = marked_paragraph();
    let other = other_text_box(MARK);
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="41"/></w:sdtPr><w:sdtContent>{outside}</w:sdtContent></w:sdt>"#
    );
    for source in [
        text_box_package(MARK, ""),
        text_box_package("", &outside),
        text_box_package("", &other),
        text_box_package("", &control),
        text_box_package(
            "",
            &format!("<w:tbl><w:tr><w:tc>{outside}</w:tc></w:tr></w:tbl>"),
        ),
    ] {
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        let result = document.replace_paragraph_text("1A000050", "Edited");
        assert!(document_xml(&document.save().unwrap()).contains("w:rPrChange"));
        assert!(matches!(result, Err(Error::UnsupportedParagraphEdit(_))));
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);

        document.replace_paragraph_text_at(1, "Other").unwrap();
        let before = document.save().unwrap();
        let version = document.version();
        let result = document.replace_paragraph_text("1A000050", "Boxed");
        assert!(matches!(result, Err(Error::UnsupportedParagraphEdit(_))));
        assert_eq!(document.version(), version);
        let after = document.save().unwrap();
        assert_eq!(after, before);
        assert_eq!(document_xml(&after).matches("<w:rPrChange").count(), 1);
    }
}

#[test]
fn text_box_replacement_keeps_tracked_marks_in_replayed_drawings() {
    let other = other_text_box(MARK);
    let bookmarked = other.replace(
        "<w:r><w:t>Boxed</w:t></w:r>",
        r#"<w:bookmarkStart w:id="7" w:name="mark"/><w:r><w:t>Boxed</w:t></w:r><w:bookmarkEnd w:id="7"/>"#,
    );
    let grouped = other
        .replace("wordprocessingShape", "wordprocessingGroup")
        .replace(
            "<wps:wsp>",
            r#"<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:cNvGrpSpPr/><wpg:grpSpPr/><wps:wsp><wps:cNvPr id="33" name="Child"/>"#,
        )
        .replace("</wps:wsp>", "</wps:wsp></wpg:wgp>");
    let pict = format!(
        r#"<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="Inner" style="width:72pt;height:36pt"><v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox></v:shape></w:pict>"#,
        marked_paragraph()
    );
    let nested = other_text_box("").replace("<w:t>Boxed</w:t>", &pict);
    for (name, outside) in [
        ("bookmark", bookmarked),
        ("group", grouped),
        ("VML", nested),
    ] {
        let mut document = Document::open(&text_box_package("", &outside)).unwrap();
        document
            .replace_paragraph_text("1A000050", "Edited")
            .unwrap_or_else(|error| panic!("{name}: {error}"));
        let xml = document_xml(&document.save().unwrap());
        assert!(xml.contains("<w:t>Edited</w:t>"), "{name}");
        assert!(xml.contains("<w:rPrChange"), "{name}");
    }
}

#[test]
fn text_box_replacement_with_mark_repeated_in_fallback_keeps_the_choice_mark() {
    let other = other_text_box(MARK);
    let grouped = other
        .replace("wordprocessingShape", "wordprocessingGroup")
        .replace(
            "<wps:wsp>",
            r#"<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:cNvGrpSpPr/><wpg:grpSpPr/><wps:wsp><wps:cNvPr id="33" name="Child"/>"#,
        )
        .replace("</wps:wsp>", "</wps:wsp></wpg:wgp>");
    let fallback = format!(
        r#"<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="Inner" style="width:72pt;height:36pt"><v:textbox><w:txbxContent><w:p w14:paraId="1A000051">{MARK}<w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"#
    );
    let alternate = grouped
        .replace(
            "<w:drawing>",
            r#"<mc:AlternateContent xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><mc:Choice Requires="wpg"><w:drawing>"#,
        )
        .replace(
            "</w:drawing>",
            &format!("</w:drawing></mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"),
        );
    let source = text_box_package("", &alternate);

    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let saved = document.save().unwrap();
    let xml = document_xml(&saved);
    assert!(xml.contains("<w:t>Edited</w:t>"), "{xml}");
    assert!(
        xml.split("<mc:Fallback>")
            .next()
            .unwrap()
            .contains("<w:rPrChange"),
        "{xml}"
    );
    assert!(xml.matches("<w:rPrChange").count() >= 1, "{xml}");

    let mut document = Document::open(&source).unwrap();
    let result = document.replace_paragraph_text("1A000051", "Changed");
    assert!(matches!(result, Err(Error::UnsupportedParagraphEdit(_))));
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn known_limit_a_second_text_box_edit_after_an_accepted_one_drops_the_tracked_mark() {
    let source = text_box_package("", &marked_paragraph());
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000050", "Boxed")
        .unwrap();
    assert_eq!(document.save().unwrap(), source);
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("<w:t>Edited</w:t>"), "{xml}");
    assert_eq!(xml.matches("<w:rPrChange").count(), 0, "{xml}");
}

#[test]
fn a_suggesting_edit_of_a_text_box_paragraph_is_refused() {
    let source = text_box_package("", "");
    let mut document = Document::open(&source).unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    assert!(matches!(
        document.replace_paragraph_text_with("1A000050", "Edited", 1, &context),
        Err(Error::SuggestingEditUnsupported)
    ));
    assert_eq!(document.save().unwrap(), source);
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    assert!(document_xml(&document.save().unwrap()).contains("<w:t>Edited</w:t>"));
}

#[test]
fn a_batch_keeps_earlier_direct_edits() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000001", "Alpha direct")
        .unwrap();
    let batch = request(&document, json!([suggested_replace("1A000005", "Omega")]));
    document.apply_edits(&batch).unwrap().unwrap();
    let saved = document.save().unwrap();

    let xml = document_xml(&saved);
    assert!(
        xml.contains("<w:b/></w:rPr><w:t>Alpha direct</w:t>"),
        "{xml}"
    );
    assert!(xml.contains("<w:t>Omega</w:t>"), "{xml}");
    assert_save_losing(&source, &saved, &[]);
    assert_eq!(texts(&Document::open(&saved).unwrap()), texts(&document));
}

fn insert_paragraph(document: &mut Document, text: &str) -> String {
    let batch = request(
        document,
        json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000005" },
            "at": "end",
            "paragraphs": [{ "text": text }],
        }]),
    );
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    applied.receipts[0].new_paragraphs[0].para_id.clone()
}

#[test]
fn replaces_the_text_of_a_paragraph_a_batch_inserted() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let key = insert_paragraph(&mut document, "Inserted paragraph");
    document.replace_paragraph_text(&key, "By key").unwrap();
    assert_eq!(texts(&document)[2], "By key");

    let word_id = document.paragraphs()[2].para_id.clone().unwrap();
    document.replace_paragraph_text(&word_id, "By id").unwrap();
    assert_eq!(texts(&document)[2], "By id");
    document.replace_paragraph_text_at(2, "By index").unwrap();
    let saved = document.save().unwrap();

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(texts(&reopened), texts(&document));
    assert_eq!(texts(&reopened)[2], "By index");
    assert_eq!(
        revision_ids(&document_xml(&saved)),
        [("<w:ins ", 11), ("<w:del ", 12)]
    );
    assert_save_losing(&source, &saved, &[]);
}

#[test]
fn suggests_replacing_the_text_of_a_paragraph_a_batch_inserted() {
    let source = package();
    for by_index in [false, true] {
        let mut document = Document::open(&source).unwrap();
        let key = insert_paragraph(&mut document, "Inserted paragraph");
        let context = EditCtx::local(REVIEWER, DATE).suggesting();
        let receipt = if by_index {
            document.replace_paragraph_text_at_with(2, "Omega", 1, &context)
        } else {
            document.replace_paragraph_text_with(&key, "Omega", 1, &context)
        }
        .unwrap();
        assert_eq!(receipt.revision_ids.len(), 1, "{by_index}");
        let saved = document.save().unwrap();

        let xml = document_xml(&saved);
        assert!(xml.contains(&format!(
            r#"<w:del w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText>Inserted paragraph</w:delText></w:r></w:del><w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t>Omega</w:t></w:r></w:ins>"#
        )), "{by_index}: {xml}");
        assert_save_losing(&source, &saved, &[]);
        let reopened = Document::open(&saved).unwrap();
        assert_eq!(texts(&reopened), texts(&document), "{by_index}");
    }
}

#[test]
fn many_small_batches_continue_one_session() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let (mut typed, mut keys) = (String::from("Epsilon plain"), BTreeSet::new());
    for index in 0..200 {
        let step = if index % 10 == 0 {
            json!({
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000001" },
                "at": "end",
                "paragraphs": [{ "text": format!("Inserted {index}") }],
            })
        } else {
            typed.push_str(&format!(" {index}"));
            insert_text("1A000005", &format!(" {index}"))
        };
        let batch = request(&document, json!([step]));
        let applied = document.apply_edits(&batch).unwrap().unwrap();
        keys.extend(
            applied.receipts[0]
                .new_paragraphs
                .iter()
                .map(|p| p.para_id.clone()),
        );
    }
    assert_eq!(keys.len(), 20);
    let first = keys.first().unwrap().clone();
    let batch = request(&document, json!([suggested_replace(&first, "Omega")]));
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    assert_eq!(applied.receipts[0].revision_ids.len(), 1);
    let saved = document.save().unwrap();

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(texts(&reopened), texts(&document));
    assert!(texts(&reopened).contains(&typed));
    assert!(document_xml(&saved).contains("<w:t>Omega</w:t>"));
    assert_save_losing(&source, &saved, &[]);
}

fn resolve(document: &mut Document, accept: bool) -> betteroffice_docx::Receipt {
    let target = ChangeTarget::Range(StoryRange::new("body", 0, "Alpha bold".len() as u32));
    if accept {
        document.accept_change(&target).unwrap()
    } else {
        document.reject_change(&target).unwrap()
    }
}

#[test]
fn resolving_a_range_without_tracked_changes_changes_nothing() {
    let source = package();
    for accept in [true, false] {
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        assert!(resolve(&mut document, accept).revision_ids.is_empty());
        assert_eq!(document.version(), version, "{accept}");
        assert_eq!(document.save().unwrap(), source, "{accept}");
    }
}

#[test]
fn text_typed_into_an_empty_paragraph_saves_without_the_formatting_it_inherits() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;
    let styled = r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/><w:rPr><w:i/></w:rPr></w:style>"#;
    let cell = |paragraph: &str| {
        CELL.replace(
            r#"<w:p w14:paraId="1A000040"><w:r><w:t>Cell text</w:t></w:r></w:p>"#,
            paragraph,
        )
    };
    let answer_style = r#"<w:pPr><w:pStyle w:val="Answer"/></w:pPr>"#;
    let strong = r#"<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#;
    let slanted = r#"<w:style w:type="paragraph" w:styleId="Slanted"><w:name w:val="Slanted"/><w:rPr><w:i/><w:iCs/></w:rPr></w:style>"#;
    let mut failures = Vec::new();
    for (label, styles, mark) in [
        ("no styles part", None, ""),
        ("document defaults", Some(defaults.to_owned()), ""),
        (
            "paragraph style",
            Some(format!("{defaults}{styled}")),
            answer_style,
        ),
        (
            "paragraph style bold with its complex-script twin",
            Some(format!("{defaults}{strong}")),
            r#"<w:pPr><w:pStyle w:val="Strong"/></w:pPr>"#,
        ),
        (
            "paragraph style italic with its complex-script twin",
            Some(format!("{defaults}{slanted}")),
            r#"<w:pPr><w:pStyle w:val="Slanted"/></w:pPr>"#,
        ),
    ] {
        for in_cell in [false, true] {
            let empty = format!(r#"<w:p w14:paraId="1A000070">{mark}</w:p>"#);
            let typed =
                format!(r#"<w:p w14:paraId="1A000070">{mark}<w:r><w:t>Answer</w:t></w:r></w:p>"#);
            let wrap = |paragraph: &str| {
                if in_cell {
                    cell(paragraph)
                } else {
                    paragraph.to_owned()
                }
            };
            let source =
                package_with_styles(&[UNTOUCHED, &wrap(&empty)].concat(), styles.as_deref());
            let mut document = Document::open(&source).unwrap();
            let story = if in_cell { "body:t0:r0c0" } else { "body" };
            let batch = request(
                &document,
                json!([{
                    "op": "insertText",
                    "target": { "kind": "paragraph", "story": story, "paraId": "1A000070" },
                    "at": "end",
                    "text": "Answer",
                }]),
            );
            let case = format!("{label}, in a cell: {in_cell}");
            match document.apply_edits(&batch) {
                Ok(Ok(_)) => {}
                other => {
                    failures.push(format!("{case}: {other:?}"));
                    continue;
                }
            }
            let report = document.save_report().unwrap();
            if report.whole_model_write {
                failures.push(format!("{case}: whole-model write"));
                continue;
            }
            let expected = document_xml(&source).replace(&wrap(&empty), &wrap(&typed));
            if document_xml(&report.bytes) != expected {
                failures.push(format!("{case}: {}", document_xml(&report.bytes)));
                continue;
            }
            assert_paragraph_survives_reopen(&document, &report.bytes, &case);
            assert_save_losing(&source, &report.bytes, &[]);
        }
    }
    assert_eq!(failures, Vec::<String>::new());
}

#[test]
fn text_typed_into_an_empty_paragraph_can_turn_off_inherited_complex_script_formatting() {
    fn rpr(flags: &str) -> String {
        if flags.is_empty() {
            String::new()
        } else {
            format!("<w:rPr>{flags}</w:rPr>")
        }
    }

    let bold = "<w:b/><w:bCs/>";
    let italic = "<w:i/><w:iCs/>";
    let b_off = r#"<w:b w:val="0"/>"#;
    let i_off = r#"<w:i w:val="0"/>"#;
    let b_off_cs_on = r#"<w:b w:val="0"/><w:bCs/>"#;
    let i_off_cs_on = r#"<w:i w:val="0"/><w:iCs/>"#;
    let both_b_off = r#"<w:b w:val="0"/><w:bCs w:val="0"/>"#;
    let both_i_off = r#"<w:i w:val="0"/><w:iCs w:val="0"/>"#;
    let light = r#"<w:rStyle w:val="Light"/>"#;
    let light_off = r#"<w:rStyle w:val="Light"/><w:b w:val="0"/>"#;
    let light_style = concat!(
        r#"<w:style w:type="character" w:styleId="Light">"#,
        r#"<w:rPr><w:b w:val="0"/></w:rPr></w:style>"#,
    );
    let tint = r#"<w:rStyle w:val="Tint"/>"#;
    let tint_off = r#"<w:rStyle w:val="Tint"/><w:b w:val="0"/>"#;
    let tint_style = concat!(
        r#"<w:style w:type="character" w:styleId="Tint">"#,
        r#"<w:rPr><w:color w:val="336699"/></w:rPr></w:style>"#,
    );
    let strong = r#"<w:rStyle w:val="Strong"/>"#;
    let strong_off = r#"<w:rStyle w:val="Strong"/><w:b w:val="0"/><w:bCs w:val="0"/>"#;
    let strong_style = concat!(
        r#"<w:style w:type="character" w:styleId="Strong">"#,
        "<w:rPr><w:b/><w:bCs/></w:rPr></w:style>",
    );
    let emphasis = r#"<w:rStyle w:val="Emphasis"/>"#;
    let emphasis_off = r#"<w:rStyle w:val="Emphasis"/><w:i w:val="0"/><w:iCs w:val="0"/>"#;
    let emphasis_style = concat!(
        r#"<w:style w:type="character" w:styleId="Emphasis">"#,
        "<w:rPr><w:i/><w:iCs/></w:rPr></w:style>",
    );
    let default_style = concat!(
        r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">"#,
        "<w:rPr><w:b/></w:rPr></w:style>",
    );
    for (style, mark, character, clear, expected) in [
        ("<w:b/>", "", "", None, ""),
        ("<w:b/>", "", "", Some("bold"), b_off),
        (bold, "", "", None, ""),
        (bold, "", "", Some("bold"), both_b_off),
        (italic, "", "", None, ""),
        (italic, "", "", Some("italic"), both_i_off),
        ("", bold, "", None, bold),
        ("", bold, "", Some("bold"), "<w:bCs/>"),
        (bold, b_off, "", None, b_off),
        (italic, i_off, "", None, i_off),
        (bold, b_off_cs_on, "", None, b_off_cs_on),
        (italic, i_off_cs_on, "", None, i_off_cs_on),
        (bold, light, light_style, None, light_off),
        (bold, light, light_style, Some("bold"), light_off),
        (bold, "<w:bCs/>", "", None, "<w:bCs/>"),
        (bold, "<w:bCs/>", "", Some("bold"), both_b_off),
        (bold, "<w:b/>", "", None, "<w:b/>"),
        (bold, "<w:b/>", "", Some("bold"), both_b_off),
        (bold, bold, "", None, bold),
        (bold, bold, "", Some("bold"), both_b_off),
        ("<w:b/>", "<w:bCs/>", "", Some("bold"), both_b_off),
        (bold, tint, tint_style, None, tint),
        (bold, tint, tint_style, Some("bold"), tint_off),
        ("", strong, strong_style, None, strong),
        ("", strong, strong_style, Some("bold"), strong_off),
        ("", emphasis, emphasis_style, None, emphasis),
        ("", emphasis, emphasis_style, Some("italic"), emphasis_off),
        (bold, "", default_style, None, b_off),
    ] {
        let (p_style, styles) = if style.is_empty() && character.is_empty() {
            ("", None)
        } else {
            let styles = format!(
                "<w:style w:type=\"paragraph\" w:styleId=\"Answer\"><w:name w:val=\"Answer\"/>\
                 <w:rPr>{style}</w:rPr></w:style>{character}"
            );
            (r#"<w:pStyle w:val="Answer"/>"#, Some(styles))
        };
        let body = format!(
            r#"<w:p w14:paraId="1A000070"><w:pPr>{p_style}{}</w:pPr></w:p>"#,
            rpr(mark)
        );
        let source = package_with_styles(&body, styles.as_deref());
        let mut document = Document::open(&source).unwrap();
        let mut step = insert_text("1A000070", "שלום");
        if let Some(key) = clear {
            let text = step.as_object_mut().unwrap().remove("text").unwrap();
            step["runs"] = json!([{ "text": text, "marks": { (key): false } }]);
        }
        let batch = request(&document, json!([step]));
        document.apply_edits(&batch).unwrap().unwrap();
        let xml = document_xml(&document.save().unwrap());
        assert!(
            xml.contains(&format!("<w:r>{}<w:t>שלום</w:t></w:r>", rpr(expected))),
            "{style}, {mark}, {character}, clear={clear:?}: {xml}"
        );
    }
}

#[test]
fn turning_off_bold_keeps_out_of_order_and_duplicate_paragraph_mark_properties() {
    let styles = concat!(
        r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/>"#,
        "<w:rPr><w:b/><w:bCs/></w:rPr></w:style>",
    );
    for (mark, run) in [
        ("<w:noProof/><w:b/>", r#"<w:noProof/><w:b w:val="0"/>"#),
        (
            "<w:b/><w:noProof/><w:noProof/>",
            r#"<w:b w:val="0"/><w:noProof/><w:noProof/>"#,
        ),
    ] {
        let properties =
            format!(r#"<w:pPr><w:pStyle w:val="Answer"/><w:rPr>{mark}</w:rPr></w:pPr>"#);
        let body = format!(r#"<w:p w14:paraId="1A000070">{properties}</w:p>"#);
        let source = package_with_styles(&body, Some(styles));
        let mut document = Document::open(&source).unwrap();
        let batch = request(
            &document,
            json!([{
                "op": "insertText",
                "target": { "kind": "paragraph", "story": "body", "paraId": "1A000070" },
                "at": "end",
                "runs": [{ "text": "שלום", "marks": { "bold": false } }],
            }]),
        );
        document.apply_edits(&batch).unwrap().unwrap();
        let typed = format!("<w:r><w:rPr>{run}</w:rPr><w:t>שלום</w:t></w:r>");
        assert_eq!(
            document_xml(&document.save().unwrap()),
            document_xml(&source).replace("</w:p>", &format!("{typed}</w:p>")),
            "{mark}"
        );
    }
}

#[test]
fn text_typed_into_a_header_row_cell_of_a_bold_table_style_saves_as_a_plain_run() {
    let styles = concat!(
        r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#,
        r#"<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/>"#,
        r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/></w:rPr></w:tblStylePr></w:style>"#,
    );
    let table = |paragraph: &str| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{paragraph}</w:tc></w:tr></w:tbl>"#
        )
    };
    let empty = r#"<w:p w14:paraId="1A000070"/>"#;
    let typed = r#"<w:p w14:paraId="1A000070"><w:r><w:t>Answer</w:t></w:r></w:p>"#;
    let source = package_with_styles(&[UNTOUCHED, &table(empty)].concat(), Some(styles));
    let mut document = Document::open(&source).unwrap();
    let batch = request(
        &document,
        json!([{
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body:t0:r0c0", "paraId": "1A000070" },
            "at": "end",
            "text": "Answer",
        }]),
    );
    document.apply_edits(&batch).unwrap().unwrap();
    let report = document.save_report().unwrap();
    assert!(!report.whole_model_write);
    assert_eq!(
        document_xml(&report.bytes),
        document_xml(&source).replace(&table(empty), &table(typed))
    );
    assert_paragraph_survives_reopen(&document, &report.bytes, "header row");
    assert_save_losing(&source, &report.bytes, &[]);
}

#[test]
fn text_typed_into_an_empty_cell_keeps_its_own_formatting_or_is_refused() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;
    let styled = r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/><w:rPr><w:i/></w:rPr></w:style>"#;
    let with_style = format!("{defaults}{styled}");
    let strong = r#"<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#;
    let with_strong = format!("{defaults}{strong}");
    let strong_mark =
        |mark: &str| format!(r#"<w:pPr><w:pStyle w:val="Strong"/><w:rPr>{mark}</w:rPr></w:pPr>"#);
    let complex_off = strong_mark(r#"<w:bCs w:val="0"/>"#);
    let upright = strong_mark(r#"<w:b w:val="0"/><w:bCs w:val="0"/>"#);
    let bold_mark = r#"<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"#;
    let upright_mark =
        r#"<w:pPr><w:pStyle w:val="Answer"/><w:rPr><w:i w:val="0"/></w:rPr></w:pPr>"#;
    let bold = json!({ "bold": true });
    for (label, styles, mark, marks) in [
        ("bold mark", defaults, bold_mark, None),
        ("explicit bold run", defaults, "", Some(bold)),
        (
            "style bold, mark complex-script bold off",
            &with_strong,
            complex_off.as_str(),
            None,
        ),
        (
            "style bold, mark bold and complex-script bold off",
            &with_strong,
            upright.as_str(),
            None,
        ),
        (
            "style italic, mark italic off",
            &with_style,
            upright_mark,
            None,
        ),
    ] {
        let empty = format!(r#"<w:p w14:paraId="1A000070">{mark}</w:p>"#);
        let cell = CELL.replace(
            r#"<w:p w14:paraId="1A000040"><w:r><w:t>Cell text</w:t></w:r></w:p>"#,
            &empty,
        );
        let source = package_with_styles(&[UNTOUCHED, &cell].concat(), Some(styles));
        let mut document = Document::open(&source).unwrap();
        let mut step = json!({
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body:t0:r0c0", "paraId": "1A000070" },
            "at": "end",
        });
        match marks {
            Some(marks) => step["runs"] = json!([{ "text": "Answer", "marks": marks }]),
            None => step["text"] = json!("Answer"),
        }
        let batch = request(&document, json!([step]));
        match document.apply_edits(&batch) {
            Ok(Ok(_)) => {
                let saved = document.save().unwrap();
                assert_paragraph_survives_reopen(&document, &saved, label);
            }
            Err(Error::SessionSave(SessionSaveError::Unsupported(_))) => {
                assert_eq!(document.save().unwrap(), source, "{label}");
            }
            other => panic!("{label}: {other:?}"),
        }
    }
}

#[test]
fn text_typed_into_an_empty_paragraph_keeps_a_tracked_mark_format_change_or_is_refused() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;
    let change = r#"<w:rPrChange w:id="6" w:author="A" w:date="2025-01-01T00:00:00Z"><w:rPr><w:b/></w:rPr></w:rPrChange>"#;
    let marks = [
        format!("<w:pPr><w:rPr>{change}</w:rPr></w:pPr>"),
        format!(r#"<w:pPr><w:jc w:val="center"/><w:rPr>{change}</w:rPr></w:pPr>"#),
    ];
    let mut failures = Vec::new();
    for mark in &marks {
        for styles in [None, Some(defaults)] {
            for in_cell in [false, true] {
                let empty = format!(r#"<w:p w14:paraId="1A000070">{mark}</w:p>"#);
                let wrapped = if in_cell {
                    CELL.replace(
                        r#"<w:p w14:paraId="1A000040"><w:r><w:t>Cell text</w:t></w:r></w:p>"#,
                        &empty,
                    )
                } else {
                    empty
                };
                let source = package_with_styles(&[UNTOUCHED, &wrapped].concat(), styles);
                let mut document = Document::open(&source).unwrap();
                let story = if in_cell { "body:t0:r0c0" } else { "body" };
                let batch = request(
                    &document,
                    json!([{
                        "op": "insertText",
                        "target": { "kind": "paragraph", "story": story, "paraId": "1A000070" },
                        "at": "end",
                        "text": "Answer",
                    }]),
                );
                let case = format!("{mark}, styles: {}, in a cell: {in_cell}", styles.is_some());
                match document.apply_edits(&batch) {
                    Ok(Ok(_)) => {
                        let xml = document_xml(&document.save().unwrap());
                        if !xml.contains(change) {
                            failures.push(format!("{case}: lost the change"));
                        }
                    }
                    Err(Error::SessionSave(SessionSaveError::Unsupported(_))) => {
                        assert_eq!(document.save().unwrap(), source, "{case}");
                    }
                    other => panic!("{case}: {other:?}"),
                }
            }
        }
    }
    assert_eq!(failures, Vec::<String>::new());
}

fn revised_mark(revision: &str) -> Document {
    let body = format!(
        r#"<w:p w14:paraId="1A000070"><w:pPr><w:rPr>{revision}<w:rPrChange w:id="6" w:author="Editor" w:date="2025-01-01T00:00:00Z"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr></w:pPr><w:r><w:t>Left</w:t></w:r></w:p><w:p w14:paraId="1A000071"><w:r><w:t>Right</w:t></w:r></w:p>"#
    );
    Document::open(&package_with_styles(&body, Some(""))).unwrap()
}

#[test]
fn accepting_mark_deletion_drops_format_revision_as_before() {
    let mut document =
        revised_mark(r#"<w:del w:id="7" w:author="Reviewer" w:date="2025-01-02T00:00:00Z"/>"#);
    document
        .accept_change(&ChangeTarget::Revision("7".to_owned()))
        .unwrap();
    let saved = document.save().unwrap();
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["LeftRight"]);
    assert!(!document_xml(&saved).contains("w:rPrChange"));
}

#[test]
fn deleting_paragraph_drops_mark_format_revision_as_before() {
    let mut document = revised_mark("");
    let batch = request(
        &document,
        json!([{
            "op": "deleteParagraphs", "story": "body",
            "firstParaId": "1A000070", "lastParaId": "1A000070",
        }]),
    );
    document.apply_edits(&batch).unwrap().unwrap();
    let saved = document.save().unwrap();
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["Right"]);
    assert!(!document_xml(&saved).contains("w:rPrChange"));
}

const SIZE_DEFAULTS: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;

fn assert_cell_typing_refused(styles: &str, content: &str) {
    let cell = CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", content);
    let source = package_with_styles(&[UNTOUCHED, &cell].concat(), Some(styles));
    let mut document = Document::open(&source).unwrap();
    let mut step = insert_text("1A000040", "Answer");
    step["target"]["story"] = json!("body:t0:r0c0");
    let batch = request(&document, json!([step]));
    assert!(matches!(
        document.apply_edits(&batch),
        Err(Error::SessionSave(SessionSaveError::Unsupported(
            Unsupported::NestedParagraph
        )))
    ));
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn typing_into_a_directly_bold_empty_cell_run_is_refused() {
    assert_cell_typing_refused(SIZE_DEFAULTS, "<w:r><w:rPr><w:b/></w:rPr><w:t/></w:r>");
}

#[test]
fn typing_into_an_empty_bold_cell_run_without_inherited_formatting_saves() {
    for properties in ["<w:rPr><w:b/></w:rPr>", "<w:rPr/>"] {
        for empty in ["<w:t/>", ""] {
            let run = format!("<w:r>{properties}{empty}</w:r>");
            let cell = CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", &run);
            let source = package_with(&[UNTOUCHED, &cell].concat());
            let mut document = Document::open(&source).unwrap();
            let mut step = insert_text("1A000040", "Answer");
            step["target"]["story"] = json!("body:t0:r0c0");
            let batch = request(&document, json!([step]));
            document.apply_edits(&batch).unwrap().unwrap();
            let saved = document.save().unwrap();
            let reopened = Document::open(&saved).unwrap();
            let paragraph = reopened.paragraph("1A000040").unwrap();
            assert_eq!(get_paragraph_text(paragraph), "Answer", "{run}");
            if properties == "<w:rPr/>" {
                let xml = document_xml(&saved);
                assert!(!xml.contains("<w:b/>"), "{run}: {xml}");
            }
        }
    }
}

#[test]
fn typing_into_a_cell_with_a_complex_script_bold_mark_is_refused() {
    assert_cell_typing_refused(SIZE_DEFAULTS, "<w:pPr><w:rPr><w:bCs/></w:rPr></w:pPr>");
}

#[test]
fn default_character_style_italic_is_written_directly_as_before() {
    let style = r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:rPr><w:i/></w:rPr></w:style>"#;
    let source = package_with_styles(r#"<w:p w14:paraId="1A000070"></w:p>"#, Some(style));
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([insert_text("1A000070", "Answer")]));
    document.apply_edits(&batch).unwrap().unwrap();
    let xml = document_xml(&document.save().unwrap());
    assert!(
        xml.contains("<w:rPr><w:i/></w:rPr><w:t>Answer</w:t>"),
        "{xml}"
    );
}

#[test]
fn typing_into_a_cell_with_inherited_rtl_is_refused_as_before() {
    let style = r#"<w:style w:type="paragraph" w:styleId="RTL"><w:name w:val="RTL"/><w:rPr><w:rtl/></w:rPr></w:style>"#;
    assert_cell_typing_refused(style, r#"<w:pPr><w:pStyle w:val="RTL"/></w:pPr>"#);
}

fn save_bold_cell_edit(mut step: Value, neighbour: &str) -> Vec<u8> {
    let mut table = CELL.replace(
        "<w:r><w:t>Cell text</w:t></w:r>",
        "<w:r><w:rPr><w:b/></w:rPr><w:t>abc</w:t></w:r>",
    );
    if !neighbour.is_empty() {
        table = table
            .replace("</w:tblGrid>", r#"<w:gridCol w:w="4000"/></w:tblGrid>"#)
            .replace("</w:tr>", &format!("{neighbour}</w:tr>"));
    }
    let source = package_with(&[UNTOUCHED, &table].concat());
    let mut document = Document::open(&source).unwrap();
    step["target"] = json!({
        "kind": "paragraph", "story": "body:t0:r0c0", "paraId": "1A000040"
    });
    let batch = request(&document, json!([step]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    document.save().unwrap()
}

#[test]
fn deleting_all_text_from_a_bold_cell_run_saves() {
    let saved = save_bold_cell_edit(json!({"op": "deleteText"}), "");
    let reopened = Document::open(&saved).unwrap();
    let paragraph = reopened.paragraph("1A000040").unwrap();
    assert_eq!(get_paragraph_text(paragraph), "");
}

#[test]
fn replacing_all_text_in_a_bold_cell_run_saves() {
    let saved = save_bold_cell_edit(json!({"op": "replaceText", "text": "xyz"}), "");
    let xml = document_xml(&saved);
    assert!(xml.contains("<w:rPr><w:b/></w:rPr><w:t>xyz</w:t>"), "{xml}");
}

#[test]
fn editing_beside_an_empty_bold_cell_run_saves() {
    let neighbour =
        r#"<w:tc><w:p w14:paraId="1A000041"><w:r><w:rPr><w:b/></w:rPr><w:t/></w:r></w:p></w:tc>"#;
    let saved = save_bold_cell_edit(json!({"op": "replaceText", "text": "xyz"}), neighbour);
    let xml = document_xml(&saved);
    assert!(xml.contains("<w:rPr><w:b/></w:rPr><w:t>xyz</w:t>"), "{xml}");
    assert!(xml.contains(neighbour), "{xml}");
}

#[test]
fn a_no_op_after_an_edit_keeps_the_version() {
    let mut document = Document::open(&package()).unwrap();
    let batch = request(&document, json!([insert_text("1A000005", " typed")]));
    document.apply_edits(&batch).unwrap().unwrap();
    let version = document.version();
    let saved = document.save().unwrap();

    for accept in [true, false] {
        assert!(resolve(&mut document, accept).revision_ids.is_empty());
        assert_eq!(document.version(), version, "{accept}");
    }
    let empty = request(&document, json!([insert_text("1A000005", "")]));
    let unchanged = document.apply_edits(&empty).unwrap().unwrap();
    assert!(!unchanged.applied);
    assert_eq!(unchanged.version, version);
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), saved);

    let revert = request(
        &document,
        json!([{
            "op": "replaceText",
            "target": { "kind": "paragraph", "story": "body", "paraId": "1A000005" },
            "text": "Epsilon plain",
        }]),
    );
    assert!(document.apply_edits(&revert).unwrap().unwrap().applied);
    assert_ne!(document.version(), version);
    assert!(texts(&document).contains(&"Epsilon plain".to_owned()));
}

#[test]
fn replacing_an_empty_cell_with_inherited_formatting_only_patches_its_paragraph() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;
    let style = r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#;
    for mark in ["", r#"<w:pPr><w:pStyle w:val="Answer"/></w:pPr>"#] {
        let cell = CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", mark);
        let source = package_with_styles(
            &[UNTOUCHED, &cell].concat(),
            Some(&format!("{defaults}{style}")),
        );
        for by_id in [false, true] {
            let mut document = Document::open(&source).unwrap();
            if by_id {
                document
                    .replace_paragraph_text("1A000040", "Answer")
                    .unwrap();
            } else {
                document
                    .replace_paragraph_text_at(document.paragraphs().len() - 1, "Answer")
                    .unwrap();
            }
            let saved = document.save_report().unwrap();
            assert!(!saved.whole_model_write);
            assert!(saved.structure_dropped.is_none());
            let expected = cell.replace("</w:p>", "<w:r><w:t>Answer</w:t></w:r></w:p>");
            assert_eq!(
                document_xml(&saved.bytes),
                document_xml(&source).replace(&cell, &expected)
            );
            let mut reopened = Document::open(&saved.bytes).unwrap();
            reopened
                .replace_paragraph_text("1A000040", "Again")
                .unwrap();
            let next = reopened.save_report().unwrap();
            assert!(!next.whole_model_write);
            assert_eq!(
                document_xml(&next.bytes),
                document_xml(&saved.bytes).replace(">Answer<", ">Again<")
            );
        }
    }
}

#[test]
fn filling_a_styled_cell_after_editing_body_text_keeps_both_edits_local() {
    let style = r#"<w:style w:type="paragraph" w:styleId="Answer"><w:name w:val="Answer"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#;
    let cell = CELL.replace(
        "<w:r><w:t>Cell text</w:t></w:r>",
        r#"<w:pPr><w:pStyle w:val="Answer"/></w:pPr>"#,
    );
    let source = package_with_styles(&[HEADER, UNTOUCHED, &cell].concat(), Some(style));
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000009", "Revised")
        .unwrap();
    document
        .replace_paragraph_text("1A000040", "Filled")
        .unwrap();
    let saved = document.save_report().unwrap();
    assert!(!saved.whole_model_write);
    assert!(saved.structure_dropped.is_none());
    let expected = cell.replace("</w:p>", "<w:r><w:t>Filled</w:t></w:r></w:p>");
    assert_eq!(
        document_xml(&saved.bytes),
        document_xml(&source)
            .replace(">Header text<", ">Revised<")
            .replace(&cell, &expected)
    );
}

#[test]
fn a_cell_with_a_formatted_paragraph_mark_still_fills_after_a_plain_one() {
    let empty = |id: &str, content: &str| {
        CELL.replace("1A000040", id)
            .replace("<w:r><w:t>Cell text</w:t></w:r>", content)
    };
    let source = package_with(
        &[
            UNTOUCHED,
            &empty("1A000040", ""),
            &empty("1A000041", "<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"),
        ]
        .concat(),
    );
    let mut document = Document::open(&source).unwrap();
    for (id, text) in [("1A000040", "Plain"), ("1A000041", "Marked")] {
        document.replace_paragraph_text(id, text).unwrap();
    }
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(texts(&reopened), ["Delta untouched", "Plain", "Marked"]);
}

#[test]
fn empty_paragraph_typing_matches_the_saved_run() {
    let style = r#"<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#;
    for content in [
        r#"<w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr>"#,
        "<w:pPr><w:rPr><w:bCs/></w:rPr></w:pPr>",
        "<w:pPr><w:rPr><w:cs/></w:rPr></w:pPr>",
        r#"<w:pPr><w:rPr><w:bCs w:val="0"/></w:rPr></w:pPr>"#,
        r#"<w:pPr><w:pStyle w:val="Strong"/><w:rPr><w:bCs w:val="0"/></w:rPr></w:pPr>"#,
        "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>",
        "<w:r><w:rPr><w:i/></w:rPr><w:t/></w:r>",
        r#"<w:hyperlink w:anchor="x"><w:r><w:t></w:t></w:r></w:hyperlink>"#,
    ] {
        for cell in [true, false] {
            if cell && content.contains("pStyle") {
                continue;
            }
            let body = if cell {
                CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", content)
            } else {
                format!(r#"<w:p w14:paraId="1A000040">{content}</w:p>"#)
            };
            let source = package_with_styles(
                &[UNTOUCHED, &body].concat(),
                content.contains("pStyle").then_some(style),
            );
            let mut document = Document::open(&source).unwrap();
            let mut step = insert_text("1A000040", "Answer");
            if cell {
                step["target"]["story"] = json!("body:t0:r0c0");
            }
            let batch = request(&document, json!([step]));
            if cell && content.starts_with("<w:hyperlink") {
                assert!(matches!(
                    document.apply_edits(&batch),
                    Err(Error::SessionSave(SessionSaveError::Unsupported(
                        Unsupported::NestedParagraph
                    )))
                ));
                assert_eq!(document.save().unwrap(), source);
                continue;
            }
            document.apply_edits(&batch).unwrap().unwrap();
            let saved = document.save_report().unwrap();
            assert!(!saved.whole_model_write);
            let xml = document_xml(&saved.bytes);
            assert!(xml.contains(UNTOUCHED));
            if cell && content.starts_with("<w:r>") {
                assert!(xml.contains("<w:r><w:t>Answer</w:t></w:r>"), "{xml}");
            }
            let reopened = Document::open(&saved.bytes).unwrap();
            let before = document.paragraph("1A000040").unwrap();
            let after = reopened.paragraph("1A000040").unwrap();
            assert_eq!(get_paragraph_text(after), "Answer");
            assert_eq!(before.content, after.content, "cell={cell} {content}");
        }
    }
}

#[test]
fn typing_into_an_empty_paragraph_keeps_its_disambiguated_id() {
    let second = r#"<w:p w14:paraId="1A000004" w14:textId="2B000005"><w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr></w:p>"#;
    let source = package_with(&[UNTOUCHED, second].concat());
    let mut document = Document::open(&source).unwrap();
    let id = document.paragraphs()[1].para_id.clone().unwrap();
    assert_ne!(id, "1A000004");
    let batch = request(&document, json!([insert_text(&id, "Answer")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);

    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let edited = document.paragraph(&id).unwrap();
    assert_eq!(get_paragraph_text(edited), "Answer");
    assert_eq!(edited, document.paragraphs()[1]);
    assert_eq!(edited, reopened.paragraph(&id).unwrap());
    assert_eq!(texts(&reopened), ["Delta untouched", "Answer"]);
}

#[test]
fn typing_into_an_empty_paragraph_can_exceed_the_open_depth_limit() {
    let source = package_with(r#"<w:p w14:paraId="1A000040"/>"#);
    let limits = ParseLimits {
        max_xml_depth: 4,
        ..ParseLimits::default()
    };
    let mut document = Document::open_with_limits(&source, &limits).unwrap();
    let batch = request(&document, json!([insert_text("1A000040", "Answer")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_eq!(texts(&document), ["Answer"]);
    let saved = document.save().unwrap();
    assert!(Document::open_with_limits(&saved, &limits).is_err());
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["Answer"]);
}

#[test]
fn empty_paragraph_mark_applies_to_each_inserted_run() {
    let source = package_with_styles(
        r#"<w:p w14:paraId="1A000040"><w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr></w:p>"#,
        None,
    );
    let mut document = Document::open(&source).unwrap();
    let mut step = insert_text("1A000040", "");
    step.as_object_mut().unwrap().remove("text");
    step["runs"] = json!([
        {"text":"A","marks":{"bold":true}},
        {"text":"B","marks":{"italic":true}}
    ]);
    let batch = request(&document, json!([step]));
    document.apply_edits(&batch).unwrap().unwrap();
    let saved = document.save_report().unwrap();
    assert!(!saved.whole_model_write);
    let reopened = Document::open(&saved.bytes).unwrap();
    let before = document.paragraph("1A000040").unwrap();
    let after = reopened.paragraph("1A000040").unwrap();
    assert_eq!(get_paragraph_text(after), "AB");
    assert_eq!(before.content, after.content);
}

const EMPTY_BOLD: &str = "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>";

fn empty_source(content: &str, cell: bool) -> Vec<u8> {
    let body = if cell {
        CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", content)
    } else {
        format!(r#"<w:p w14:paraId="1A000040">{content}</w:p>"#)
    };
    package_with(&[UNTOUCHED, &body].concat())
}

fn empty_insert(text: &str, bold: Option<bool>, cell: bool) -> Value {
    let mut step = insert_text("1A000040", text);
    if cell {
        step["target"]["story"] = json!("body:t0:r0c0");
    }
    if let Some(bold) = bold {
        step.as_object_mut().unwrap().remove("text");
        step["runs"] = json!([{ "text": text, "marks": { "bold": bold } }]);
    }
    step
}

fn check_empty_insert(document: &Document, text: &str) -> String {
    let saved = document.save_report().unwrap();
    assert!(!saved.whole_model_write);
    let reopened = Document::open(&saved.bytes).unwrap();
    let before = document.paragraph("1A000040").unwrap();
    let after = reopened.paragraph("1A000040").unwrap();
    assert_eq!(get_paragraph_text(after), text);
    assert_eq!(before.content, after.content);
    assert_eq!(document.sections()[0].content, document.body().content);
    document_xml(&saved.bytes)
}

#[test]
fn explicit_bold_off_overrides_an_empty_bold_cell_run() {
    let mut document = Document::open(&empty_source(EMPTY_BOLD, true)).unwrap();
    let step = empty_insert("Answer", Some(false), true);
    let batch = request(&document, json!([step]));
    document.apply_edits(&batch).unwrap().unwrap();
    let xml = check_empty_insert(&document, "Answer");
    assert!(xml.contains("<w:r><w:t>Answer</w:t></w:r>"), "{xml}");
}

#[test]
fn empty_hyperlink_matches_the_whole_paragraph_fallback() {
    let link = r#"<w:hyperlink w:anchor="x"><w:r><w:rPr><w:highlight w:val="none"/></w:rPr><w:t/></w:r></w:hyperlink>"#;
    let mut document = Document::open(&empty_source(link, false)).unwrap();
    let batch = request(&document, json!([insert_text("1A000040", "\u{f000}")]));
    document.apply_edits(&batch).unwrap().unwrap();
    check_empty_insert(&document, "\u{f000}");
}

#[test]
fn empty_cell_insertion_matches_the_replica_across_batches() {
    use docx_edit::{CanonicalItem, EditingDoc, project_story};

    let mut document = Document::open(&empty_source(EMPTY_BOLD, true)).unwrap();
    let first = request(&document, json!([empty_insert("Answer", None, true)]));
    document.apply_edits(&first).unwrap().unwrap();
    let first_xml = check_empty_insert(&document, "Answer");
    let second = request(
        &document,
        json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000004" },
            "at": "start",
            "paragraphs": [{ "text": "Before the table" }],
        }]),
    );
    document.apply_edits(&second).unwrap().unwrap();
    let second_xml = check_empty_insert(&document, "Answer");
    assert!(second_xml.contains("Before the table"));
    let (_, cell) = first_xml.split_once("<w:tc>").unwrap();
    let (cell, _) = cell.split_once("</w:tc>").unwrap();
    assert!(second_xml.contains(&format!("<w:tc>{cell}</w:tc>")));

    let replica = EditingDoc::new(2);
    replica
        .apply_update_v1(&document.encode_state_as_update_v1().unwrap())
        .unwrap();
    let story = project_story(&replica, "body:t0:r0c0").unwrap();
    let bold: Vec<_> = story
        .iter()
        .filter_map(|item| match item {
            CanonicalItem::CharItem { marks, .. } => {
                Some(marks.get("bold").and_then(Value::as_bool) == Some(true))
            }
            _ => None,
        })
        .collect();
    assert_eq!(bold, vec![false; "Answer".len()]);
}

#[test]
fn textless_bold_run_with_a_language_mark_matches_the_saved_run() {
    let content = concat!(
        r#"<w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr>"#,
        "<w:r><w:rPr><w:b/></w:rPr></w:r>",
    );
    for cell in [false, true] {
        let mut document = Document::open(&empty_source(content, cell)).unwrap();
        let batch = request(&document, json!([empty_insert("Answer", None, cell)]));
        document.apply_edits(&batch).unwrap().unwrap();
        let xml = check_empty_insert(&document, "Answer");
        assert!(xml.contains(r#"<w:lang w:val="fr-FR"/>"#), "{xml}");
        assert!(xml.contains("<w:r><w:t>Answer</w:t></w:r>"), "{xml}");
    }
}

#[test]
fn empty_paragraph_insertion_matrix() {
    use docx_edit::projection::ProjectionFamily;

    let mut shapes = vec![
        ("bare", ""),
        ("run", "<w:r><w:t/></w:r>"),
        ("bold run", EMPTY_BOLD),
        (
            "small caps run",
            "<w:r><w:rPr><w:smallCaps/></w:rPr><w:t/></w:r>",
        ),
        ("two runs", "<w:r><w:t/></w:r><w:r><w:t/></w:r>"),
        (
            "hyperlink",
            r#"<w:hyperlink w:anchor="x"><w:r><w:t/></w:r></w:hyperlink>"#,
        ),
        (
            "bookmark",
            r#"<w:bookmarkStart w:id="1" w:name="x"/><w:bookmarkEnd w:id="1"/>"#,
        ),
    ];
    let marks = [
        ("lang", r#"<w:lang w:val="fr-FR"/>"#),
        ("cs", "<w:cs/>"),
        ("bCs", "<w:bCs/>"),
        ("b", "<w:b/>"),
        ("i", "<w:i/>"),
        ("sz", r#"<w:sz w:val="24"/>"#),
        ("color", r#"<w:color w:val="AA1133"/>"#),
        ("rStyle-free", ""),
    ]
    .map(|(name, mark)| (name, format!("<w:pPr><w:rPr>{mark}</w:rPr></w:pPr>")));
    shapes.extend(marks.iter().map(|(name, xml)| (*name, xml.as_str())));
    let mut unequal = Vec::new();
    let mut errors = Vec::new();
    let mut outcomes = Vec::new();
    for (name, content) in shapes {
        for cell in [false, true] {
            let source = empty_source(content, cell);
            for (kind, text, bold) in [
                ("plain", "Answer", None),
                ("tab", "A\tB", None),
                ("bold", "Answer", Some(true)),
                ("complex", "\u{05e9}\u{05dc}\u{05d5}\u{05dd}", None),
                ("empty", "", None),
            ] {
                let case = (name, cell, kind);
                let expected_refusal = match case {
                    (_, _, "empty") => None,
                    (_, false, "tab") => Some(Unsupported::Paragraph {
                        family: ProjectionFamily::Fields,
                        kind: "unsourcedTab".to_owned(),
                        paragraph: 1,
                    }),
                    ("bookmark", false, _) => Some(Unsupported::Paragraph {
                        family: ProjectionFamily::Markers,
                        kind: "bookmarks".to_owned(),
                        paragraph: 1,
                    }),
                    (_, true, "bold")
                    | ("two runs" | "hyperlink" | "bookmark", true, _)
                    | ("b" | "i" | "sz" | "color", true, _) => Some(Unsupported::NestedParagraph),
                    _ => None,
                };
                let mut document = match Document::open(&source) {
                    Ok(document) => document,
                    Err(error) => {
                        errors.push(format!("{case:?}: open failed: {error:?}"));
                        continue;
                    }
                };
                let Some(original) = document.paragraph("1A000040").cloned() else {
                    errors.push(format!("{case:?}: missing source paragraph"));
                    continue;
                };
                let batch = request(&document, json!([empty_insert(text, bold, cell)]));
                match document.apply_edits(&batch) {
                    Ok(Ok(applied)) => {
                        outcomes.push(format!("{case:?}: applied"));
                        if let Some(reason) = expected_refusal {
                            errors.push(format!("{case:?}: expected refusal {reason:?}"));
                        }
                        if applied.applied == text.is_empty() {
                            errors.push(format!("{case:?}: unexpected applied flag"));
                        }
                    }
                    Err(Error::SessionSave(SessionSaveError::Unsupported(reason))) => {
                        outcomes.push(format!("{case:?}: refused {reason:?}"));
                        if expected_refusal.as_ref() != Some(&reason) {
                            errors.push(format!(
                                "{case:?}: expected {expected_refusal:?}, refused {reason:?}"
                            ));
                        }
                        if document.paragraph("1A000040") != Some(&original) {
                            errors.push(format!("{case:?}: refusal changed the paragraph"));
                        }
                        match document.save() {
                            Ok(bytes) if bytes == source => {}
                            Ok(_) => errors.push(format!("{case:?}: refusal changed the bytes")),
                            Err(error) => errors.push(format!("{case:?}: save failed: {error:?}")),
                        }
                        continue;
                    }
                    other => {
                        errors.push(format!("{case:?}: {other:?}"));
                        continue;
                    }
                }
                let reopened = match document
                    .save_report()
                    .and_then(|report| Document::open(&report.bytes))
                {
                    Ok(reopened) => reopened,
                    Err(error) => {
                        errors.push(format!("{case:?}: save or reopen failed: {error:?}"));
                        continue;
                    }
                };
                let (Some(before), Some(after)) = (
                    document.paragraph("1A000040"),
                    reopened.paragraph("1A000040"),
                ) else {
                    errors.push(format!("{case:?}: missing paragraph after edit or reopen"));
                    continue;
                };
                let actual = get_paragraph_text(after);
                if actual != text {
                    errors.push(format!("{case:?}: expected {text:?}, reopened {actual:?}"));
                }
                if before.content != after.content {
                    unequal.push(case);
                }
            }
        }
    }
    let expected_unequal: &[(&str, bool, &str)] = &[];
    assert_eq!(
        (unequal.as_slice(), errors),
        (expected_unequal, Vec::<String>::new()),
        "Expected the pinned model/reopen differences and no errors. Outcomes:\n{}",
        outcomes.join("\n")
    );
}

#[test]
fn replaces_paragraph_text_after_typing_into_an_empty_hyperlink() {
    let link = r#"<w:hyperlink w:anchor="x" w:tooltip="A&amp;B"><w:r><w:t/></w:r></w:hyperlink>"#;
    let source = package_with(&format!(r#"<w:p w14:paraId="1A000040">{link}</w:p>"#));
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([insert_text("1A000040", "Typed")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_eq!(texts(&document), ["Typed"]);

    document
        .replace_paragraph_text("1A000040", "Replacement")
        .unwrap();
    let saved = document.save().unwrap();
    let xml = document_xml(&saved);
    assert!(xml.contains("Replacement"), "{xml}");
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["Replacement"]);
    assert_eq!(texts(&document), ["Replacement"]);
    assert!(xml.contains(link), "{xml}");

    document
        .replace_paragraph_text("1A000040", "Third edit")
        .unwrap();
    let xml = check_empty_insert(&document, "Third edit");
    assert!(xml.contains(link), "{xml}");
}

#[test]
fn clearing_text_beside_an_empty_hyperlink_allows_typing_again() {
    let link = r#"<w:hyperlink w:anchor="x"><w:r><w:t/></w:r></w:hyperlink>"#;
    let source = package_with(&format!(r#"<w:p w14:paraId="1A000040">{link}</w:p>"#));
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([insert_text("1A000040", "Typed")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_eq!(texts(&document), ["Typed"]);

    document.replace_paragraph_text("1A000040", "").unwrap();
    assert_eq!(texts(&document), [""]);
    let xml = document_xml(&document.save().unwrap());
    assert_eq!(xml, document_xml(&source));
    assert_eq!(xml.matches("<w:hyperlink").count(), 1);

    let batch = request(&document, json!([insert_text("1A000040", "Again")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_eq!(texts(&document), ["Again"]);
    document
        .replace_paragraph_text("1A000040", "Replacement")
        .unwrap();
    let xml = check_empty_insert(&document, "Replacement");
    assert!(xml.contains(link), "{xml}");
    assert_eq!(xml.matches("<w:hyperlink").count(), 1);
}

fn assert_link_replacement_refused(
    document: &mut Document,
    link: &str,
    text: &str,
    replacement: &str,
    context: Option<&EditCtx>,
) {
    let version = document.version();
    let state = document.encode_state_as_update_v1().unwrap();
    let model = document.model().clone();
    let saved = document.save().unwrap();
    let result = match context {
        Some(context) => document.replace_paragraph_text_with("1A000040", replacement, 1, context),
        None => document.replace_paragraph_text("1A000040", replacement),
    };
    assert!(matches!(
        result,
        Err(Error::UnsupportedParagraphEdit(id)) if id == "1A000040"
    ));
    assert_eq!(document.version(), version);
    assert_eq!(document.encode_state_as_update_v1().unwrap(), state);
    assert_eq!(document.model(), &model);
    assert_eq!(texts(document), [text]);
    let after = document.save().unwrap();
    assert_eq!(after, saved);
    let xml = document_xml(&after);
    assert!(xml.contains(link), "{xml}");
    assert_eq!(texts(&Document::open(&after).unwrap()), [text]);
}

#[test]
fn replacement_refuses_to_drop_the_empty_hyperlink_after_typing() {
    let link = r#"<w:hyperlink w:anchor="x"><w:r><w:t/></w:r></w:hyperlink>"#;
    let source = package_with(&format!(r#"<w:p w14:paraId="1A000040">{link}</w:p>"#));
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, json!([insert_text("1A000040", "Typed")]));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);

    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    assert_link_replacement_refused(&mut document, link, "Typed", "Suggested", Some(&context));
    assert_link_replacement_refused(&mut document, link, "Typed", "\u{f000}", None);
    document
        .replace_paragraph_text("1A000040", "Replacement")
        .unwrap();
    check_empty_insert(&document, "Replacement");
}

#[test]
fn restyling_an_empty_hyperlink_does_not_enable_replacement() {
    let link = concat!(
        r#"<w:hyperlink w:anchor="x"><w:commentRangeStart w:id="7"/>"#,
        r#"<w:r><w:t/></w:r><w:commentRangeEnd w:id="7"/></w:hyperlink>"#,
    );
    let body = format!(r#"<w:p w14:paraId="1A000040">{link}<w:r><w:t/></w:r></w:p>"#);
    let style = r#"<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="H1"/></w:style>"#;
    let source = package_with_styles(&body, Some(style));
    let mut document = Document::open(&source).unwrap();
    let batch = request(
        &document,
        json!([{
            "op": "setParagraphStyle",
            "target": { "story": "body", "paraId": "1A000040" },
            "styleId": "H1",
        }]),
    );
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    assert_link_replacement_refused(&mut document, link, "", "X", None);
}

#[test]
fn session_replacement_refuses_mixed_paragraphs() {
    for content in [
        "<w:r><w:t>First</w:t></w:r>",
        r#"<w:hyperlink w:anchor="x"><w:r><w:t>Link</w:t></w:r></w:hyperlink>"#,
        r#"<w:hyperlink w:anchor="x"><w:r><w:t/></w:r></w:hyperlink>"#,
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
        concat!(
            "<w:r><w:drawing><wp:inline xmlns:wp=",
            r#""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/>"#,
            "</w:drawing></w:r>",
        ),
    ] {
        let body = format!("{content}<w:r><w:t>Text</w:t></w:r>");
        let mut document = Document::open(&empty_source(&body, false)).unwrap();
        let batch = request(&document, json!([insert_text("1A000004", "Typed")]));
        assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
        let version = document.version();
        assert!(matches!(
            document.replace_paragraph_text("1A000040", "Replacement"),
            Err(Error::UnsupportedParagraphEdit(id)) if id == "1A000040"
        ));
        assert_eq!(document.version(), version);
    }
}

#[test]
fn direct_replacement_refuses_tracked_mark_formatting_before_mutation() {
    let marked = marked_paragraph();
    let source = package_with(&[UNTOUCHED, &marked].concat());
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    assert!(matches!(
        document.replace_paragraph_text("1A000070", "Omega"),
        Err(Error::UnsupportedParagraphEdit(_))
    ));
    assert!(matches!(
        document.replace_paragraph_text_at(1, "Omega"),
        Err(Error::UnsupportedParagraphEdit(_))
    ));
    assert_eq!(document.version(), version);
    assert_eq!(
        document_xml(&document.save().unwrap()),
        document_xml(&source)
    );
    document.replace_paragraph_text_at(0, "Other").unwrap();
    let saved = document.save().unwrap();
    assert!(document_xml(&saved).contains(&marked));
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["Other", "Zeta"]);
    document.replace_paragraph_text("1A000070", "Zeta").unwrap();
    assert_eq!(document.save().unwrap(), saved);
}

#[test]
fn replacing_with_current_text_keeps_tracked_marks_and_source_bytes() {
    let marked = marked_paragraph();
    let body = package_with(&[UNTOUCHED, &marked].concat());
    let cell = CELL.replace("<w:r>", &format!("{MARK}<w:r>"));
    let cell = package_with(&[UNTOUCHED, &cell].concat());
    for (source, id, index, text) in [
        (body, "1A000070", Some(1), "Zeta"),
        (cell, "1A000040", Some(1), "Cell text"),
        (text_box_package("", &marked), "1A000050", None, "Boxed"),
        (text_box_package(MARK, ""), "1A000050", None, "Boxed"),
    ] {
        let mut document = Document::open(&source).unwrap();
        document.replace_paragraph_text(id, text).unwrap();
        assert_eq!(document.save().unwrap(), source);
        if let Some(index) = index {
            let mut document = Document::open(&source).unwrap();
            document.replace_paragraph_text_at(index, text).unwrap();
            assert_eq!(document.save().unwrap(), source);
        }
    }
}

#[test]
fn text_box_replacement_after_removing_the_marked_paragraph() {
    let id = "1A000070";
    let source = text_box_package("", &marked_paragraph());
    for batch in [false, true] {
        let mut document = Document::open(&source).unwrap();
        if batch {
            let delete = request(
                &document,
                json!([{
                    "op": "deleteParagraphs", "story": "body",
                    "firstParaId": id, "lastParaId": id,
                }]),
            );
            document.apply_edits(&delete).unwrap().unwrap();
        } else {
            let body = &mut document.model_mut().body;
            let keep = |block: &BlockContent| !matches!(block, BlockContent::Paragraph(p) if p.para_id.as_deref() == Some(id));
            body.content.retain(keep);
            for section in body.sections.iter_mut().flatten() {
                section.content.retain(keep);
            }
        }
        document
            .replace_paragraph_text("1A000050", "Edited")
            .unwrap();
        let xml = document_xml(&document.save().unwrap());
        assert!(xml.contains("<w:t>Edited</w:t>"));
        assert!(!xml.contains("w:rPrChange"));
        assert!(!xml.contains(id));
    }
}

#[test]
fn replacing_the_body_invalidates_source_mark_ordinals() {
    let mut document = Document::open(&package_with(&marked_paragraph())).unwrap();
    let donor = Document::open(&package_with(UNTOUCHED)).unwrap();
    document.model_mut().body = donor.into_model().body;
    document.replace_paragraph_text_at(0, "Edited").unwrap();
    let saved = document.save().unwrap();
    assert_eq!(texts(&Document::open(&saved).unwrap()), ["Edited"]);
}

#[test]
fn text_box_replacement_keeps_tracked_marks_in_raw_blocks() {
    let marked = marked_paragraph();
    let wrapper = format!(r#"<x:wrapper xmlns:x="urn:probe">{marked}</x:wrapper>"#);
    let mut document = Document::open(&text_box_package("", &wrapper)).unwrap();
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("w:rPrChange"));
    assert!(xml.contains("<w:t>Edited</w:t>"));
}

fn raised_limits_text_box_package(outside: &str) -> Vec<u8> {
    let mut parts = parts(&text_box_package("", outside));
    let xml = String::from_utf8(parts.remove("word/document.xml").unwrap()).unwrap();
    let padding: String = (0..1100)
        .map(|index| format!(r#" w:budget{index}="x""#))
        .collect();
    let xml = xml.replacen("<w:body>", &format!("<w:body{padding}>"), 1);
    parts.insert("word/document.xml".to_owned(), xml.into_bytes());
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

#[test]
fn text_box_replacement_with_raised_limits_keeps_tracked_mark() {
    let marked = marked_paragraph();
    let wrapper = format!(r#"<x:wrapper xmlns:x="urn:probe">{marked}</x:wrapper>"#);
    let source = raised_limits_text_box_package(&wrapper);
    let limits = ParseLimits {
        max_attributes_per_element: 2048,
        ..ParseLimits::default()
    };
    let mut document = Document::open_with_limits(&source, &limits).unwrap();
    document
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let xml = document_xml(&document.save().unwrap());
    assert_eq!(xml.matches("<w:rPrChange").count(), 1);
    assert!(xml.contains("<w:t>Edited</w:t>"));
}

#[test]
fn text_box_replacement_with_raised_limits_refuses_losing_tracked_mark() {
    let source = raised_limits_text_box_package(&marked_paragraph());
    let limits = ParseLimits {
        max_attributes_per_element: 2048,
        ..ParseLimits::default()
    };
    let mut document = Document::open_with_limits(&source, &limits).unwrap();
    let result = document.replace_paragraph_text("1A000050", "Edited");
    assert!(matches!(result, Err(Error::UnsupportedParagraphEdit(_))));
    let xml = document_xml(&document.save().unwrap());
    assert_eq!(xml.matches("<w:rPrChange").count(), 1);
    assert!(xml.contains("<w:t>Boxed</w:t>"));
    assert!(!xml.contains("<w:t>Edited</w:t>"));
}

fn checkbox(id: u32, checked: bool) -> String {
    let (state, glyph) = if checked { (1, '☒') } else { (0, '☐') };
    format!(
        concat!(
            r#"<w:sdt><w:sdtPr><w:id w:val="{}"/><w14:checkbox><w14:checked w14:val="{}"/>"#,
            r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
            r#"<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>"#,
            r#"<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" "#,
            r#"w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>{}</w:t></w:r></w:sdtContent></w:sdt>"#
        ),
        id, state, glyph
    )
}

#[test]
fn ticked_checkboxes_save_in_the_body_and_in_a_cell() {
    let label = r#"<w:r w:rsidR="00A1B2C3"><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve"> Yes</w:t></w:r>"#;
    let body = |first, second| {
        format!(
            r#"{UNTOUCHED}<w:p w14:paraId="1A000070">{}{label}</w:p>{}"#,
            checkbox(11, first),
            CELL.replace(
                "<w:r><w:t>Cell text</w:t></w:r>",
                &format!("{}{label}", checkbox(12, second))
            )
        )
    };
    let source = package_with(&body(false, false));
    let tick = |id: u32| {
        json!({
            "op": "setCheckbox",
            "target": { "kind": "ooxmlId", "ooxmlId": id.to_string() },
            "checked": true,
        })
    };
    for (ids, first, second) in [
        (&[11][..], true, false),
        (&[12], false, true),
        (&[11, 12], true, true),
    ] {
        let mut document = Document::open(&source).unwrap();
        for id in ids {
            let batch = request(&document, json!([tick(*id)]));
            assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
        }
        let saved = document.save_report().unwrap();
        assert!(!saved.whole_model_write);
        assert_eq!(
            document_xml(&saved.bytes),
            document_xml(&package_with(&body(first, second)))
        );
        let reopened = Document::open(&saved.bytes).unwrap();
        assert_eq!(texts(&reopened), texts(&document));
        assert_eq!(document.model().body.content, reopened.model().body.content);
        document.model_mut();
        let xml = document_xml(&document.save().unwrap());
        assert_eq!(xml.matches(r#"w:hint="eastAsia""#).count(), 2);
    }
}

/// Word gives the slots of one box different fonts where the declared one lacks the character.
#[test]
fn a_tick_leaves_the_checkbox_beside_it_alone() {
    let font = r#"w:ascii="Segoe UI Symbol""#;
    let beside = checkbox(12, false).replace(r#"w:ascii="MS Gothic""#, font);
    // A paragraph without text would be read back from the saved file.
    let label = "<w:r><w:t>Yes</w:t></w:r>".to_owned();
    let boxes = [checkbox(11, false), label, beside].concat();
    let cell = boxes
        .replace(r#"w:id w:val="11""#, r#"w:id w:val="21""#)
        .replace(r#"w:id w:val="12""#, r#"w:id w:val="22""#);
    let source = package_with(&format!(
        r#"{UNTOUCHED}<w:p w14:paraId="1A000070">{boxes}</w:p>{}"#,
        CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", &cell)
    ));
    let mut document = Document::open(&source).unwrap();
    let steps = ["11", "21"].map(|id| {
        json!({
            "op": "setCheckbox",
            "target": { "kind": "ooxmlId", "ooxmlId": id },
            "checked": true,
        })
    });
    let batch = request(&document, json!(steps));
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    let saved = document.save().unwrap();
    assert_eq!(document_xml(&saved).matches(font).count(), 2);
    assert_eq!(document_xml(&saved).matches("☒").count(), 2);
    assert_eq!(
        document.model().body.content,
        Document::open(&saved).unwrap().model().body.content
    );
    document.model_mut();
    let xml = document_xml(&document.save().unwrap());
    assert_eq!(xml.matches(font).count(), 2);
}

#[test]
fn a_ticked_checkbox_names_the_font_its_style_gave_it() {
    let styles = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/></w:rPr></w:style>"#;
    let plain = checkbox(11, false)
        .split("<w:rPr>")
        .next()
        .unwrap()
        .to_owned();
    let body = format!(
        r#"<w:p w14:paraId="1A000070">{plain}<w:t>☐</w:t></w:r></w:sdtContent></w:sdt></w:p>"#
    );
    let mut document = Document::open(&package_with_styles(&body, Some(styles))).unwrap();
    let batch = request(
        &document,
        json!([{
            "op": "setCheckbox",
            "target": { "kind": "ooxmlId", "ooxmlId": "11" },
            "checked": true,
        }]),
    );
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    let saved = document.save().unwrap();
    assert!(document_xml(&saved).contains(r#"w:eastAsia="MS Gothic""#));
    assert_eq!(
        document.model().body.content,
        Document::open(&saved).unwrap().model().body.content
    );
}

#[test]
fn a_ticked_checkbox_that_shows_a_symbol_is_refused() {
    let symbol = checkbox(11, false)
        .replace("MS Gothic", "Wingdings")
        .replace("2612", "00FE")
        .replace("2610", "00A8")
        .replace(
            "<w:t>☐</w:t>",
            r#"<w:sym w:font="Wingdings" w:char="F0A8"/>"#,
        );
    let cell = CELL.replace("<w:r><w:t>Cell text</w:t></w:r>", &symbol);
    for body in [
        format!(r#"<w:p w14:paraId="1A000070">{symbol}</w:p>"#),
        cell,
    ] {
        let source = package_with(&[UNTOUCHED, &body].concat());
        let mut document = Document::open(&source).unwrap();
        let batch = request(
            &document,
            json!([{
                "op": "setCheckbox",
                "target": { "kind": "ooxmlId", "ooxmlId": "11" },
                "checked": true,
            }]),
        );
        assert!(matches!(
            document.apply_edits(&batch),
            Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
        ));
        assert_eq!(document.save().unwrap(), source);
    }
}

const PIXEL: &[u8] = &[
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
    0x89, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x78, 0xda, 0x63, 0x64, 0xf8, 0xcf, 0x50,
    0x0f, 0x00, 0x03, 0x86, 0x01, 0x80, 0x5a, 0x34, 0x7d, 0x6b, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
    0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
];

/// A line with a picture as Word saves it, a plain line, a table and a last line.
fn picture_package(extension: &str) -> Vec<u8> {
    let picture = format!(
        r#"<w:p w14:paraId="1A0000AA"><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="228600"/><wp:docPr id="8" name="Photo"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="8" name="Photo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPicture">{extension}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    );
    let last = r#"<w:p w14:paraId="1A000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#;
    let source = package_with(&[&picture, UNTOUCHED, CELL, last].concat());
    let mut parts: Vec<_> = parts(&source).into_iter().collect();
    for (name, bytes) in &mut parts {
        let (from, to) = match name.as_str() {
            "word/_rels/document.xml.rels" => (
                "</Relationships>",
                r#"<Relationship Id="rIdPicture" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#,
            ),
            "[Content_Types].xml" => (
                "<Override ",
                r#"<Default Extension="png" ContentType="image/png"/><Override "#,
            ),
            _ => continue,
        };
        *bytes = std::str::from_utf8(bytes)
            .unwrap()
            .replacen(from, to, 1)
            .into_bytes();
    }
    parts.push(("word/media/image1.png".to_owned(), PIXEL.to_vec()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_cell_is_edited_after_a_picture_was_deleted() {
    let own = r#"<a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/></a:ext></a:extLst>"#;
    let mut wrong = Vec::new();
    for (name, extension) in [("a bare picture", ""), ("a picture from Word", own)] {
        let source = picture_package(extension);
        let delete = json!({ "op": "deleteParagraphs", "story": "body", "firstParaId": "1A0000AA", "lastParaId": "1A0000AA" });
        let mut cell = insert_text("1A000040", "!");
        cell["target"]["story"] = json!("body:t0:r0c0");
        for steps in [
            vec![json!([delete, cell])],
            vec![json!([delete]), json!([cell])],
        ] {
            let batches = steps.len();
            let mut document = Document::open(&source).unwrap();
            for step in steps {
                let batch = request(&document, step);
                let result = document.apply_edits(&batch).map(|done| done.map(|_| ()));
                if !matches!(result, Ok(Ok(()))) {
                    wrong.push(format!("{name}, {batches} batch(es): {result:?}"));
                }
            }
            let xml = document_xml(&document.save().unwrap());
            if !xml.contains("Cell text!") || xml.contains("<w:drawing>") {
                wrong.push(format!(
                    "{name}, {batches} batch(es): the saved file lacks an edit"
                ));
            }
        }
    }
    assert!(wrong.is_empty(), "{wrong:#?}");
}
