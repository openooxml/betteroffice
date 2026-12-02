use betteroffice_docx::{
    ChangeItemKind, CompareOptions, Document, DocumentVersion, EditFailureCode, EditRequest, Error,
    SummaryOptions, compare_docx, summarize_compare,
};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#
);
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";

fn paragraph(id: &str, style: Option<&str>, text: &str) -> String {
    let properties = style
        .map(|style| format!(r#"<w:pPr><w:pStyle w:val="{style}"/></w:pPr>"#))
        .unwrap_or_default();
    format!(
        r#"<w:p w14:paraId="{id}" w14:textId="2B{id}">{properties}<w:r><w:t>{text}</w:t></w:r></w:p>"#
    )
}

fn package_with(due: &str) -> Vec<u8> {
    let body = [
        paragraph("1A000001", Some("Heading1"), "Plan"),
        paragraph("1A000002", None, "Opening remarks"),
        paragraph("1A000003", Some("Heading2"), "Schedule"),
        paragraph("1A000004", None, "First step"),
        paragraph("1A000005", None, &format!("Report is due by {due} noon")),
        paragraph("1A000006", None, "Closing remarks"),
    ]
    .concat();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn package() -> Vec<u8> {
    package_with("Friday")
}

fn edit(document: &mut Document, steps: Value) {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
}

fn target(para_id: &str) -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": para_id })
}

fn replace(para_id: &str, text: &str) -> Value {
    json!({ "op": "replaceText", "target": target(para_id), "text": text })
}

#[test]
fn a_batch_lists_one_item_per_changed_paragraph_with_a_location() {
    let mut document = Document::open(&package()).unwrap();
    let before = document.version();
    edit(
        &mut document,
        json!([
            replace("1A000005", "Report is due by Thursday noon"),
            replace("1A000002", "Opening words"),
            {
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000006" },
                "at": "end",
                "paragraphs": [{ "text": "Appendix" }],
            },
        ]),
    );
    let summary = document
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert!(!summary.truncated);
    assert_eq!(summary.counts.total, 3);
    assert_eq!(
        (
            summary.counts.modified,
            summary.counts.added,
            summary.counts.tracked
        ),
        (2, 1, 0)
    );
    let by_location = |location: &str| {
        summary
            .items
            .iter()
            .find(|item| item.location == location)
            .unwrap_or_else(|| panic!("{location}: {:?}", summary.items))
    };
    let due = by_location("§1.1 ¶2");
    assert_eq!(due.kind, ChangeItemKind::Modified);
    assert_eq!(due.before.as_deref(), Some("Friday"));
    assert_eq!(due.after.as_deref(), Some("Thursday"));
    assert_eq!(due.anchor.para_id.as_deref(), Some("1A000005"));
    assert!(!due.tracked);
    let opening = by_location("§1 ¶1");
    assert_eq!(opening.before.as_deref(), Some("remarks"));
    assert_eq!(opening.after.as_deref(), Some("words"));
    let appendix = by_location("§1.1 ¶4");
    assert_eq!(appendix.kind, ChangeItemKind::Added);
    assert_eq!(appendix.after.as_deref(), Some("Appendix"));
}

#[test]
fn the_current_version_and_a_reverted_edit_summarise_to_nothing() {
    let mut document = Document::open(&package()).unwrap();
    let before = document.version();
    let options = SummaryOptions::default();
    assert!(
        document
            .changes_since(&before, &options)
            .unwrap()
            .unwrap()
            .items
            .is_empty()
    );
    edit(&mut document, json!([replace("1A000004", "Changed")]));
    edit(&mut document, json!([replace("1A000004", "First step")]));
    let summary = document.changes_since(&before, &options).unwrap().unwrap();
    assert_eq!(summary.counts.total, 0);
}

#[test]
fn an_unknown_or_foreign_version_is_refused_as_stale() {
    let mut document = Document::open(&package()).unwrap();
    edit(&mut document, json!([replace("1A000004", "Changed")]));
    let foreign = Document::open(&package()).unwrap().version();
    for version in [DocumentVersion::from("nope"), foreign] {
        let refusal = document
            .changes_since(&version, &SummaryOptions::default())
            .unwrap()
            .unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
        assert_eq!(refusal.version, document.version());
    }
}

#[test]
fn only_the_recent_versions_are_summarised() {
    let mut document = Document::open(&package()).unwrap();
    let oldest = document.version();
    for round in 0..20 {
        edit(
            &mut document,
            json!([replace("1A000004", &format!("Round {round}"))]),
        );
    }
    let refusal = document
        .changes_since(&oldest, &SummaryOptions::default())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
}

#[test]
fn caps_set_truncated_and_clip_text_while_counts_stay_whole() {
    let mut document = Document::open(&package()).unwrap();
    let before = document.version();
    edit(
        &mut document,
        json!([
            replace("1A000002", "Opening a very long replacement paragraph"),
            replace("1A000004", "Second"),
            replace("1A000006", "Third"),
        ]),
    );
    let options = SummaryOptions {
        max_items: 2,
        max_text_chars: 8,
    };
    let summary = document.changes_since(&before, &options).unwrap().unwrap();
    assert!(summary.truncated);
    assert_eq!(summary.items.len(), 2);
    assert_eq!(summary.counts.total, 3);
    assert!(summary.items[0].after.as_deref().unwrap().ends_with('…'));
}

#[test]
fn a_suggested_edit_is_tracked_and_attributed_to_its_author() {
    let mut document = Document::open(&package()).unwrap();
    let before = document.version();
    edit(
        &mut document,
        json!([{
            "op": "replaceText",
            "target": target("1A000005"),
            "text": "Report is due by Thursday noon",
            "suggest": { "author": REVIEWER, "date": DATE },
        }]),
    );
    let summary = document
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(summary.items.len(), 1);
    let item = &summary.items[0];
    assert!(item.tracked);
    assert_eq!(item.author.as_deref(), Some(REVIEWER));
    assert_eq!(item.before.as_deref(), Some("Friday"));
    assert_eq!(item.after.as_deref(), Some("Thursday"));
    assert_eq!(summary.counts.tracked, 1);
}

#[test]
fn a_compare_result_summarises_to_the_tracked_changes_it_produced() {
    let original = package();
    let revised = package_with("Thursday");
    let options = CompareOptions::new(REVIEWER, DATE);
    let result = compare_docx(&original, &revised, &options).unwrap();
    let betteroffice_docx::CompareResult::Compared { changes, .. } = &result else {
        panic!("refused");
    };
    let summary = summarize_compare(&original, &result, &SummaryOptions::default()).unwrap();
    assert_eq!(changes.len(), 1);
    assert_eq!(summary.items.len(), 1);
    let item = &summary.items[0];
    assert!(item.tracked);
    assert_eq!(item.author.as_deref(), Some(REVIEWER));
    assert_eq!(item.location, "§1.1 ¶2");
    assert_eq!(
        item.before.as_deref(),
        Some(changes[0].original.text.as_str())
    );
    assert_eq!(
        item.after.as_deref(),
        Some(changes[0].revised.text.as_str())
    );
}

#[test]
fn a_refused_compare_has_no_summary() {
    let original = package();
    let result = compare_docx(
        &original,
        b"not a package",
        &CompareOptions::new(REVIEWER, DATE),
    )
    .unwrap();
    assert!(matches!(
        summarize_compare(&original, &result, &SummaryOptions::default()),
        Err(Error::CompareRefused)
    ));
}

#[test]
fn a_two_peer_summary_attributes_each_change_to_its_peer() {
    let source = package();
    let mut left = Document::open_collaborative(&source, 7).unwrap();
    let mut right = Document::open_collaborative(&source, 8).unwrap();
    let before = left.version();
    edit(&mut left, json!([replace("1A000002", "Left opening")]));
    edit(&mut right, json!([replace("1A000006", "Right closing")]));
    let diff = right
        .encode_diff_v1(&left.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(left.apply_update_v1(&diff).unwrap());
    let summary = left
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    let client = |para_id: &str| {
        summary
            .items
            .iter()
            .find(|item| item.anchor.para_id.as_deref() == Some(para_id))
            .unwrap()
            .client_id
    };
    assert_eq!(summary.items.len(), 2);
    assert_eq!(client("1A000002"), Some(7));
    assert_eq!(client("1A000006"), Some(8));
}

#[test]
fn an_update_carrying_two_peers_credits_neither() {
    let source = package();
    let mut left = Document::open_collaborative(&source, 7).unwrap();
    let mut right = Document::open_collaborative(&source, 8).unwrap();
    let mut relay = Document::open_collaborative(&source, 9).unwrap();
    edit(&mut left, json!([replace("1A000002", "Left opening")]));
    edit(&mut right, json!([replace("1A000006", "Right closing")]));
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1().unwrap())
        .unwrap();
    left.apply_update_v1(&to_left).unwrap();
    let before = relay.version();
    let both = left
        .encode_diff_v1(&relay.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(relay.apply_update_v1(&both).unwrap());
    let summary = relay
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(summary.items.len(), 2);
    assert!(summary.items.iter().all(|item| item.client_id.is_none()));
}
