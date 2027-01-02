use std::collections::BTreeMap;

use betteroffice_agents::docx::{
    AcceptOptions, GrepMatch, ProposalChangeKind, ProposalStatus, ProposeRequest,
};
use betteroffice_agents::{DocxAgentDocument, attach_docx, open_docx};
use betteroffice_docx::{ChangeTarget, Document, EditRequest, get_paragraph_text};
use ooxml_fidelity::{element_census, losses};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#
);
const AUTHOR: &str = "Agent";
const DATE: &str = "2026-01-01T00:00:00Z";

fn package() -> Vec<u8> {
    package_with("")
}

fn package_with(extra: &str) -> Vec<u8> {
    let body = [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:r><w:rPr><w:b/></w:rPr><w:t>Alpha bold</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000006" w14:textId="2B000006"><w:r><w:t>Eta plain</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000004" w14:textId="2B000004"><w:r><w:t>Delta untouched</w:t></w:r></w:p>"#,
        extra,
    ]
    .concat();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}><w:p w14:paraId="1A000009"><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#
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

fn paragraph(para_id: &str) -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": para_id })
}

fn append(para_id: &str, text: &str) -> Value {
    json!({ "op": "insertText", "target": paragraph(para_id), "at": "end", "text": text })
}

fn replace(para_id: &str, text: &str) -> Value {
    json!({ "op": "replaceText", "target": paragraph(para_id), "text": text })
}

fn suggested(mut step: Value) -> Value {
    step["suggest"] = json!({ "author": AUTHOR, "date": DATE });
    step
}

fn proposal(edits: Value) -> ProposeRequest {
    ProposeRequest {
        author: AUTHOR.to_owned(),
        note: None,
        edits: serde_json::from_value(edits).unwrap(),
    }
}

fn apply(document: &mut Document, steps: Value) {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
}

fn texts(document: &Document) -> Vec<String> {
    document
        .paragraphs()
        .into_iter()
        .map(get_paragraph_text)
        .collect()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove("word/document.xml").unwrap()).unwrap()
}

fn assert_untouched_kept(source: &[u8], saved: &[u8]) {
    let (before, after) = (parts(source), parts(saved));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    let lost = losses(&census(&before), &census(&after));
    assert!(lost.is_empty(), "{lost:?}");
}

fn tracked() -> AcceptOptions {
    AcceptOptions {
        tracked: true,
        date: Some(DATE.to_owned()),
    }
}

fn assert_stale(document: &mut DocxAgentDocument, id: &str, reference: &str) {
    let version = document.document().version();
    let saved = document.export(None).unwrap();
    let review = document.review(id).unwrap();
    assert_eq!(review.stale_refs, [reference]);
    let list = document.list_proposals().unwrap();
    assert_eq!(list.len(), 1);
    assert_eq!(list[0].stale_refs, [reference]);
    assert!(review.stale && list[0].stale);
    for error in [
        document.export(Some(id)).unwrap_err(),
        document.accept(id, &AcceptOptions::default()).unwrap_err(),
    ] {
        assert_eq!(error.code, "STALE_TARGET");
        assert_eq!(error.details, Some(json!({ "refs": [reference] })));
    }
    assert_eq!(document.document().version(), version);
    assert_eq!(document.export(None).unwrap(), saved);
    assert_eq!(document.review(id).unwrap(), review);
}

#[test]
fn a_document_with_proposals_is_send_and_sync() {
    fn send_sync<T: Send + Sync>() {}
    send_sync::<DocxAgentDocument>();
}

fn search(document: &DocxAgentDocument, text: &str) -> Vec<GrepMatch> {
    let query = serde_json::from_value(json!({ "query": text })).unwrap();
    document.grep(&query).unwrap().matches
}

#[test]
fn a_match_is_replaced_and_told_as_it_was_given() {
    let mut document = open_docx(&package()).unwrap();
    let found = search(&document, "plain");
    assert!(found[0].found.ends_with(":match1"));
    let read = document.read("1A000005", &Default::default()).unwrap();
    assert_eq!((read.revision, read.paragraph), (1, 2));
    let request = proposal(json!([
        { "match": found[1].found, "newText": "plane" },
        { "ref": "1A000005", "revision": 1, "oldText": "Epsilon", "newText": "Zeta" }
    ]));
    let wire = serde_json::to_value(&request).unwrap();
    assert_eq!(
        serde_json::from_value::<ProposeRequest>(wire).unwrap(),
        request
    );
    let proposed = document.propose(request).unwrap();
    assert_eq!(
        serde_json::to_value(&proposed.changes).unwrap(),
        json!([
            {
                "ref": found[1].reference, "revision": 1, "kind": "changed", "story": "body",
                "paragraph": 3, "start": 4, "oldText": "plain", "newText": "plane"
            },
            {
                "ref": "1A000005", "revision": 1, "kind": "changed", "story": "body",
                "paragraph": 2, "start": 0, "oldText": "Epsilon", "newText": "Zeta"
            }
        ])
    );
    assert_eq!(document.review(&proposed.id).unwrap(), proposed);
    document
        .accept(&proposed.id, &AcceptOptions::default())
        .unwrap();
    assert_eq!(
        texts(document.document()),
        ["Alpha bold", "Zeta plain", "Eta plane", "Delta untouched"]
    );
}

#[test]
fn a_match_stays_until_its_own_paragraph_changes() {
    let mut document = open_docx(&package()).unwrap();
    let found = search(&document, "plain");
    let edit = |one: &GrepMatch| proposal(json!([{ "match": one.found, "newText": "plane" }]));
    let id = document.propose(edit(&found[0])).unwrap().id;
    document.accept(&id, &AcceptOptions::default()).unwrap();
    let id = document.propose(edit(&found[1])).unwrap().id;
    document.accept(&id, &AcceptOptions::default()).unwrap();
    for one in &found {
        let error = document.propose(edit(one)).unwrap_err();
        assert_eq!(error.code, "STALE_TARGET");
        assert_eq!(
            error.details,
            Some(json!({ "refs": [one.reference], "pointer": "/edits/0" }))
        );
        let read = document.read(&one.reference, &Default::default()).unwrap();
        assert_eq!(read.revision, 2);
    }
    let bold = json!([{
        "op": "formatText", "target": paragraph("1A000005"), "set": { "bold": true }
    }]);
    apply(document.document_mut(), bold);
    let read = document.read("1A000005", &Default::default()).unwrap();
    assert_eq!(read.revision, 3);
}

#[test]
fn a_match_ends_when_its_line_is_parted_again() {
    let lines = r#"<w:p w14:paraId="1A000010"><w:pPr><w:rPr><w:del w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Go</w:t></w:r></w:p><w:p w14:paraId="1A000011"><w:r><w:t>Go</w:t></w:r></w:p>"#;
    let mut document = open_docx(&package_with(lines)).unwrap();
    let found = search(&document, "Go");
    assert_eq!(found[0].reference, found[1].reference);
    let parted = ChangeTarget::Revision("7".into());
    document.document_mut().reject_change(&parted).unwrap();
    for one in &found {
        let edit = json!([{ "match": one.found, "newText": "Stop" }]);
        let error = document.propose(proposal(edit)).unwrap_err();
        assert_eq!(error.code, "STALE_TARGET");
    }
}

#[test]
fn an_edit_of_a_header_is_refused_for_what_it_is() {
    let same = r#"<w:p w14:paraId="1A000009"><w:r><w:t>Body</w:t></w:r></w:p>"#;
    for extra in ["", same] {
        let source = package_with(extra);
        let mut document = open_docx(&source).unwrap();
        let found = search(&document, "Header").remove(0);
        let target = json!({ "kind": "paragraph", "story": found.story, "paraId": "1A000009" });
        for edit in [
            json!({ "match": found.found, "newText": "Page" }),
            json!({ "op": "insertText", "target": target, "at": "end", "text": "!" }),
        ] {
            let error = document.propose(proposal(json!([edit]))).unwrap_err();
            assert_eq!(error.code, "UNSUPPORTED", "{error:?}");
            assert!(!format!("{error:?}").contains("not found"), "{error:?}");
        }
        assert!(document.list_proposals().unwrap().is_empty());
        assert_eq!(document.export(None).unwrap(), source);
    }
}

#[test]
fn what_is_missing_is_told_as_missing() {
    let twice = r#"<w:p w14:paraId="1A000005"><w:r><w:t>Theta</w:t></w:r></w:p>"#;
    let mut document = open_docx(&package_with(twice)).unwrap();
    let renamed = search(&document, "Theta").remove(0).reference;
    assert_ne!(renamed, "1A000005");
    let nowhere = |story: &str, id: &str| {
        let within = json!({ "kind": "paragraph", "story": story, "paraId": id });
        let target = json!({
            "kind": "search", "text": "nowhere", "within": within, "view": "accepted"
        });
        json!({ "op": "replaceText", "target": target, "text": "!" })
    };
    let header = search(&document, "Header").remove(0).story;
    for edit in [
        append("0F0F0F0F", "!"),
        nowhere("body", "1A000005"),
        nowhere("body", &renamed),
        nowhere(&header, "1A000009"),
        json!({
            "op": "deleteParagraphs", "story": "body",
            "firstParaId": "1A000005", "lastParaId": "0F0F0F0F"
        }),
    ] {
        let error = document.propose(proposal(json!([edit]))).unwrap_err();
        assert_eq!(error.code, "missing-target", "{error:?}");
    }
}

#[test]
fn what_one_document_names_is_unknown_in_another() {
    let source = package();
    let mut one = open_docx(&source).unwrap();
    let mut other = open_docx(&source).unwrap();
    let edit = |found: &str| proposal(json!([{ "match": found, "newText": "plane" }]));
    let [mine, foreign] = [&one, &other].map(|file| search(file, "plain").remove(0).found);
    let error = one.propose(edit(&foreign)).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_MATCH");
    let mine = one.propose(edit(&mine)).unwrap().id;
    let foreign = other.propose(edit(&foreign)).unwrap().id;
    let refused = [
        one.review(&foreign).unwrap_err(),
        one.accept(&foreign, &AcceptOptions::default()).unwrap_err(),
        one.reject(&foreign).unwrap_err(),
        one.discard(&foreign).unwrap_err(),
        one.export(Some(&foreign)).unwrap_err(),
    ];
    for error in refused {
        assert_eq!(error.code, "UNKNOWN_PROPOSAL");
    }
    let page = |file: &DocxAgentDocument, cursor: Option<&str>| {
        let options = json!({ "query": "plain", "limit": 1, "cursor": cursor });
        file.grep(&serde_json::from_value(options).unwrap())
    };
    let cursor = page(&other, None).unwrap().next_cursor;
    let error = page(&one, cursor.as_deref()).unwrap_err();
    assert_eq!(error.code, "STALE_CURSOR");
    one.accept(&mine, &AcceptOptions::default()).unwrap();
    assert_eq!(texts(one.document())[1], "Epsilon plane");
    assert_eq!(texts(other.document())[1], "Epsilon plain");
}

#[test]
fn short_edits_are_refused_by_name() {
    let mut document = open_docx(&package()).unwrap();
    let found = search(&document, "plain").remove(0).found;
    let exact = |old: &str, new: &str, more: Value| {
        let mut edit = json!({
            "ref": "1A000005", "revision": 1, "oldText": old, "newText": new
        });
        edit.as_object_mut()
            .unwrap()
            .extend(more.as_object().unwrap().clone());
        edit
    };
    let long = "x".repeat(16_000);
    for (edit, code) in [
        (json!({ "match": "m9", "newText": "a" }), "UNKNOWN_MATCH"),
        (
            json!({ "match": found, "newText": "a\nb" }),
            "INVALID_ARGUMENT",
        ),
        (json!({ "match": found, "newText": "plain" }), "NO_CHANGE"),
        (json!({ "match": found, "newText": long }), "EDIT_LIMIT"),
        (
            json!({ "paragraph": "1A000005", "revision": 1, "newText": "a" }),
            "TEXT_MISMATCH",
        ),
        (
            json!({ "paragraph": "nowhere", "revision": 1, "newText": "a" }),
            "UNKNOWN_REF",
        ),
        (exact("Eps", "a", json!({ "revision": 2 })), "STALE_TARGET"),
        (exact("psi", "a", json!({ "start": 0 })), "TEXT_MISMATCH"),
        (exact("Alpha", "a", json!({})), "TEXT_MISMATCH"),
        (exact("i", "a", json!({})), "AMBIGUOUS_TEXT"),
        (exact("", "a", json!({})), "INVALID_ARGUMENT"),
    ] {
        let error = document.propose(proposal(json!([edit]))).unwrap_err();
        assert_eq!(error.code, code, "{edit}");
        let pointer = error.details.unwrap()["pointer"].clone();
        assert!(pointer.as_str().unwrap().starts_with("/edits/0"), "{edit}");
    }
    let beside = json!([
        { "match": found, "newText": "a" },
        exact(" ", "b", json!({ "start": 7 }))
    ]);
    let error = document.propose(proposal(beside)).unwrap_err();
    assert_eq!(error.code, "OVERLAPPING_EDITS");
    assert!(document.list_proposals().unwrap().is_empty());
}

#[test]
fn proposing_and_previewing_leave_the_document_unchanged() {
    let source = package();
    let mut document = open_docx(&source).unwrap();
    let version = document.document().version();
    let request = json!({ "author": AUTHOR, "edits": [append("1A000005", " more")] });
    let parsed: ProposeRequest = serde_json::from_value(request.clone()).unwrap();
    assert_eq!(serde_json::to_value(&parsed).unwrap(), request);
    let proposed = document.propose(parsed).unwrap();
    assert_eq!(
        serde_json::to_value(&proposed).unwrap(),
        json!({
            "id": proposed.id, "author": AUTHOR, "note": "", "status": "pending",
            "version": version.to_string(), "stale": false,
            "changes": [{
                "kind": "changed", "story": "body", "paragraph": 2, "ref": "1A000005",
                "revision": 1, "start": 13, "oldText": "", "newText": " more"
            }],
            "staleRefs": [],
        })
    );
    assert_eq!(document.review(&proposed.id).unwrap(), proposed);
    let list = document.list_proposals().unwrap();
    assert_eq!(list.len(), 1);
    assert_eq!(list[0].id, proposed.id);
    assert_eq!(list[0].changes, 1);
    let preview = document.export(Some(&proposed.id)).unwrap();
    assert_eq!(
        texts(&Document::open(&preview).unwrap()),
        [
            "Alpha bold",
            "Epsilon plain more",
            "Eta plain",
            "Delta untouched"
        ]
    );
    assert_eq!(document.document().version(), version);
    assert_eq!(document.export(None).unwrap(), source);
    assert_eq!(texts(document.document())[1], "Epsilon plain");
}

#[test]
fn requests_round_trip_guards_runs_and_suggestions() {
    let request = json!({
        "author": AUTHOR, "note": "Check these",
        "edits": [
            {
                "op": "replaceText", "target": paragraph("1A000005"),
                "expect": { "text": "old" }, "runs": [{ "text": "new" }],
                "suggest": { "author": AUTHOR, "date": DATE },
            },
            {
                "op": "insertParagraphs", "target": { "story": "body", "paraId": "1A000001" },
                "at": "end", "paragraphs": [{ "runs": [{ "text": "x" }] }, { "text": "" }],
            },
        ],
    });
    let parsed: ProposeRequest = serde_json::from_value(request.clone()).unwrap();
    assert_eq!(serde_json::to_value(parsed).unwrap(), request);
}

#[test]
fn changes_trim_whole_graphemes_and_count_utf16_units() {
    let mut document = open_docx(&package()).unwrap();
    apply(
        document.document_mut(),
        json!([replace("1A000005", "😀a\u{301} end")]),
    );
    let proposed = document
        .propose(proposal(json!([replace("1A000005", "😀a\u{308} end")])))
        .unwrap();
    let change = &proposed.changes[0];
    assert_eq!(change.start, 2);
    assert_eq!(change.old_text, "a\u{301}");
    assert_eq!(change.new_text, "a\u{308}");
}

#[test]
fn inserted_and_deleted_paragraphs_are_reported() {
    let mut document = open_docx(&package()).unwrap();
    let proposed = document
        .propose(proposal(json!([
            {
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000001" },
                "at": "end",
                "paragraphs": [{ "text": "New" }],
            },
            {
                "op": "deleteParagraphs", "story": "body",
                "firstParaId": "1A000006", "lastParaId": "1A000006",
            },
        ])))
        .unwrap();
    let changes: Vec<_> = proposed
        .changes
        .iter()
        .map(|change| {
            (
                change.kind,
                change.old_text.as_str(),
                change.new_text.as_str(),
            )
        })
        .collect();
    assert_eq!(
        changes,
        [
            (ProposalChangeKind::Inserted, "", "New"),
            (ProposalChangeKind::Deleted, "Eta plain", ""),
        ]
    );
    let preview = document.export(Some(&proposed.id)).unwrap();
    let result = document
        .accept(&proposed.id, &AcceptOptions::default())
        .unwrap();
    assert_eq!(result.changes, 2);
    assert_eq!(document.export(None).unwrap(), preview);
    assert_eq!(
        texts(document.document()),
        ["Alpha bold", "New", "Epsilon plain", "Delta untouched"]
    );
}

#[test]
fn a_plain_acceptance_saves_as_the_same_batch_applied_directly() {
    let source = package();
    let steps = json!([
        append("1A000005", " more"),
        replace("1A000001", "Alpha new")
    ]);
    let mut direct = Document::open(&source).unwrap();
    apply(&mut direct, steps.clone());

    let mut document = open_docx(&source).unwrap();
    let id = document.propose(proposal(steps)).unwrap().id;
    let version = document.document().version();
    let preview = document.export(Some(&id)).unwrap();
    let accepted = document.accept(&id, &AcceptOptions::default()).unwrap();
    assert_eq!(accepted.id, id);
    assert_eq!(accepted.status, ProposalStatus::Accepted);
    assert_eq!(accepted.changes, 2);
    assert!(!accepted.tracked);
    assert_ne!(document.document().version(), version);
    let saved = document.export(None).unwrap();
    assert_eq!(saved, preview);
    assert_eq!(saved, direct.save().unwrap());
    assert_eq!(
        texts(document.document())[..2],
        ["Alpha new", "Epsilon plain more"]
    );
    assert_untouched_kept(&source, &saved);
}

#[test]
fn a_tracked_acceptance_saves_attributed_revisions() {
    let source = package();
    let steps = json!([append("1A000005", " more"), replace("1A000006", "Theta")]);
    let mut direct = Document::open(&source).unwrap();
    let suggesting: Vec<Value> = steps
        .as_array()
        .unwrap()
        .iter()
        .cloned()
        .map(suggested)
        .collect();
    apply(&mut direct, json!(suggesting));

    let mut document = open_docx(&source).unwrap();
    let id = document.propose(proposal(steps)).unwrap().id;
    for (tracked, date) in [
        (true, None),
        (true, Some("")),
        (true, Some("2026-02-29")),
        (true, Some("not a date")),
        (false, Some(DATE)),
    ] {
        let options = AcceptOptions {
            tracked,
            date: date.map(str::to_owned),
        };
        let error = document.accept(&id, &options).unwrap_err();
        assert_eq!(error.code, "INVALID_ARGUMENT");
        assert_eq!(document.export(None).unwrap(), source);
    }
    let options = AcceptOptions {
        tracked: true,
        date: Some("2026-01-01".to_owned()),
    };
    let accepted = document.accept(&id, &options).unwrap();
    assert!(accepted.tracked);
    let saved = document.export(None).unwrap();
    assert_eq!(saved, direct.save().unwrap());
    let xml = document_xml(&saved);
    assert!(
        xml.matches("<w:ins ").count() >= 2 && xml.contains("<w:del "),
        "{xml}"
    );
    assert!(
        xml.contains(&format!(r#"w:author="{AUTHOR}" w:date="{DATE}""#)),
        "{xml}"
    );
    assert_untouched_kept(&source, &saved);
}

#[test]
fn closed_proposals_stay_reviewable_until_discarded() {
    for status in [ProposalStatus::Rejected, ProposalStatus::Accepted] {
        let source = package();
        let mut document = open_docx(&source).unwrap();
        let version = document.document().version();
        let request = proposal(json!([append("1A000005", " more")]));
        let proposed = document.propose(request.clone()).unwrap();
        let id = &proposed.id;
        if status == ProposalStatus::Rejected {
            let rejected = document.reject(id).unwrap();
            assert_eq!(rejected.id, *id);
            assert_eq!(rejected.status, status);
            assert_eq!(document.document().version(), version);
            assert_eq!(document.export(None).unwrap(), source);
        } else {
            document.accept(id, &AcceptOptions::default()).unwrap();
        }
        let review = document.review(id).unwrap();
        assert_eq!(review.status, status);
        assert!(review.stale_refs.is_empty());
        assert_eq!(review.changes, proposed.changes);
        let list = document.list_proposals().unwrap();
        assert_eq!(list[0].status, status);
        assert!(list[0].stale_refs.is_empty());
        for error in [
            document.reject(id).unwrap_err(),
            document.accept(id, &AcceptOptions::default()).unwrap_err(),
            document.export(Some(id)).unwrap_err(),
            #[cfg(feature = "raster")]
            document.render(1, Some(id)).unwrap_err(),
        ] {
            assert_eq!(error.code, "PROPOSAL_CLOSED");
        }
        let pending = document.propose(request).unwrap();
        document.discard(&pending.id).unwrap();
        assert_eq!(document.list_proposals().unwrap().len(), 1);
        document.discard(id).unwrap();
        assert!(document.list_proposals().unwrap().is_empty());
        for error in [
            document.accept(id, &AcceptOptions::default()).unwrap_err(),
            document.export(Some(id)).unwrap_err(),
            document.review(id).unwrap_err(),
            document.discard(id).unwrap_err(),
            document.reject(id).unwrap_err(),
        ] {
            assert_eq!(error.code, "UNKNOWN_PROPOSAL");
            assert_eq!(error.details, Some(json!({ "id": id })));
        }
    }
}

#[test]
fn an_edit_to_a_target_preserves_the_review_and_blocks_acceptance() {
    let mut document = open_docx(&package()).unwrap();
    let proposed = document
        .propose(proposal(json!([replace("1A000005", "Omega")])))
        .unwrap();
    apply(
        document.document_mut(),
        json!([append("1A000005", " meanwhile")]),
    );
    assert_stale(&mut document, &proposed.id, "1A000005");
    assert_eq!(
        document.review(&proposed.id).unwrap().changes,
        proposed.changes
    );
    assert_eq!(texts(document.document())[1], "Epsilon plain meanwhile");
}

#[test]
fn an_edit_elsewhere_keeps_the_proposal_fresh() {
    let mut document = open_docx(&package()).unwrap();
    let id = document
        .propose(proposal(json!([replace("1A000005", "Omega")])))
        .unwrap()
        .id;
    apply(
        document.document_mut(),
        json!([append("1A000006", " elsewhere"), append("1A000001", " too")]),
    );
    assert!(document.list_proposals().unwrap()[0].stale_refs.is_empty());
    let preview = document.export(Some(&id)).unwrap();
    document.accept(&id, &AcceptOptions::default()).unwrap();
    assert_eq!(document.export(None).unwrap(), preview);
    assert_eq!(
        texts(document.document())[..3],
        ["Alpha bold too", "Omega", "Eta plain elsewhere"]
    );
}

#[test]
fn joining_the_preceding_paragraph_changes_the_reviewed_target() {
    let package = |mark: &str| {
        package_with(&format!(
            r#"<w:p w14:paraId="1A000007">{mark}<w:r><w:t>First</w:t></w:r></w:p><w:p w14:paraId="1A000008"><w:r><w:t>Second</w:t></w:r></w:p>"#
        ))
    };
    let mut document = open_docx(&package("")).unwrap();
    let proposed = document
        .propose(proposal(json!([append("1A000008", "!")])))
        .unwrap();
    let deletion = r#"<w:pPr><w:rPr><w:del w:id="3" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
    *document.document_mut() = Document::open(&package(deletion)).unwrap();
    assert_stale(&mut document, &proposed.id, "1A000008");
}

fn bold_search(text: &str) -> Value {
    json!({
        "op": "formatText",
        "target": {
            "kind": "search",
            "text": text,
            "within": { "kind": "story", "story": "body" },
            "view": "accepted",
        },
        "set": { "bold": true },
    })
}

#[test]
fn a_target_the_proposal_leaves_unchanged_still_goes_stale() {
    let mut document = open_docx(&package()).unwrap();
    let id = document
        .propose(proposal(json!([
            replace("1A000005", "Omega"),
            bold_search("Alpha bold"),
        ])))
        .unwrap()
        .id;
    assert!(document.list_proposals().unwrap()[0].stale_refs.is_empty());
    apply(
        document.document_mut(),
        json!([{ "op": "formatText", "target": paragraph("1A000001"), "clear": ["bold"] }]),
    );
    assert_stale(&mut document, &id, "1A000001");
}

fn delete_span() -> Value {
    json!([{
        "op": "deleteParagraphs", "story": "body",
        "firstParaId": "1A000005", "lastParaId": "1A000006",
    }])
}

fn insert_after(para_id: &str, text: &str) -> Value {
    json!([{
        "op": "insertParagraphs",
        "target": { "story": "body", "paraId": para_id },
        "at": "end",
        "paragraphs": [{ "text": text }],
    }])
}

#[test]
fn a_paragraph_inserted_into_a_deleted_span_makes_the_proposal_stale() {
    let mut document = open_docx(&package()).unwrap();
    let id = document.propose(proposal(delete_span())).unwrap().id;
    apply(
        document.document_mut(),
        insert_after("1A000005", "Unreviewed"),
    );
    let inserted = document.document().paragraphs()[2].para_id.clone().unwrap();
    assert_stale(&mut document, &id, &inserted);
}

#[test]
fn an_edit_outside_a_deleted_span_keeps_the_proposal_fresh() {
    let mut document = open_docx(&package()).unwrap();
    let id = document.propose(proposal(delete_span())).unwrap().id;
    apply(document.document_mut(), insert_after("1A000001", "Before"));
    apply(document.document_mut(), insert_after("1A000006", "After"));
    apply(
        document.document_mut(),
        json!([append("1A000004", " edited")]),
    );
    assert!(document.list_proposals().unwrap()[0].stale_refs.is_empty());
    document.accept(&id, &AcceptOptions::default()).unwrap();
    assert_eq!(
        texts(document.document()),
        ["Alpha bold", "Before", "After", "Delta untouched edited"]
    );
}

#[test]
fn refused_proposals_leave_no_state() {
    let source = package();
    let mut document = open_docx(&source).unwrap();
    let version = document.document().version();
    let error = document
        .propose(proposal(json!([append("1AFFFFFF", "x")])))
        .unwrap_err();
    assert_eq!(error.code, "missing-target");
    let details = error.details.unwrap();
    assert_eq!(details["stepIndex"], 0);
    assert_eq!(details["target"]["paraId"], "1AFFFFFF");
    let noop = proposal(json!([replace("1A000005", "Epsilon plain")]));
    assert_eq!(document.propose(noop).unwrap_err().code, "NO_CHANGE");
    let oversized = proposal(json!([append("1A000005", &"x".repeat(1_048_577))]));
    let error = document.propose(oversized).unwrap_err();
    assert_eq!(error.code, "limit-exceeded");
    assert_eq!(error.details.unwrap()["code"], "limit-exceeded");
    for step in [
        json!({
            "op": "setSectionProperties", "section": "final",
            "properties": { "margins": { "left": 1800 } },
        }),
        json!({
            "op": "insertSectionBreakAfter",
            "target": { "story": "body", "paraId": "1A000001" },
            "kind": "nextPage",
        }),
    ] {
        let error = document.propose(proposal(json!([step]))).unwrap_err();
        assert_eq!(error.code, "UNSUPPORTED");
    }
    assert!(document.list_proposals().unwrap().is_empty());
    let proposed = document
        .propose(proposal(insert_after("1A000005", "New")))
        .unwrap();
    assert!(proposed.id.ends_with(":proposal1"));
    let error = document.accept(&proposed.id, &tracked()).unwrap_err();
    assert_eq!(error.code, "unsupported");
    assert_eq!(document.review(&proposed.id).unwrap(), proposed);
    assert_eq!(document.document().version(), version);
    assert_eq!(document.export(None).unwrap(), source);
}

#[test]
fn a_range_holding_a_tracked_change_is_refused() {
    let tracked = r#"<w:p w14:paraId="1A000003"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#;
    let mut document = open_docx(&package_with(tracked)).unwrap();
    let error = document
        .propose(proposal(json!([replace("1A000003", "Zeta")])))
        .unwrap_err();
    assert_eq!(error.code, "TRACKED_REVISION_CONFLICT");
    let conflicts = error.details.unwrap();
    assert_eq!(conflicts["conflicts"][0]["ref"], "1A000003");
    assert_eq!(conflicts["conflicts"][0]["author"], "Source");
    assert!(document.list_proposals().unwrap().is_empty());
}

#[test]
fn a_conflict_names_every_change_in_its_paragraph() {
    let tracked = r#"<w:p w14:paraId="1A000002"><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="10" w:author="Neighbour" w:date="2025-01-01T00:00:00Z"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Before</w:t></w:r></w:p><w:p w14:paraId="1A000003"><w:r><w:t>AAAA</w:t></w:r><w:del w:id="11" w:author="Other" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>0123456789</w:delText></w:r></w:del><w:r><w:t>DDDD</w:t></w:r><w:ins w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>CC</w:t></w:r></w:ins></w:p>"#;
    let mut document = open_docx(&package_with(tracked)).unwrap();
    let at = |offset: u32| json!({ "paraId": "1A000003", "offset": offset });
    let step = json!({
        "op": "replaceText",
        "target": {
            "kind": "range", "story": "body",
            "start": at(8), "end": at(10), "view": "accepted",
        },
        "text": "EE",
    });
    let error = document.propose(proposal(json!([step]))).unwrap_err();
    assert_eq!(error.code, "TRACKED_REVISION_CONFLICT");
    let details = error.details.unwrap();
    let authors: Vec<_> = details["conflicts"]
        .as_array()
        .unwrap()
        .iter()
        .map(|conflict| conflict["author"].as_str().unwrap())
        .collect();
    assert_eq!(authors, ["Other", "Source"]);
}

#[test]
fn a_conflict_names_the_revised_mark_before_its_paragraph() {
    let tracked = r#"<w:p w14:paraId="1A000002"><w:pPr><w:rPr><w:del w:id="10" w:author="Source" w:date="2025-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Before</w:t></w:r></w:p><w:p w14:paraId="1A000003"><w:r><w:t>Clean</w:t></w:r></w:p>"#;
    let mut document = open_docx(&package_with(tracked)).unwrap();
    let error = document
        .propose(proposal(json!([replace("1A000003", "Other")])))
        .unwrap_err();
    assert_eq!(error.code, "TRACKED_REVISION_CONFLICT");
    let details = error.details.unwrap();
    assert_eq!(details["conflicts"][0]["ref"], "1A000002");
    assert_eq!(details["conflicts"][0]["kind"], "pPrDel");
}

#[test]
fn changed_paragraphs_keep_their_number_in_the_current_document() {
    let mut document = open_docx(&package()).unwrap();
    let mut edits = insert_after("1A000001", "New");
    edits.as_array_mut().unwrap().push(append("1A000005", "!"));
    let proposed = document.propose(proposal(edits)).unwrap();
    let numbers: Vec<_> = proposed
        .changes
        .iter()
        .map(|change| (change.kind, change.paragraph))
        .collect();
    assert_eq!(
        numbers,
        [
            (ProposalChangeKind::Inserted, 2),
            (ProposalChangeKind::Changed, 2),
        ]
    );
}

#[test]
fn a_formatting_change_is_reported_as_one() {
    let mut document = open_docx(&package()).unwrap();
    let proposed = document
        .propose(proposal(json!([bold_search("Eta plain")])))
        .unwrap();
    let [change] = proposed.changes.as_slice() else {
        panic!("{:?}", proposed.changes);
    };
    assert_eq!(change.kind, ProposalChangeKind::Formatted);
    assert_eq!(change.reference, "1A000006");
}

#[test]
fn a_proposal_starts_from_text_replaced_before_it() {
    let mut document = open_docx(&package()).unwrap();
    document
        .document_mut()
        .replace_paragraph_text("1A000005", "Changed")
        .unwrap();
    let proposed = document
        .propose(proposal(json!([append("1A000005", " again")])))
        .unwrap();
    assert_eq!(proposed.changes[0].start, "Changed".len());
    let preview = document.export(Some(&proposed.id)).unwrap();
    document
        .accept(&proposed.id, &AcceptOptions::default())
        .unwrap();
    assert_eq!(texts(document.document())[1], "Changed again");
    assert_eq!(document.export(None).unwrap(), preview);
}

#[test]
fn proposal_limits_count_utf16_units_and_steps() {
    let extra: String = (0..32)
        .map(|n| format!(r#"<w:p w14:paraId="2A{n:06X}"><w:r><w:t>X</w:t></w:r></w:p>"#))
        .collect();
    let mut document = open_docx(&package_with(&extra)).unwrap();
    let edits: Vec<_> = (0..32)
        .map(|n| append(&format!("2A{n:06X}"), "y"))
        .collect();
    let mut request = proposal(json!(edits));
    request.author = "😀".repeat(100);
    request.note = Some(format!("x{}y", "😀".repeat(999)));
    let mut too_many = request.clone();
    too_many.edits.push(request.edits[0].clone());
    for invalid in [
        proposal(json!([])),
        too_many,
        ProposeRequest {
            author: String::new(),
            ..request.clone()
        },
        ProposeRequest {
            author: " ".to_owned(),
            ..request.clone()
        },
        ProposeRequest {
            author: "A\u{1}".to_owned(),
            ..request.clone()
        },
        proposal(json!([suggested(append("2A000000", "y"))])),
        ProposeRequest {
            author: format!("{}x", request.author),
            ..request.clone()
        },
        ProposeRequest {
            note: Some(format!("{}x", "😀".repeat(1000))),
            ..request.clone()
        },
    ] {
        let error = document.propose(invalid).unwrap_err();
        assert_eq!(error.code, "INVALID_ARGUMENT");
    }
    assert!(document.list_proposals().unwrap().is_empty());
    let proposed = document.propose(request).unwrap();
    assert_eq!(proposed.changes.len(), 32);
    let list = document.list_proposals().unwrap();
    assert_eq!(list[0].note, format!("x{}", "😀".repeat(59)));
    assert_eq!(list[0].author, proposed.author);
}

#[test]
fn the_oldest_closed_proposal_makes_room_at_capacity() {
    let mut document = open_docx(&package()).unwrap();
    let request = proposal(json!([append("1A000005", "x")]));
    let ids = [(); 64].map(|()| document.propose(request.clone()).unwrap().id);
    let error = document.propose(request.clone()).unwrap_err();
    assert_eq!(error.code, "PROPOSAL_LIMIT");
    document.reject(&ids[2]).unwrap();
    document.reject(&ids[1]).unwrap();
    assert_eq!(document.list_proposals().unwrap().len(), 64);
    let next = document.propose(request).unwrap().id;
    assert!(next.ends_with(":proposal65"));
    let list = document.list_proposals().unwrap();
    assert_eq!(list.len(), 64);
    assert_eq!([&list[0].id, &list[1].id], [&ids[0], &ids[2]]);
    assert_eq!(list[1].status, ProposalStatus::Rejected);
}

#[test]
fn session_reads_and_edits_fail_after_direct_model_access() {
    let mut document = open_docx(&package()).unwrap();
    let request = proposal(json!([append("1A000005", " more")]));
    let id = document.propose(request.clone()).unwrap().id;
    document.document_mut().model_mut();
    for error in [
        document.propose(request).unwrap_err(),
        document.list_proposals().unwrap_err(),
        document.review(&id).unwrap_err(),
        document.accept(&id, &AcceptOptions::default()).unwrap_err(),
        document.export(Some(&id)).unwrap_err(),
        #[cfg(feature = "raster")]
        document.render(1, Some(&id)).unwrap_err(),
    ] {
        assert_eq!(error.code, "UNSUPPORTED");
        assert!(error.message.contains("editing session"));
    }
    document.discard(&id).unwrap();
    assert!(document.list_proposals().unwrap().is_empty());
}

fn replica(source: &[u8], client: u64) -> DocxAgentDocument {
    attach_docx(Document::open_collaborative(source, client).unwrap())
}

fn sync(from: &DocxAgentDocument, to: &mut DocxAgentDocument) {
    let vector = to.document().encode_state_vector_v1().unwrap();
    let diff = from.document().encode_diff_v1(&vector).unwrap();
    assert!(to.document_mut().apply_update_v1(&diff).unwrap());
}

#[test]
fn an_accepted_proposal_reaches_a_collaborating_replica() {
    let source = package();
    let mut a = replica(&source, 7);
    let mut b = replica(&source, 8);
    let request = proposal(json!([replace("1A000005", "Omega")]));
    let id = a.propose(request.clone()).unwrap().id;
    assert!(b.list_proposals().unwrap().is_empty());
    assert_eq!(
        a.document().encode_state_vector_v1().unwrap(),
        b.document().encode_state_vector_v1().unwrap()
    );
    let other = b.propose(request).unwrap();
    a.accept(&id, &tracked()).unwrap();
    sync(&a, &mut b);
    assert_stale(&mut b, &other.id, "1A000005");
    assert_eq!(texts(a.document()), texts(b.document()));
    let saved = a.export(None).unwrap();
    assert_eq!(saved, b.export(None).unwrap());
    assert!(document_xml(&saved).contains(&format!(r#"w:author="{AUTHOR}""#)));
    assert_untouched_kept(&source, &saved);
}

#[test]
fn an_inserted_paragraph_uses_its_model_id_through_acceptance() {
    let mut document = open_docx(&package()).unwrap();
    apply(document.document_mut(), insert_after("1A000001", "New"));
    let id = document.document().paragraphs()[1].para_id.clone().unwrap();
    let request = proposal(json!([append(&id, " more")]));
    let proposed = document.propose(request).unwrap();
    assert_eq!(proposed.changes[0].reference, id);
    assert_eq!(proposed.changes[0].new_text, " more");
    assert_eq!(document.review(&proposed.id).unwrap(), proposed);
    let preview = document.export(Some(&proposed.id)).unwrap();
    document
        .accept(&proposed.id, &AcceptOptions::default())
        .unwrap();
    assert_eq!(texts(document.document())[1], "New more");
    assert_eq!(document.export(None).unwrap(), preview);
}

#[test]
fn a_repeated_source_id_uses_the_repaired_ref_for_review_and_save() {
    let duplicate = r#"<w:p w14:paraId="1A000004" w14:textId="2B000007"><w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr></w:p>"#;
    let mut document = open_docx(&package_with(duplicate)).unwrap();
    let id = document.document().paragraphs()[4].para_id.clone().unwrap();
    assert_ne!(id, "1A000004");
    let proposed = document
        .propose(proposal(json!([append(&id, "Answer")])))
        .unwrap();
    assert_eq!(proposed.changes[0].reference, id);
    assert_eq!(document.review(&proposed.id).unwrap(), proposed);
    document
        .accept(&proposed.id, &AcceptOptions::default())
        .unwrap();
    let reopened = Document::open(&document.export(None).unwrap()).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph(&id).unwrap()),
        "Answer"
    );
    assert_eq!(texts(&reopened)[3], "Delta untouched");
}

#[test]
fn a_repaired_id_never_redirects_acceptance_to_a_peer_paragraph() {
    use docx_parse::paragraph_identity::paragraph_id_candidate;

    let mut candidates = BTreeMap::new();
    let (reviewer_client, peer_client) = (2..=250_000)
        .find_map(|client| {
            let key = format!("{client}:0");
            let candidate = paragraph_id_candidate(&key, 0);
            let (other, other_key) = candidates.insert(candidate, (client, key.clone()))?;
            Some(if key > other_key {
                (client, other)
            } else {
                (other, client)
            })
        })
        .unwrap();
    let source = package();
    let mut reviewer = replica(&source, reviewer_client);
    let mut peer = replica(&source, peer_client);
    apply(
        reviewer.document_mut(),
        insert_after("1A000001", "Reviewed"),
    );
    apply(peer.document_mut(), insert_after("1A000005", "Peer"));
    let id = reviewer.document().paragraphs()[1].para_id.clone().unwrap();
    assert_eq!(peer.document().paragraphs()[2].para_id.as_ref(), Some(&id));
    let proposed = reviewer
        .propose(proposal(json!([append(&id, " more")])))
        .unwrap();
    assert_eq!(proposed.changes[0].reference, id);
    sync(&peer, &mut reviewer);
    let repaired = reviewer.document().paragraphs()[1].para_id.clone().unwrap();
    assert_ne!(repaired, id);
    assert_stale(&mut reviewer, &proposed.id, &id);
    assert_eq!(texts(reviewer.document())[1], "Reviewed");
    assert_eq!(
        get_paragraph_text(reviewer.document().paragraph(&id).unwrap()),
        "Peer"
    );
}

#[cfg(feature = "raster")]
#[test]
fn a_proposal_renders_as_its_acceptance_does() {
    use betteroffice_docx::{PngTarget, RenderOptions};

    let mut document = open_docx(&package()).unwrap();
    let font = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
    for bold in [false, true] {
        document
            .document_mut()
            .register_font("Calibri", bold, false, font)
            .unwrap();
    }
    let id = document
        .propose(proposal(json!([replace("1A000005", "Omega Omega Omega")])))
        .unwrap()
        .id;
    let before = document.render(1, None).unwrap();
    let proposed = document.render(1, Some(&id)).unwrap();
    assert_ne!(proposed.png, before.png);
    assert_eq!(document.render(1, None).unwrap(), before);
    assert_eq!(proposed.page, 1);
    assert!(proposed.width > 0 && proposed.height > 0);
    let wire = serde_json::to_value(&proposed).unwrap();
    assert!(wire.get("png").is_none());
    assert_eq!(wire["pageCount"], proposed.page_count);
    for page in [0, proposed.page_count + 1] {
        let error = document.render(page, Some(&id)).unwrap_err();
        assert_eq!(error.code, "PAGE_OUT_OF_RANGE");
        assert_eq!(
            error.details,
            Some(json!({ "pageCount": proposed.page_count }))
        );
    }
    document.accept(&id, &AcceptOptions::default()).unwrap();
    assert_eq!(document.render(1, None).unwrap(), proposed);
    let painted = document
        .document()
        .render_png(PngTarget { page: 0 }, &RenderOptions::default())
        .unwrap();
    assert_eq!(painted.bytes, proposed.png);
}
