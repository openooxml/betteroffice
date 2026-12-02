use std::collections::BTreeMap;

use betteroffice_docx::{
    Document, EditFailureCode, EditRequest, EditStep, Error, ParagraphTarget, ProposalChangeKind,
    ProposalError, ProposalRequest, SessionSaveError, get_paragraph_text,
};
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

fn proposal(edits: Value) -> ProposalRequest {
    ProposalRequest {
        agent_id: AUTHOR.to_owned(),
        note: None,
        edits: serde_json::from_value::<Vec<EditStep>>(edits).unwrap(),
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

/// Asserts that only the body part changed and that the element census lost nothing.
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

fn target(para_id: &str) -> ParagraphTarget {
    ParagraphTarget {
        story: "body".to_owned(),
        para_id: para_id.to_owned(),
    }
}

#[test]
fn a_document_with_proposals_is_send_and_sync() {
    fn send_sync<T: Send + Sync>() {}
    send_sync::<Document>();
}

#[test]
fn proposing_and_previewing_leave_the_document_unchanged() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let proposed = document
        .propose(proposal(json!([append("1A000005", " more")])))
        .unwrap();
    assert_eq!(proposed.agent_id, AUTHOR);
    assert_eq!(proposed.changes.len(), 1);
    let change = &proposed.changes[0];
    assert_eq!(change.kind, ProposalChangeKind::Changed);
    assert_eq!(change.para_id, "1A000005");
    assert_eq!(
        (change.old_text.as_str(), change.new_text.as_str()),
        ("Epsilon plain", "Epsilon plain more")
    );
    assert_eq!(document.proposals().unwrap(), vec![proposed.clone()]);

    let preview = document.preview_proposal(&proposed.id).unwrap();
    assert_eq!(preview.proposal, proposed);
    let previewed: Vec<_> = preview
        .paragraphs
        .iter()
        .map(|paragraph| paragraph.text.as_str())
        .collect();
    assert_eq!(
        previewed,
        [
            "Alpha bold",
            "Epsilon plain more",
            "Eta plain",
            "Delta untouched"
        ]
    );
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
    assert_eq!(texts(&document)[1], "Epsilon plain");
}

#[test]
fn inserted_and_deleted_paragraphs_are_reported() {
    let mut document = Document::open(&package()).unwrap();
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
    let accepted = document.accept_proposal(&proposed.id, false).unwrap();
    assert!(accepted.application.applied);
    assert_eq!(
        texts(&document),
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

    let mut document = Document::open(&source).unwrap();
    let id = document.propose(proposal(steps)).unwrap().id;
    let version = document.version();
    let accepted = document.accept_proposal(&id, false).unwrap();
    assert_eq!(accepted.proposal_id, id);
    assert!(!accepted.tracked && accepted.application.applied);
    assert_eq!(accepted.application.base_version, version);
    assert_eq!(accepted.application.version, document.version());
    assert_ne!(document.version(), version);
    assert!(document.proposals().unwrap().is_empty());

    let saved = document.save().unwrap();
    assert_eq!(saved, direct.save().unwrap());
    assert_eq!(texts(&document)[..2], ["Alpha new", "Epsilon plain more"]);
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

    let mut document = Document::open(&source).unwrap();
    let id = document.propose(proposal(steps)).unwrap().id;
    assert!(matches!(
        document.accept_proposal_tracked(&id, false, ""),
        Err(Error::Proposal(ProposalError::Invalid(_)))
    ));
    let accepted = document.accept_proposal_tracked(&id, false, DATE).unwrap();
    assert!(accepted.tracked);
    let revisions = accepted
        .application
        .receipts
        .iter()
        .map(|receipt| receipt.revision_ids.len())
        .sum::<usize>();
    assert!(revisions >= 2, "{accepted:?}");

    let saved = document.save().unwrap();
    assert_eq!(saved, direct.save().unwrap());
    let xml = document_xml(&saved);
    assert!(xml.contains("<w:ins ") && xml.contains("<w:del "), "{xml}");
    assert!(
        xml.contains(&format!(r#"w:author="{AUTHOR}" w:date="{DATE}""#)),
        "{xml}"
    );
    assert_untouched_kept(&source, &saved);
}

#[test]
fn a_rejected_proposal_is_gone_and_the_document_unchanged() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let id = document
        .propose(proposal(json!([append("1A000005", " more")])))
        .unwrap()
        .id;
    assert!(document.reject_proposal(&id));
    assert!(!document.reject_proposal(&id));
    assert!(document.proposals().unwrap().is_empty());
    for result in [
        document.preview_proposal(&id).map(|_| ()),
        document.accept_proposal(&id, true).map(|_| ()),
    ] {
        assert!(
            matches!(result, Err(Error::Proposal(ProposalError::NotFound(_)))),
            "{result:?}"
        );
    }
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn an_edit_to_a_target_makes_the_proposal_stale_until_forced() {
    let mut document = Document::open(&package()).unwrap();
    let id = document
        .propose(proposal(json!([replace("1A000005", "Omega")])))
        .unwrap()
        .id;
    apply(&mut document, json!([append("1A000005", " meanwhile")]));
    assert_eq!(
        document.proposals().unwrap()[0].stale_targets,
        [target("1A000005")]
    );
    let preview = document.preview_proposal(&id).unwrap();
    assert_eq!(preview.proposal.stale_targets, [target("1A000005")]);
    assert_eq!(
        preview.proposal.changes[0].old_text,
        "Epsilon plain meanwhile"
    );

    let version = document.version();
    let saved = document.save().unwrap();
    match document.accept_proposal(&id, false) {
        Err(Error::Proposal(ProposalError::Stale(targets))) => {
            assert_eq!(targets, [target("1A000005")])
        }
        other => panic!("{other:?}"),
    }
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), saved);
    assert_eq!(document.proposals().unwrap().len(), 1);

    document.accept_proposal(&id, true).unwrap();
    assert_eq!(texts(&document)[1], "Omega");
    assert!(document.proposals().unwrap().is_empty());
}

#[test]
fn an_edit_elsewhere_keeps_the_proposal_fresh() {
    let mut document = Document::open(&package()).unwrap();
    let id = document
        .propose(proposal(json!([replace("1A000005", "Omega")])))
        .unwrap()
        .id;
    apply(
        &mut document,
        json!([append("1A000006", " elsewhere"), append("1A000001", " too")]),
    );
    assert!(document.proposals().unwrap()[0].stale_targets.is_empty());
    document.accept_proposal(&id, false).unwrap();
    assert_eq!(
        texts(&document)[..3],
        ["Alpha bold too", "Omega", "Eta plain elsewhere"]
    );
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
    let mut document = Document::open(&package()).unwrap();
    let id = document
        .propose(proposal(json!([
            replace("1A000005", "Omega"),
            bold_search("Alpha bold"),
        ])))
        .unwrap()
        .id;
    assert!(document.proposals().unwrap()[0].stale_targets.is_empty());
    apply(
        &mut document,
        json!([{ "op": "formatText", "target": paragraph("1A000001"), "clear": ["bold"] }]),
    );
    assert_eq!(
        document.proposals().unwrap()[0].stale_targets,
        [target("1A000001")]
    );
    match document.accept_proposal(&id, false) {
        Err(Error::Proposal(ProposalError::Stale(targets))) => {
            assert_eq!(targets, [target("1A000001")])
        }
        other => panic!("{other:?}"),
    }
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
fn section_property_proposals_are_refused_up_front() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let margin = json!([{
        "op": "setSectionProperties", "section": "final",
        "properties": { "margins": { "left": 1800 } },
    }]);
    assert!(matches!(
        document.propose(proposal(margin)),
        Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
    ));
    assert!(document.proposals().unwrap().is_empty());
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn a_paragraph_inserted_into_a_deleted_span_makes_the_proposal_stale() {
    let mut document = Document::open(&package()).unwrap();
    let id = document.propose(proposal(delete_span())).unwrap().id;
    apply(&mut document, insert_after("1A000005", "Unreviewed"));
    let inserted = document
        .preview_proposal(&id)
        .unwrap()
        .proposal
        .changes
        .into_iter()
        .find(|change| change.old_text == "Unreviewed")
        .unwrap()
        .para_id;
    assert_eq!(
        document.proposals().unwrap()[0].stale_targets,
        [target(&inserted)]
    );
    let version = document.version();
    match document.accept_proposal(&id, false) {
        Err(Error::Proposal(ProposalError::Stale(targets))) => {
            assert_eq!(targets, [target(&inserted)])
        }
        other => panic!("{other:?}"),
    }
    assert_eq!(document.version(), version);

    document.accept_proposal(&id, true).unwrap();
    assert_eq!(texts(&document), ["Alpha bold", "Delta untouched"]);
}

#[test]
fn an_edit_outside_a_deleted_span_keeps_the_proposal_fresh() {
    let mut document = Document::open(&package()).unwrap();
    let id = document.propose(proposal(delete_span())).unwrap().id;
    apply(&mut document, insert_after("1A000001", "Before"));
    apply(&mut document, insert_after("1A000006", "After"));
    apply(&mut document, json!([append("1A000004", " edited")]));
    assert!(document.proposals().unwrap()[0].stale_targets.is_empty());
    document.accept_proposal(&id, false).unwrap();
    assert_eq!(
        texts(&document),
        ["Alpha bold", "Before", "After", "Delta untouched edited"]
    );
}

#[test]
fn invalid_proposals_are_refused_up_front() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    match document.propose(proposal(json!([append("1AFFFFFF", "x")]))) {
        Err(Error::Proposal(ProposalError::Refused(refusal))) => {
            assert_eq!(refusal.failure.code, EditFailureCode::MissingTarget);
            assert_eq!(refusal.version, version);
        }
        other => panic!("{other:?}"),
    }
    for request in [
        proposal(json!([])),
        proposal(json!([replace("1A000005", "Epsilon plain")])),
        ProposalRequest {
            agent_id: " ".to_owned(),
            ..proposal(json!([append("1A000005", "x")]))
        },
    ] {
        let result = document.propose(request);
        assert!(
            matches!(result, Err(Error::Proposal(ProposalError::Invalid(_)))),
            "{result:?}"
        );
    }
    assert!(document.proposals().unwrap().is_empty());
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn a_range_holding_a_tracked_change_is_refused() {
    let tracked = r#"<w:p w14:paraId="1A000003"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#;
    let mut document = Document::open(&package_with(tracked)).unwrap();
    match document.propose(proposal(json!([replace("1A000003", "Zeta")]))) {
        Err(Error::Proposal(ProposalError::Refused(refusal))) => {
            assert_eq!(
                refusal.failure.code,
                EditFailureCode::TrackedRevisionConflict
            );
        }
        other => panic!("{other:?}"),
    }
    assert!(document.proposals().unwrap().is_empty());
}

#[test]
fn pending_proposals_are_capped() {
    let mut document = Document::open(&package()).unwrap();
    for _ in 0..docx_edit::MAX_PENDING_PROPOSALS {
        document
            .propose(proposal(json!([append("1A000005", "x")])))
            .unwrap();
    }
    let result = document.propose(proposal(json!([append("1A000005", "x")])));
    assert!(
        matches!(result, Err(Error::Proposal(ProposalError::Invalid(_)))),
        "{result:?}"
    );
    assert!(document.reject_proposal("p1"));
    document
        .propose(proposal(json!([append("1A000005", "x")])))
        .unwrap();
}

#[test]
fn what_the_session_save_cannot_write_is_refused_and_changes_nothing() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let result = document.propose(proposal(json!([{
        "op": "insertSectionBreakAfter",
        "target": { "story": "body", "paraId": "1A000001" },
        "kind": "nextPage",
    }])));
    assert!(
        matches!(
            result,
            Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
        ),
        "{result:?}"
    );
    assert!(document.proposals().unwrap().is_empty());

    let id = document
        .propose(proposal(json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000005" },
            "at": "end",
            "paragraphs": [{ "text": "New" }],
        }])))
        .unwrap()
        .id;
    let result = document.accept_proposal_tracked(&id, false, DATE);
    assert!(
        matches!(result, Err(Error::Proposal(ProposalError::Refused(_)))),
        "{result:?}"
    );
    assert_eq!(document.proposals().unwrap().len(), 1);
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn a_borrowed_model_drops_pending_proposals() {
    let mut document = Document::open(&package()).unwrap();
    document
        .propose(proposal(json!([append("1A000005", " more")])))
        .unwrap();
    document.model_mut();
    assert!(document.proposals().unwrap().is_empty());
    assert!(matches!(
        document.propose(proposal(json!([append("1A000005", " more")]))),
        Err(Error::SessionConflict)
    ));
}

#[test]
fn an_accepted_proposal_reaches_a_collaborating_replica() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    let id = a
        .propose(proposal(json!([replace("1A000005", "Omega")])))
        .unwrap()
        .id;
    assert!(b.proposals().unwrap().is_empty());
    assert_eq!(
        a.encode_state_vector_v1().unwrap(),
        b.encode_state_vector_v1().unwrap()
    );
    a.accept_proposal_tracked(&id, false, DATE).unwrap();
    let diff = a
        .encode_diff_v1(&b.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(b.apply_update_v1(&diff).unwrap());
    assert_eq!(texts(&a), texts(&b));
    let saved = a.save().unwrap();
    assert_eq!(saved, b.save().unwrap());
    assert!(document_xml(&saved).contains(&format!(r#"w:author="{AUTHOR}""#)));
    assert_untouched_kept(&source, &saved);
}

#[cfg(feature = "raster")]
#[test]
fn a_proposal_renders_as_its_acceptance_does() {
    use betteroffice_docx::{PngTarget, RenderOptions};

    let mut document = Document::open(&package()).unwrap();
    let id = document
        .propose(proposal(json!([replace("1A000005", "Omega Omega Omega")])))
        .unwrap()
        .id;
    let (page, options) = (PngTarget { page: 0 }, RenderOptions::default());
    let before = document.render_png(page, &options).unwrap();
    let proposed = document.render_proposal(&id, page, &options).unwrap();
    assert_ne!(proposed.bytes, before.bytes);
    assert_eq!(
        document.render_png(page, &options).unwrap().bytes,
        before.bytes
    );
    document.accept_proposal(&id, false).unwrap();
    assert_eq!(
        document.render_png(page, &options).unwrap().bytes,
        proposed.bytes
    );
}
