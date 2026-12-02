use std::collections::BTreeMap;

use betteroffice_docx::{
    ChangeTarget, Document, EditError, EditRequest, Error, SessionSaveError, get_paragraph_text,
};
use docx_edit::{EditingDoc, UndoSession, seed_from_docx_with_generation};
use ooxml_fidelity::{element_census, losses};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#
);
const UNTOUCHED: &str = r#"<w:p w14:paraId="1A000004" w14:textId="2B000004"><w:r><w:t>Delta untouched</w:t></w:r></w:p>"#;
const HEADER: &str = r#"<w:p w14:paraId="1A000009"><w:r><w:t>Header text</w:t></w:r></w:p>"#;
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";

fn package() -> Vec<u8> {
    let body = [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:r><w:rPr><w:b/></w:rPr><w:t>Alpha bold</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000006" w14:textId="2B000006"><w:r><w:t>Eta plain</w:t></w:r></w:p>"#,
        UNTOUCHED,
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
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{HEADER}</w:hdr>"#),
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

fn request(version: &str, steps: Value) -> EditRequest {
    let request = json!({ "expectVersion": version, "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn edit(document: &mut Document, steps: Value) -> betteroffice_docx::EditApplication {
    let batch = request(document.version().as_str(), steps);
    let applied = document.apply_edits(&batch).unwrap().unwrap();
    assert!(applied.applied);
    applied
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

/// Sends `from`'s changes that `to` lacks.
fn sync(from: &Document, to: &mut Document) -> bool {
    let diff = from
        .encode_diff_v1(&to.encode_state_vector_v1().unwrap())
        .unwrap();
    to.apply_update_v1(&diff).unwrap()
}

fn assert_converged(left: &Document, right: &Document) {
    assert_eq!(texts(left), texts(right));
    assert_eq!(
        left.encode_state_vector_v1().unwrap(),
        right.encode_state_vector_v1().unwrap()
    );
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

/// Asserts that only the body part changed and that the census lost nothing but `resolved`.
fn assert_untouched_kept(source: &[u8], saved: &[u8], resolved: &[&str]) {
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
}

/// A bare editing session that joins `source` as a peer would, outside `Document`.
fn raw_peer(source: &[u8], client_id: u64) -> EditingDoc {
    let generation = format!("{:x}", Sha256::digest(source));
    let seeded = EditingDoc::new(1);
    seed_from_docx_with_generation(&seeded, source, &generation[..32]).unwrap();
    let peer = EditingDoc::new(client_id);
    peer.join_seeded(&seeded, source.to_vec().into(), client_id)
        .unwrap();
    peer
}

#[test]
fn replicas_opened_from_the_same_bytes_share_one_base() {
    let source = package();
    let left = Document::open_collaborative(&source, 7).unwrap();
    let right = Document::open_collaborative(&source, 8).unwrap();
    assert_eq!((left.client_id(), right.client_id()), (7, 8));
    assert!(left.is_collaborative());
    assert_eq!(
        left.encode_state_vector_v1().unwrap(),
        right.encode_state_vector_v1().unwrap()
    );
    assert_eq!(
        left.encode_state_as_update_v1().unwrap(),
        Document::open(&source)
            .unwrap()
            .encode_state_as_update_v1()
            .unwrap()
    );
    let diff = left
        .encode_diff_v1(&right.encode_state_vector_v1().unwrap())
        .unwrap();
    let mut right = right;
    let version = right.version();
    assert!(!right.apply_update_v1(&diff).unwrap());
    assert_eq!(right.version(), version);
    assert_eq!(right.save().unwrap(), source);
}

#[test]
fn reserved_client_ids_and_standalone_documents_are_refused() {
    let source = package();
    for client_id in [1, 1 << 53] {
        assert!(matches!(
            Document::open_collaborative(&source, client_id),
            Err(Error::InvalidClientId { .. })
        ));
    }
    let mut standalone = Document::open(&source).unwrap();
    assert_eq!(standalone.client_id(), 1);
    let update = Document::open_collaborative(&source, 7)
        .unwrap()
        .encode_state_as_update_v1()
        .unwrap();
    assert!(matches!(
        standalone.apply_update_v1(&update),
        Err(Error::NotCollaborative)
    ));
}

#[test]
fn two_replicas_exchange_batches_and_suggestions_and_converge() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();

    let applied = edit(
        &mut a,
        json!([
            insert_text("1A000001", " from A"),
            {
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000001" },
                "at": "end",
                "paragraphs": [{ "text": "Inserted by A" }],
            },
        ]),
    );
    let inserted = applied.receipts[1].new_paragraphs[0].para_id.clone();
    edit(&mut a, json!([suggested_replace("1A000005", "Omega")]));

    let version = b.version();
    assert!(sync(&a, &mut b));
    assert_ne!(b.version(), version);
    assert_converged(&a, &b);

    edit(&mut b, json!([insert_text(&inserted, " and B")]));
    b.replace_paragraph_text("1A000006", "Eta by B").unwrap();
    assert!(sync(&b, &mut a));
    assert_converged(&a, &b);

    let saved = a.save().unwrap();
    let xml = document_xml(&saved);
    for expected in [
        "Alpha bold from A",
        "Inserted by A and B",
        "Eta by B",
        r#"w:author="Reviewer""#,
        UNTOUCHED,
    ] {
        assert!(xml.contains(expected), "{expected}: {xml}");
    }
    assert_untouched_kept(&source, &saved, &[]);
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(texts(&reopened), texts(&a));
}

#[test]
fn concurrent_edits_to_one_paragraph_converge() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    edit(&mut a, json!([insert_text("1A000005", " left")]));
    edit(&mut b, json!([insert_text("1A000005", " right")]));
    let from_a = a
        .encode_diff_v1(&b.encode_state_vector_v1().unwrap())
        .unwrap();
    let from_b = b
        .encode_diff_v1(&a.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(b.apply_update_v1(&from_a).unwrap());
    assert!(a.apply_update_v1(&from_b).unwrap());
    assert_converged(&a, &b);
    let text = &texts(&a)[1];
    assert!(text.starts_with("Epsilon plain"), "{text}");
    assert!(text.contains(" left") && text.contains(" right"), "{text}");
}

#[test]
fn a_remote_suggestion_is_accepted_or_rejected_on_either_replica() {
    for accept in [true, false] {
        let source = package();
        let mut a = Document::open_collaborative(&source, 7).unwrap();
        let mut b = Document::open_collaborative(&source, 8).unwrap();
        let applied = edit(&mut a, json!([suggested_replace("1A000005", "Omega")]));
        sync(&a, &mut b);
        let target = ChangeTarget::Revision(applied.receipts[0].revision_ids[0].clone());
        let receipt = if accept {
            b.accept_change(&target).unwrap()
        } else {
            b.reject_change(&target).unwrap()
        };
        assert_eq!(receipt.revision_ids, applied.receipts[0].revision_ids);
        assert!(sync(&b, &mut a));
        assert_converged(&a, &b);
        let expected = if accept { "Omega" } else { "Epsilon plain" };
        assert_eq!(texts(&a)[1], expected, "{accept}");
        let xml = document_xml(&a.save().unwrap());
        assert!(
            !xml.contains("<w:ins ") && !xml.contains("<w:del "),
            "{xml}"
        );
        assert_untouched_kept(&source, &a.save().unwrap(), &[]);
    }
}

#[test]
fn a_duplicate_update_is_a_no_op() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    edit(&mut a, json!([insert_text("1A000005", " once")]));
    let diff = a
        .encode_diff_v1(&b.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(b.apply_update_v1(&diff).unwrap());
    let (version, saved) = (b.version(), b.save().unwrap());
    assert!(!b.apply_update_v1(&diff).unwrap());
    assert_eq!(b.version(), version);
    assert_eq!(b.save().unwrap(), saved);
    assert_eq!(texts(&b)[1], "Epsilon plain once");
}

#[test]
fn an_invalid_update_is_refused_and_changes_nothing() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    edit(&mut b, json!([insert_text("1A000006", " kept")]));
    let (version, saved) = (b.version(), b.save().unwrap());

    assert!(matches!(
        b.apply_update_v1(b"\x07not an update"),
        Err(Error::Edit(EditError::InvalidUpdate(_)))
    ));
    assert_eq!(b.version(), version);
    assert_eq!(b.save().unwrap(), saved);

    let base = a.encode_state_vector_v1().unwrap();
    edit(&mut a, json!([insert_text("1A000005", " first")]));
    let first_state = a.encode_state_vector_v1().unwrap();
    edit(&mut a, json!([insert_text("1A000005", " second")]));
    let second_only = a.encode_diff_v1(&first_state).unwrap();
    assert!(matches!(
        b.apply_update_v1(&second_only),
        Err(Error::MissingUpdateDependencies)
    ));
    assert_eq!(b.version(), version);
    assert_eq!(b.save().unwrap(), saved);

    assert!(
        b.apply_update_v1(&a.encode_diff_v1(&base).unwrap())
            .unwrap()
    );
    assert_eq!(texts(&b)[1], "Epsilon plain first second");
    assert_eq!(texts(&b)[2], "Eta plain kept");
}

#[test]
fn an_update_the_session_save_cannot_write_is_refused() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let peer = raw_peer(&source, 9);
    assert_eq!(
        peer.encode_state_vector_v1(),
        document.encode_state_vector_v1().unwrap()
    );
    let batch = request(
        peer.version().as_str(),
        json!([{
            "op": "insertSectionBreakAfter",
            "target": { "story": "body", "paraId": "1A000001" },
            "kind": "nextPage",
        }]),
    );
    assert!(
        peer.apply_edits(&batch, &UndoSession::new())
            .unwrap()
            .unwrap()
            .applied
    );
    let update = peer
        .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
        .unwrap();
    let version = document.version();
    let applied = document.apply_update_v1(&update);
    assert!(
        matches!(
            applied,
            Err(Error::SessionSave(SessionSaveError::Unsupported(_)))
        ),
        "{applied:?}"
    );
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn a_raw_peer_and_a_document_exchange_edits() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let peer = raw_peer(&source, 9);
    let batch = request(
        peer.version().as_str(),
        json!([insert_text("1A000005", " from peer")]),
    );
    peer.apply_edits(&batch, &UndoSession::new())
        .unwrap()
        .unwrap();
    let update = peer
        .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(document.apply_update_v1(&update).unwrap());
    edit(
        &mut document,
        json!([insert_text("1A000001", " from document")]),
    );
    peer.apply_update_v1(
        &document
            .encode_diff_v1(&peer.encode_state_vector_v1())
            .unwrap(),
    )
    .unwrap();
    assert_eq!(
        peer.encode_state_vector_v1(),
        document.encode_state_vector_v1().unwrap()
    );
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("Epsilon plain from peer"), "{xml}");
    assert!(xml.contains("Alpha bold from document"), "{xml}");
}

#[test]
fn a_model_change_ends_collaboration() {
    let mut document = Document::open_collaborative(&package(), 7).unwrap();
    document.model_mut();
    assert!(matches!(
        document.encode_state_vector_v1(),
        Err(Error::SessionConflict)
    ));
    assert!(matches!(
        document.apply_update_v1(&[0, 0]),
        Err(Error::SessionConflict)
    ));
}
