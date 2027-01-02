use std::collections::BTreeMap;

use betteroffice_docx::{
    ChangeTarget, Document, EditCtx, EditError, EditRequest, Error, ParseLimits, SessionSaveError,
    get_paragraph_text,
};
use docx_edit::save::session::Unsupported;
use docx_edit::{
    EditingDoc, MAX_UPDATE_BYTES, StoryRange, UndoSession, seed_from_docx_with_generation,
};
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

fn edit_part(
    parts: &mut BTreeMap<String, Vec<u8>>,
    name: &str,
    edit: impl FnOnce(String) -> String,
) {
    let xml = String::from_utf8(parts.remove(name).unwrap()).unwrap();
    parts.insert(name.to_owned(), edit(xml).into_bytes());
}

fn rezip(parts: BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

fn with_body_xml(edit: impl FnOnce(String) -> String) -> Vec<u8> {
    let mut parts = parts(&package());
    edit_part(&mut parts, "word/document.xml", edit);
    rezip(parts)
}

fn assert_unchanged_after<T>(
    document: &mut Document,
    action: impl FnOnce(&mut Document) -> T,
) -> T {
    let version = document.version();
    let vector = document.encode_state_vector_v1().unwrap();
    let model = document.model().clone();
    let result = action(document);
    assert_eq!(document.version(), version);
    assert_eq!(document.encode_state_vector_v1().unwrap(), vector);
    assert_eq!(document.model(), &model);
    result
}

fn raw_append(peer: &EditingDoc, text: &str) {
    let key = &peer.paragraphs("body").unwrap()[1].para_id;
    let index = peer.paragraph_mark_position(key).unwrap().index;
    peer.apply_raw_ops(
        "body",
        vec![docx_edit::RawOp::Insert {
            index,
            text: text.to_owned(),
            attrs: Default::default(),
        }],
        &EditCtx::local(REVIEWER, DATE),
    )
    .unwrap();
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

fn source_seed_client(generation: &str) -> u64 {
    let hash = u64::from_str_radix(&generation[..16], 16).unwrap();
    ((1 << 53) - (1 << 49)) | (hash & ((1 << 49) - 1))
}

/// A bare editing session that joins `source` as a peer would, outside `Document`.
fn raw_peer(source: &[u8], client_id: u64) -> EditingDoc {
    let generation = format!("{:x}", Sha256::digest(source));
    raw_peer_with_generation(source, client_id, &generation)
}

fn raw_peer_with_generation(source: &[u8], client_id: u64, generation: &str) -> EditingDoc {
    let seeded = EditingDoc::new(source_seed_client(generation));
    seed_from_docx_with_generation(&seeded, source, &generation[..32]).unwrap();
    let peer = EditingDoc::new(client_id);
    peer.join_seeded(&seeded, source.to_vec().into(), client_id)
        .unwrap();
    peer
}

fn assert_seed_mismatch<T>(result: Result<T, Error>) {
    let Err(Error::Edit(EditError::InvalidUpdate(message))) = result else {
        panic!("expected an incompatible collaboration state");
    };
    assert_eq!(
        message,
        "this collaboration state was made from a different version of the document or of the \
         library; save it with the version that made it"
    );
}

fn seed_entry(vector: &[u8]) -> (&[u8], &[u8]) {
    assert_eq!(vector[0], 1);
    let entry = &vector[1..];
    let client_len = entry.iter().position(|byte| byte & 0x80 == 0).unwrap() + 1;
    entry.split_at(client_len)
}

#[test]
fn longer_and_shorter_seeds_under_the_same_client_are_refused() {
    let source = package();
    let generation = format!("{:x}", Sha256::digest(&source));
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let base = document.encode_state_vector_v1().unwrap();
    let (client, _) = seed_entry(&base);
    let zero = [&[1][..], client, &[0]].concat();
    assert_unchanged_after(&mut document, |document| {
        document.encode_diff_v1(&[0]).unwrap();
        assert_seed_mismatch(document.encode_diff_v1(&zero));
    });
    let prefix = [&[1][..], client, &[1]].concat();
    edit(&mut document, json!([insert_text("1A000006", " kept")]));
    let joined = raw_peer(&source, 8);
    for text in ["A", "A much longer opening paragraph"] {
        let other = with_body_xml(|xml| xml.replace("Alpha bold", text));
        let peer = raw_peer_with_generation(&other, 9, &generation);
        assert_ne!(base, peer.encode_state_vector_v1());
        raw_append(&peer, " from peer");
        let whole = peer.encode_state_as_update_v1();
        let relay = EditingDoc::new(10);
        relay.apply_update_v1(&whole).unwrap();
        let diff = relay.encode_diff_v1(&prefix).unwrap();
        let vector = peer.encode_state_vector_v1();
        let parts = peer.encode_diff_chunks_v1(&[0], 1).unwrap();
        assert_seed_mismatch(joined.apply_update_chunks_v1(&parts).map_err(Error::Edit));
        assert_unchanged_after(&mut document, |document| {
            assert_seed_mismatch(document.apply_update_v1(&whole));
            assert_seed_mismatch(document.apply_update_v1(&diff));
            assert_seed_mismatch(document.encode_diff_v1(&vector));
        });
    }
}

#[test]
fn a_state_stored_by_0_7_1_is_refused_and_the_file_stays_usable() {
    let source = include_bytes!("fixtures/no-paragraph-defaults.docx");
    let state = include_bytes!("fixtures/no-paragraph-defaults-0.7.1.update.bin");
    let mut document = Document::open_collaborative(source, 8).unwrap();
    assert_unchanged_after(&mut document, |document| {
        assert_seed_mismatch(document.apply_update_v1(state));
    });
    assert_eq!(document.save().unwrap(), source);
    edit(&mut document, json!([insert_text("1A000005", " New")]));
    let saved = Document::open(&document.save().unwrap()).unwrap();
    assert_eq!(texts(&saved)[1..3], ["Line 2", "Line 3 New"]);
}

#[test]
fn references_and_deletions_at_the_seed_end_are_refused_without_seed_structs() {
    let mut document = Document::open_collaborative(&package(), 7).unwrap();
    let vector = document.encode_state_vector_v1().unwrap();
    let (client, clock) = seed_entry(&vector);
    assert_unchanged_after(&mut document, |document| {
        for header in [&[0x84][..], &[0x44], &[4, 0]] {
            let update = [&[1, 1, 9, 0][..], header, client, clock, &[1, b'x', 0]].concat();
            assert_seed_mismatch(document.apply_update_v1(&update));
        }
        let deletes = [&[0, 1][..], client, &[1], clock, &[1]].concat();
        assert_seed_mismatch(document.apply_update_v1(&deletes));
    });
}

#[test]
fn same_seed_survives_random_edits_merges_and_reopens() {
    fn merged_state(left: &Document, right: &Document) -> Vec<u8> {
        let relay = EditingDoc::new(100);
        let (send, receive) = std::sync::mpsc::channel();
        let _subscription = relay
            .yrs_doc()
            .observe_update_v1(move |_, event| send.send(event.update.clone()).unwrap())
            .unwrap();
        let states = [left, right].map(|peer| peer.encode_state_as_update_v1().unwrap());
        relay.apply_update_chunks_v1(&states).unwrap();
        receive.try_recv().unwrap()
    }

    let mut seed = 0x7d06_ba31_u32;
    let mut random = |n: usize| {
        seed ^= seed << 13;
        seed ^= seed >> 17;
        seed ^= seed << 5;
        seed as usize % n
    };
    let source = package();
    let mut peers = [7, 8].map(|id| Document::open_collaborative(&source, id).unwrap());
    let mut pending = [None, None];
    for step in 0..48 {
        let writer = random(2);
        let document = &mut peers[writer];
        let paragraph = ["1A000005", "1A000006"][writer];
        let text = format!(" edit {step}");
        if let Some(target) = pending[writer].take() {
            if random(2) == 0 {
                document.accept_change(&target).unwrap();
            } else {
                document.reject_change(&target).unwrap();
            }
        } else {
            match random(3) {
                0 => {
                    edit(document, json!([insert_text(paragraph, &text)]));
                }
                1 => {
                    document.replace_paragraph_text(paragraph, &text).unwrap();
                }
                _ => {
                    let applied = edit(document, json!([suggested_replace(paragraph, &text)]));
                    let id = applied.receipts[0].revision_ids[0].clone();
                    pending[writer] = Some(ChangeTarget::Revision(id));
                }
            }
        }

        let from = random(2);
        let to = 1 - from;
        let update = match random(4) {
            0 => peers[from].encode_state_as_update_v1().unwrap(),
            1 => peers[from]
                .encode_diff_v1(&peers[to].encode_state_vector_v1().unwrap())
                .unwrap(),
            2 => merged_state(&peers[from], &peers[to]),
            _ => {
                let state = peers[from].encode_state_as_update_v1().unwrap();
                let mut reopened = Document::open_collaborative(&source, 10 + step).unwrap();
                reopened.apply_update_v1(&state).unwrap();
                reopened.encode_state_as_update_v1().unwrap()
            }
        };
        peers[to].apply_update_v1(&update).unwrap();
    }
    for (peer, target) in peers.iter_mut().zip(pending) {
        if let Some(target) = target {
            peer.accept_change(&target).unwrap();
        }
    }
    let [mut left, mut right] = peers;
    sync(&left, &mut right);
    sync(&right, &mut left);
    assert_converged(&left, &right);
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
        right.encode_state_as_update_v1().unwrap()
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
    for client_id in [0, 1, (1 << 53) - 1, 1 << 53] {
        assert!(matches!(
            Document::open_collaborative(&source, client_id),
            Err(Error::InvalidClientId { client_id: refused, max })
                if refused == client_id && max == (1 << 53) - (1 << 49) - 1
        ));
    }
    let largest = (1 << 53) - (1 << 49) - 1;
    assert_eq!(
        Document::open_collaborative(&source, largest)
            .unwrap()
            .client_id(),
        largest
    );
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
fn collaborative_open_refuses_actual_seed_clients() {
    let sequence_client = 0x1_0000_05e9;
    assert!(Document::open_collaborative(&package(), sequence_client).is_ok());
    let source = with_body_xml(|xml| {
        xml.replace(
            "<w:sectPr>",
            r#"<w:p><w:fldSimple w:instr="SEQ Figure"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p><w:sectPr>"#,
        )
    });
    let generation = format!("{:x}", Sha256::digest(&source));
    let seed_client = source_seed_client(&generation);
    let document = Document::open_collaborative(&source, 7).unwrap();
    let seeded = EditingDoc::new(seed_client);
    seed_from_docx_with_generation(&seeded, &source, &generation[..32]).unwrap();
    let vector = document.encode_state_vector_v1().unwrap();
    assert_eq!(vector[0], 2);
    assert_eq!(
        seeded.encode_diff_v1(&vector).unwrap(),
        seeded
            .encode_diff_v1(&seeded.encode_state_vector_v1())
            .unwrap()
    );
    for client_id in [1, seed_client, sequence_client] {
        assert!(matches!(
            Document::open_collaborative(&source, client_id),
            Err(Error::InvalidClientId { client_id: refused, .. }) if refused == client_id
        ));
    }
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
    a.encode_diff_v1(&base).unwrap();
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
fn a_line_deleted_by_a_peer_beside_a_like_citation_is_taken_and_edited_on() {
    let cite = |id: &str, data: &str| {
        format!(
            r#"<w:p w14:paraId="{id}"><w:fldSimple w:instr=" ADDIN EN.CITE "><w:fldData xml:space="preserve">{data}</w:fldData><w:r><w:t>(1)</w:t></w:r></w:fldSimple></w:p>"#
        )
    };
    let source = with_body_xml(|xml| {
        let cited = [cite("1A000042", "QUFB"), cite("1A000043", "QkJC")].concat();
        xml.replace(UNTOUCHED, &format!("{cited}{UNTOUCHED}"))
    });
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let peer = raw_peer(&source, 9);
    let line = &peer.paragraphs("body").unwrap()[3].para_id;
    let end = peer.paragraph_mark_position(line).unwrap().index;
    peer.delete_range(
        &EditCtx::local(REVIEWER, DATE),
        StoryRange::new("body", end - 1, end + 1),
    )
    .unwrap();
    let update = peer
        .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(document.apply_update_v1(&update).unwrap());
    edit(&mut document, json!([insert_text("1A000005", " later")]));
    let xml = document_xml(&document.save().unwrap());
    assert_eq!(xml.matches("(1)").count(), 1, "{xml}");
    assert!(xml.contains("Epsilon plain later"), "{xml}");
    assert!(xml.contains("QkJC") && !xml.contains("QUFB"), "{xml}");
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
fn joined_replicas_accept_editor_full_state_and_diff() {
    let source = with_body_xml(|xml| {
        xml.replace(
            "<w:sectPr>",
            concat!(
                r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>"#,
                r#"<w:p w14:paraId="1A000040"><w:r><w:t>Cell text</w:t></w:r></w:p>"#,
                "</w:tc></w:tr></w:tbl>",
                r#"<w:p w14:paraId="1A000041"><w:r><w:t>Page </w:t></w:r>"#,
                r#"<w:fldSimple w:instr="PAGE">"#,
                "<w:r><w:t>1</w:t></w:r></w:fldSimple></w:p><w:sectPr>",
            ),
        )
    });
    let editor = raw_peer(&source, 7);
    let full_peer = raw_peer(&source, 8);
    let diff_peer = raw_peer(&source, 9);
    let batch = request(
        editor.version().as_str(),
        json!([
            insert_text("1A000005", " edited"),
            {
                "op": "insertParagraphs",
                "target": { "story": "body", "paraId": "1A000001" },
                "at": "end",
                "paragraphs": [{ "text": "Inserted paragraph" }],
            },
            {
                "op": "insertText",
                "target": { "kind": "paragraph", "story": "body:t0:r0c0", "paraId": "1A000040" },
                "at": "end",
                "text": " edited",
            },
            {
                "op": "insertText",
                "target": { "kind": "paragraph", "story": "body", "paraId": "1A000041" },
                "at": "start",
                "text": "Current ",
            },
        ]),
    );
    let applied = editor
        .apply_edits(&batch, &UndoSession::new())
        .unwrap()
        .unwrap();
    assert!(applied.applied);
    let state = editor.encode_state_as_update_v1();
    full_peer.apply_update_v1(&state).unwrap();
    let diff = editor
        .encode_diff_v1(&diff_peer.encode_state_vector_v1())
        .unwrap();
    diff_peer.apply_update_v1(&diff).unwrap();
    for peer in [&full_peer, &diff_peer] {
        assert!(!peer.holds_pending_update());
        assert_eq!(peer.encode_state_as_update_v1(), state);
        assert_eq!(
            peer.paragraphs("body:t0:r0c0").unwrap()[0].text,
            "Cell text edited"
        );
    }
}

#[test]
fn a_model_change_ends_collaboration() {
    let mut document = Document::open_collaborative(&package(), 7).unwrap();
    document
        .replace_paragraph_text("1A000005", "Session")
        .unwrap();
    document.model_mut();
    assert!(!document.is_collaborative());
    assert!(matches!(
        document.encode_state_vector_v1(),
        Err(Error::SessionConflict)
    ));
    assert!(matches!(
        document.encode_state_as_update_v1(),
        Err(Error::SessionConflict)
    ));
    assert!(matches!(
        document.encode_diff_v1(&[0]),
        Err(Error::SessionConflict)
    ));
    assert!(matches!(
        document.apply_update_v1(&[0, 0]),
        Err(Error::NotCollaborative)
    ));
    document
        .replace_paragraph_text("1A000005", "Direct")
        .unwrap();
    assert_eq!(texts(&document)[1], "Direct");
}

#[test]
fn different_sources_refuse_update_blocks_and_state_vectors() {
    let source = package();
    let other_source = with_body_xml(|xml| xml.replace("Epsilon plain", "Upsilon plain"));
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&other_source, 8).unwrap();
    let base = a.encode_state_vector_v1().unwrap();
    let other_base = b.encode_state_vector_v1().unwrap();
    edit(&mut a, json!([insert_text("1A000005", "!")]));
    let diff = a.encode_diff_v1(&base).unwrap();
    let whole = a.encode_state_as_update_v1().unwrap();
    let (client, _) = seed_entry(&base);
    let deletes = [&[0, 1][..], client, &[1, 0, 1]].concat();
    assert_unchanged_after(&mut b, |b| {
        for update in [&diff, &whole, &deletes] {
            assert!(matches!(
                b.apply_update_v1(update),
                Err(Error::Edit(EditError::InvalidUpdate(_)))
            ));
        }
    });
    assert_unchanged_after(&mut a, |a| {
        assert!(matches!(
            a.encode_diff_v1(&other_base),
            Err(Error::Edit(EditError::InvalidUpdate(_)))
        ));
    });
}

#[test]
fn collaboration_refuses_standalone_seed_vectors_blocks_and_deletes() {
    let source = package();
    let other_source = with_body_xml(|xml| xml.replace("Epsilon plain", "Upsilon plain"));
    let standalone = Document::open(&other_source).unwrap();
    let vector = standalone.encode_state_vector_v1().unwrap();
    let update = standalone.encode_state_as_update_v1().unwrap();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    assert_unchanged_after(&mut document, |document| {
        assert!(matches!(
            document.encode_diff_v1(&vector),
            Err(Error::Edit(EditError::InvalidUpdate(_)))
        ));
        for update in [update.as_slice(), &[0, 1, 1, 1, 0, 1]] {
            assert!(matches!(
                document.apply_update_v1(update),
                Err(Error::Edit(EditError::InvalidUpdate(_)))
            ));
        }
    });
}

#[test]
fn an_incoming_update_cannot_extend_the_replicas_own_clock() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut duplicate = Document::open_collaborative(&source, 7).unwrap();
    edit(
        &mut duplicate,
        json!([insert_text("1A000005", " from duplicate")]),
    );
    let update = duplicate.encode_state_as_update_v1().unwrap();
    assert!(matches!(
        assert_unchanged_after(&mut a, |a| a.apply_update_v1(&update)),
        Err(Error::Edit(EditError::InvalidUpdate(_)))
    ));
}

#[test]
fn named_xml_hooks_obey_collaboration_client_limits() {
    let source = package();
    let hook_update = |client: &[u8]| {
        let mut update = vec![1, 1];
        update.extend_from_slice(client);
        update.extend_from_slice(&[0, 7, 1, 5]);
        update.extend_from_slice(b"hooks");
        update.extend_from_slice(&[5, 0]);
        update
    };
    let peer = raw_peer(&source, 7);
    let base = peer.encode_state_vector_v1();
    peer.apply_update_v1(&hook_update(&[9])).unwrap();
    assert_ne!(peer.encode_state_vector_v1(), base);
    assert!(!peer.holds_pending_update());

    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let vector = document.encode_state_vector_v1().unwrap();
    let state = document.encode_state_as_update_v1().unwrap();
    let diff = document.encode_diff_v1(&vector).unwrap();
    let above_limit = [0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x10];
    assert_unchanged_after(&mut document, |document| {
        for client in [&[7][..], &[1], &above_limit] {
            assert!(matches!(
                document.apply_update_v1(&hook_update(client)),
                Err(Error::Edit(EditError::InvalidUpdate(_)))
            ));
        }
    });
    assert_eq!(document.encode_state_as_update_v1().unwrap(), state);
    assert_eq!(document.encode_diff_v1(&vector).unwrap(), diff);
    assert_eq!(document.save().unwrap(), source);

    let mut vector = vec![1];
    vector.extend_from_slice(&above_limit);
    vector.push(0);
    assert!(matches!(
        peer.encode_diff_v1(&vector),
        Err(EditError::InvalidStateVector(_))
    ));
}

#[test]
fn a_reopened_client_refuses_a_clock_it_has_never_emitted() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    edit(&mut a, json!([insert_text("1A000005", " first")]));
    assert!(sync(&a, &mut b));
    let known = b.encode_state_vector_v1().unwrap();
    assert!(a.encode_diff_v1(&known).is_ok());
    drop(a);
    for replacement in [" other", " longer"] {
        let mut reopened = Document::open_collaborative(&source, 7).unwrap();
        edit(&mut reopened, json!([insert_text("1A000005", replacement)]));
        assert_unchanged_after(&mut reopened, |reopened| {
            let published = reopened.encode_state_vector_v1().unwrap();
            assert_eq!(published == known, replacement == " other");
            assert!(b.encode_diff_v1(&published).is_ok());
            assert!(matches!(
                reopened.encode_diff_v1(&known),
                Err(Error::Edit(EditError::InvalidUpdate(_)))
            ));
            reopened.encode_state_as_update_v1().unwrap();
            assert!(reopened.encode_diff_v1(&known).is_ok());
        });
    }
}

#[test]
fn local_replacements_and_batches_omit_forbidden_xml_characters() {
    let bytes = package();
    for mut document in [
        Document::open(&bytes).unwrap(),
        Document::open_collaborative(&bytes, 7).unwrap(),
    ] {
        let receipt = document
            .replace_paragraph_text("1A000005", "A\u{1}😀\u{c}")
            .unwrap();
        assert_eq!(receipt.range.unwrap().end.offset, 3);
        assert_eq!(texts(&document)[1], "A😀");
        let applied = edit(&mut document, json!([insert_text("1A000005", "\u{ffff}B")]));
        assert_eq!(applied.receipts[0].range.as_ref().unwrap().end.offset, 4);
        let saved = document.save().unwrap();
        assert_eq!(texts(&Document::open(&saved).unwrap())[1], "A😀B");
    }
}

#[test]
fn filtered_replacement_of_an_empty_paragraph_replays_before_a_batch() {
    let source = with_body_xml(|xml| xml.replace("<w:r><w:t>Epsilon plain</w:t></w:r>", ""));
    let mut document = Document::open(&source).unwrap();
    assert_eq!(texts(&document)[1], "");
    document
        .replace_paragraph_text("1A000005", "\u{c}")
        .unwrap();
    document.replace_paragraph_text("1A000006", "New").unwrap();
    edit(&mut document, json!([insert_text("1A000006", "!")]));
    let saved = document.save().unwrap();
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(&texts(&reopened)[1..3], &["", "New!"]);
}

#[test]
fn replacing_a_source_symbol_with_its_own_text_is_a_noop() {
    let source = with_body_xml(|xml| {
        xml.replace(
            "<w:t>Epsilon plain</w:t>",
            r#"<w:sym w:font="Wingdings" w:char="0001"/><w:t>abc</w:t>"#,
        )
    });
    for mut step in [
        json!({"text": "\u{1}abc"}),
        json!({"runs": [{"text": "\u{1}"}, {"text": "abc"}]}),
    ] {
        let mut document = Document::open(&source).unwrap();
        step["op"] = json!("replaceText");
        step["target"] = json!({"kind": "paragraph", "story": "body", "paraId": "1A000005"});
        let batch = request(document.version().as_str(), json!([step]));
        assert!(!document.apply_edits(&batch).unwrap().unwrap().applied);
        assert_eq!(document.save().unwrap(), source);
    }
}

#[test]
fn paragraph_replacements_keep_source_characters() {
    let source = with_body_xml(|xml| xml.replace("Epsilon plain", "a\u{1}b"));
    for suffix in ["", "X"] {
        let mut document = Document::open(&source).unwrap();
        let replacement = format!("{}{suffix}", texts(&document)[1]);
        document
            .replace_paragraph_text("1A000005", &replacement)
            .unwrap();
        assert_eq!(texts(&document)[1], replacement);
        document
            .replace_paragraph_text("1A000006", "x\u{c}y")
            .unwrap();
        assert_eq!(texts(&document)[2], "xy");
    }
}

#[test]
fn replacing_a_paragraph_uses_the_full_length_of_the_source_text() {
    let source = with_body_xml(|xml| xml.replace("Epsilon plain", "a\u{1}b\u{1}c"));
    let mut document = Document::open(&source).unwrap();
    assert_eq!(texts(&document)[1], "a\u{1}b\u{1}c");
    document
        .replace_paragraph_text("1A000005", "Replacement")
        .unwrap();
    assert_eq!(texts(&document)[1], "Replacement");
    let saved = document.save().unwrap();
    assert_eq!(texts(&Document::open(&saved).unwrap())[1], "Replacement");
}

#[test]
fn collaborative_typing_beside_a_source_symbol_keeps_it() {
    let symbol = r#"<w:r><w:sym w:font="Wingdings" w:char="0001"/></w:r>"#;
    let source = with_body_xml(|xml| {
        xml.replace(
            "<w:r><w:t>Epsilon plain</w:t></w:r>",
            &format!("{symbol}<w:r><w:t>Epsilon plain</w:t></w:r>"),
        )
    });
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    edit(&mut document, json!([insert_text("1A000005", "!")]));
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains(symbol), "{xml}");
    assert!(xml.contains("Epsilon plain!"), "{xml}");
}

#[test]
fn collaborative_typing_in_a_sibling_cell_keeps_a_source_symbol() {
    let symbol = r#"<w:r><w:sym w:font="Wingdings" w:char="0001"/></w:r>"#;
    let source = with_body_xml(|xml| {
        let table = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="1A000040">{symbol}</w:p></w:tc><w:tc><w:p w14:paraId="1A000041"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
        );
        xml.replace("<w:sectPr>", &format!("{table}<w:sectPr>"))
    });
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let mut step = insert_text("1A000041", "!");
    step["target"]["story"] = json!("body:t0:r0c1");
    edit(&mut document, json!([step]));
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains(symbol), "{xml}");
    assert!(xml.contains("Cell text!"), "{xml}");
}

#[test]
fn remote_text_that_cannot_be_written_as_xml_is_refused() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    for text in ["\0", "\u{1}", "\u{8}", "\u{c}", "\u{fffe}", "\u{ffff}"] {
        let peer = raw_peer(&source, 9);
        raw_append(&peer, text);
        let update = peer
            .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
            .unwrap();
        assert!(matches!(
            assert_unchanged_after(&mut document, |document| document.apply_update_v1(&update)),
            Err(Error::SessionSave(_))
        ));
    }
}

#[test]
fn remote_change_author_and_link_tooltip_must_be_writable_as_xml() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    for author in [true, false] {
        let peer = raw_peer(&source, 9);
        if author {
            peer.insert_text(
                &EditCtx::local("A\u{1}B", DATE).suggesting(),
                docx_edit::Position::new("body", 1),
                "x",
                docx_edit::FormatPolicy::Inherit,
            )
            .unwrap();
        } else {
            let link = json!({"href": "#target", "tooltip": "A\u{fffe}B"});
            peer.set_hyperlink(
                &EditCtx::local(REVIEWER, DATE),
                docx_edit::StoryRange::new("body", 0, 5),
                Some(serde_json::from_value(link).unwrap()),
            )
            .unwrap();
        }
        let update = peer
            .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
            .unwrap();
        assert!(matches!(
            assert_unchanged_after(&mut document, |document| document.apply_update_v1(&update)),
            Err(Error::SessionSave(_))
        ));
    }
}

#[test]
fn source_symbol_does_not_prevent_a_valid_peer_edit() {
    let source = with_body_xml(|xml| {
        xml.replace(
            "<w:t>Delta untouched</w:t>",
            r#"<w:sym w:font="Wingdings" w:char="0001"/><w:t>Delta untouched</w:t>"#,
        )
    });
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let peer = raw_peer(&source, 9);
    raw_append(&peer, "!");
    let update = peer
        .encode_diff_v1(&document.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(document.apply_update_v1(&update).unwrap());
    assert_eq!(texts(&document)[1], "Epsilon plain!");
}

#[test]
fn explicit_replacement_client_must_match_the_replica() {
    let mut document = Document::open_collaborative(&package(), 7).unwrap();
    let context = EditCtx::local(REVIEWER, DATE);
    assert_unchanged_after(&mut document, |document| {
        assert!(matches!(
            document.replace_paragraph_text_with("1A000005", "wrong", 99, &context),
            Err(Error::InvalidClientId { client_id: 99, .. })
        ));
        assert!(matches!(
            document.replace_paragraph_text_at_with(1, "wrong", 99, &context),
            Err(Error::InvalidClientId { client_id: 99, .. })
        ));
    });
    document
        .replace_paragraph_text_at_with(1, "right", 7, &context)
        .unwrap();
    assert_eq!(texts(&document)[1], "right");
}

#[test]
fn raised_parse_limits_survive_local_and_remote_commits() {
    let source = with_body_xml(|xml| {
        let mut body = "<w:body".to_owned();
        for at in 0..1025 {
            body.push_str(&format!(r#" w:budget{at}="x""#));
        }
        body.push('>');
        xml.replace("<w:body>", &body)
    });
    let limits = ParseLimits {
        max_attributes_per_element: 2048,
        ..ParseLimits::default()
    };
    assert!(Document::open_collaborative(&source, 7).is_err());
    let mut a = Document::open_collaborative_with_limits(&source, 7, &limits).unwrap();
    let mut b = Document::open_collaborative_with_limits(&source, 8, &limits).unwrap();
    edit(&mut a, json!([insert_text("1A000005", " patched")]));
    assert!(sync(&a, &mut b));
    assert_converged(&a, &b);
    let xml = document_xml(&a.save().unwrap());
    assert!(xml.contains(r#" w:budget1024="x">"#));
    assert!(xml.contains("Epsilon plain patched"));
}

#[test]
fn sync_rejects_malformed_and_oversized_vectors_and_updates() {
    let source = package();
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    assert_unchanged_after(&mut document, |document| {
        let oversized = vec![0; MAX_UPDATE_BYTES + 1];
        for vector in [
            &[0, 0][..],
            &[1, 7],
            &[1, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x10, 0],
            &[1, 9, 0x80, 0x80, 0x80, 0x80, 0x10],
            &[2, 9, 1, 9, 1],
            &[0x81, 0x80, 0x04],
            &oversized,
        ] {
            assert!(matches!(
                document.encode_diff_v1(vector),
                Err(Error::Edit(EditError::InvalidStateVector(_)))
            ));
        }
        for update in [
            &[0, 0, 0][..],
            &[0x81, 0x80, 0x04],
            &[1, 0x81, 0x80, 0x04, 7, 0, 0],
            &[0, 1, 7, 0x81, 0x80, 0x04, 0, 1],
            &oversized,
        ] {
            assert!(matches!(
                document.apply_update_v1(update),
                Err(Error::Edit(EditError::InvalidUpdate(_)))
            ));
        }
    });
}

#[test]
fn encoders_refuse_updates_over_the_byte_cap() {
    let mut parts = parts(&package());
    edit_part(&mut parts, "word/header1.xml", |xml| {
        xml.replace("Header text", &"x".repeat(MAX_UPDATE_BYTES))
    });
    let document = Document::open_collaborative(&rezip(parts), 7).unwrap();
    let check_cap = |update| {
        assert!(matches!(
            update,
            Err(Error::Edit(EditError::InvalidUpdate(message)))
                if message == format!("update exceeds {MAX_UPDATE_BYTES} bytes")
        ));
    };
    check_cap(document.encode_diff_v1(&[0]));
    check_cap(document.encode_state_as_update_v1());
}

#[test]
fn same_source_full_state_accepts_more_than_65536_seed_structs() {
    let source = with_body_xml(|xml| {
        let paragraphs = "<w:p><w:r><w:t>x</w:t></w:r></w:p>".repeat(66_000);
        xml.replace("<w:sectPr>", &format!("{paragraphs}<w:sectPr>"))
    });
    let a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    let update = a.encode_state_as_update_v1().unwrap();
    assert_eq!(update[0], 1);
    let mut count = 0;
    for (index, &byte) in update[1..].iter().enumerate() {
        count |= u32::from(byte & 0x7f) << (7 * index);
        if byte & 0x80 == 0 {
            break;
        }
    }
    assert!(count > 65_536);
    assert!(!b.apply_update_v1(&update).unwrap());
    assert_eq!(b.save().unwrap(), source);
}

/// A document that ends in a paragraph with a text box, as `around` holds it.
fn with_text_box(around: impl FnOnce(&str) -> String) -> Vec<u8> {
    with_body_xml(|xml| {
        let text_box = r#"<w:p w14:paraId="1A000060"><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p w14:paraId="1A000050"><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#;
        xml.replacen(
            "<w:document ",
            r#"<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
            1,
        )
        .replace("<w:sectPr>", &format!("{}<w:sectPr>", around(text_box)))
    })
}

#[test]
fn a_text_box_takes_new_words_whatever_the_control_around_it_locks() {
    for lock in ["sdtLocked", "contentLocked", "sdtContentLocked"] {
        let source = with_text_box(|held| {
            format!(
                r#"<w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{held}</w:sdtContent></w:sdt>"#
            )
        });
        let mut document = Document::open(&source).unwrap();
        document
            .replace_paragraph_text("1A000050", "Edited")
            .unwrap();
        let xml = document_xml(&document.save().unwrap());
        assert!(xml.contains("<w:t>Edited</w:t>"), "{lock}: {xml}");
        assert!(
            xml.contains(&format!(r#"<w:lock w:val="{lock}"/>"#)),
            "{lock}"
        );
    }
}

#[test]
fn textbox_replacement_is_refused_in_collaboration() {
    let source = with_text_box(str::to_owned);
    let mut standalone = Document::open(&source).unwrap();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    standalone
        .replace_paragraph_text("1A000050", "Edited")
        .unwrap();
    let xml = document_xml(&standalone.save().unwrap());
    assert!(xml.contains("<w:t>Edited</w:t>"), "{xml}");
    assert!(matches!(
        assert_unchanged_after(&mut a, |a| a.replace_paragraph_text("1A000050", "Edited")),
        Err(Error::UnsupportedParagraphEdit(id)) if id == "1A000050"
    ));
    assert!(a.is_collaborative());
    assert_eq!(a.save().unwrap(), source);
}

#[test]
fn an_anchored_comment_is_refused_at_collaborative_open() {
    let mut parts = parts(&package());
    edit_part(&mut parts, "[Content_Types].xml", |xml| {
        xml.replace("</Types>", r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#)
    });
    edit_part(&mut parts, "word/_rels/document.xml.rels", |xml| {
        xml.replace("</Relationships>", r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#)
    });
    edit_part(&mut parts, "word/document.xml", |xml| {
        xml.replace(
            "<w:r><w:t>Epsilon plain</w:t></w:r>",
            r#"<w:commentRangeStart w:id="7"/><w:r><w:t>Epsilon plain</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#,
        )
    });
    parts.insert("word/comments.xml".to_owned(), format!(
        r#"<w:comments {NS}><w:comment w:id="7" w:author="Ann"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#,
    ).into_bytes());
    let source = rezip(parts);
    assert!(Document::open(&source).is_ok());
    assert!(matches!(
        Document::open_collaborative(&source, 7),
        Err(Error::SessionSave(SessionSaveError::Unsupported(
            Unsupported::Comments
        )))
    ));
}

#[test]
fn each_body_comment_marker_is_refused_without_a_comments_part() {
    for marker in [
        r#"<w:commentRangeStart w:id="7"/>"#,
        r#"<w:commentRangeEnd w:id="7"/>"#,
        r#"<w:r><w:commentReference w:id="7"/></w:r>"#,
    ] {
        let source = with_body_xml(|xml| {
            xml.replace(
                "<w:r><w:t>Epsilon plain</w:t></w:r>",
                &format!("{marker}<w:r><w:t>Epsilon plain</w:t></w:r>"),
            )
        });
        assert!(Document::open(&source).is_ok());
        assert!(matches!(
            Document::open_collaborative(&source, 7),
            Err(Error::SessionSave(SessionSaveError::Unsupported(
                Unsupported::Comments
            )))
        ));
    }
}

#[test]
fn each_header_comment_marker_is_refused_without_a_comments_part() {
    for marker in [
        r#"<w:commentRangeStart w:id="7"/>"#,
        r#"<w:commentRangeEnd w:id="7"/>"#,
        r#"<w:r><w:commentReference w:id="7"/></w:r>"#,
    ] {
        let mut parts = parts(&package());
        edit_part(&mut parts, "word/header1.xml", |xml| {
            let run = "<w:r><w:t>Header text</w:t></w:r>";
            xml.replace(run, &format!("{marker}{run}"))
        });
        let source = rezip(parts);
        assert!(Document::open(&source).is_ok());
        assert!(matches!(
            Document::open_collaborative(&source, 7),
            Err(Error::SessionSave(SessionSaveError::Unsupported(
                Unsupported::Comments
            )))
        ));
    }
}

#[test]
fn comment_markers_in_related_note_parts_are_refused() {
    for (part, note) in [("footnotes", "footnote"), ("endnotes", "endnote")] {
        let mut parts = parts(&package());
        edit_part(&mut parts, "[Content_Types].xml", |xml| {
            xml.replace(
                "</Types>",
                &format!(r#"<Override PartName="/word/notes1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{part}+xml"/></Types>"#),
            )
        });
        edit_part(&mut parts, "word/_rels/document.xml.rels", |xml| {
            xml.replace(
                "</Relationships>",
                &format!(r#"<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{part}" Target="notes1.xml"/></Relationships>"#),
            )
        });
        parts.insert(
            "word/notes1.xml".to_owned(),
            format!(
                r#"<w:{part} {NS}><w:{note} w:id="1"><w:p><w:r><w:commentReference w:id="7"/></w:r></w:p></w:{note}></w:{part}>"#,
            )
            .into_bytes(),
        );
        assert!(matches!(
            Document::open_collaborative(&rezip(parts), 7),
            Err(Error::SessionSave(SessionSaveError::Unsupported(
                Unsupported::Comments
            )))
        ));
    }
}

#[test]
fn a_foreign_drawing_extension_may_contain_unprefixed_comment_references() {
    for extension in [
        r#"<extension xmlns="urn:foreign"><commentReference/></extension>"#,
        r#"<ext:extension xmlns:ext="urn:foreign"><commentReference/></ext:extension>"#,
    ] {
        let source = with_body_xml(|xml| {
            let drawing = format!(
                concat!(
                    r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">"#,
                    r#"<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Drawing"/>"#,
                    r#"<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
                    r#"<a:graphicData uri="urn:foreign">{}</a:graphicData>"#,
                    "</a:graphic></wp:inline></w:drawing></w:r></w:p>",
                ),
                extension
            );
            xml.replace("<w:sectPr>", &format!("{drawing}<w:sectPr>"))
        });
        assert!(Document::open_collaborative(&source, 7).is_ok());
    }
}

#[test]
fn an_inserted_paragraph_can_be_replaced_by_index() {
    let source = package();
    let mut a = Document::open_collaborative(&source, 7).unwrap();
    let mut b = Document::open_collaborative(&source, 8).unwrap();
    edit(
        &mut a,
        json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000001" },
            "at": "end",
            "paragraphs": [{ "text": "New paragraph" }],
        }]),
    );
    let index = texts(&a)
        .iter()
        .position(|text| text == "New paragraph")
        .unwrap();
    let context = EditCtx::local(REVIEWER, DATE);
    assert!(matches!(
        assert_unchanged_after(&mut a, |a| {
            a.replace_paragraph_text_at_with(index, "Wrong client", 99, &context)
        }),
        Err(Error::InvalidClientId { client_id: 99, .. })
    ));
    a.replace_paragraph_text_at(index, "Replaced").unwrap();
    assert!(sync(&a, &mut b));
    assert_eq!(texts(&b)[index], "Replaced");
    assert_converged(&a, &b);
}

#[test]
fn standalone_high_client_suggestion_can_be_followed_by_a_batch() {
    let mut document = Document::open(&package()).unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    document
        .replace_paragraph_text_with("1A000005", "Omega", (1 << 53) - 1, &context)
        .unwrap();
    edit(&mut document, json!([insert_text("1A000006", " kept")]));
    let xml = document_xml(&document.save().unwrap());
    assert!(xml.contains("<w:ins ") && xml.contains("Omega"), "{xml}");
    assert!(xml.contains("Eta plain kept"), "{xml}");
}

#[test]
fn standalone_logged_edits_are_in_every_sync_encoding() {
    let source = package();
    let mut document = Document::open(&source).unwrap();
    let base = document.encode_state_vector_v1().unwrap();
    document
        .replace_paragraph_text("1A000005", "Logged")
        .unwrap();
    let vector = document.encode_state_vector_v1().unwrap();
    assert_ne!(base, vector);
    let whole = document.encode_state_as_update_v1().unwrap();
    let diff = document.encode_diff_v1(&base).unwrap();
    let seeded = EditingDoc::new(8);
    let generation = format!("{:x}", Sha256::digest(&source));
    let base_doc = EditingDoc::new(1);
    seed_from_docx_with_generation(&base_doc, &source, &generation[..32]).unwrap();
    seeded
        .apply_update_v1(&base_doc.encode_state_as_update_v1())
        .unwrap();
    let empty = EditingDoc::new(9);
    seeded.apply_update_v1(&diff).unwrap();
    empty.apply_update_v1(&whole).unwrap();
    assert_eq!(seeded.encode_state_vector_v1(), vector);
    assert_eq!(empty.encode_state_vector_v1(), vector);
    assert_eq!(seeded.paragraphs("body").unwrap()[1].text, "Logged");
    assert_eq!(empty.paragraphs("body").unwrap()[1].text, "Logged");
    let mut trailing = base;
    trailing.push(0);
    assert!(matches!(
        document.encode_diff_v1(&trailing),
        Err(Error::Edit(EditError::InvalidUpdate(_)))
    ));
}

#[test]
fn a_cell_is_edited_beside_a_line_that_took_over_a_like_citation() {
    let cite = |id: u32, long: bool, data: &str| {
        let data = format!(r#"<w:fldData xml:space="preserve">{data}</w:fldData>"#);
        let field = match long {
            true => format!(
                r#"<w:r><w:fldChar w:fldCharType="begin">{data}</w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(1)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
            ),
            false => format!(
                r#"<w:fldSimple w:instr=" ADDIN EN.CITE ">{data}<w:r><w:t>(1)</w:t></w:r></w:fldSimple>"#
            ),
        };
        format!(r#"<w:p w14:paraId="1A00001{id}">{field}</w:p>"#)
    };
    let plain = |id: &str, text: &str| {
        format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
    };
    let cell = plain("1A000020", "Cell text");
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"#
    );
    // A text edit in a line of its own lets the save copy the long form too.
    for (long, cell_first) in [(false, false), (false, true), (true, false), (true, true)] {
        let mut files = parts(&package());
        let body = [
            cite(1, long, "QUFB"),
            cite(2, long, "QkJC"),
            plain("1A000021", "Typed"),
            table.clone(),
            plain("1A000022", "Last"),
        ];
        let xml = String::from_utf8(files["word/document.xml"].clone()).unwrap();
        let (head, rest) = xml.split_once("<w:body>").unwrap();
        let end = &rest[rest.find("<w:sectPr").unwrap()..];
        let xml = format!("{head}<w:body>{}{end}", body.concat());
        files.insert("word/document.xml".to_owned(), xml.into_bytes());
        let source = ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap();
        let mut document = Document::open_collaborative(&source, 7).unwrap();
        edit(&mut document, json!([insert_text("1A000021", " more")]));
        let mut in_cell = insert_text("1A000020", " kept");
        in_cell["target"]["story"] = json!("body:t0:r0c0");
        let in_cell = json!([in_cell]);
        if cell_first {
            edit(&mut document, in_cell.clone());
        }
        let peer = raw_peer(&source, 8);
        peer.delete_range(
            &EditCtx::local(REVIEWER, DATE),
            StoryRange::new("body", 0, 2),
        )
        .unwrap();
        document
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        if !cell_first {
            let saved = parts(&document.save().unwrap());
            let xml = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
            assert!(xml.contains("QkJC") && !xml.contains("QUFB"), "{xml}");
            edit(&mut document, in_cell);
        }
        let saved = parts(&document.save().unwrap());
        let xml = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
        assert_eq!(xml.matches("(1)").count(), 1, "{xml}");
        assert!(xml.contains(" kept"), "{xml}");
        assert!(xml.contains(" more"), "{xml}");
    }
}
