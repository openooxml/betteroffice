use std::sync::Arc;

use serde_json::Value;
use yrs::Transact;

use super::{EditSessionCore, EngineErrorKind, Host};
use crate::seed::fixture::{NS, Package};
use crate::structured::{ExportRead, MarkdownContent};
use crate::{EditTextView, ReadParagraphsRequest, StoryRange, TriState};

const BODY: &str = r#"[{"storyId":"body","paragraphs":[{"text":"First"},{"text":"Second"}]}]"#;

fn core(client_id: u64) -> EditSessionCore {
    EditSessionCore::new(client_id, Host::deterministic())
}

#[test]
fn load_json_then_load_converges() {
    let source = core(1);
    source.load_json(BODY).unwrap();
    let loaded = core(2);
    loaded.load(&source.encode_state()).unwrap();
    assert_eq!(source.encode_state_vector(), loaded.encode_state_vector());
    assert_eq!(loaded.story_ids(), vec!["body".to_owned()]);
}

#[test]
fn a_session_that_loads_a_handed_out_state_draws_the_same_ids() {
    let first = core(41);
    first.load_json(BODY).unwrap();
    // Ids that nothing in the document holds any more.
    for _ in 0..3 {
        let doc = first.engine.doc();
        doc.next_id(&doc.yrs_doc().transact());
    }
    let state = first.encode_state();
    let second = core(41);
    second.load(&state).unwrap();
    for session in [&first, &second] {
        let paragraph = session.engine.doc().read_paragraphs(&body()).unwrap();
        let id = &paragraph.paragraphs[0].para_id;
        session.split_paragraph("body", id, 2, None, None).unwrap();
    }
    // The bytes of the states may differ: the entries of a map are written in no fixed order.
    let held = |session: &EditSessionCore| {
        (
            session.paragraphs("body").unwrap(),
            session.story_segments("body").unwrap(),
            session.encode_state_vector(),
        )
    };
    assert_eq!(held(&first), held(&second));
}

#[test]
fn diff_chunks_round_trip_converges() {
    let source = core(1);
    source.load_json(BODY).unwrap();
    let target = core(2);
    let chunks = source
        .encode_diff_chunks(&target.encode_state_vector(), 64)
        .unwrap();
    assert!(!chunks.is_empty());
    target.apply_update_chunks(&chunks).unwrap();
    assert_eq!(source.encode_state_vector(), target.encode_state_vector());
}

#[test]
fn update_events_carry_origin_byte() {
    let source = core(1);
    source.load_json(BODY).unwrap();
    let state = source.encode_state();

    let mut remote = core(2);
    remote.start_update_event_observation().unwrap();
    remote.apply_update(&state).unwrap();
    let event = remote.drain_update_event();
    assert_eq!(event.first(), Some(&1));
    assert!(event.len() > 1);
    assert!(remote.drain_update_event().is_empty());

    let mut local = core(3);
    local.start_update_event_observation().unwrap();
    local.apply_local_update(&state).unwrap();
    let event = local.drain_update_event();
    assert_eq!(event.first(), Some(&0));
    assert!(event.len() > 1);
}

#[test]
fn malformed_update_error_matches_shim_text() {
    let session = core(1);
    let error = session.apply_update(&[255, 255, 255]).unwrap_err();
    assert_eq!(error.kind, EngineErrorKind::Message);
    assert!(
        error.message.starts_with("invalid yrs update: "),
        "{}",
        error.message
    );
}

#[test]
fn version_nonce_depends_on_host_entropy() {
    let one = EditSessionCore::new(7, Host::with_entropy(Arc::new(|| 1)));
    let two = EditSessionCore::new(7, Host::with_entropy(Arc::new(|| 2)));
    assert_ne!(one.engine.doc().version(), two.engine.doc().version());
}

fn body() -> ReadParagraphsRequest {
    ReadParagraphsRequest {
        story: None,
        para_ids: None,
        view: EditTextView::Accepted,
    }
}

fn paragraph_texts(session: &EditSessionCore) -> Vec<String> {
    session
        .engine
        .doc()
        .read_paragraphs(&body())
        .unwrap()
        .paragraphs
        .into_iter()
        .map(|paragraph| paragraph.text)
        .collect()
}

#[test]
fn markdown_omits_hidden_text_only_until_the_first_edit() {
    let body = r#"<w:p w14:paraId="10000001">
        <w:pPr><w:pStyle w:val="SecretPara"/></w:pPr>
        <w:r><w:t>Secret</w:t></w:r>
    </w:p>
    <w:p w14:paraId="10000002"><w:r><w:t>Other</w:t></w:r></w:p>"#;
    let styles = format!(
        r#"<w:styles {NS}>
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
            <w:style w:type="paragraph" w:styleId="SecretPara">
                <w:rPr><w:vanish/></w:rPr>
            </w:style>
        </w:styles>"#
    );
    let bytes = Package::new(body).styles(&styles).bytes();
    let export = |session: &EditSessionCore| {
        let json = session
            .export_markdown_json(r#"{"revisionView":"accepted"}"#)
            .unwrap();
        serde_json::from_str::<ExportRead<MarkdownContent>>(&json)
            .unwrap()
            .content
    };
    let session = core(1);
    session.open_docx(&bytes, true, None, None).unwrap();
    let opened = export(&session);
    assert!(opened.markdown.contains("Other"));
    assert!(!opened.markdown.contains("Secret"));
    let replica = core(3);
    replica.load(&session.encode_state()).unwrap();
    assert!(export(&replica).markdown.contains("Secret"));

    session
        .insert_text("body", "10000002", 5, "!", None, None)
        .unwrap();
    let edited = export(&session);
    assert!(edited.markdown.contains("Secret"));
    assert!(
        edited
            .diagnostics
            .iter()
            .any(|note| note.message == "Hidden text is rendered as visible text.")
    );

    let session = core(2);
    session.open_docx(&bytes, true, None, None).unwrap();
    let id = "10000001";
    session
        .apply_paragraph_style("body", id, 0, id, 6, "Normal", None, None)
        .unwrap();
    assert!(export(&session).markdown.contains("Secret"));
}

#[test]
fn an_empty_read_answers_with_the_version_of_a_full_read() {
    fn read(
        session: &EditSessionCore,
        story: Option<&str>,
        para_ids: Option<Vec<String>>,
    ) -> Result<crate::ReadParagraphsResponse, crate::EditRefusal> {
        session
            .engine
            .doc()
            .read_paragraphs(&ReadParagraphsRequest {
                story: story.map(str::to_owned),
                para_ids,
                view: EditTextView::Accepted,
            })
    }
    let same = |session: &EditSessionCore| {
        let empty = read(session, None, Some(Vec::new())).unwrap();
        let full = read(session, None, None).unwrap();
        assert_eq!(empty.version, full.version);
        assert!(empty.paragraphs.is_empty());
        assert!(!full.paragraphs.is_empty());
        full.version
    };
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap().to_owned();
    session.track_undo();
    let opened = same(&session);
    session
        .insert_text("body", &para_id, 5, "!", None, None)
        .unwrap();
    let edited = same(&session);
    assert_ne!(edited, opened);
    assert!(session.undo());
    let undone = same(&session);
    assert_ne!(undone, edited);
    let remote = core(2);
    let doc = session.engine.doc();
    remote
        .engine
        .doc()
        .apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    remote
        .insert_text("body", &para_id, 0, "r", None, None)
        .unwrap();
    doc.apply_update_v1(&remote.engine.doc().encode_state_as_update_v1())
        .unwrap();
    assert_ne!(same(&session), undone);
    assert!(read(&session, Some("missing"), Some(Vec::new())).is_err());
    assert!(read(&session, Some("missing"), None).is_err());
}

#[test]
fn text_edits_marks_and_raw_ops_run_without_wasm() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    let inserted: Value = serde_json::from_str(
        &session
            .insert_text("body", para_id, 5, "!", None, None)
            .unwrap(),
    )
    .unwrap();
    assert!(inserted["revisionId"].is_null());
    assert_eq!(inserted["range"]["story"], "body");
    assert_eq!(paragraph_texts(&session), ["First!", "Second"]);
    let deleted: Value = serde_json::from_str(
        &session
            .delete_range("body", para_id, 5, para_id, 6, None, None)
            .unwrap(),
    )
    .unwrap();
    assert!(deleted["revisionId"].is_null());
    assert_eq!(deleted["range"]["story"], "body");
    assert_eq!(paragraph_texts(&session), ["First", "Second"]);

    session
        .toggle_mark(
            "body",
            para_id,
            0,
            para_id,
            5,
            r#"{"type":"bold"}"#,
            None,
            None,
        )
        .unwrap();
    assert_eq!(
        session
            .engine
            .doc()
            .selection_context(&StoryRange::new("body", 0, 5))
            .unwrap()
            .bold,
        TriState::On
    );
    session
        .apply_raw_ops("body", r#"[{"op":"insert","index":0,"text":"+"}]"#)
        .unwrap();
    assert_eq!(paragraph_texts(&session), ["+First", "Second"]);
}

#[test]
fn table_edits_run_without_wasm() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    let inserted: Value = serde_json::from_str(
        &session
            .insert_table("body", para_id, 5, 1, 2, None, None)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(inserted["rows"], 1);
    assert_eq!(inserted["columns"], 2);
    let row: Value = serde_json::from_str(
        &session
            .insert_row(
                r#"{"story":"body","tableIndex":0,"row":0,"column":0}"#,
                true,
                None,
                None,
            )
            .unwrap(),
    )
    .unwrap();
    assert_eq!(row["rows"], 2);
    assert_eq!(row["columns"], 2);
    let deleted: Value = serde_json::from_str(
        &session
            .delete_table(&inserted["table"].to_string(), None, None)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(deleted["deletedTable"], true);
    assert_eq!(session.story_ids(), ["body"]);
}

#[test]
fn incomplete_suggesting_author_matches_shim_error() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    let before = session.encode_state();
    let error = session
        .insert_text("body", para_id, 0, "!", Some("author".to_owned()), None)
        .unwrap_err();
    assert_eq!(error.kind, EngineErrorKind::Message);
    assert_eq!(
        error.message,
        "suggesting requires both an author name and an ISO date"
    );
    assert_eq!(session.encode_state(), before);
}

#[test]
fn selection_and_undo_run_without_wasm() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    session
        .set_selection("body", para_id, 1, para_id, 4)
        .unwrap();
    let selection: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
    assert_eq!(
        selection,
        serde_json::json!({
            "anchor": { "story": "body", "paraId": para_id, "offset": 1 },
            "head": { "story": "body", "paraId": para_id, "offset": 4 },
        })
    );

    session.track_undo();
    session
        .insert_text("body", para_id, 5, "!", None, None)
        .unwrap();
    assert_eq!(paragraph_texts(&session), ["First!", "Second"]);
    assert!(session.undo());
    assert_eq!(paragraph_texts(&session), ["First", "Second"]);
    assert!(session.can_redo());
}

/// Paragraph ordinal and offset.
type Place = (usize, u32);

fn para(session: &EditSessionCore, ordinal: usize) -> String {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    paragraphs[ordinal]["paraId"].as_str().unwrap().to_owned()
}

/// Where the anchor and head of `chosen` stand after another peer did `act`, by this peer's own
/// selection and by the same selection kept elsewhere.
fn chosen_after(anchor: Place, head: Place, act: impl Fn(&EditSessionCore)) -> (Place, Place) {
    let session = core(1);
    session.load_json(BODY).unwrap();
    let ids = [para(&session, 0), para(&session, 1)];
    let (from, to) = (&ids[anchor.0], &ids[head.0]);
    let sent: Value = serde_json::from_str(
        &session
            .encode_sticky_selection("body", from, anchor.1, to, head.1)
            .unwrap(),
    )
    .unwrap();
    session
        .set_selection("body", from, anchor.1, to, head.1)
        .unwrap();
    let shared: Value = serde_json::from_str(&session.encoded_selection().unwrap()).unwrap();
    let bytes = |name: &str| -> Vec<u8> { serde_json::from_value(sent[name].clone()).unwrap() };
    for (name, id, offset) in [("anchor", from, anchor.1), ("head", to, head.1)] {
        assert_eq!(shared[name], sent[name]);
        assert_eq!(
            bytes(name),
            session.encode_sticky_position("body", id, offset).unwrap()
        );
    }
    let peer = core(2);
    peer.load(&session.encode_state()).unwrap();
    act(&peer);
    session.apply_update(&peer.encode_state()).unwrap();
    let place = |at: &Value| {
        let ordinal = (0..)
            .find(|ordinal| para(&session, *ordinal) == at["paraId"].as_str().unwrap())
            .unwrap();
        (
            ordinal,
            u32::try_from(at["offset"].as_u64().unwrap()).unwrap(),
        )
    };
    let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
    if let Some(since) = sent["since"].as_array() {
        let [age, clock] =
            [&since[0], &since[1]].map(|n| u32::try_from(n.as_u64().unwrap()).unwrap());
        let kept: Value = serde_json::from_str(
            &session
                .resolve_sticky_selection("body", &bytes("anchor"), &bytes("head"), age, clock)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(
            (&kept["anchor"], &kept["head"]),
            (&own["anchor"], &own["head"])
        );
        assert_eq!(kept["emptied"] == true, own["emptied"] == true);
    }
    (place(&own["anchor"]), place(&own["head"]))
}

#[test]
fn what_a_peer_puts_at_the_edges_of_a_range_is_not_chosen() {
    let types = |ordinal: usize, offset: u32| {
        move |peer: &EditSessionCore| {
            let id = para(peer, ordinal);
            peer.insert_text("body", &id, offset, "XY", None, None)
                .unwrap();
        }
    };
    let deletes = |from: Place, to: Place| {
        move |peer: &EditSessionCore| {
            let (start, end) = (para(peer, from.0), para(peer, to.0));
            peer.delete_range("body", &start, from.1, &end, to.1, None, None)
                .unwrap();
        }
    };
    let types_over = |from: u32, to: u32| {
        move |peer: &EditSessionCore| {
            let id = para(peer, 0);
            peer.replace_range("body", &id, from, &id, to, "XY", None, None)
                .unwrap();
        }
    };
    let splits = |offset: u32| {
        move |peer: &EditSessionCore| {
            peer.split_paragraph("body", &para(peer, 0), offset, None, None)
                .unwrap();
        }
    };
    let (near, far) = ((0, 1), (0, 3));
    for (name, act, expected) in [
        (
            "behind",
            &types(0, 3) as &dyn Fn(&EditSessionCore),
            (near, far),
        ),
        ("in front", &types(0, 1), ((0, 3), (0, 5))),
        ("inside", &types(0, 2), (near, (0, 5))),
        ("a new line behind", &splits(3), (near, far)),
        ("a new line in front", &splits(1), ((1, 0), (1, 2))),
        (
            "the last one gone",
            &deletes((0, 2), (0, 3)),
            (near, (0, 2)),
        ),
        (
            "the first one gone",
            &deletes((0, 1), (0, 2)),
            (near, (0, 2)),
        ),
        ("its end typed over", &types_over(2, 4), (near, (0, 2))),
        ("its start typed over", &types_over(0, 2), ((0, 2), (0, 3))),
        ("all gone", &deletes(near, far), (near, near)),
        (
            "all gone and more",
            &deletes((0, 0), (0, 4)),
            ((0, 0), (0, 0)),
        ),
    ] {
        let (anchor, head) = expected;
        assert_eq!(chosen_after(near, far, act), (anchor, head), "{name}");
        assert_eq!(
            chosen_after(far, near, act),
            (head, anchor),
            "{name}, chosen from its end"
        );
    }
    assert_eq!(chosen_after(near, far, types_over(1, 3)), (far, far));
    assert_eq!(chosen_after(far, near, types_over(1, 3)), (near, near));
    // Where nothing is left the caret stands at the end that was moved.
    let behind_then_gone = |peer: &EditSessionCore| {
        types(0, 3)(peer);
        deletes(near, far)(peer);
    };
    assert_eq!(chosen_after(near, far, behind_then_gone), (far, far));
    assert_eq!(chosen_after(far, near, behind_then_gone), (near, near));
    // To the start of the next line: the end of the line is the last thing chosen.
    let line = ((0, 0), (1, 0));
    assert_eq!(chosen_after(line.0, line.1, types(1, 0)), line);
    assert_eq!(
        chosen_after(line.0, line.1, deletes((0, 5), (1, 0))),
        ((0, 0), (0, 5))
    );
    // From the start of the story, and to its end.
    assert_eq!(chosen_after((0, 0), (1, 6), types(0, 0)), ((0, 2), (1, 6)));
    assert_eq!(chosen_after((0, 0), (1, 6), types(1, 6)), ((0, 0), (1, 6)));
    for at in [(0, 0), (0, 2), (0, 5), (1, 0), (1, 6)] {
        let moved = (at.0, at.1 + 2);
        assert_eq!(chosen_after(at, at, types(at.0, at.1)), (moved, moved));
    }
}

#[test]
fn a_range_tells_what_a_peer_wrote_before_it_was_chosen_from_what_came_later() {
    type Merge = fn(&EditSessionCore, &[u8]);
    let merges: [Merge; 3] = [
        |session, update| session.apply_update(update).unwrap(),
        |session, update| session.apply_update_chunks(&[update.to_vec()]).unwrap(),
        |session, update| {
            session.apply_update_with_inference(update).unwrap();
        },
    ];
    for merge in merges {
        let session = core(1);
        session.load_json(BODY).unwrap();
        let peer = core(2);
        peer.load(&session.encode_state()).unwrap();
        let id = para(&session, 0);
        let types = |offset: u32, text: &str| {
            peer.insert_text("body", &id, offset, text, None, None)
                .unwrap();
            merge(&session, &peer.encode_state());
        };
        let chosen = || {
            let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
            let at = |end: &str| own[end]["offset"].as_u64().unwrap();
            (at("anchor"), at("head"), own["emptied"] == true)
        };
        // An update that is known already is no arrival: one's own deletion stays one's own.
        session.set_selection("body", &id, 1, &id, 3).unwrap();
        let since = session.encode_sticky_selection("body", &id, 1, &id, 3);
        merge(&session, &peer.encode_state());
        assert_eq!(
            since.unwrap(),
            session
                .encode_sticky_selection("body", &id, 1, &id, 3)
                .unwrap()
        );
        types(3, "XY");
        // "sXY" of "FirsXYt", with letters of the peer at its end.
        session.set_selection("body", &id, 2, &id, 5).unwrap();
        types(5, "Z");
        assert_eq!(chosen(), (2, 5, false));
        // The peer goes on behind letters of their own that are chosen.
        types(6, &"z".repeat(100));
        assert_eq!(chosen(), (2, 5, false));
        // One's own text at the end of the range counts to it, the peer's behind it does not.
        session
            .insert_text("body", &id, 5, "o", None, None)
            .unwrap();
        types(6, &"z".repeat(1000));
        assert_eq!(chosen(), (2, 6, false));
        // Nothing of it is left: it says so until something else is selected.
        merge(&session, &{
            peer.apply_update(&session.encode_state()).unwrap();
            peer.delete_range("body", &id, 2, &id, 6, None, None)
                .unwrap();
            peer.encode_state()
        });
        let (anchor, head, emptied) = chosen();
        assert_eq!((anchor, emptied), (head, true));
        let refused = session.collapsed_resident_input_selection().unwrap_err();
        assert!(refused.to_string().contains("collapsed"), "{refused}");
        types(2, "P");
        // A caret as any other: it goes along behind what comes in front of it.
        assert_eq!(chosen(), (anchor + 1, head + 1, true));
        // One's own typing ends that, also where a worker did it.
        session.apply_local_update(&peer.encode_state()).unwrap();
        assert!(!chosen().2);
        for own_act in [EditSessionCore::undo, EditSessionCore::redo] {
            session.mark_selection_emptied();
            assert!(chosen().2);
            own_act(&session);
            assert!(!chosen().2);
        }
        session.set_selection("body", &id, 1, &id, 2).unwrap();
        session.mark_selection_emptied();
        assert!(!chosen().2);
        // What is deleted here is told from what a peer deletes.
        session
            .delete_range("body", &id, 1, &id, 2, None, None)
            .unwrap();
        types(1, "Q");
        assert!(!chosen().2);
    }
}

#[test]
fn what_a_peer_puts_between_a_range_and_ones_own_text_beside_it_is_not_chosen() {
    let puts = |by: &EditSessionCore, from: u32, to: u32, text: &str| {
        by.replace_range(
            "body",
            &para(by, 0),
            from,
            &para(by, 0),
            to,
            text,
            None,
            None,
        )
        .unwrap();
    };
    // "irs" of "First" is chosen; then comes one's own "o", then the peer's text.
    for (name, own, peer_at, chosen) in [
        ("behind it", (4, 4), 4, (1, 4)),
        ("behind one's own", (4, 4), 5, (1, 5)),
        ("in front of it", (1, 2), 2, (4, 6)),
        ("in front of one's own", (1, 2), 1, (3, 6)),
        ("all written over", (1, 4), 2, (1, 5)),
    ] {
        for peer_text in ["XY".to_owned(), "z".repeat(1000)] {
            let session = core(1);
            session.load_json(BODY).unwrap();
            let id = para(&session, 0);
            session.set_selection("body", &id, 1, &id, 4).unwrap();
            puts(
                &session,
                own.0,
                own.1,
                if name == "all written over" {
                    "op"
                } else {
                    "o"
                },
            );
            let peer = core(2);
            peer.load(&session.encode_state()).unwrap();
            puts(&peer, peer_at, peer_at, &peer_text);
            session.apply_update(&peer.encode_state()).unwrap();
            let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
            let at = |end: &str| own[end]["offset"].as_u64().unwrap();
            let longer = |offset: u64| {
                let before = offset > u64::from(peer_at) + 1;
                offset
                    + if before {
                        peer_text.len() as u64 - 2
                    } else {
                        0
                    }
            };
            assert_eq!(
                (at("anchor"), at("head")),
                (longer(chosen.0), longer(chosen.1)),
                "{name}"
            );
        }
    }
}

#[test]
fn the_caret_of_an_emptied_range_stands_at_the_end_that_was_moved() {
    for (anchor, head, caret) in [(1, 3, 3), (3, 1, 1)] {
        let session = core(1);
        session.load_json(BODY).unwrap();
        let id = para(&session, 0);
        let peer = core(2);
        peer.load(&session.encode_state()).unwrap();
        session
            .set_selection("body", &id, anchor, &id, head)
            .unwrap();
        // Text of the peer behind the range comes first, and then the range goes.
        peer.insert_text("body", &id, 3, "XY", None, None).unwrap();
        session.apply_update(&peer.encode_state()).unwrap();
        peer.delete_range("body", &id, 1, &id, 3, None, None)
            .unwrap();
        session.apply_update(&peer.encode_state()).unwrap();
        let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
        let at = |end: &str| own[end]["offset"].as_u64().unwrap();
        assert_eq!((at("anchor"), at("head")), (caret, caret));
    }
}

#[test]
fn a_range_keeps_its_two_positions_where_no_peer_wrote_at_an_edge() {
    let session = core(1);
    session.load_json(BODY).unwrap();
    let (id, next) = (para(&session, 0), para(&session, 1));
    let peer = core(2);
    peer.load(&session.encode_state()).unwrap();
    let ends = || {
        let ends: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
        ["anchor", "head"].map(|end| ends[end]["offset"].as_u64().unwrap())
    };
    let shown = || {
        let sent = session.encoded_selection().unwrap();
        let sent: Value = serde_json::from_str(&sent).unwrap();
        let bytes = |end: &str| serde_json::from_value::<Vec<u8>>(sent[end].clone()).unwrap();
        peer.apply_update(&session.encode_state()).unwrap();
        let there = peer.resolve_encoded_selection("body", &bytes("anchor"), &bytes("head"));
        let there: Value = serde_json::from_str(&there.unwrap()).unwrap();
        ["anchor", "head"].map(|end| there[end]["offset"].as_u64().unwrap())
    };
    let replaces = |from: u32, to: u32, text: &str| {
        session.add_undo_boundary();
        session
            .replace_range("body", &id, from, &id, to, text, None, None)
            .unwrap();
        session.add_undo_boundary();
    };
    session.track_undo();
    session.set_selection("body", &id, 1, &id, 4).unwrap();
    replaces(1, 4, "other");
    peer.insert_text("body", &next, 0, "P", None, None).unwrap();
    session.apply_update(&peer.encode_state()).unwrap();
    assert!(session.undo());
    assert_eq!(ends(), [1, 4]);
    // "iPrs": a program writes behind the letter of the peer.
    session.set_selection("body", &id, 1, &id, 4).unwrap();
    peer.apply_update(&session.encode_state()).unwrap();
    peer.insert_text("body", &id, 2, "P", None, None).unwrap();
    session.apply_update(&peer.encode_state()).unwrap();
    assert_eq!(ends(), [1, 5]);
    replaces(3, 5, "X");
    // Others are shown what is selected here.
    assert_eq!((ends(), shown()), ([1, 2], [1, 2]));
}

#[test]
fn what_a_peer_writes_costs_a_chosen_text_of_ones_own_a_few_looks() {
    use crate::sticky_positions::{STICKY_INDEX_WALKS, STICKY_OFFSET_WALKS};
    let walks = || STICKY_INDEX_WALKS.get() + STICKY_OFFSET_WALKS.get();
    let session = core(1);
    session.load_json(BODY).unwrap();
    let (id, next) = (para(&session, 0), para(&session, 1));
    session.set_selection("body", &id, 0, &id, 5).unwrap();
    session
        .replace_range("body", &id, 0, &id, 5, &"o".repeat(1000), None, None)
        .unwrap();
    let peer = core(2);
    peer.load(&session.encode_state()).unwrap();
    let long = "p".repeat(500);
    for (round, (line, offset, typed)) in [
        (&next, 0, "P"),
        (&next, 0, &long),
        (&next, 0, &long),
        (&id, 1000, "P"),
        (&next, 0, &long),
        (&id, 1000, "P"),
    ]
    .into_iter()
    .enumerate()
    {
        peer.insert_text("body", line, offset, typed, None, None)
            .unwrap();
        let before = walks();
        session.apply_update(&peer.encode_state()).unwrap();
        let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
        let at = |end: &str| own[end]["offset"].as_u64().unwrap();
        assert_eq!((at("anchor"), at("head")), (0, 1000));
        let walked = walks() - before;
        assert!(walked < 12, "{round}: {walked}");
    }
}

#[test]
fn what_a_peer_typed_in_turn_around_a_chosen_letter_does_not_hide_it() {
    let session = core(1);
    session
        .load_json(r#"[{"storyId":"body","paragraphs":[{"text":"xPOy"},{"text":"Second"}]}]"#)
        .unwrap();
    let ids = [para(&session, 0), para(&session, 1)];
    let peer = core(2);
    peer.load(&session.encode_state()).unwrap();
    let chosen = || {
        let own: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
        ["anchor", "head"].map(|end| own[end]["offset"].as_u64().unwrap())
    };
    let types = |id: &str, offset: u32, text: &str| {
        peer.insert_text("body", id, offset, text, None, None)
            .unwrap();
    };
    session
        .set_selection("body", &ids[0], 1, &ids[0], 3)
        .unwrap();
    peer.delete_range("body", &ids[0], 1, &ids[0], 2, None, None)
        .unwrap();
    types(&ids[0], 1, "abc");
    types(&ids[1], 6, "d");
    types(&ids[0], 5, "e");
    session.apply_update(&peer.encode_state()).unwrap();
    assert_eq!(chosen(), [4, 5]);

    // Long texts on both sides, each written on in front of or behind what was there before.
    types(&ids[0], 5, &"f".repeat(300));
    session.apply_update(&peer.encode_state()).unwrap();
    session
        .set_selection("body", &ids[0], 4, &ids[0], 305)
        .unwrap();
    for round in 0..3 {
        types(&ids[0], 305 + 200 * round, &"g".repeat(200));
        types(&ids[0], 4, &"h".repeat(200));
    }
    session.apply_update(&peer.encode_state()).unwrap();
    assert_eq!(chosen(), [604, 905]);
}

#[test]
fn comments_reads_and_identities_run_without_wasm() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    let ranges = serde_json::json!([{
        "story": "body", "startPara": para_id, "startOffset": 0,
        "endPara": para_id, "endOffset": 5,
    }]);
    let added: Value = serde_json::from_str(
        &session
            .add_comment(&ranges.to_string(), "Reviewer", "2026-01-01", r#""Note""#)
            .unwrap(),
    )
    .unwrap();
    let comments: Value = serde_json::from_str(&session.list_comments().unwrap()).unwrap();
    assert_eq!(comments.as_array().unwrap().len(), 1);
    assert_eq!(comments[0]["id"], added["commentId"]);
    assert_eq!(comments[0]["body"], "Note");

    let read: Value = serde_json::from_str(
        &session
            .read_paragraphs_json(r#"{"story":"body","view":"accepted"}"#)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(read["ok"], true);
    let paragraphs = read["paragraphs"].as_array().unwrap();
    assert_eq!(paragraphs.len(), 2);
    assert_eq!(paragraphs[0]["text"], "First");
    assert_eq!(paragraphs[1]["text"], "Second");
    let identities: Value = serde_json::from_str(&session.paragraph_identities().unwrap()).unwrap();
    let identities = identities["paragraphs"].as_array().unwrap();
    assert_eq!(identities.len(), paragraphs.len());
    for (identity, paragraph) in identities.iter().zip(paragraphs) {
        assert_eq!(identity["session"]["paraId"], paragraph["paraId"]);
    }
}

#[test]
fn unknown_selection_story_matches_shim_error() {
    let error = core(1)
        .set_selection("missing", "p1", 0, "p1", 0)
        .unwrap_err();
    assert_eq!(error.kind, EngineErrorKind::Message);
    assert_eq!(error.message, "story \"missing\" was not found");
}

#[test]
fn a_resident_frame_paints_an_arabic_word_from_its_measured_glyphs() {
    let session = core(1);
    session
        .load_json(r#"[{"storyId":"body","paragraphs":[{"text":"مرحبا بالعالم"}]}]"#)
        .unwrap();
    let font = session
        .register_measure_font(include_bytes!(
            "../../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf"
        ))
        .unwrap();
    let request = serde_json::json!({
        "bodyStory": "body",
        "regions": {"sections": [{
            "sectionId": "main",
            "properties": {
                "pageWidth": 4320,
                "pageHeight": 2880,
                "marginTop": 300,
                "marginRight": 300,
                "marginBottom": 300,
                "marginLeft": 300
            }
        }]},
        "measurement": {
            "fontChains": {"calibri|0|0": [font]},
            "defaults": {"fontSize": 11, "fontFamily": "Calibri"},
            "authoritativeShaping": true
        },
        "renderEnv": {}
    });
    session
        .layout_document_with_regions_json(&request.to_string())
        .unwrap();
    session
        .build_display_list_frame(
            &serde_json::json!({"fontChains": {"calibri|0|0": [font]}}).to_string(),
            0.0,
        )
        .unwrap();
    let texts = session
        .engine
        .with_display_list(|list| {
            list.pages[0]
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    docx_layout::display_list::Primitive::GlyphRun(run) => Some(run.text.clone()),
                    _ => None,
                })
                .collect::<Vec<_>>()
        })
        .unwrap();
    assert_eq!(texts, ["مرحبا بالعالم"]);
}

#[test]
fn fonts_layout_frames_and_resident_input_run_without_wasm() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap();
    let ordinary = core(2);
    ordinary.load(&session.encode_state()).unwrap();
    let font = session
        .register_measure_font(include_bytes!(
            "../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
    let request = serde_json::json!({
        "bodyStory": "body",
        "regions": {"sections": [{
            "sectionId": "main",
            "properties": {
                "pageWidth": 4320,
                "pageHeight": 2880,
                "marginTop": 300,
                "marginRight": 300,
                "marginBottom": 300,
                "marginLeft": 300
            }
        }]},
        "measurement": {
            "fontChains": {"calibri|0|0": [font]},
            "defaults": {"fontSize": 11, "fontFamily": "Calibri"},
            "authoritativeShaping": true
        },
        "renderEnv": {}
    });
    let layout: Value = serde_json::from_str(
        &session
            .layout_document_with_regions_json(&request.to_string())
            .unwrap(),
    )
    .unwrap();
    assert!(!layout["layout"]["pages"].as_array().unwrap().is_empty());
    let frame = session
        .build_display_list_frame(
            &serde_json::json!({"fontChains": {"calibri|0|0": [font]}}).to_string(),
            0.0,
        )
        .unwrap();
    assert!(!frame.is_empty());
    session
        .set_selection("body", para_id, 2, para_id, 2)
        .unwrap();
    let caret: Value =
        serde_json::from_str(&session.resident_caret_snapshot_json().unwrap()).unwrap();
    let rect = &caret["caretRect"];
    let hit: Value = serde_json::from_str(
        &session
            .display_hit_test_regions_json(
                rect["pageIndex"].as_u64().unwrap() as u32,
                rect["x"].as_f64().unwrap(),
                rect["y"].as_f64().unwrap() + rect["height"].as_f64().unwrap() / 2.0,
            )
            .unwrap(),
    )
    .unwrap();
    assert_eq!(hit["region"], "body");
    assert_eq!(hit["target"], "text");
    let hit_pos = hit["pos"].as_i64().unwrap();
    let hit_caret = session
        .engine
        .with_display_list(|list| docx_layout::hit::caret_rect(list, hit_pos))
        .unwrap()
        .unwrap();
    let hit_caret = serde_json::to_value(hit_caret).unwrap();
    for key in ["pageIndex", "x", "y", "height"] {
        assert_eq!(hit_caret[key], rect[key], "{key}");
    }

    let receipt: Value = serde_json::from_str(
        &ordinary
            .insert_text("body", para_id, 2, "!", None, None)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(
        receipt,
        serde_json::json!({
            "revisionId": null,
            "range": {
                "story": "body",
                "start": {"paraId": para_id, "offset": 2},
                "end": {"paraId": para_id, "offset": 3}
            }
        })
    );
    let frame = session
        .apply_input("!", caret["frameEpoch"].as_f64().unwrap())
        .unwrap();
    assert!(!frame.is_empty());
    assert_eq!(paragraph_texts(&session), ["Fi!rst", "Second"]);
    assert_eq!(paragraph_texts(&session), paragraph_texts(&ordinary));
    let selection: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
    assert_eq!(selection["head"]["story"], receipt["range"]["story"]);
    assert_eq!(
        selection["head"]["paraId"],
        receipt["range"]["end"]["paraId"]
    );
    assert_eq!(
        selection["head"]["offset"],
        receipt["range"]["end"]["offset"]
    );
    assert_eq!(selection["anchor"], selection["head"]);
}

#[test]
fn invalid_resident_frame_epoch_matches_shim_error_before_mutation() {
    let session = core(1);
    session.load_json(BODY).unwrap();
    let before = session.encode_state();
    let error = session.apply_input("!", -1.0).unwrap_err();
    assert_eq!(error.kind, EngineErrorKind::Message);
    assert_eq!(
        error.message,
        "expected_frame_epoch must be a non-negative safe integer"
    );
    assert_eq!(session.encode_state(), before);
}

/// A session whose body table names cell (0, 2) while its story is missing: one replica split
/// a cell, another inserted a row, the first undid its split, after the row reached it when
/// `synced`. With `select_early` the session placed its caret in that cell while it still had
/// its story.
fn missing_cell_session(synced: bool, select_early: bool) -> (EditSessionCore, String) {
    let ctx = crate::EditCtx::local("Ada", "2026-11-10T00:00:00Z");
    let origin = crate::EditingDoc::new(100);
    origin
        .create_story("body", "Hello", "Normal", "left")
        .unwrap();
    origin
        .insert_table(&ctx, crate::Position::new("body", 0), 1, 2)
        .unwrap();
    let state = origin.encode_state_as_update_v1();
    let open = |client| {
        let doc = crate::EditingDoc::new(client);
        doc.apply_update_v1(&state).unwrap();
        doc
    };
    let (splitter, peer) = (open(91), open(92));
    let exchange = || {
        let from_splitter = splitter.encode_state_as_update_v1();
        let from_peer = peer.encode_state_as_update_v1();
        peer.apply_update_v1(&from_splitter).unwrap();
        splitter.apply_update_v1(&from_peer).unwrap();
    };
    let mut undo = splitter.undo_manager();
    splitter
        .split_cell_grid(
            &ctx,
            &crate::CellLoc::new("body", 0, 0, 1),
            Some(1),
            Some(2),
        )
        .unwrap();
    exchange();
    let session = core(93);
    if select_early {
        session
            .apply_update(&splitter.encode_state_as_update_v1())
            .unwrap();
        let payload = session
            .engine
            .doc()
            .table_payload(&crate::TableLocator::new("body", 0))
            .unwrap();
        let rows = serde_json::to_value(&payload["rows"]).unwrap();
        let cell = rows[0]["cells"][2]["story"].as_str().unwrap().to_owned();
        let paragraphs = session.engine.doc().paragraphs(&cell).unwrap();
        let para = paragraphs[0].para_id.clone();
        session.set_selection(&cell, &para, 0, &para, 0).unwrap();
    }
    peer.insert_row(&ctx, &crate::CellLoc::new("body", 0, 0, 0), true)
        .unwrap();
    if synced {
        exchange();
    }
    assert!(undo.undo());
    exchange();
    session
        .apply_update(&splitter.encode_state_as_update_v1())
        .unwrap();
    let payload = session
        .engine
        .doc()
        .table_payload(&crate::TableLocator::new("body", 0))
        .unwrap();
    let rows = serde_json::to_value(&payload["rows"]).unwrap();
    let cell = rows[0]["cells"][2]["story"].as_str().unwrap().to_owned();
    assert!(!session.story_ids().contains(&cell), "{cell}");
    (session, cell)
}

#[test]
fn every_write_aimed_at_a_cell_without_its_story_is_refused_before_its_argument_checks() {
    for synced in [true, false] {
        refuses_every_write(synced);
    }
}

fn refuses_every_write(synced: bool) {
    let (session, cell) = missing_cell_session(synced, false);
    let key = format!("{cell}#p0");
    let collapsed = serde_json::json!([{
        "story": cell, "startPara": key, "startOffset": 0, "endPara": key, "endOffset": 0,
    }])
    .to_string();
    let before = (session.encode_state_vector(), session.encode_state());
    let (c, k) = (cell.as_str(), key.as_str());
    let results: Vec<(&str, Result<(), super::EngineError>)> = vec![
        (
            "insert_text with a break",
            session.insert_text(c, k, 0, "a\nb", None, None).map(drop),
        ),
        (
            "edit_text_resident",
            session
                .edit_text_resident(c, k, 0, k, 0, Some("x".to_owned()))
                .map(drop),
        ),
        (
            "edit_text_resident over a range",
            session.edit_text_resident(c, k, 0, k, 0, None).map(drop),
        ),
        (
            "collapsed delete_range",
            session.delete_range(c, k, 0, k, 0, None, None).map(drop),
        ),
        (
            "collapsed replace_range with no text",
            session
                .replace_range(c, k, 0, k, 0, "", None, None)
                .map(drop),
        ),
        (
            "collapsed toggle_mark",
            session
                .toggle_mark(c, k, 0, k, 0, r#"{"type":"bold"}"#, None, None)
                .map(drop),
        ),
        (
            "collapsed format_range",
            session
                .format_range(c, k, 0, k, 0, r#"{"bold":true}"#, None, None)
                .map(drop),
        ),
        (
            "collapsed set_hyperlink",
            session
                .set_hyperlink(c, k, 0, k, 0, r#"{"url":"x"}"#, None, None)
                .map(drop),
        ),
        (
            "collapsed clear_formatting",
            session
                .clear_formatting(c, k, 0, k, 0, None, None)
                .map(drop),
        ),
        (
            "merge_paragraphs on the last paragraph",
            session.merge_paragraphs(c, k, None, None).map(drop),
        ),
        (
            "insert_image with a malformed payload",
            session
                .insert_image(c, k, 0, "not json", None, None)
                .map(drop),
        ),
        (
            "insert_section_break",
            session.insert_section_break(c, k, 0, "nextPage"),
        ),
        (
            "insert_watermark",
            session.insert_watermark(c, k, 0, r#"{"text":"DRAFT"}"#),
        ),
        ("insert_page_break", session.insert_page_break(c, k, 0)),
        (
            "collapsed add_comment",
            session
                .add_comment(&collapsed, "Ada", "2026-11-10T00:00:00Z", "\"note\"")
                .map(drop),
        ),
        (
            "collapsed set_comment_ranges",
            session.set_comment_ranges("missing", &collapsed),
        ),
        ("apply_raw_ops", session.apply_raw_ops(c, "not json")),
    ];
    for (what, result) in results {
        let error = result.expect_err(what);
        assert!(error.message.contains("has no story"), "{what}: {error}");
        assert_eq!(error.kind, EngineErrorKind::CellHasNoStory, "{what}");
    }
    assert_eq!(
        (session.encode_state_vector(), session.encode_state()),
        before
    );
}

#[test]
fn a_caret_placed_before_the_cell_lost_its_story_reads_at_its_empty_paragraph() {
    for synced in [true, false] {
        let (session, cell) = missing_cell_session(synced, true);
        let before = (session.encode_state_vector(), session.encode_state());
        let selection: Value = serde_json::from_str(&session.selection().unwrap()).unwrap();
        for end in ["anchor", "head"] {
            assert_eq!(selection[end]["story"], cell.as_str(), "synced={synced}");
            assert_eq!(selection[end]["paraId"], format!("{cell}#p0"));
            assert_eq!(selection[end]["offset"], 0);
        }
        assert_eq!(
            (session.encode_state_vector(), session.encode_state()),
            before
        );
    }
}

#[test]
fn loading_stories_that_include_a_cell_without_its_story_seeds_none_of_them() {
    for synced in [true, false] {
        let (session, cell) = missing_cell_session(synced, false);
        let before = (session.encode_state_vector(), session.encode_state());
        let request = serde_json::json!([
            {"storyId": "fresh", "paragraphs": [{"text": "first"}]},
            {"storyId": cell, "paragraphs": [{"text": "second"}]},
        ])
        .to_string();
        let error = session.load_json(&request).unwrap_err();
        assert_eq!(error.kind, EngineErrorKind::CellHasNoStory, "{error}");
        assert!(!session.story_ids().contains(&"fresh".to_owned()));
        assert_eq!(
            (session.encode_state_vector(), session.encode_state()),
            before
        );
    }
}

#[test]
fn resident_input_and_delete_in_a_cell_without_its_story_refuse_with_its_kind() {
    for synced in [true, false] {
        let (session, cell) = missing_cell_session(synced, true);
        let key = format!("{cell}#p0");
        let before = (session.encode_state_vector(), session.encode_state());
        let results: Vec<(&str, Result<(), super::EngineError>)> = vec![
            ("apply_input", session.apply_input("x", 0.0).map(drop)),
            (
                "apply_input_profiled",
                session.apply_input_profiled("x", 0.0).map(drop),
            ),
            (
                "apply_delete",
                session.apply_delete("backward", 0.0, 1).map(drop),
            ),
            (
                "apply_delete_profiled",
                session.apply_delete_profiled("forward", 0.0, 1).map(drop),
            ),
            (
                "edit_text_resident",
                session
                    .edit_text_resident(&cell, &key, 0, &key, 0, Some("x".to_owned()))
                    .map(drop),
            ),
        ];
        for (what, result) in results {
            let error = result.expect_err(what);
            assert_eq!(error.kind, EngineErrorKind::CellHasNoStory, "{what}");
        }
        assert_eq!(
            (session.encode_state_vector(), session.encode_state()),
            before
        );
    }
}

#[test]
fn a_cell_refusal_keeps_its_kind_through_a_plain_message() {
    let refusal = crate::OpError::CellHasNoStory("body:t0:r0c2~7".to_owned());
    assert_eq!(
        super::EngineError::message(refusal).kind,
        EngineErrorKind::CellHasNoStory
    );
    let missing = crate::EditError::StoryNotFound("table cell \"x\" has no story".to_owned());
    assert_eq!(
        super::EngineError::message(missing).kind,
        EngineErrorKind::Message
    );
}

fn control_package(body: &str) -> Vec<u8> {
    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#),
        ),
        (
            "word/document.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="{W}"><w:body>{body}<w:sectPr/></w:body></w:document>"#),
        ),
    ];
    let entries: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, content)| (name.to_owned(), content.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

#[test]
fn control_targets_are_reused_until_a_story_their_controls_read_changes() {
    let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
    let paragraph = |id: &str, content: &str| {
        format!(
            r#"<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="{id}">{content}</w:p>"#
        )
    };
    let inline = format!(
        r#"{}<w:sdt><w:sdtPr><w:tag w:val="name"/><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        run("Before "),
        run("Ada"),
        run(" after")
    );
    let block = format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="block"/><w:id w:val="8"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        paragraph("10000002", &run("Inside the block"))
    );
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        paragraph("10000003", &run("Cell text"))
    );
    let body = format!(
        "{}{block}{table}{}",
        paragraph("10000001", &inline),
        paragraph("10000004", &run("Tail"))
    );
    let session = core(31);
    session
        .open_docx(&control_package(&body), true, None, None)
        .unwrap();
    let fresh = |session: &EditSessionCore| {
        let cached = session.control_targets.take();
        let answer = session.content_control_targets_json().unwrap();
        session.control_targets.replace(cached);
        answer
    };
    let targets = |session: &EditSessionCore| {
        crate::content_controls::INVENTORY_BUILDS.with(|builds| builds.set(0));
        let answer = session.content_control_targets_json().unwrap();
        let built = crate::content_controls::INVENTORY_BUILDS.with(|builds| builds.get());
        assert_eq!(answer, fresh(session));
        (answer, built)
    };
    let type_into = |session: &EditSessionCore, story: &str| {
        let index = session.engine.doc().paragraph_index(story).unwrap();
        let para = index.para_at(0).unwrap().para_id.to_string();
        session
            .insert_text(story, &para, 1, "x", None, None)
            .unwrap();
    };
    let stories = session.story_ids();
    let cell = stories
        .iter()
        .find(|story| story.contains(":t0:r0c0"))
        .expect("a table cell story")
        .clone();
    let (first, built) = targets(&session);
    let listed: Vec<Value> = serde_json::from_str(&first).unwrap();
    assert_eq!((listed.len(), built), (2, 1), "{first}");
    let block_story = stories
        .iter()
        .find(|story| *story != "body" && *story != &cell && !story.starts_with("hf:"))
        .expect("the block control's story")
        .clone();

    assert_eq!(targets(&session).1, 0, "nothing changed");
    type_into(&session, &cell);
    assert_eq!(targets(&session).1, 0, "the cell holds no control");
    type_into(&session, &block_story);
    let (inside, built) = targets(&session);
    assert_eq!(built, 1, "the block control reads its story");
    assert_ne!(inside, first);
    type_into(&session, "body");
    assert_eq!(targets(&session).1, 1, "the body holds the inline control");
    assert_eq!(targets(&session).1, 0);
}

#[test]
fn ensured_list_attributes_are_written_with_nested_keys_sorted() {
    let session = core(1);
    let seeded: Value = serde_json::from_str(&session.load_json(BODY).unwrap()).unwrap();
    let para_id = seeded["body"][0].as_str().unwrap().to_owned();
    let json = session
        .ensure_list_definition("body", &para_id, "bullet")
        .unwrap();
    assert!(json.contains(r#""listDef":{"key":""#), "{json}");
    assert!(json.contains(r#""numPr":{"ilvl":"#), "{json}");
}

#[test]
fn later_edits_keep_the_imported_localized_size() {
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Alternate"><w:name w:val="Normalny"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style></w:styles>"#
    );
    let bytes = Package::new("<w:p/>")
        .part("styles.xml", "rIdStyles", "styles", "styles", &styles)
        .bytes();
    let session = core(1);
    docx_parse::styles::with_localized_normal_name("Normalny", || {
        session.seed_from_docx(&bytes, None)
    })
    .unwrap();
    docx_parse::styles::with_localized_normal_name("", || {
        let resolver = session.paragraph_style_resolver().unwrap();
        assert_eq!(
            resolver.as_ref().unwrap().run_attrs(Some("Child"), None)["fontSize"]["size"].as_f64(),
            Some(20.)
        );
    });
}

#[test]
fn a_session_materializes_with_the_localized_normal_name_of_its_opening() {
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Local"><w:name w:val="Normalny"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style></w:styles>"#
    );
    let bytes = Package::new("<w:p/>")
        .part("styles.xml", "rIdStyles", "styles", "styles", &styles)
        .bytes();
    let session = core(1);
    docx_parse::styles::with_localized_normal_name("Normalny", || {
        session.seed_from_docx(&bytes, None)
    })
    .unwrap();
    let materialized: Value =
        serde_json::from_str(&session.materialize_docx().unwrap().unwrap()).unwrap();
    assert_eq!(
        materialized["document"]["package"]["styles"]["styles"][0]["rPr"]["fontSize"].as_f64(),
        Some(20.)
    );
}

#[test]
fn a_session_opens_previews_materializes_and_saves_with_its_localized_normal_name() {
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Local"><w:name w:val="Normalny"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style></w:styles>"#
    );
    let bytes = Package::new("<w:p><w:r><w:t>One</w:t></w:r></w:p>")
        .part("styles.xml", "rIdStyles", "styles", "styles", &styles)
        .bytes();
    let normal_size = |json: &str| {
        let host: Value = serde_json::from_str(json).unwrap();
        let envelope = host.get("envelope").unwrap_or(&host);
        envelope["document"]["package"]["styles"]["styles"][0]["rPr"]["fontSize"].as_f64()
    };
    let named = |name: Option<&str>| {
        let session = core(1);
        if let Some(name) = name {
            session.set_localized_normal_name(name);
        }
        session
    };
    for (name, size) in [
        (Some("Normalny"), 20.),
        (Some("Standard"), 40.),
        (None, 40.),
    ] {
        let preview = named(name).open_docx_preview(&bytes, 5).unwrap().unwrap();
        assert_eq!(normal_size(&preview), Some(size));
        let session = named(name);
        let host = session.seed_from_docx(&bytes, None).unwrap();
        assert_eq!(normal_size(&host), Some(size));
        let materialized = session.materialize_docx().unwrap().unwrap();
        assert_eq!(normal_size(&materialized), Some(size));
        let saved = session.save_docx(&Default::default()).unwrap();
        let styles_part = |bytes: &[u8]| {
            let parts = ooxml_opc::unzip_parts(bytes).unwrap();
            parts
                .into_iter()
                .find(|(name, _)| name == "word/styles.xml")
                .unwrap()
                .1
        };
        assert_eq!(styles_part(&saved.bytes), styles_part(&bytes));
    }
}
