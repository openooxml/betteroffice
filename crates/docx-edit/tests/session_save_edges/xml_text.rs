use super::*;
use docx_edit::{EditRequest, OpError, RichRun, TriState, UndoSession};
use docx_parse::serializer::{S13SaveOptions, S13SaveRequest, SerializerDeterminism};
use docx_parse::xml::{ParseBudget, ParseLimits, parse_xml};
use docx_parse::{S13SourceParagraph, S13SourceParagraphs, write_docx_s13};
use serde_json::json;
use sha2::{Digest, Sha256};

const INPUTS: [&str; 9] = [
    "a\u{1}b",
    "a\u{8}b",
    "a\u{c}b",
    "a\u{1f}b",
    "a\u{fffe}b",
    "a\u{ffff}b",
    "😀\0\u{1}\u{8}\u{c}\u{e}\u{1f}\u{fffe}\u{ffff}&<>\u{85}",
    "\0\u{1}\u{c}\u{ffff}",
    "a\u{1}\t😀b",
];

fn source() -> Vec<u8> {
    package(
        concat!(
            r#"<w:p w14:paraId="1A000001"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="1A000002"><w:r><w:t>Tabbed</w:t>"#,
            r#"<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r></w:p>"#,
            r#"<w:p w14:paraId="1A000003"><w:r><w:t>After</w:t></w:r></w:p>"#,
            "<w:sectPr/>"
        ),
        true,
        &[],
    )
}

fn legal(ch: char) -> bool {
    !matches!(ch, '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}')
}

fn check_xml(bytes: &[u8]) {
    for (name, data) in parts(bytes) {
        let xml = std::str::from_utf8(&data).unwrap();
        assert!(xml.chars().all(legal), "{name}: {xml:?}");
        let limits = ParseLimits::default();
        let parsed = parse_xml(&data, &name, &mut ParseBudget::new(&limits)).unwrap();
        assert_eq!(parsed.roots.len(), 1, "{name}");
    }
}

fn texts(doc: &EditingDoc) -> Vec<String> {
    doc.paragraphs("body")
        .unwrap()
        .into_iter()
        .map(|p| p.text)
        .collect()
}

fn save_routes(
    doc: &EditingDoc,
    bytes: &[u8],
    options: &SessionSaveOptions,
) -> [Result<Vec<u8>, SessionSaveError>; 2] {
    let native = doc.save_docx_with_options(options).map(|save| save.bytes);
    let request = doc.save_docx_request(options).map(|request| match request {
        Some(request) => write_docx_s13(request, bytes).unwrap(),
        None => bytes.to_vec(),
    });
    [native, request]
}

fn selective(bytes: &[u8], slot: usize) -> SessionSaveOptions {
    SessionSaveOptions {
        source_paragraphs: Some(S13SourceParagraphs {
            part_sha256: format!("{:x}", Sha256::digest(&parts(bytes)[DOCUMENT])),
            paragraphs: vec![S13SourceParagraph {
                path: vec![0, slot as u32],
                block: slot,
            }],
        }),
        ..Default::default()
    }
}

fn full_save(doc: &EditingDoc, bytes: &[u8]) -> Vec<u8> {
    let package = doc
        .project_document(&Default::default())
        .unwrap()
        .document
        .package;
    let body = package.document;
    let request = S13SaveRequest {
        determinism: SerializerDeterminism {
            seed: format!("{:x}", Sha256::digest(bytes)),
            now: SessionSaveOptions::default().now,
        },
        document: docx_parse::DocumentBody {
            content: body.content,
            final_section_properties: body.final_section_properties,
            custom_root_bindings: body.custom_root_bindings,
            comments: body.comments,
            ..Default::default()
        },
        header_entries: Vec::new(),
        footer_entries: Vec::new(),
        footnotes: Vec::new(),
        endnotes: Vec::new(),
        footnote_separators: Vec::new(),
        endnote_separators: Vec::new(),
        relationship_entries: package.relationship_entries,
        numbering: None,
        options: S13SaveOptions {
            update_modified_date: false,
            modified_by: None,
        },
        paragraph_ids: None,
        selective: None,
    };
    write_docx_s13(request, bytes).unwrap()
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Place {
    Plain,
    New,
    Tabbed,
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Entry {
    Insert,
    Replace,
    Rich,
    BatchInsert,
    BatchReplace,
    Paragraph,
}

fn exercise(bytes: &[u8], place: Place, entry: Entry, runs: bool, input: &str) -> Vec<Vec<u8>> {
    let doc = open(bytes);
    assert!(doc.prime_save_seed_states(4096, 16 * 1024 * 1024));
    let ctx = EditCtx::local("", "");
    if place == Place::New {
        doc.split_paragraph(&ctx, Position::new("body", 2), None)
            .unwrap();
    }
    let slot = usize::from(place != Place::Plain);
    let before = texts(&doc);
    let key = &doc.paragraphs("body").unwrap()[slot].para_id;
    let end = doc.paragraph_mark_position(key).unwrap().index;
    let len = before[slot].encode_utf16().count() as u32;
    let undo = UndoSession::new();
    undo.track(&doc);
    let cleaned: String = input.chars().filter(|&ch| legal(ch)).collect();
    let range = StoryRange::new("body", end - len, end);
    let (from, to) = match entry {
        Entry::Insert | Entry::Replace | Entry::Rich => {
            let receipt = match entry {
                Entry::Insert => doc.insert_text(
                    &ctx,
                    Position::new("body", end),
                    input,
                    FormatPolicy::Inherit,
                ),
                Entry::Replace => doc.replace_range(&ctx, range, input),
                _ => doc.replace_range_rich(
                    &ctx,
                    range,
                    &[RichRun {
                        text: input.to_owned(),
                        ..Default::default()
                    }],
                ),
            }
            .unwrap();
            let range = receipt.range.unwrap();
            (range.start.offset, range.end.offset)
        }
        _ => {
            let mut content = if runs && !input.is_empty() {
                json!({"runs": [{"text": input, "marks": {"bold": true}}]})
            } else {
                json!({"text": input})
            };
            let step = if entry == Entry::Paragraph {
                json!({"op": "insertParagraphs", "target": {"story": "body", "paraId": key},
                    "at": "end", "paragraphs": [content]})
            } else {
                content["target"] = json!({"kind": "paragraph", "story": "body", "paraId": key});
                if entry == Entry::BatchInsert {
                    content["op"] = json!("insertText");
                    content["at"] = json!("end");
                } else {
                    content["op"] = json!("replaceText");
                }
                content
            };
            let batch = json!({"expectVersion": doc.version().as_str(), "steps": [step]});
            let request = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
            let applied = doc.apply_edits(&request, &undo).unwrap().unwrap();
            let range = applied.receipts[0].range.as_ref().unwrap();
            (range.start.offset, range.end.offset)
        }
    };
    let mut expected = before.clone();
    let start = match entry {
        Entry::Insert | Entry::BatchInsert => {
            expected[slot].push_str(&cleaned);
            len
        }
        Entry::Paragraph => {
            expected.insert(slot + 1, cleaned.clone());
            0
        }
        _ => {
            expected[slot].clone_from(&cleaned);
            0
        }
    };
    assert_eq!(
        (from, to),
        (start, start + cleaned.encode_utf16().count() as u32)
    );
    assert_eq!(texts(&doc), expected);
    let mut options = vec![SessionSaveOptions::default()];
    if place != Place::New && entry != Entry::Paragraph {
        options.push(selective(bytes, slot));
    }
    let mut saves = Vec::new();
    for option in options {
        for result in save_routes(&doc, bytes, &option) {
            if option.source_paragraphs.is_some() && before != expected {
                let SessionSaveError::Write(message) = result.unwrap_err() else {
                    panic!("expected selective save to refuse a seed without raw marks");
                };
                assert_eq!(
                    message,
                    "the live document has changes outside the selected paragraph runs"
                );
            } else if cleaned.contains('\t') {
                assert!(matches!(
                    result,
                    Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                        family: ProjectionFamily::Fields, kind, ..
                    })) if kind == "unsourcedTab"
                ));
            } else {
                let saved = result.unwrap();
                check_xml(&saved);
                assert_eq!(texts(&open(&saved)), expected);
                saves.push(saved);
            }
        }
    }
    assert_eq!(undo.undo(), before != expected);
    assert_eq!(texts(&doc), before);
    saves
}

#[test]
fn filtered_edits_match_clean_edits_on_each_save_route() {
    let bytes = source();
    for place in [Place::Plain, Place::New, Place::Tabbed] {
        for (entry, runs) in [
            (Entry::Insert, false),
            (Entry::Replace, false),
            (Entry::Rich, false),
            (Entry::BatchInsert, false),
            (Entry::BatchInsert, true),
            (Entry::BatchReplace, false),
            (Entry::BatchReplace, true),
            (Entry::Paragraph, false),
            (Entry::Paragraph, true),
        ] {
            for input in INPUTS {
                let clean: String = input.chars().filter(|&ch| legal(ch)).collect();
                let saved = exercise(&bytes, place, entry, runs, input);
                let reference = exercise(&bytes, place, entry, runs, &clean);
                assert!(saved == reference, "{place:?} {entry:?} {runs} {input:?}");
            }
        }
    }
}

#[test]
fn bold_replacements_keep_source_characters() {
    let symbol = r#"<w:sym w:font="Wingdings" w:char="0001"/>"#;
    for (content, expected) in [
        ("<w:t>a\u{1}b</w:t>".to_owned(), "a\u{1}b"),
        (format!("<w:t>a</w:t>{symbol}<w:t>b</w:t>"), "a\u{1}b"),
        (symbol.to_owned(), "\u{1}"),
    ] {
        let body = paragraph("1A000001", &format!("<w:r>{content}</w:r>"));
        let doc = open(&package(&body, false, &[]));
        let p = &doc.paragraphs("body").unwrap()[0];
        assert_eq!(p.text, expected);
        let replace = |mut step: Value| {
            step["op"] = json!("replaceText");
            step["target"] = json!({"kind": "paragraph", "story": "body", "paraId": p.para_id});
            let batch = json!({"expectVersion": doc.version().as_str(), "steps": [step]});
            let request = EditRequest::from_json(&batch.to_string()).unwrap().unwrap();
            let applied = doc
                .apply_edits(&request, &UndoSession::new())
                .unwrap()
                .unwrap();
            assert!(applied.applied);
        };
        replace(json!({"runs": [{"text": p.text, "marks": {"bold": true}}]}));
        assert_eq!(texts(&doc), [expected]);
        let range = StoryRange::new("body", 0, expected.encode_utf16().count() as u32);
        assert_eq!(doc.selection_context(&range).unwrap().bold, TriState::On);
        let extended = format!("{expected}X");
        replace(json!({"text": extended}));
        assert_eq!(texts(&doc), [extended]);
    }
}

#[test]
fn only_forbidden_text_inside_the_replaced_range_disables_filtering() {
    let body = paragraph("1A000001", &run("😀a\u{1}b"));
    let bytes = package(&body, false, &[]);
    let ctx = EditCtx::local("", "");
    for rich in [false, true] {
        for (start, expected) in [(2, "😀xy\u{1}b"), (3, "😀ax\u{c}yb")] {
            let doc = open(&bytes);
            let range = StoryRange::new("body", start, start + 1);
            if rich {
                let runs = ["x", "\u{c}y"].map(|text| RichRun {
                    text: text.to_owned(),
                    ..Default::default()
                });
                doc.replace_range_rich(&ctx, range, &runs).unwrap();
            } else {
                doc.replace_range(&ctx, range, "x\u{c}y").unwrap();
            }
            assert_eq!(texts(&doc), [expected]);
        }
    }
}

#[test]
fn selective_save_with_raw_marks_matches_clean_text() {
    let bytes = source();
    let options = selective(&bytes, 0);
    let save = |input: &str| {
        let doc = open(&bytes);
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 5),
            input,
            FormatPolicy::Inherit,
        )
        .unwrap();
        save_routes(&doc, &bytes, &options).map(|result| {
            let saved = result.unwrap();
            check_xml(&saved);
            assert_eq!(texts(&open(&saved))[0], "Plaina😀");
            saved
        })
    };
    assert_eq!(save("a\u{1}😀\u{c}"), save("a😀"));
}

#[test]
fn only_filtered_empty_text_is_a_noop_at_a_collapsed_range() {
    let doc = open(&source());
    let before = doc.encode_state_as_update_v1();
    let ctx = EditCtx::local("", "");
    let range = StoryRange::new("body", 2, 2);
    let receipt = doc
        .replace_range(&ctx, range.clone(), "\u{c}\u{ffff}")
        .unwrap();
    let landed = receipt.range.unwrap();
    assert_eq!((landed.start.offset, landed.end.offset), (2, 2));
    assert!(matches!(
        doc.replace_range(&ctx, range, ""),
        Err(OpError::EmptyRange)
    ));
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn rich_runs_that_filter_to_empty_leave_a_collapsed_range_unchanged() {
    let doc = open(&source());
    let before = doc.encode_state_as_update_v1();
    let receipt = doc
        .replace_range_rich(
            &EditCtx::local("", ""),
            StoryRange::new("body", 2, 2),
            &[RichRun {
                text: "\u{c}\u{ffff}".to_owned(),
                ..Default::default()
            }],
        )
        .unwrap();
    let range = receipt.range.unwrap();
    assert_eq!((range.start.offset, range.end.offset), (2, 2));
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn session_caret_and_indexes_follow_only_inserted_units() {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.seed_from_docx(&source(), None).unwrap();
    let body: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    let id = body[0]["paraId"].as_str().unwrap();
    session.track_undo();
    let reply = session
        .insert_text("body", id, 5, "a\u{c}😀\u{1}", None, None)
        .unwrap();
    let receipt: Value = serde_json::from_str(&reply).unwrap();
    assert_eq!(receipt["range"]["end"]["offset"], 8);
    let options = SessionSaveOptions::default();
    check_xml(&session.save_docx(&options).unwrap().bytes);
    session.add_undo_boundary();
    let font = session
        .register_measure_font(include_bytes!(
            "../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
    let layout = json!({
        "bodyStory": "body",
        "regions": {"sections": [{"sectionId": "main", "properties": {}}]},
        "measurement": {
            "fontChains": {"calibri|0|0": [font]},
            "defaults": {"fontSize": 11, "fontFamily": "Calibri"}
        },
        "renderEnv": {}
    })
    .to_string();
    session
        .layout_document_with_regions_retained(&layout)
        .unwrap();
    session.build_display_list_frame("{}", 0.0).unwrap();
    let reply = session
        .edit_text_resident_marked("body", id, 6, id, 8, "b\u{ffff}", r#"{"bold":true}"#)
        .unwrap()
        .expect("resident edit");
    let receipt: Value = serde_json::from_str(&reply).unwrap();
    assert_eq!(receipt["range"]["end"]["offset"], 7);
    session
        .layout_document_with_regions_after_edit(&layout)
        .unwrap();
    let saved = session.save_docx(&options).unwrap().bytes;
    assert_eq!(texts(&open(&saved))[0], "Plainab");
    assert!(session.undo());
    let restored = session.save_docx(&options).unwrap();
    assert_eq!(texts(&open(&restored.bytes))[0], "Plaina😀");
}

#[test]
fn second_save_agrees_with_a_whole_model_write() {
    let bytes = source();
    let doc = open(&bytes);
    let ctx = EditCtx::local("", "");
    for (at, text) in [(5, "a\u{c}😀"), (8, "b")] {
        doc.insert_text(&ctx, Position::new("body", at), text, FormatPolicy::Inherit)
            .unwrap();
        check_xml(&doc.save_docx().unwrap().bytes);
    }
    let full = full_save(&doc, &bytes);
    check_xml(&full);
    let incremental = doc.save_docx().unwrap().bytes;
    assert_eq!(texts(&open(&incremental)), texts(&open(&full)));
    assert_eq!(texts(&open(&incremental))[0], "Plaina😀b");
    let clean = open(&bytes);
    clean
        .insert_text(
            &ctx,
            Position::new("body", 5),
            "a😀b",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert_eq!(incremental, clean.save_docx().unwrap().bytes);
}

#[test]
fn pasted_table_text_round_trips_through_session_state() {
    let bytes = source();
    for input in INPUTS.into_iter().chain([""]) {
        let doc = open(&bytes);
        let mut undo = doc.undo_manager();
        let mut content = Vec::new();
        if !input.is_empty() {
            content.push(json!({"kind": "text", "text": input, "attributes": {}}));
        }
        content.push(json!({"kind": "pilcrow", "properties": {}, "attributes": {}}));
        let fragment = json!({"tblPr": {}, "grid": [], "rows": [{"trPr": {}, "cells": [
            {"tcPr": {}, "content": content}
        ]}]});
        let receipt = doc
            .insert_table_fragment(&EditCtx::local("", ""), Position::new("body", 0), &fragment)
            .unwrap();
        let expected: String = input.chars().filter(|&ch| legal(ch)).collect();
        let story = &receipt.created_story_ids[0];
        assert_eq!(doc.paragraphs(story).unwrap()[0].text, expected);
        let reopened = EditingDoc::new(8);
        reopened
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let table = reopened.table_payload(&receipt.table).unwrap();
        let rows = serde_json::to_value(&table["rows"]).unwrap();
        let cell = rows[0]["cells"][0]["story"].as_str().unwrap();
        assert_eq!(reopened.paragraphs(cell).unwrap()[0].text, expected);
        assert!(undo.undo());
        assert_eq!(texts(&doc), texts(&open(&bytes)));
    }
}

#[test]
fn refusing_a_peer_edit_on_save_does_not_change_the_shared_text() {
    let bytes = source();
    let doc = open(&bytes);
    let peer = EditingDoc::new(8);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    peer.apply_raw_ops(
        "body",
        vec![RawOp::Insert {
            index: 5,
            text: "a\u{1}b".to_owned(),
            attrs: Default::default(),
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let update = peer.encode_diff_v1(&doc.encode_state_vector_v1()).unwrap();
    doc.apply_update_v1(&update).unwrap();
    assert_eq!(texts(&doc)[0], "Plaina\u{1}b");
    let state = doc.encode_state_as_update_v1();
    assert_eq!(state, peer.encode_state_as_update_v1());
    let Err(SessionSaveError::Write(message)) = doc.save_docx() else {
        panic!("expected an invalid paragraph patch");
    };
    assert!(message.contains("[INVALID_PLAN]"), "{message}");
    assert!(message.contains("invalid inserted XML scalar"), "{message}");
    assert_eq!(doc.encode_state_as_update_v1(), state);
    assert_eq!(peer.encode_state_as_update_v1(), state);
}

#[test]
fn modifier_is_filtered_on_stamp_only_and_edited_saves() {
    let doc = open(&source());
    for edited in [false, true] {
        if edited {
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 0),
                "X",
                FormatPolicy::Inherit,
            )
            .unwrap();
        }
        let options = SessionSaveOptions {
            modified_by: Some("A\u{1}B".into()),
            ..Default::default()
        };
        let saved = doc.save_docx_with_options(&options).unwrap().bytes;
        check_xml(&saved);
        assert!(
            std::str::from_utf8(&parts(&saved)[CORE])
                .unwrap()
                .contains("<cp:lastModifiedBy>AB</cp:lastModifiedBy>")
        );
    }
}

#[test]
fn typing_still_refuses_breaks_alongside_forbidden_characters() {
    let doc = EditingDoc::new(7);
    doc.create_story("body", "ab", "Normal", "left").unwrap();
    for ch in ['\n', '\r', '\u{b}', '\u{2028}', '\u{2029}'] {
        let input = format!("a\u{1}{ch}b");
        assert!(matches!(
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 0),
                &input,
                FormatPolicy::Inherit
            ),
            Err(OpError::TextContainsBreak)
        ));
    }
}
