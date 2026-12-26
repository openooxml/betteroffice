use super::*;
use crate::{ChangeKind, ChangeTarget, EngineSession, seed_from_docx};
use serde_json::json;

#[test]
fn language_delta_parses_and_lowers_keep_set_clear_slots() {
    let parse = |value: Value| parse_inline_format_delta(value.as_object().unwrap()).unwrap();
    assert_eq!(parse(json!({})).language, Patch::Keep);
    let delta = parse(json!({"language": {"lang": "de-DE", "eastAsia": null}}));
    assert_eq!(
        delta.language,
        Patch::Set(LanguagePatch {
            latin: Patch::Set("de-DE".to_owned()),
            east_asia: Patch::Clear,
            bidi: Patch::Keep,
        })
    );
    let attributes = delta.to_attrs().unwrap();
    assert_eq!(
        serde_json::to_value(&attributes["language"]).unwrap(),
        json!({"latin": "de-DE", "eastAsia": null})
    );
    assert_eq!(
        serde_json::to_value(
            parse(json!({"language": null}))
                .to_attrs()
                .unwrap()
                .get("language")
                .unwrap()
        )
        .unwrap(),
        json!({"latin": null, "eastAsia": null, "bidi": null})
    );
    for value in [
        json!({"language": "de-DE"}),
        json!({"language": {"lang": "en_US"}}),
        json!({"language": {"val": "de-DE"}}),
    ] {
        assert!(parse_inline_format_delta(value.as_object().unwrap()).is_err());
    }
}

#[test]
fn language_range_merges_each_runs_live_slots() {
    let engine = engine();
    let doc = engine.doc();
    let ctx = EditCtx::local("", "");
    let range = StoryRange::new("body", 0, 6);
    let apply = |range: StoryRange, slots: Value| {
        let delta =
            parse_inline_format_delta(json!({"language": slots}).as_object().unwrap()).unwrap();
        doc.format_range(&ctx, range, &delta).unwrap();
    };
    apply(
        range.clone(),
        json!({"lang": "en-US", "eastAsia": "ja-JP", "bidi": "ar-SA"}),
    );
    apply(
        StoryRange::new("body", 3, 6),
        json!({"eastAsia": "zh-Hant"}),
    );
    apply(range.clone(), json!({"lang": "de-DE"}));
    let runs = attrs(&engine);
    assert_eq!(
        runs[0].1["language"],
        json!({"latin": "de-DE", "eastAsia": "ja-JP", "bidi": "ar-SA"})
    );
    assert_eq!(
        runs[1].1["language"],
        json!({"latin": "de-DE", "eastAsia": "zh-Hant", "bidi": "ar-SA"})
    );
    apply(range, json!({"lang": null}));
    for (_, attributes) in attrs(&engine) {
        assert!(attributes["language"]["latin"].is_null());
        assert_eq!(attributes["language"]["bidi"], "ar-SA");
    }
}

#[test]
fn paragraph_language_updates_the_mark_even_without_text() {
    let engine = EngineSession::new(9306);
    seed_from_docx(
        engine.doc(),
        &document("<w:p><w:pPr><w:rPr><w:lang w:val=\"en-US\"/></w:rPr></w:pPr></w:p>"),
    )
    .unwrap();
    let id = engine.doc().paragraphs("body").unwrap()[0].para_id.clone();
    let delta = InlineFormatDelta {
        language: Patch::Set(LanguagePatch {
            latin: Patch::Set("de-DE".to_owned()),
            ..Default::default()
        }),
        ..Default::default()
    };
    engine
        .doc()
        .format_text_target(
            &crate::TextTarget::Paragraph(crate::ParagraphTarget {
                story: "body".to_owned(),
                para_id: id,
            }),
            &delta,
        )
        .unwrap()
        .unwrap();
    let segments = engine.doc().story_segments("body").unwrap();
    let crate::SegmentContent::Pilcrow(mark) = &segments.last().unwrap().content else {
        panic!("mark missing")
    };
    assert_eq!(
        serde_json::to_value(&mark.values["language"]).unwrap(),
        json!({"latin": "de-DE"})
    );
}

fn document(body: &str) -> Vec<u8> {
    ooxml_opc::rezip_parts(&[
        ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
        ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/document.xml".to_owned(), format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#).into_bytes()),
    ]).unwrap()
}

fn engine() -> EngineSession {
    let engine = EngineSession::new(9301);
    seed_from_docx(
        engine.doc(),
        &document("<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>abcdef</w:t></w:r></w:p>"),
    )
    .unwrap();
    engine
}

fn suggesting() -> EditCtx {
    EditCtx::local("Ada", "2026-10-01T12:00:00Z").suggesting()
}

fn attrs(engine: &EngineSession) -> Vec<(String, Value)> {
    engine
        .doc()
        .story_segments("body")
        .unwrap()
        .into_iter()
        .filter_map(|segment| {
            let crate::SegmentContent::Text(text) = segment.content else {
                return None;
            };
            Some((
                text.to_string(),
                serde_json::to_value(segment.attributes).unwrap(),
            ))
        })
        .collect()
}

#[test]
fn suggested_format_refuses_containers_without_mutation() {
    let simple = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>field</w:t></w:r></w:fldSimple>"#;
    let control = r#"<w:sdt><w:sdtPr><w:id w:val="42"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>"#;
    let complex = concat!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        "<w:r><w:instrText> PAGE </w:instrText></w:r>",
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        "<w:r><w:t>field</w:t></w:r>",
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
    );
    for containers in [
        simple.to_owned(),
        control.to_owned(),
        format!("{simple}{control}"),
        complex.to_owned(),
    ] {
        for (operation, origin) in [
            ("format", crate::EditOrigin::Local),
            ("format", crate::EditOrigin::Agent),
            ("toggle", crate::EditOrigin::Local),
            ("clear", crate::EditOrigin::Local),
            ("empty", crate::EditOrigin::Local),
        ] {
            let ctx = EditCtx {
                origin,
                ..suggesting()
            };
            let engine = EngineSession::new(9310);
            seed_from_docx(
                engine.doc(),
                &document(&format!(
                    "<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>text</w:t></w:r>{containers}</w:p>"
                )),
            )
            .unwrap();
            let end = engine
                .doc()
                .paragraph_index("body")
                .unwrap()
                .pilcrow_at(0)
                .unwrap();
            let before = engine.doc().encode_state_as_update_v1();
            let range = StoryRange::new("body", 0, end);
            let result = match operation {
                "toggle" => engine.doc().toggle_format(&ctx, range, SimpleFormat::Bold),
                "clear" => engine.doc().clear_formatting(&ctx, range),
                _ => engine.doc().format_range(
                    &ctx,
                    range,
                    &InlineFormatDelta {
                        bold: if operation == "empty" {
                            Patch::Keep
                        } else {
                            Patch::Set(true)
                        },
                        ..Default::default()
                    },
                ),
            };
            assert_eq!(result, Err(OpError::SuggestedFormattingOverContainer));
            assert_eq!(engine.doc().encode_state_as_update_v1(), before);
            assert!(engine.doc().list_revisions().unwrap().is_empty());
        }
    }
}

#[test]
fn suggested_bold_across_comment_reference_tracks_only_text() {
    let engine = EngineSession::new(9313);
    seed_from_docx(
        engine.doc(),
        &document(concat!(
            r#"<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>hello</w:t></w:r>"#,
            r#"<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"> world</w:t></w:r></w:p>"#,
        )),
    )
    .unwrap();
    let before = engine.doc().story_segments("body").unwrap();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 12),
            SimpleFormat::Bold,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let after = engine.doc().story_segments("body").unwrap();
    assert_eq!(after[1], before[1]);
    assert!(
        matches!(&after[1].content, crate::SegmentContent::OtherEmbed { kind, payload }
        if kind == "field" && payload.get("modelKind") == Some(&Any::from("commentReference")))
    );
    let runs = attrs(&engine);
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].0, "hello");
    assert_eq!(runs[1].0, " world");
    for (_, attributes) in runs {
        assert_eq!(attributes["bold"], true);
        assert_eq!(attributes["rPrChange"][0]["info"]["author"], "Ada");
    }
    let revisions = engine.doc().list_revisions().unwrap();
    assert!(!revisions.is_empty());
    assert!(
        revisions
            .iter()
            .all(|revision| revision.change.kind == ChangeKind::RunPropertiesChanged)
    );
    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
    assert_eq!(engine.doc().story_segments("body").unwrap(), before);
}

#[test]
fn suggested_bold_refuses_projected_field_code_and_result_without_mutation() {
    let engine = EngineSession::new(9314);
    seed_from_docx(
        engine.doc(),
        &document(concat!(
            "<w:p><w:r><w:t>text</w:t></w:r>",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            r#"<w:hyperlink w:anchor="top"><w:r><w:t>HYPERLINK</w:t></w:r></w:hyperlink>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:hyperlink w:anchor="top"><w:r><w:t>link</w:t></w:r></w:hyperlink>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        )),
    )
    .unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs[1].0, "HYPERLINK");
    assert_eq!(runs[1].1["fieldResult"]["index"], -1);
    assert_eq!(runs[2].0, "link");
    assert_eq!(runs[2].1["fieldResult"]["index"], 0);
    let before = engine.doc().encode_state_as_update_v1();
    for (start, end) in [(4, 13), (13, 17), (0, 13), (0, 17)] {
        for operation in ["toggle", "format", "clear"] {
            let range = StoryRange::new("body", start, end);
            let result = match operation {
                "toggle" => engine
                    .doc()
                    .toggle_format(&suggesting(), range, SimpleFormat::Bold),
                "clear" => engine.doc().clear_formatting(&suggesting(), range),
                _ => engine.doc().format_range(
                    &suggesting(),
                    range,
                    &InlineFormatDelta {
                        bold: Patch::Set(true),
                        ..Default::default()
                    },
                ),
            };
            assert_eq!(result, Err(OpError::SuggestedFormattingOverContainer));
            assert_eq!(engine.doc().encode_state_as_update_v1(), before);
            assert_eq!(attrs(&engine), runs);
            assert!(engine.doc().list_revisions().unwrap().is_empty());
        }
    }
}

fn ref_field_paragraph(revision: &str) -> String {
    format!(
        concat!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            r#"<w:r><w:instrText xml:space="preserve"> REF entry \h </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:hyperlink w:anchor="entry"><w:r><w:rPr><w:i/>{}</w:rPr><w:t>Entry</w:t></w:r></w:hyperlink>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        ),
        revision,
    )
}

#[test]
fn imported_field_result_reject_preserves_projection() {
    let engine = EngineSession::new(9315);
    seed_from_docx(
        engine.doc(),
        &document(&ref_field_paragraph(
            r#"<w:rPrChange w:id="41" w:author="Prior" w:date="2026-10-01T12:00:00Z"><w:rPr><w:b/></w:rPr></w:rPrChange>"#,
        )),
    )
    .unwrap();
    let before = engine.doc().story_segments("body").unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs[0].0, "Entry");
    assert_eq!(runs[0].1["fieldResult"]["index"], 0);
    let revision = engine.doc().list_revisions().unwrap().remove(0);
    assert_eq!(revision.change.kind, ChangeKind::RunPropertiesChanged);
    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Revision(revision.change.revision_id),
        )
        .unwrap();

    let after = engine.doc().story_segments("body").unwrap();
    assert_eq!(
        after
            .iter()
            .map(|segment| &segment.content)
            .collect::<Vec<_>>(),
        before
            .iter()
            .map(|segment| &segment.content)
            .collect::<Vec<_>>()
    );
    let rejected = attrs(&engine);
    assert_eq!(rejected[0].0, "Entry");
    assert_eq!(rejected[0].1["fieldResult"], runs[0].1["fieldResult"]);
    assert_eq!(rejected[0].1["hyperlink"], runs[0].1["hyperlink"]);
    assert_eq!(rejected[0].1["bold"], true);
    assert!(rejected[0].1["italic"].is_null());
    assert!(rejected[0].1["rPrChange"].is_null());
    assert!(engine.doc().list_revisions().unwrap().is_empty());
}

#[test]
fn suggested_hyperlink_refuses_projected_field_result_without_mutation() {
    let engine = EngineSession::new(9316);
    seed_from_docx(engine.doc(), &document(&ref_field_paragraph(""))).unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs[0].0, "Entry");
    assert_eq!(runs[0].1["fieldResult"]["index"], 0);
    let before = engine.doc().encode_state_as_update_v1();
    let segments = engine.doc().story_segments("body").unwrap();
    let result = engine.doc().set_hyperlink(
        &suggesting(),
        StoryRange::new("body", 0, 5),
        Some(Any::from_json(r##"{"href":"#new-entry"}"##).unwrap()),
    );

    assert_eq!(result, Err(OpError::SuggestedFormattingOverContainer));
    assert_eq!(engine.doc().encode_state_as_update_v1(), before);
    assert_eq!(engine.doc().story_segments("body").unwrap(), segments);
    assert_eq!(attrs(&engine), runs);
    assert!(engine.doc().list_revisions().unwrap().is_empty());
}

#[test]
fn plain_text_suggestions_and_plain_container_formatting_remain_supported() {
    let engine = EngineSession::new(9311);
    seed_from_docx(
        engine.doc(),
        &document(concat!(
            "<w:p><w:r><w:t>text</w:t></w:r>",
            r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>field</w:t></w:r></w:fldSimple>"#,
            r#"<w:sdt><w:sdtPr><w:id w:val="42"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>"#,
            "</w:p>",
        )),
    )
    .unwrap();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 4),
            SimpleFormat::Bold,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    assert_eq!(attrs(&engine)[0].1["bold"], true);
    let receipt = engine
        .doc()
        .toggle_format(
            &EditCtx::local("Ada", "2026-10-01T12:00:00Z"),
            StoryRange::new("body", 4, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    assert!(receipt.revision_ids.is_empty());
    let segments = engine.doc().story_segments("body").unwrap();
    for segment in &segments[1..3] {
        assert_eq!(segment.attributes.get("bold"), Some(&Any::Bool(true)));
        assert!(!segment.attributes.contains_key(RPR_CHANGE));
    }
    assert_eq!(engine.doc().list_revisions().unwrap().len(), 1);
}

#[test]
fn suggested_container_formatting_keeps_its_typed_session_error() {
    let core = crate::session::EditSessionCore::new(9312, crate::session::Host::deterministic());
    seed_from_docx(
        core.engine.doc(),
        &document(concat!(
            "<w:p><w:r><w:t>text</w:t></w:r>",
            r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>field</w:t></w:r></w:fldSimple>"#,
            "</w:p>",
        )),
    )
    .unwrap();
    let paragraphs: Value = serde_json::from_str(&core.paragraphs("body").unwrap()).unwrap();
    let id = paragraphs[0]["paraId"].as_str().unwrap();
    let before = core.encode_state();
    for operation in ["format", "toggle", "font", "clear"] {
        let author = Some("Ada".to_owned());
        let date = Some("2026-10-01T12:00:00Z".to_owned());
        let result = match operation {
            "format" => core
                .format_range("body", id, 0, id, 5, r#"{"bold":true}"#, author, date)
                .map(|_| ()),
            "clear" => core
                .clear_formatting("body", id, 0, id, 5, author, date)
                .map(|_| ()),
            _ => core
                .toggle_mark(
                    "body",
                    id,
                    0,
                    id,
                    5,
                    if operation == "font" {
                        r#"{"type":"fontFamily","value":"Arial"}"#
                    } else {
                        r#"{"type":"bold"}"#
                    },
                    author,
                    date,
                )
                .map(|_| ()),
        };
        assert_eq!(
            result.unwrap_err().kind,
            crate::session::EngineErrorKind::SuggestedFormattingOverContainer
        );
        assert_eq!(core.encode_state(), before);
        assert!(core.engine.doc().list_revisions().unwrap().is_empty());
    }
}

#[test]
fn suggested_format_captures_previous_run_properties() {
    let engine = engine();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let runs = attrs(&engine);
    assert_eq!(runs[0].1["bold"], true);
    let change = &runs[0].1["rPrChange"][0];
    assert_eq!(change["previousFormatting"]["italic"], true);
    assert!(change["previousFormatting"]["bold"].is_null());
    assert_eq!(change["info"]["author"], "Ada");
    assert_eq!(change["info"]["date"], "2026-10-01T12:00:00Z");
    assert_eq!(
        engine.doc().list_revisions().unwrap()[0].change.kind,
        ChangeKind::RunPropertiesChanged
    );
}

#[test]
fn partial_and_repeated_format_keep_original_properties_on_both_sides() {
    let engine = engine();
    engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 1, 5),
            SimpleFormat::Bold,
        )
        .unwrap();
    engine
        .doc()
        .clear_formatting(&suggesting(), StoryRange::new("body", 2, 4))
        .unwrap();
    let runs = attrs(&engine);
    assert_eq!(
        runs.iter().map(|run| run.0.as_str()).collect::<Vec<_>>(),
        ["a", "b", "cd", "e", "f"]
    );
    assert!(runs[0].1["rPrChange"].is_null());
    assert!(runs[4].1["rPrChange"].is_null());
    for run in &runs[1..4] {
        assert_eq!(
            run.1["rPrChange"][0]["previousFormatting"],
            json!({"italic": true})
        );
    }
}

#[test]
fn accept_and_reject_run_properties_by_id_and_range() {
    for accept in [true, false] {
        for by_id in [true, false] {
            let engine = engine();
            let receipt = engine
                .doc()
                .toggle_format(
                    &suggesting(),
                    StoryRange::new("body", 0, 6),
                    SimpleFormat::Bold,
                )
                .unwrap();
            let target = if by_id {
                ChangeTarget::Revision(receipt.revision_ids[0].clone())
            } else {
                ChangeTarget::Range(StoryRange::new("body", 0, 6))
            };
            if accept {
                engine.doc().accept_change(&suggesting(), &target).unwrap();
            } else {
                engine.doc().reject_change(&suggesting(), &target).unwrap();
            }
            assert!(engine.doc().list_revisions().unwrap().is_empty());
            let runs = attrs(&engine);
            assert_eq!(runs[0].1["bold"].as_bool().unwrap_or(false), accept);
            assert_eq!(runs[0].1["italic"], true);
            assert!(runs[0].1["rPrChange"].is_null());
        }
    }
}

#[test]
fn suggested_hyperlink_refuses_pending_deletions_without_mutation() {
    let engine = EngineSession::new(9305);
    seed_from_docx(
        engine.doc(),
        &document(concat!(
            "<w:p><w:r><w:t>Click </w:t></w:r>",
            r#"<w:del w:id="7" w:author="Bob"><w:r><w:delText>old </w:delText></w:r></w:del>"#,
            "<w:r><w:t>here</w:t></w:r></w:p>",
        )),
    )
    .unwrap();
    let before = engine.doc().encode_state_as_update_v1();
    let runs = attrs(&engine);
    assert_eq!(runs[1].0, "old ");
    assert!(!runs[1].1["del"].is_null());
    let result = engine.doc().set_hyperlink(
        &suggesting(),
        StoryRange::new("body", 0, 14),
        Some(Any::from_json(r##"{"href":"#target"}"##).unwrap()),
    );
    assert_eq!(result, Err(OpError::OverlapsTrackedChange));
    assert_eq!(engine.doc().encode_state_as_update_v1(), before);
    assert_eq!(attrs(&engine), runs);
}

#[test]
fn suggested_hyperlink_refuses_insertions_and_preserves_run_property_changes() {
    for author in ["Ada", "Bob"] {
        for property_change in [false, true] {
            let engine = EngineSession::new(9306);
            let properties = if property_change {
                r#"<w:rPr><w:i/><w:rPrChange w:id="8" w:author="Prior"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr>"#
            } else {
                "<w:rPr><w:i/></w:rPr>"
            };
            seed_from_docx(
                engine.doc(),
                &document(&format!(
                    r#"<w:p><w:r><w:t>before</w:t></w:r><w:ins w:id="7" w:author="{author}"><w:r>{properties}<w:t>link</w:t></w:r></w:ins></w:p>"#,
                )),
            )
            .unwrap();
            let before = engine.doc().encode_state_as_update_v1();
            let runs = attrs(&engine);
            assert!(!runs[1].1["ins"].is_null());
            assert_eq!(!runs[1].1["rPrChange"].is_null(), property_change);
            let result = engine.doc().set_hyperlink(
                &suggesting(),
                StoryRange::new("body", 0, 10),
                Some(Any::from_json(r##"{"href":"#target"}"##).unwrap()),
            );
            assert_eq!(result, Err(OpError::OverlapsTrackedChange));
            assert_eq!(engine.doc().encode_state_as_update_v1(), before);
            assert_eq!(attrs(&engine), runs);
        }
    }
}

#[test]
fn suggested_hyperlink_refuses_existing_run_property_changes_without_mutation() {
    let engine = engine();
    engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 2, 4),
            SimpleFormat::Bold,
        )
        .unwrap();
    for hyperlink in [
        None,
        Some(Any::from_json(r##"{"href":"#target"}"##).unwrap()),
    ] {
        let before = engine.doc().encode_state_as_update_v1();
        let runs = attrs(&engine);
        let result =
            engine
                .doc()
                .set_hyperlink(&suggesting(), StoryRange::new("body", 1, 5), hyperlink);
        assert_eq!(result, Err(OpError::OverlapsTrackedChange));
        assert_eq!(engine.doc().encode_state_as_update_v1(), before);
        assert_eq!(attrs(&engine), runs);
    }
}

#[test]
fn suggested_hyperlink_can_be_rejected() {
    let engine = engine();
    let receipt = engine
        .doc()
        .set_hyperlink(
            &suggesting(),
            StoryRange::new("body", 1, 5),
            Some(Any::from_json(r##"{"href":"#target"}"##).unwrap()),
        )
        .unwrap();
    assert!(!receipt.revision_ids.is_empty());
    let runs = attrs(&engine);
    assert_eq!(
        runs.iter()
            .filter(|run| !run.1["ins"].is_null())
            .map(|run| run.0.as_str())
            .collect::<String>(),
        "bcde"
    );
    assert_eq!(
        runs.iter()
            .filter(|run| !run.1["del"].is_null())
            .map(|run| run.0.as_str())
            .collect::<String>(),
        "bcde"
    );
    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
    assert!(
        attrs(&engine)
            .iter()
            .all(|run| run.1["hyperlink"].is_null())
    );
    assert_eq!(
        attrs(&engine)
            .iter()
            .map(|run| run.0.as_str())
            .collect::<String>(),
        "abcdef"
    );
}

#[test]
fn generated_run_change_serializes_and_reopens() {
    let engine = engine();
    engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    let runs = attrs(&engine);
    let mut change = runs[0].1["rPrChange"][0].clone();
    change["info"]["id"] = json!(42);
    let run = serde_json::from_value(json!({"type":"run", "formatting":{"bold":true,"italic":true}, "propertyChanges":[change], "content":[{"type":"text","text":"abcdef"}]})).unwrap();
    let mut context = docx_parse::serializer::SerializerContext::new(
        &docx_parse::serializer::SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2000-01-01T00:00:00.000Z".to_owned(),
        },
    )
    .unwrap();
    let xml = docx_parse::serializer::serialize_run(&run, &mut context).unwrap();
    assert!(xml.contains("w:rPrChange"));
    let reopened = EngineSession::new(9302);
    seed_from_docx(reopened.doc(), &document(&format!("<w:p>{xml}</w:p>"))).unwrap();
    let revisions = reopened.doc().list_revisions().unwrap();
    assert_eq!(revisions[0].change.kind, ChangeKind::RunPropertiesChanged);
    reopened
        .doc()
        .reject_change(&suggesting(), &ChangeTarget::Revision("42".to_owned()))
        .unwrap();
    assert!(attrs(&reopened)[0].1["bold"].is_null());
    assert_eq!(attrs(&reopened)[0].1["italic"], true);
}

#[test]
fn run_property_decision_preview_uses_old_or_new_properties_without_mutating() {
    use crate::bridge::{RenderEnv, RevisionPreview};
    let engine = engine();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 1, 5),
            SimpleFormat::Bold,
        )
        .unwrap();
    let before = engine.doc().encode_state_as_update_v1();
    for (decision, bold) in [
        (RevisionPreview::Accepted, true),
        (RevisionPreview::Rejected, false),
    ] {
        let env = RenderEnv::default().with_revision_preview(&receipt.revision_ids[0], decision);
        let blocks: Value =
            serde_json::from_str(&engine.lower_story_json("body", &env).unwrap()).unwrap();
        for run in blocks[0]["runs"].as_array().unwrap() {
            if run["text"].as_str().unwrap_or_default().contains("bcde") {
                assert_eq!(run["bold"].as_bool().unwrap_or(false), bold);
                assert_eq!(run["italic"], true);
                assert!(run["formatChange"].is_null());
            }
        }
    }
    assert_eq!(engine.doc().encode_state_as_update_v1(), before);
}

#[test]
fn formatted_change_has_a_dotted_display_cue_and_decisions_remove_it() {
    use crate::bridge::{RenderEnv, RevisionPreview};
    use docx_layout::display_list::{Primitive, RevisionKind};
    let font = docx_layout::register_measure_font(include_bytes!(
        "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
    ))
    .unwrap();
    let engine = engine();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    for decision in [
        None,
        Some(RevisionPreview::Accepted),
        Some(RevisionPreview::Rejected),
        None,
    ] {
        let env = decision.map_or_else(RenderEnv::default, |decision| {
            RenderEnv::default().with_revision_preview(&receipt.revision_ids[0], decision)
        });
        engine.layout_document_with_regions_json(&json!({
            "bodyStory":"body", "renderEnv":env, "options":{},
            "measurement":{"fontChains":{"calibri|0|0":[font]},"defaults":{"fontFamily":"Calibri","fontSize":12}}
        }).to_string()).unwrap();
        engine
            .build_display_list_frame("{}", engine.stats().frame_epoch)
            .unwrap();
        let cues = engine.with_display_list(|list| list.pages.iter().flat_map(|page| &page.primitives).filter(|primitive| {
            matches!(primitive, Primitive::Decoration(cue) if cue.dotted && cue.attrs.revision.as_ref().is_some_and(|revision| revision.kind == RevisionKind::Format && revision.author == "Ada"))
        }).count()).unwrap();
        assert_eq!(cues > 0, decision.is_none());
    }
}

#[test]
fn no_op_format_does_not_create_a_revision_and_typing_does_not_inherit_one() {
    let engine = engine();
    engine
        .doc()
        .format_range(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            &InlineFormatDelta {
                italic: Patch::Set(true),
                ..Default::default()
            },
        )
        .unwrap();
    assert!(engine.doc().list_revisions().unwrap().is_empty());
    engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    engine
        .doc()
        .insert_text(
            &EditCtx::local("", ""),
            crate::Position::new("body", 3),
            "X",
            FormatPolicy::Inherit,
        )
        .unwrap();
    let runs = attrs(&engine);
    let inserted = runs.iter().find(|run| run.0 == "X").unwrap();
    assert!(inserted.1["rPrChange"].is_null());
    assert_eq!(inserted.1["bold"], true);
}

#[test]
fn imported_change_keeps_its_original_properties_after_a_partial_format() {
    let engine = EngineSession::new(9304);
    seed_from_docx(engine.doc(), &document(r#"<w:p><w:r><w:rPr><w:i/><w:rPrChange w:id="8" w:author="Prior" w:date="2026-09-01T00:00:00Z"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>abcdef</w:t></w:r></w:p>"#)).unwrap();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 2, 4),
            SimpleFormat::Underline,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids, ["8"]);
    let runs = attrs(&engine);
    assert_eq!(runs.len(), 3);
    for run in &runs {
        assert_eq!(
            run.1["rPrChange"][0]["previousFormatting"],
            json!({"bold":true})
        );
        assert_eq!(run.1["rPrChange"][0]["info"]["author"], "Prior");
    }
    engine
        .doc()
        .reject_change(&suggesting(), &ChangeTarget::Revision("8".to_owned()))
        .unwrap();
    for run in attrs(&engine) {
        assert_eq!(run.1["bold"], true);
        assert!(run.1["italic"].is_null());
        assert!(run.1["underline"].is_null());
    }
}

#[test]
fn resolving_all_includes_run_properties_alongside_text_changes() {
    for accept in [true, false] {
        let engine = engine();
        engine
            .doc()
            .toggle_format(
                &suggesting(),
                StoryRange::new("body", 0, 6),
                SimpleFormat::Bold,
            )
            .unwrap();
        engine
            .doc()
            .insert_text(
                &suggesting(),
                crate::Position::new("body", 6),
                "X",
                FormatPolicy::Inherit,
            )
            .unwrap();
        let ids: Vec<_> = engine
            .doc()
            .list_revisions()
            .unwrap()
            .into_iter()
            .map(|revision| revision.change.revision_id)
            .collect();
        assert_eq!(ids.len(), 2);
        engine
            .doc()
            .settle_revisions(
                if accept { &ids } else { &[] },
                if accept { &[] } else { &ids },
                &crate::UndoSession::new(),
            )
            .unwrap()
            .unwrap();
        assert!(engine.doc().list_revisions().unwrap().is_empty());
        assert_eq!(
            attrs(&engine)[0].1["bold"].as_bool().unwrap_or(false),
            accept
        );
    }
}

#[test]
fn every_character_format_can_be_suggested_and_rejected() {
    for format in [
        SimpleFormat::Bold,
        SimpleFormat::Italic,
        SimpleFormat::Underline,
        SimpleFormat::Strike,
        SimpleFormat::Superscript,
        SimpleFormat::Subscript,
    ] {
        let engine = engine();
        let receipt = engine
            .doc()
            .toggle_format(&suggesting(), StoryRange::new("body", 0, 6), format)
            .unwrap();
        assert_eq!(receipt.revision_ids.len(), 1);
        engine
            .doc()
            .reject_change(
                &suggesting(),
                &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
            )
            .unwrap();
        assert_eq!(attrs(&engine)[0].1, json!({"italic":true}));
    }
    let engine = engine();
    let delta = InlineFormatDelta {
        color: Patch::Set(ColorPatch::Rgb("123456".to_owned())),
        highlight: Patch::Set("yellow".to_owned()),
        font_size: Patch::Set(18.0),
        font_family: Patch::Set(FontFamilyPatch {
            ascii: "Serif".to_owned(),
            h_ansi: None,
        }),
        ..Default::default()
    };
    engine
        .doc()
        .format_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 0, 6),
            &delta,
        )
        .unwrap();
    let previous = attrs(&engine)[0].1.clone();
    let receipt = engine
        .doc()
        .clear_formatting(&suggesting(), StoryRange::new("body", 0, 6))
        .unwrap();
    let changes = attrs(&engine);
    assert_eq!(
        changes[0].1["rPrChange"][0]["previousFormatting"]["highlight"],
        "yellow"
    );
    assert_eq!(
        changes[0].1["rPrChange"][0]["previousFormatting"]["fontSize"].as_f64(),
        Some(36.0)
    );
    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
    assert_eq!(attrs(&engine)[0].1, previous);
}

#[test]
fn partial_rejection_keeps_the_remaining_run_property_change() {
    let engine = engine();
    engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Range(StoryRange::new("body", 2, 4)),
        )
        .unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs.len(), 3);
    assert_eq!(runs[0].1["bold"], true);
    assert!(runs[1].1["bold"].is_null());
    assert_eq!(runs[2].1["bold"], true);
    assert!(runs[1].1["rPrChange"].is_null());
    assert!(runs[0].1["rPrChange"].is_array());
    assert!(runs[2].1["rPrChange"].is_array());
}

#[test]
fn empty_previous_and_current_properties_still_reopen_as_a_change() {
    let engine = EngineSession::new(9305);
    seed_from_docx(engine.doc(), &document(r#"<w:p><w:r><w:rPr><w:rPrChange w:id="9" w:author="Writer"><w:rPr/></w:rPrChange></w:rPr><w:t>text</w:t></w:r></w:p>"#)).unwrap();
    assert_eq!(
        engine.doc().list_revisions().unwrap()[0].change.kind,
        ChangeKind::RunPropertiesChanged
    );
    engine
        .doc()
        .accept_change(&suggesting(), &ChangeTarget::Revision("9".to_owned()))
        .unwrap();
    assert!(engine.doc().list_revisions().unwrap().is_empty());
}

/// A body of every place typed text may take formatting from: a bold run beside a plain one,
/// a hyperlink, a tracked insertion, a run with languages and a size, an empty paragraph, a
/// table cell, a paragraph of nested fields, which format_range keeps unchanged, and a
/// paragraph whose style is bold.
fn typed_document() -> Vec<u8> {
    styled_document(concat!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bo</w:t></w:r><w:r><w:t>pl</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>a</w:t></w:r><w:hyperlink w:anchor="t"><w:r><w:t>li</w:t></w:r></w:hyperlink><w:r><w:t>c</w:t></w:r></w:p>"#,
        r#"<w:p><w:ins w:id="1" w:author="Bo" w:date="2026-01-01T00:00:00Z"><w:r><w:t>in</w:t></w:r></w:ins><w:r><w:t>af</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:rPr><w:sz w:val="28"/><w:lang w:val="en-US" w:eastAsia="ko-KR"/></w:rPr><w:t>la</w:t></w:r></w:p>"#,
        r#"<w:p/>"#,
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>ce</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        r#"<w:p><w:r><w:t>f</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 "</w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve">" "0" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>g</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>en</w:t></w:r></w:p>"#,
        r#"<w:p><w:pPr><w:pStyle w:val="Strong"/></w:pPr><w:r><w:t>st</w:t></w:r></w:p>"#,
    ))
}

/// [`document`] with a styles part holding the bold paragraph style `Strong`.
fn styled_document(body: &str) -> Vec<u8> {
    ooxml_opc::rezip_parts(&[
        ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_vec()),
        ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/_rels/document.xml.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec()),
        ("word/styles.xml".to_owned(), br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style></w:styles>"#.to_vec()),
        ("word/document.xml".to_owned(), format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#).into_bytes()),
    ]).unwrap()
}

/// Each paragraph of `story` with whether the edits recorded the splices applied to it and
/// whether they left it unproven.
fn proven(doc: &EditingDoc, story: &str) -> Vec<(String, bool, bool)> {
    let proof = doc.provenance_snapshot();
    doc.paragraphs(story)
        .unwrap()
        .into_iter()
        .map(|paragraph| {
            let key = paragraph.para_id;
            let (recorded, unproven) = (proof.has_records(&key), proof.unproven(&key));
            (key, recorded, unproven)
        })
        .collect()
}

#[test]
fn typing_with_caret_marks_leaves_what_typing_then_formatting_leaves() {
    use crate::Position;
    let bytes = typed_document();
    let seeded = |indexed: bool, story: &str| {
        let engine = EngineSession::new(9302);
        seed_from_docx(engine.doc(), &bytes).unwrap();
        if indexed {
            engine.doc().segment_index(story).unwrap();
            engine.doc().segment_index(story).unwrap();
        }
        engine
    };
    let probe = seeded(false, "body");
    assert!(
        probe
            .doc()
            .story_segments("body")
            .unwrap()
            .iter()
            .any(|segment| matches!(&segment.content, crate::SegmentContent::Pilcrow(mark)
                if mark.values.values().any(|value| matches!(value, Any::String(style) if &**style == "Strong")))),
        "the bold paragraph style is seeded"
    );
    let cell = probe
        .doc()
        .list_stories()
        .stories
        .into_iter()
        .find(|story| story.kind == crate::StoryInfoKind::TableCell)
        .unwrap()
        .story;
    let field = probe
        .doc()
        .paragraphs("body")
        .unwrap()
        .into_iter()
        .find(|paragraph| {
            probe
                .doc()
                .formatting_keeps_field_paragraph(&paragraph.para_id)
        })
        .expect("a paragraph format_range keeps unchanged")
        .para_id;
    let field_start = crate::session::args::loc_index(probe.doc(), "body", &field, 0).unwrap();
    let ctx = EditCtx::local("", "");
    let index_of = |doc: &EditingDoc, story: &str, loc: &crate::op::Loc| {
        crate::session::args::loc_index(doc, story, &loc.para, loc.offset).unwrap()
    };
    let deltas = [
        json!({"bold": true}),
        json!({"bold": false}),
        json!({"italic": true, "fontSize": 9}),
        json!({"underline": {"style": "double"}, "color": {"rgb": "FF0000"}}),
        json!({"language": {"lang": "de-DE", "eastAsia": null}}),
        json!({"highlight": "yellow", "bold": null}),
    ];
    let mut from_records = 0;
    for story in ["body", cell.as_str()] {
        // Typing reaches a story through a paragraph and an offset in it, so up to the last
        // paragraph mark, never past it.
        let len = probe.doc().story_len(story).unwrap() - 1;
        for delta in &deltas {
            let delta = parse_inline_format_delta(delta.as_object().unwrap()).unwrap();
            let marks = CaretMarks::new(&delta).unwrap();
            for start in 0..=len {
                for (end, text) in [
                    (start, "x"),
                    (start, "가"),
                    (start + 1, "y"),
                    (start + 2, "가나"),
                ] {
                    if end > len {
                        continue;
                    }
                    let range = StoryRange::new(story, start, end);
                    let expected = seeded(false, story);
                    let typed = if start == end {
                        expected.doc().insert_text(
                            &ctx,
                            Position::new(story, start),
                            text,
                            FormatPolicy::Inherit,
                        )
                    } else {
                        expected.doc().replace_range(&ctx, range.clone(), text)
                    };
                    // The worker formats what it typed unless the receipt range is collapsed.
                    if let Ok(receipt) = &typed
                        && receipt
                            .range
                            .as_ref()
                            .is_some_and(|range| range.start != range.end)
                    {
                        let typed = receipt.range.as_ref().unwrap();
                        let (from, to) = (
                            index_of(expected.doc(), story, &typed.start),
                            index_of(expected.doc(), story, &typed.end),
                        );
                        expected
                            .doc()
                            .format_range(&ctx, StoryRange::new(story, from, to), &delta)
                            .unwrap_or_else(|error| panic!("{error:?} {story} {start}..{end} {text:?} {typed:?} {from}..{to}"));
                    }
                    for indexed in [false, true] {
                        let actual = seeded(indexed, story);
                        let marked = if start == end {
                            actual.doc().insert_text_marked_observed(
                                &ctx,
                                Position::new(story, start),
                                text,
                                &marks,
                                |_| {},
                            )
                        } else {
                            actual
                                .doc()
                                .replace_range_marked_observed(
                                    &ctx,
                                    range.clone(),
                                    text,
                                    &marks,
                                    |_| {},
                                )
                                .map(|(receipt, _)| receipt)
                        };
                        let place =
                            format!("{story} {start}..{end} {text:?} {delta:?} indexed={indexed}");
                        assert_eq!(marked, typed, "{place}");
                        let state = proven(actual.doc(), story);
                        assert_eq!(state, proven(expected.doc(), story), "{place}");
                        if state.iter().any(|(_, recorded, _)| *recorded) {
                            from_records += 1;
                        }
                        assert_eq!(
                            actual.doc().paragraph_save_plan_from_records(),
                            expected.doc().paragraph_save_plan_from_records(),
                            "{place}"
                        );
                        for story in [story, "body"] {
                            assert_eq!(
                                actual.doc().story_segments(story).unwrap(),
                                expected.doc().story_segments(story).unwrap(),
                                "{place}"
                            );
                        }
                    }
                }
            }
        }
    }
    assert!(
        from_records > 0,
        "typing with marks records the splices it applied"
    );
    // Typed bold, the key stays plain in the paragraph format_range keeps and turns bold in
    // the next one.
    let bold = parse_inline_format_delta(json!({"bold": true}).as_object().unwrap()).unwrap();
    let marks = CaretMarks::new(&bold).unwrap();
    let typed = seeded(true, "body");
    let next = crate::session::args::find_para_span(typed.doc(), "body", &field)
        .unwrap()
        .pilcrow
        + 1;
    for at in [next, field_start + 1] {
        typed
            .doc()
            .insert_text_marked_observed(&ctx, Position::new("body", at), "z", &marks, |_| {})
            .unwrap();
    }
    let bold_z: Vec<bool> = typed
        .doc()
        .story_segments("body")
        .unwrap()
        .into_iter()
        .filter(|segment| matches!(&segment.content, crate::SegmentContent::Text(text) if text.contains('z')))
        .map(|segment| segment.attributes.get("bold") == Some(&Any::Bool(true)))
        .collect();
    assert_eq!(bold_z, [false, true]);
    // A key that takes the marks from the text before it already reads no paragraph source,
    // as typing on after Ctrl+B does; one the marks change reads it once.
    let checks = || crate::format::FIELD_PARAGRAPH_CHECKS.with(std::cell::Cell::get);
    let zen = crate::session::args::find_para_span(typed.doc(), "body", &field)
        .unwrap()
        .pilcrow
        + 1;
    for (at, text, read) in [(zen + 1, "w", 0), (zen + 3, "v", 1)] {
        let before = checks();
        typed
            .doc()
            .insert_text_marked_observed(&ctx, Position::new("body", at), text, &marks, |_| {})
            .unwrap();
        assert_eq!(checks() - before, read, "{text:?} at {at}");
    }
}

#[test]
fn host_bold_and_italic_write_only_the_released_attributes() {
    let engine = engine();
    let doc = engine.doc();
    let ctx = EditCtx::local("", "");
    for (start, end, marks) in [
        (0, 3, json!({"bold": true, "italic": false})),
        (3, 6, json!({"bold": false, "italic": true})),
    ] {
        let overlay = text_marks_overlay(marks.as_object().unwrap()).unwrap();
        doc.format_for_batch(
            &ctx,
            StoryRange::new("body", start, end),
            &overlay,
            None,
            None,
            None,
        )
        .unwrap();
    }
    assert_eq!(
        attrs(&engine),
        vec![
            ("abc".to_owned(), json!({"bold": true})),
            ("def".to_owned(), json!({"italic": true})),
        ]
    );
}

#[test]
fn text_marks_overlay_and_clear_use_host_mark_keys() {
    let overlay = |marks: Value| text_marks_overlay(marks.as_object().unwrap()).unwrap();
    assert_eq!(
        overlay(json!({"bold": true, "italic": false})),
        vec![
            ("bold".to_owned(), Any::Bool(true)),
            ("italic".to_owned(), Any::Null),
        ]
    );
    assert_eq!(
        overlay(json!({"bold": false, "italic": true})),
        vec![
            ("bold".to_owned(), Any::Null),
            ("italic".to_owned(), Any::Bool(true)),
        ]
    );
    assert_eq!(
        overlay(json!({"underline": true})),
        vec![(
            "underline".to_owned(),
            Any::Map(Arc::new(HashMap::from([(
                "style".to_owned(),
                Any::from("single")
            )]))),
        )]
    );
    let (clear, names) = parse_clear_marks(&json!(["bold", "italic"])).unwrap();
    assert_eq!(clear, ClearMarks::Keys(vec!["bold", "italic"]));
    assert_eq!(names, vec!["bold".to_owned(), "italic".to_owned()]);
}

fn document_with_styles(body: &str, styles: &str) -> Vec<u8> {
    ooxml_opc::rezip_parts(&[
        (
            "[Content_Types].xml".to_owned(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/styles.xml".to_owned(),
            format!(
                r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{styles}</w:styles>"#
            )
            .into_bytes(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
            )
            .into_bytes(),
        ),
    ])
    .unwrap()
}

const WORD_HYPERLINK_STYLE: &str = r#"<w:style w:type="character" w:styleId="Hyperlink"><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>"#;
const PARAGRAPH_HYPERLINK_STYLE: &str = r#"<w:style w:type="paragraph" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style>"#;
const WORD_LINK: &str = r#"<w:p><w:hyperlink w:anchor="target"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>site</w:t></w:r></w:hyperlink></w:p>"#;

fn link_target() -> Any {
    Any::from_json(r##"{"href":"#target"}"##).unwrap()
}

#[test]
fn set_hyperlink_applies_the_same_run_marks_as_a_word_link() {
    let engine = EngineSession::new(9310);
    let body = format!(
        r#"<w:p><w:r><w:t xml:space="preserve">Visit </w:t></w:r><w:r><w:rPr><w:rStyle w:val="DefaultParagraphFont"/></w:rPr><w:t>site</w:t></w:r></w:p>{WORD_LINK}"#,
    );
    let styles = format!(
        r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"/>{WORD_HYPERLINK_STYLE}"#,
    );
    seed_from_docx(engine.doc(), &document_with_styles(&body, &styles)).unwrap();
    let ctx = EditCtx::local("", "");
    engine
        .doc()
        .set_hyperlink(&ctx, StoryRange::new("body", 6, 10), Some(link_target()))
        .unwrap();

    let runs = attrs(&engine);
    assert_eq!(runs[0].0, "Visit ");
    assert!(runs[0].1["hyperlink"].is_null());
    assert!(runs[0].1["runStyle"].is_null());
    assert_eq!(runs[1].0, "site");
    assert_eq!(runs[1].1["hyperlink"]["href"], "#target");
    assert_eq!(runs[1].1["runStyle"]["styleId"], "Hyperlink");
    assert_eq!(runs[1].1["textColor"]["rgb"], "0563C1");
    assert_eq!(runs[1].1["textColor"]["themeColor"], "hyperlink");
    assert_eq!(runs[1].1["textColor"]["inheritedHyperlink"], true);
    assert_eq!(runs[1].1["underline"]["style"], "single");
    assert_eq!(runs[1].1["underline"]["inheritedHyperlink"], true);
    for key in ["runStyle", "textColor", "underline"] {
        assert_eq!(runs[1].1[key], runs[2].1[key], "{key}");
    }
}

fn assert_hyperlink_rebases_run_marks(
    body: &str,
    styles: &str,
    check_marks: impl Fn(&Value, &Value, &Value),
) {
    let bytes = document_with_styles(body, styles);
    for ctx in [EditCtx::local("", ""), suggesting()] {
        let engine = EngineSession::new(9318);
        let doc = engine.doc();
        seed_from_docx(doc, &bytes).unwrap();
        let before = attrs(&engine);
        assert_eq!(before[0].0, "link");
        assert_eq!(before[1].0, "site");
        let receipt = doc
            .set_hyperlink(&ctx, StoryRange::new("body", 0, 4), Some(link_target()))
            .unwrap();
        let after = attrs(&engine);
        let (_, linked) = after
            .iter()
            .find(|(text, attrs)| text == "link" && attrs["hyperlink"]["href"] == "#target")
            .expect("new link run");
        assert_eq!(linked["runStyle"]["styleId"], "Hyperlink");
        assert_eq!(!linked["ins"].is_null(), ctx.is_suggesting());
        check_marks(&before[0].1, &before[1].1, linked);

        if ctx.is_suggesting() {
            doc.reject_change(
                &ctx,
                &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
            )
            .unwrap();
            assert_eq!(attrs(&engine), before);
        }
    }
}

#[test]
fn set_hyperlink_inherits_bold_and_font_size() {
    let body = format!("<w:p><w:r><w:t>link</w:t></w:r></w:p>{WORD_LINK}");
    let styles = r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>"#;
    assert_hyperlink_rebases_run_marks(&body, styles, |original, word, linked| {
        assert!(original.get("bold").is_none());
        assert!(original.get("fontSize").is_none());
        assert_eq!(word["bold"], true);
        assert_eq!(word["fontSize"]["size"].as_f64(), Some(28.0));
        assert_eq!(linked["bold"], word["bold"]);
        assert_eq!(linked["fontSize"], word["fontSize"]);
    });
}

#[test]
fn set_hyperlink_clears_paragraph_underline_when_the_link_style_turns_it_off() {
    let body = format!("<w:p><w:r><w:t>link</w:t></w:r></w:p>{WORD_LINK}");
    let styles = concat!(
        r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:u w:val="single"/></w:rPr></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:u w:val="none"/></w:rPr></w:style>"#,
    );
    assert_hyperlink_rebases_run_marks(&body, styles, |original, word, linked| {
        assert_eq!(original["underline"]["style"], "single");
        assert!(word.get("underline").is_none());
        assert_eq!(linked.get("underline"), word.get("underline"));
    });
}

#[test]
fn set_hyperlink_rebases_color_from_default_paragraph_font() {
    let body = format!(
        r#"<w:p><w:r><w:rPr><w:rStyle w:val="DefaultParagraphFont"/></w:rPr><w:t>link</w:t></w:r></w:p>{WORD_LINK}"#,
    );
    let styles = format!(
        r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:rPr><w:color w:val="333333"/></w:rPr></w:style>{WORD_HYPERLINK_STYLE}"#,
    );
    assert_hyperlink_rebases_run_marks(&body, &styles, |original, word, linked| {
        assert_eq!(original["textColor"]["rgb"], "333333");
        assert_eq!(word["textColor"]["rgb"], "0563C1");
        assert_eq!(linked["textColor"], word["textColor"]);
    });
}

const BOLD_RED_RUN_PROPERTIES: &str = r#"<w:b/><w:color w:val="FF0000"/>"#;
const ARIAL_HYPERLINK_STYLE: &str = r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:style>"#;

fn assert_hyperlink_add_changes_only_the_link(styles: &str, run_properties: &str) {
    let engine = EngineSession::new(9311);
    let body = format!("<w:p><w:r><w:rPr>{run_properties}</w:rPr><w:t>site</w:t></w:r></w:p>");
    seed_from_docx(engine.doc(), &document_with_styles(&body, styles)).unwrap();
    let before = attrs(&engine);
    let ctx = EditCtx::local("", "");
    engine
        .doc()
        .set_hyperlink(&ctx, StoryRange::new("body", 0, 4), Some(link_target()))
        .unwrap();
    let mut after = attrs(&engine);
    let hyperlink = after[0].1.as_object_mut().unwrap().remove("hyperlink");
    assert_eq!(hyperlink, Some(json!({"href": "#target"})));
    assert_eq!(after, before);
}

#[test]
fn set_hyperlink_without_a_hyperlink_style_changes_only_the_link() {
    assert_hyperlink_add_changes_only_the_link("", BOLD_RED_RUN_PROPERTIES);
}

#[test]
fn set_hyperlink_without_a_hyperlink_style_takes_the_word_hyperlink_style() {
    let engine = EngineSession::new(9329);
    let body = "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>site</w:t></w:r></w:p>";
    seed_from_docx(engine.doc(), &document_with_styles(body, "")).unwrap();
    engine
        .doc()
        .set_hyperlink(
            &EditCtx::local("", ""),
            StoryRange::new("body", 0, 4),
            Some(link_target()),
        )
        .unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs.len(), 1);
    let linked = &runs[0].1;
    assert_eq!(linked["hyperlink"]["href"], "#target");
    assert_eq!(linked["bold"], true);
    assert_eq!(linked["runStyle"]["styleId"], "Hyperlink");
    assert_eq!(linked["textColor"]["rgb"], "0563C1");
    assert_eq!(linked["textColor"]["themeColor"], "hyperlink");
    assert_eq!(linked["textColor"]["inheritedHyperlink"], true);
    assert_eq!(linked["underline"]["style"], "single");
    assert_eq!(linked["underline"]["inheritedHyperlink"], true);
}

#[test]
fn set_hyperlink_with_a_hyperlink_paragraph_style_changes_only_the_link() {
    assert_hyperlink_add_changes_only_the_link(PARAGRAPH_HYPERLINK_STYLE, BOLD_RED_RUN_PROPERTIES);
    assert_hyperlink_add_changes_only_the_link(
        r#"<w:style w:type="paragraph" w:styleId="P"><w:name w:val="Hyperlink"/></w:style>"#,
        BOLD_RED_RUN_PROPERTIES,
    );
}

#[test]
fn set_hyperlink_with_rtl_style_changes_only_the_link() {
    assert_hyperlink_add_changes_only_the_link(
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:rtl/></w:rPr></w:style>"#,
        "",
    );
}

#[test]
fn set_hyperlink_with_direct_font_override_changes_only_the_link() {
    let styles = format!(
        r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="SimSun"/></w:rPr></w:style>{ARIAL_HYPERLINK_STYLE}"#,
    );
    assert_hyperlink_add_changes_only_the_link(&styles, r#"<w:rFonts w:eastAsia="MS Gothic"/>"#);
}

#[test]
fn set_hyperlink_with_subscript_style_and_direct_superscript_changes_only_the_link() {
    assert_hyperlink_add_changes_only_the_link(
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:vertAlign w:val="subscript"/></w:rPr></w:style>"#,
        r#"<w:vertAlign w:val="superscript"/>"#,
    );
}

#[test]
fn set_hyperlink_inherits_fonts_on_a_plain_run() {
    let body = format!("<w:p><w:r><w:t>link</w:t></w:r></w:p>{WORD_LINK}");
    assert_hyperlink_rebases_run_marks(&body, ARIAL_HYPERLINK_STYLE, |original, word, linked| {
        assert!(original.get("fontFamily").is_none());
        assert_eq!(word["fontFamily"]["ascii"], "Arial");
        assert_eq!(linked["fontFamily"], word["fontFamily"]);
    });
}

#[test]
fn set_hyperlink_matches_style_name_and_keeps_custom_run_formatting() {
    let styles = concat!(
        r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
        r#"<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>"#,
        r#"<w:style w:type="character" w:styleId="af"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr></w:style>"#,
        r#"<w:style w:type="character" w:styleId="CustomChar"><w:name w:val="Custom"/><w:rPr><w:color w:val="008000"/></w:rPr></w:style>"#,
    );
    let body = concat!(
        r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Red</w:t></w:r><w:r><w:rPr><w:rStyle w:val="CustomChar"/></w:rPr><w:t>Char</w:t></w:r></w:p>"#,
    );
    let engine = EngineSession::new(9311);
    seed_from_docx(engine.doc(), &document_with_styles(body, styles)).unwrap();
    let ctx = EditCtx::local("", "");

    engine
        .doc()
        .set_hyperlink(
            &ctx,
            StoryRange::new("body", 0, 5),
            Some(Any::from_json(r#"{"href":"https://example.com"}"#).unwrap()),
        )
        .unwrap();
    let runs = attrs(&engine);
    assert_eq!(runs[0].0, "Title");
    assert_eq!(runs[0].1["runStyle"]["styleId"], "af");
    assert_eq!(runs[0].1["textColor"]["rgb"], "0000FF");
    assert_eq!(runs[0].1["textColor"]["inheritedHyperlink"], true);
    assert_eq!(runs[0].1["underline"]["style"], "single");
    assert_eq!(runs[0].1["underline"]["inheritedHyperlink"], true);

    engine
        .doc()
        .set_hyperlink(
            &ctx,
            StoryRange::new("body", 6, 13),
            Some(Any::from_json(r#"{"href":"https://example.org"}"#).unwrap()),
        )
        .unwrap();
    let second_para = attrs(&engine);
    assert_eq!(second_para[1].0, "Red");
    assert_eq!(second_para[1].1["hyperlink"]["href"], "https://example.org");
    assert!(second_para[1].1["runStyle"].is_null());
    assert_eq!(second_para[1].1["textColor"]["rgb"], "FF0000");
    assert!(second_para[1].1["textColor"]["inheritedHyperlink"].is_null());
    assert!(second_para[1].1["underline"].is_null());

    assert_eq!(second_para[2].0, "Char");
    assert_eq!(second_para[2].1["runStyle"]["styleId"], "CustomChar");
    assert_eq!(second_para[2].1["textColor"]["rgb"], "008000");
}

#[test]
fn a_bootstrapped_cell_link_rebases_table_color_to_style_inheritance() {
    let styles = format!(
        r#"{WORD_HYPERLINK_STYLE}<w:style w:type="table" w:styleId="Cells"><w:rPr><w:color w:val="008000"/></w:rPr></w:style>"#,
    );
    let body = concat!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Cells"/></w:tblPr>"#,
        r#"<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>"#,
        "<w:p><w:r><w:t>site</w:t></w:r></w:p>",
        "</w:tc></w:tr></w:tbl>",
    );
    let bytes = document_with_styles(body, &styles);
    let worker = EngineSession::new(9312);
    seed_from_docx(worker.doc(), &bytes).unwrap();
    let state = worker.doc().encode_state_as_update_v1();
    let metadata = worker.doc().encode_peer_metadata().unwrap();
    let peer = crate::EditingDoc::new(9313);
    let bootstrap = peer
        .prepare_peer_bootstrap(&state, &metadata, Some(bytes.into()))
        .unwrap();
    peer.install_peer_bootstrap(bootstrap, 17).unwrap();
    peer.apply_update_v1(&state).unwrap();

    let cell = "body:t0:r0c0";
    let cell_attrs = || {
        let segment = peer
            .story_segments(cell)
            .unwrap()
            .into_iter()
            .find(|segment| matches!(&segment.content, crate::SegmentContent::Text(_)))
            .unwrap();
        serde_json::to_value(segment.attributes).unwrap()
    };
    let source = peer.source_metadata().unwrap();
    assert!(
        !source
            .patch_inheritance(cell, None, None)
            .1
            .contains_key("textColor")
    );
    assert_eq!(cell_attrs()["textColor"]["rgb"], "008000");
    let ctx = EditCtx::local("", "");
    let range = StoryRange::new(cell, 0, 4);
    peer.set_hyperlink(&ctx, range.clone(), Some(link_target()))
        .unwrap();
    let linked = cell_attrs();
    assert_eq!(linked["runStyle"]["styleId"], "Hyperlink");
    assert_eq!(linked["textColor"]["rgb"], "0563C1");
    assert_eq!(linked["textColor"]["inheritedHyperlink"], true);

    peer.set_hyperlink(&ctx, range, None).unwrap();
    let unlinked = cell_attrs();
    assert!(unlinked["hyperlink"].is_null());
    assert_eq!(unlinked["runStyle"], linked["runStyle"]);
    assert_eq!(unlinked["textColor"], linked["textColor"]);
    let inherited = source.patch_inheritance(cell, None, Some("Hyperlink")).1;
    assert_eq!(inherited.get("textColor"), Some(&unlinked["textColor"]));
}

#[test]
fn word_link_unlink_and_typing_keep_the_run_style_without_a_hyperlink_character_style() {
    for styles in ["", PARAGRAPH_HYPERLINK_STYLE] {
        let engine = EngineSession::new(9314);
        let doc = engine.doc();
        seed_from_docx(doc, &document_with_styles(WORD_LINK, styles)).unwrap();
        let before = attrs(&engine);
        assert_eq!(before[0].1["runStyle"]["styleId"], "Hyperlink");
        if !styles.is_empty() {
            assert_eq!(before[0].1["textColor"]["rgb"], "C00000");
            assert_eq!(before[0].1["bold"], true);
        }

        let ctx = EditCtx::local("", "");
        doc.insert_text(
            &ctx,
            crate::Position::new("body", 4),
            "!",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let typed = attrs(&engine);
        assert_eq!(typed[1].0, "!");
        assert!(typed[1].1["hyperlink"].is_null());
        for key in ["runStyle", "textColor", "bold"] {
            assert_eq!(typed[1].1[key], before[0].1[key], "{key}");
        }

        doc.set_hyperlink(&ctx, StoryRange::new("body", 0, 4), None)
            .unwrap();
        let unlinked = attrs(&engine);
        let mut expected = before[0].1.clone();
        expected.as_object_mut().unwrap().remove("hyperlink");
        assert_eq!(
            unlinked
                .iter()
                .map(|(text, _)| text.as_str())
                .collect::<String>(),
            "site!"
        );
        for (_, attributes) in unlinked {
            assert_eq!(attributes, expected);
        }
    }
}

#[test]
fn unlink_without_source_metadata_keeps_link_style_marks() {
    let seed = EngineSession::new(9315);
    seed_from_docx(
        seed.doc(),
        &document_with_styles(WORD_LINK, WORD_HYPERLINK_STYLE),
    )
    .unwrap();
    let engine = EngineSession::new(9316);
    let doc = engine.doc();
    doc.apply_update_v1(&seed.doc().encode_state_as_update_v1())
        .unwrap();
    assert!(doc.source_metadata().is_none());
    let mut expected = attrs(&engine);
    assert_eq!(expected[0].1["textColor"]["inheritedHyperlink"], true);
    assert_eq!(expected[0].1["underline"]["inheritedHyperlink"], true);
    expected[0].1.as_object_mut().unwrap().remove("hyperlink");

    doc.set_hyperlink(&EditCtx::local("", ""), StoryRange::new("body", 0, 4), None)
        .unwrap();
    assert_eq!(attrs(&engine), expected);
}

#[test]
fn suggested_hyperlink_applies_document_style_and_rejects_cleanly() {
    let engine = EngineSession::new(9317);
    seed_from_docx(
        engine.doc(),
        &document_with_styles(
            "<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>abcdef</w:t></w:r></w:p>",
            WORD_HYPERLINK_STYLE,
        ),
    )
    .unwrap();
    let receipt = engine
        .doc()
        .set_hyperlink(
            &suggesting(),
            StoryRange::new("body", 1, 5),
            Some(link_target()),
        )
        .unwrap();
    let inserted = attrs(&engine)
        .into_iter()
        .find(|(_, attrs)| !attrs["ins"].is_null())
        .expect("inserted suggestion run");
    assert_eq!(inserted.1["runStyle"]["styleId"], "Hyperlink");
    assert_eq!(inserted.1["textColor"]["rgb"], "0563C1");
    assert_eq!(inserted.1["textColor"]["inheritedHyperlink"], true);
    assert_eq!(inserted.1["underline"]["style"], "single");
    assert_eq!(inserted.1["underline"]["inheritedHyperlink"], true);
    assert_eq!(inserted.1["italic"], true);

    engine
        .doc()
        .reject_change(
            &suggesting(),
            &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
    for (_, attrs) in attrs(&engine) {
        for key in ["hyperlink", "runStyle", "textColor", "underline"] {
            assert!(attrs[key].is_null(), "{key}");
        }
    }
}

#[test]
fn formatted_change_has_a_change_bar_and_decisions_remove_it() {
    use crate::bridge::{RenderEnv, RevisionPreview};
    use docx_layout::display_list::{Primitive, RevisionKind};
    let font = docx_layout::register_measure_font(include_bytes!(
        "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
    ))
    .unwrap();
    let engine = engine();
    let receipt = engine
        .doc()
        .toggle_format(
            &suggesting(),
            StoryRange::new("body", 0, 6),
            SimpleFormat::Bold,
        )
        .unwrap();
    for decision in [
        None,
        Some(RevisionPreview::Accepted),
        Some(RevisionPreview::Rejected),
        None,
    ] {
        let mut env = decision.map_or_else(RenderEnv::default, |decision| {
            RenderEnv::default().with_revision_preview(&receipt.revision_ids[0], decision)
        });
        env.tracked_change_appearance = serde_json::from_value(json!("word")).unwrap();

        engine.layout_document_with_regions_json(&json!({
            "bodyStory":"body", "renderEnv":env, "options":{},
            "measurement":{"fontChains":{"calibri|0|0":[font]},"defaults":{"fontFamily":"Calibri","fontSize":12}}
        }).to_string()).unwrap();
        engine
            .build_display_list_frame("{}", engine.stats().frame_epoch)
            .unwrap();
        let (bars, formatted) = engine
            .with_display_list(|list| {
                let primitives: Vec<&Primitive> =
                    list.pages.iter().flat_map(|page| &page.primitives).collect();
                let bars = primitives
                    .iter()
                    .filter(|primitive| matches!(primitive, Primitive::Rect(bar) if bar.fill == "#000000"))
                    .count();
                let formatted = primitives.iter().any(|primitive| {
                    let attrs = match primitive {
                        Primitive::Text(text) => &text.attrs,
                        Primitive::GlyphRun(run) => &run.attrs,
                        _ => return false,
                    };
                    attrs.revision.as_ref().is_some_and(|revision| {
                        revision.kind == RevisionKind::Format && revision.author == "Ada"
                    })
                });
                (bars, formatted)
            })
            .unwrap();
        assert_eq!(bars > 0, decision.is_none());
        assert_eq!(formatted, decision.is_none());
    }
}

/// A line of a contents list in a link: `Chapter`, a tab and the page number 7 with `properties`.
fn contents_line(properties: &str) -> EngineSession {
    let body = format!(
        r#"<w:p><w:hyperlink w:anchor="target"><w:r><w:t>Chapter</w:t><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF target </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr>{properties}</w:rPr><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>"#,
    );
    let engine = EngineSession::new(9319);
    let bytes = document_with_styles(&body, WORD_HYPERLINK_STYLE);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    engine
}

/// The formatting of the page number of [`contents_line`].
fn page_number(engine: &EngineSession) -> Value {
    let segments = engine.doc().story_segments("body").unwrap();
    let number = segments
        .into_iter()
        .find(|segment| matches!(segment.content, crate::SegmentContent::OtherEmbed { .. }))
        .unwrap();
    serde_json::to_value(number.attributes).unwrap()
}

#[test]
fn clearing_a_contents_line_keeps_its_formatted_page_number() {
    let engine = contents_line("<w:b/>");
    let doc = engine.doc();
    let before = doc.encode_state_as_update_v1();
    let (_, kept) = doc
        .clear_formatting_keeping(&EditCtx::local("", ""), StoryRange::new("body", 0, 9))
        .unwrap();
    assert_eq!(kept.values().sum::<u32>(), 1);
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn the_selection_state_reads_a_linked_page_number_as_text() {
    use crate::TriState::{Mixed, Off, On};
    let engine = contents_line(r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/>"#);
    for (from, to, bold) in [(8, 9, On), (9, 9, On), (0, 9, Mixed), (0, 8, Off)] {
        let range = StoryRange::new("body", from, to);
        let context = engine.doc().selection_context(&range).unwrap();
        assert_eq!(context.bold, bold, "{from}..{to}");
        if bold == On {
            assert_eq!(context.font_family.as_deref(), Some("Arial"));
        }
    }
}

#[test]
fn a_new_link_gives_a_linked_page_number_its_look() {
    let engine = contents_line("<w:b/>");
    assert!(page_number(&engine)["runStyle"].is_null());
    for target in [None, Some(link_target())] {
        let line = StoryRange::new("body", 0, 9);
        engine
            .doc()
            .set_hyperlink(&EditCtx::local("", ""), line, target)
            .unwrap();
    }
    let number = page_number(&engine);
    assert_eq!(number["runStyle"]["styleId"], "Hyperlink");
    assert_eq!(number["bold"], true);
}

#[test]
fn a_suggested_link_writes_a_linked_page_number_as_text() {
    let engine = contents_line("<w:b/>");
    let before = page_number(&engine);
    let target = Any::from_json(r##"{"href":"#other"}"##).unwrap();
    let receipt = engine
        .doc()
        .set_hyperlink(&suggesting(), StoryRange::new("body", 0, 9), Some(target))
        .unwrap();
    let written: Vec<_> = attrs(&engine)
        .into_iter()
        .filter(|(_, attrs)| !attrs["ins"].is_null())
        .collect();
    let text: String = written.iter().map(|(text, _)| text.as_str()).collect();
    assert_eq!(text, "Chapter\t7");
    for (_, attrs) in &written {
        assert_eq!(attrs["hyperlink"]["href"], "#other");
    }
    let revision = ChangeTarget::Revision(receipt.revision_ids[0].clone());
    engine
        .doc()
        .reject_change(&suggesting(), &revision)
        .unwrap();
    assert_eq!(page_number(&engine), before);
}

#[test]
fn text_typed_over_a_linked_page_number_takes_its_look() {
    let engine = contents_line("<w:b/>");
    engine
        .doc()
        .replace_range(&EditCtx::local("", ""), StoryRange::new("body", 8, 9), "8")
        .unwrap();
    let runs = attrs(&engine);
    let typed = runs.iter().find(|(text, _)| text == "8").unwrap();
    assert_eq!(typed.1["bold"], true);
}
