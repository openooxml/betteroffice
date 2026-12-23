#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{
    DeckSession, EditCtx, EditRequest, EditStep, TextParagraphDraft, TextRange, TextRunDraft,
    TextStyle, TextStylePatch, TextTarget,
};
use serde_json::Value;

const ADDRESS: &str = r#"r:id="docs""#;
const JUMP: &str = r#"r:id="" action="ppaction://hlinkshowjump?jump=nextslide""#;
const TOOLTIP: &str = r#"r:id="docs" tooltip="Read help""#;
const SLIDE: &str = "ppt/slides/slide1.xml";

fn file(place: &str, attributes: &str, fill: &str) -> Vec<u8> {
    let click = if attributes.is_empty() {
        String::new()
    } else {
        format!("<a:hlinkClick {attributes}/>")
    };
    let text = format!("<a:p><a:r><a:rPr>{fill}{click}</a:rPr><a:t>docs</a:t></a:r></a:p>");
    let shape = support::placeholder(2, "body", &text, false);
    let shape = match place {
        "shape" => shape,
        "group" => support::group(&shape),
        "cell" => format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/>
            <p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="1200000"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="8000000"/></a:tblGrid>
            <a:tr h="1200000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{text}</a:txBody>
            <a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
        ),
        _ => unreachable!(),
    };
    let bytes = support::deck(&[(&shape, false)], "", "", "", None);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    for (path, data) in &mut parts {
        if path == "ppt/slides/_rels/slide1.xml.rels" && attributes.contains(ADDRESS) {
            *data = String::from_utf8(data.clone()).unwrap().replace(
                "</Relationships>",
                r#"<Relationship Id="docs" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/docs" TargetMode="External"/></Relationships>"#,
            ).into_bytes();
        }
        if path == SLIDE && !fill.is_empty() {
            *data = String::from_utf8(data.clone()).unwrap().replace(
                "</p:sld>",
                r#"<p:clrMapOvr><a:overrideClrMapping tx1="lt1" bg1="dk1"/></p:clrMapOvr></p:sld>"#,
            ).into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn strip(value: &mut Value, keys: &[&str]) {
    match value {
        Value::Object(map) => {
            for key in keys {
                map.remove(*key);
            }
            for child in map.values_mut() {
                strip(child, keys);
            }
        }
        Value::Array(items) => items.iter_mut().for_each(|item| strip(item, keys)),
        _ => {}
    }
}

fn var_uint(mut n: usize) -> Vec<u8> {
    let mut bytes = Vec::new();
    while n >= 128 {
        bytes.push((n as u8) | 128);
        n >>= 7;
    }
    bytes.push(n as u8);
    bytes
}

/// The first value in a Yjs v1 map item's ContentAny array.
fn value_at(update: &[u8], key: &str) -> usize {
    let at = update
        .windows(key.len())
        .position(|w| w == key.as_bytes())
        .unwrap()
        + key.len();
    assert_eq!(update[at], 1);
    at + 1
}

fn legacy_state(source: &[u8], version: f64, step: &str) -> Vec<u8> {
    let mut seed = pptx_parse::parse_pptx(source).unwrap();
    let mut stored = serde_json::to_value(&seed).unwrap();
    strip(&mut stored, &["hyperlinkTextColor", "underlineNoFill"]);
    if version < 2.2 {
        strip(&mut stored, &["colorMap", "colorMapOverride"]);
    }
    let package = serde_json::to_vec(&stored).unwrap();
    strip(&mut stored, &["hyperlinkRelationshipId", "hyperlinkAction"]);
    seed.slides = serde_json::from_value(stored["slides"].take()).unwrap();
    seed.masters = serde_json::from_value(stored["masters"].take()).unwrap();
    let session = DeckSession::from_package_with_source(seed, source, 810).unwrap();
    edit(&session, step);
    let mut update = session.encode_state_as_update_v1();
    let at = value_at(&update, "schemaVersion");
    let width = match update[at] {
        124 => 4,
        123 => 8,
        tag => panic!("unexpected number tag {tag}"),
    };
    update.splice(
        at..at + 1 + width,
        [123].into_iter().chain(version.to_be_bytes()),
    );
    let seed = serde_json::to_vec(session.package()).unwrap();
    let encoded = var_uint(seed.len())
        .into_iter()
        .chain(seed)
        .collect::<Vec<_>>();
    let at = update
        .windows(encoded.len())
        .position(|w| w == encoded.as_slice())
        .unwrap();
    update.splice(
        at..at + encoded.len(),
        var_uint(package.len()).into_iter().chain(package),
    );
    update
}

fn edit(session: &DeckSession, step: &str) {
    let ctx = EditCtx::local("user");
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let root = &slide.shapes[0];
    let shape = root.children.first().unwrap_or(root);
    let id = &shape.text_stories[0].id;
    let choose = |start, end| {
        let patch = TextStylePatch {
            color: Some("#008833".into()),
            ..Default::default()
        };
        session.format_text(&ctx, id, start, end, &patch).unwrap();
    };
    match step {
        "none" => {}
        "type" | "black" => {
            let style = TextStyle {
                color: (step == "black").then(|| "#000000".into()),
                ..Default::default()
            };
            session.insert_text(&ctx, id, 2, "X", &style).unwrap();
        }
        "two-calls" | "inside" => {
            let (start, end) = if step == "inside" { (1, 3) } else { (0, 4) };
            session.delete_text(&ctx, id, start, end).unwrap();
            session
                .insert_text(&ctx, id, start, "help", &TextStyle::default())
                .unwrap();
        }
        "letters" => {
            for (at, letter) in [(2, "X"), (3, "Y"), (4, "Z")] {
                let style = TextStyle {
                    color: Some("#008833".into()),
                    ..Default::default()
                };
                session.insert_text(&ctx, id, at, letter, &style).unwrap();
                choose(at, at + 1);
            }
        }
        "whole" | "part" | "recolour" | "typing" => {
            if step == "recolour" {
                choose(1, 3);
            }
            let (start, end) = if step == "part" { (1, 3) } else { (0, 4) };
            let target = TextTarget::Range(TextRange {
                slide_id: slide.id.clone(),
                shape_id: shape.id.clone(),
                story_id: id.clone(),
                start,
                end,
            });
            let request = EditRequest {
                expect_version: session.version(),
                source: Default::default(),
                history: Default::default(),
                steps: vec![EditStep::ReplaceText {
                    target,
                    text: if step == "typing" { "h" } else { "help" }.into(),
                    expect: None,
                }],
            };
            assert!(session.apply_edits(&request).unwrap().unwrap().applied);
            if step == "typing" {
                for (at, letter) in [(1, "e"), (2, "l"), (3, "p")] {
                    session
                        .insert_text(&ctx, id, at, letter, &TextStyle::default())
                        .unwrap();
                }
            }
        }
        "split" | "join" => {
            session.insert_paragraph_break(&ctx, id, 2).unwrap();
            if step == "join" {
                session.delete_paragraph_break(&ctx, id, 2).unwrap();
            }
        }
        "copy" | "twice" | "delete" => {
            let copy = session.duplicate_slide(&ctx, &slide.id, 1).unwrap();
            if step == "twice" {
                session.duplicate_slide(&ctx, &copy.slide_id, 2).unwrap();
            } else if step == "delete" {
                session.delete_slide(&ctx, &slide.id).unwrap();
            }
        }
        _ => unreachable!(),
    }
}

fn check(session: &DeckSession, attributes: &str, step: &str, row: &str) {
    let saved = session.save().unwrap();
    let package = pptx_parse::parse_pptx(&saved).unwrap();
    let count = match step {
        "twice" => 3,
        "copy" => 2,
        _ => 1,
    };
    assert_eq!(package.slides.len(), count, "{row}");
    for slide in &package.slides {
        let xml = std::str::from_utf8(package.part_bytes(&slide.part_path).unwrap()).unwrap();
        let mut text = String::new();
        for run in xml.split("<a:r>").skip(1) {
            let run = run.split_once("</a:r>").unwrap().0;
            let piece = run
                .split_once("<a:t>")
                .unwrap()
                .1
                .split_once("</a:t>")
                .unwrap()
                .0;
            if step != "split" || text.len() + piece.len() > 2 {
                let click = run
                    .split_once("<a:hlinkClick ")
                    .unwrap_or_else(|| panic!("{row}: {run}"))
                    .1;
                let click = click.split_once('>').unwrap().0;
                for name in ["r:id", "action", "tooltip"] {
                    let prefix = format!("{name}=\"");
                    let read = |s: &str| {
                        s.split_once(prefix.as_str())
                            .and_then(|(_, tail)| tail.split_once('"'))
                            .map(|(value, _)| value.to_owned())
                    };
                    assert_eq!(read(click), read(attributes), "{row}: {run}");
                }
            }
            text.push_str(piece);
        }
        let expected = match step {
            "type" | "black" => "doXcs",
            "letters" => "doXYZcs",
            "whole" | "recolour" | "two-calls" | "typing" => "help",
            "part" | "inside" => "dhelps",
            _ => "docs",
        };
        assert_eq!(text, expected, "{row}");
        if step == "black" {
            assert!(!xml.contains("hlinkClr"), "{row}: {xml}");
        }
        if step == "split" {
            assert_eq!(xml.matches("<a:p>").count(), 2, "{row}");
        }
    }
}

fn exchange(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

#[test]
fn saved_links_across_edits_and_copies() {
    for place in ["shape", "group", "cell"] {
        for kind in [ADDRESS, JUMP, TOOLTIP] {
            let source = file(place, kind, "");
            for step in [
                "type",
                "letters",
                "whole",
                "part",
                "recolour",
                "split",
                "join",
                "copy",
                "twice",
                "delete",
                "two-calls",
                "inside",
                "typing",
                "black",
            ] {
                let row = format!("{place} {kind} {step}");
                let fresh = DeckSession::open(&source, 811).unwrap();
                edit(&fresh, step);
                check(&fresh, kind, step, &format!("fresh {row}"));

                let update = legacy_state(&source, 2.4, step);
                let attached =
                    DeckSession::open_from_update_with_source(&update, &source, 812).unwrap();
                check(&attached, kind, step, &format!("attached {row}"));

                let peer = DeckSession::open_from_update(&update, 813).unwrap();
                exchange(&attached, &peer);
                let peer = peer.attach_source_if_matching(&source).unwrap();
                check(&peer, kind, step, &format!("merged {row}"));
                check(&attached, kind, step, &format!("sender {row}"));
            }
        }
    }
}

fn mixed_file(runs: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&file("shape", TOOLTIP, "")).unwrap();
    let (_, part) = parts.iter_mut().find(|(path, _)| path == SLIDE).unwrap();
    let mut xml = String::from_utf8(part.clone()).unwrap();
    xml.replace_range(
        xml.find("<a:r>").unwrap()..xml.find("</a:r>").unwrap() + 6,
        runs,
    );
    *part = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn rewriting_both_sides_keeps_the_link_between_them() {
    let source = mixed_file(&format!(
        r#"<a:r><a:t>A</a:t></a:r><a:r><a:rPr><a:hlinkClick {TOOLTIP}/></a:rPr><a:t>docs</a:t></a:r><a:r><a:t>Z</a:t></a:r>"#
    ));
    let session = DeckSession::open(&source, 829).unwrap();
    let story = &session.snapshot().unwrap().slides[0].shapes[0].text_stories[0].id;
    let draft = TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: "BdocsY".into(),
            style: TextStyle::default(),
        }],
    };
    session
        .set_story_paragraphs(&EditCtx::local("user"), story, &[draft])
        .unwrap();
    let package = pptx_parse::parse_pptx(&session.save().unwrap()).unwrap();
    let xml = std::str::from_utf8(package.part_bytes(SLIDE).unwrap()).unwrap();
    assert!(
        xml.contains("<a:t>B</a:t>") && xml.contains("<a:t>Y</a:t>"),
        "{xml}"
    );
    assert!(
        xml.contains(&format!(
            r#"<a:hlinkClick {TOOLTIP}/></a:rPr><a:t>docs</a:t>"#
        )),
        "{xml}"
    );
}

#[test]
fn undo_restores_text_deleted_before_source_attachment() {
    let source = file("shape", TOOLTIP, "");
    let update = legacy_state(&source, 2.4, "none");
    let session = DeckSession::open_from_update(&update, 830).unwrap();
    let story = &session.snapshot().unwrap().slides[0].shapes[0].text_stories[0].id;
    session
        .delete_text(&EditCtx::local("user"), story, 0, 4)
        .unwrap();
    let session = session.attach_source_if_matching(&source).unwrap();
    assert!(session.undo());
    check(&session, TOOLTIP, "none", "undo after attachment");
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn legacy_insertions_follow_the_source_run_in_a_mixed_paragraph() {
    let source = mixed_file(&format!(
        r#"<a:r><a:t>A</a:t></a:r><a:r><a:rPr><a:hlinkClick {TOOLTIP}/></a:rPr>
        <a:t>docs</a:t></a:r><a:r><a:rPr><a:hlinkClick {JUMP}/></a:rPr><a:t>Z</a:t></a:r>"#
    ));
    let update = legacy_state(&source, 2.4, "type");
    let left = DeckSession::open_from_update_with_source(&update, &source, 827).unwrap();
    let right = DeckSession::open_from_update_with_source(&update, &source, 828).unwrap();
    exchange(&left, &right);
    for session in [&left, &right] {
        let package = pptx_parse::parse_pptx(&session.save().unwrap()).unwrap();
        let pptx_parse::ShapeNode::Shape(shape) = &package.slides[0].shapes[0] else {
            panic!()
        };
        let runs = &shape.text.as_ref().unwrap().paragraphs[0].runs;
        let mut linked = String::new();
        for run in runs {
            if run.properties.hyperlink_relationship_id.as_deref() == Some("docs") {
                linked.push_str(&run.text);
            }
        }
        assert_eq!(linked, "dXocs");
        let xml = std::str::from_utf8(package.part_bytes(SLIDE).unwrap()).unwrap();
        assert!(xml.contains(r#"tooltip="Read help""#));
        assert!(xml.contains("ppaction://hlinkshowjump?jump=nextslide"));
    }
}

#[test]
fn concurrent_split_or_copy_and_source_attachment() {
    for place in ["shape", "group", "cell"] {
        for kind in [ADDRESS, JUMP, TOOLTIP] {
            let source = file(place, kind, "");
            let update = legacy_state(&source, 2.4, "none");
            for step in ["split", "copy"] {
                for (a, b) in [(820, 821), (821, 820)] {
                    let left =
                        DeckSession::open_from_update_with_source(&update, &source, a).unwrap();
                    let right = DeckSession::open_from_update(&update, b).unwrap();
                    edit(&right, step);
                    exchange(&left, &right);
                    let right = right.attach_source_if_matching(&source).unwrap();
                    for deck in [&left, &right] {
                        check(deck, kind, step, place);
                    }
                }
            }
        }
    }
}

#[test]
fn attaching_a_plain_file_does_not_change_the_update() {
    let source = file("shape", "", "");
    let update = legacy_state(&source, 2.4, "none");
    let migrated = DeckSession::open_from_update(&update, 822).unwrap();
    let state = migrated.encode_state_as_update_v1();
    let attached = DeckSession::open_from_update_with_source(&state, &source, 823).unwrap();
    assert_eq!(attached.encode_state_as_update_v1(), state);
    assert_eq!(attached.save().unwrap(), source);
}

#[test]
fn untouched_mapped_link_round_trips() {
    let source = file(
        "shape",
        TOOLTIP,
        r#"<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>"#,
    );
    let update = legacy_state(&source, 2.1, "none");
    let restored = DeckSession::open_from_update_with_source(&update, &source, 824).unwrap();
    assert_eq!(restored.save().unwrap(), source);
}

#[test]
fn source_attachment_merges_in_either_client_order() {
    let source = file("shape", TOOLTIP, "");
    let update = legacy_state(&source, 2.4, "type");
    for (a, b) in [(825, 826), (826, 825)] {
        for both in [false, true] {
            let left = DeckSession::open_from_update_with_source(&update, &source, a).unwrap();
            let right = DeckSession::open_from_update(&update, b).unwrap();
            let right = if both {
                right.attach_source_if_matching(&source).unwrap()
            } else {
                right
            };
            exchange(&left, &right);
            let right = if both {
                right
            } else {
                right.attach_source_if_matching(&source).unwrap()
            };
            for deck in [&left, &right] {
                check(deck, TOOLTIP, "type", "attachment order");
            }
        }
    }
}
