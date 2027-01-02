use std::sync::Arc;

use docx_edit::session::{EditSessionCore, EngineErrorKind, Host};
use docx_parse::{MAX_NESTING_DEPTH, S13SaveRequest};
use serde::Deserialize;
use serde_json::{Value, json};

#[allow(dead_code)]
mod source {
    include!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../docx-parse/tests/deep_nesting.rs"
    ));
}

const REQUEST: &str = concat!(
    r#"{"bodyStory":"body","renderEnv":{},"measured":[],"#,
    r#""options":{"pageSize":{"w":816,"h":1056},"#,
    r#""margins":{"top":96,"bottom":96,"left":96,"right":96}}}"#,
);

fn session() -> EditSessionCore {
    EditSessionCore::new(
        1,
        Host::new(Arc::new(|| 0), Arc::new(|| 1), Arc::new(|| 0.0)),
    )
}

fn reparse_output(json: &str) -> Value {
    let mut deserializer = serde_json::Deserializer::from_str(json);
    deserializer.disable_recursion_limit();
    let value = Value::deserialize(&mut deserializer).unwrap();
    deserializer.end().unwrap();
    value
}

fn paragraph(session: &EditSessionCore, text: &str) -> Option<(String, String)> {
    session.story_ids().into_iter().find_map(|story| {
        let entries: Vec<Value> =
            serde_json::from_str(&session.paragraphs(&story).unwrap()).unwrap();
        let entry = entries.iter().find(|entry| entry["text"] == text)?;
        Some((story, entry["paraId"].as_str()?.to_owned()))
    })
}

fn shape_text(session: &EditSessionCore, text: &str, replacement: Option<&str>) -> bool {
    for story in session.story_ids() {
        let entries: Vec<Value> =
            serde_json::from_str(&session.story_segments(&story).unwrap()).unwrap();
        let mut index = 0;
        for entry in entries {
            if let Some(json) = entry["payload"]["shapeJson"].as_str() {
                let mut shape = reparse_output(json);
                if let Some(node) = text_node(&mut shape, text) {
                    if let Some(replacement) = replacement {
                        node["text"] = json!(replacement);
                        let operations = json!([{
                            "op": "setEmbedAttr",
                            "index": index,
                            "key": "shapeJson",
                            "value": shape.to_string(),
                        }]);
                        session
                            .apply_raw_ops(&story, &operations.to_string())
                            .unwrap();
                    }
                    return true;
                }
            }
            index += entry["text"]
                .as_str()
                .map_or(1, |text| text.encode_utf16().count());
        }
    }
    false
}

fn text_node<'a>(value: &'a mut Value, text: &str) -> Option<&'a mut Value> {
    let mut pending = vec![value];
    while let Some(value) = pending.pop() {
        if value["type"] == "text" && value["text"] == text {
            return Some(value);
        }
        match value {
            Value::Array(values) => pending.extend(values.iter_mut()),
            Value::Object(values) => pending.extend(values.values_mut()),
            _ => {}
        }
    }
    None
}

fn open_edit_save(shape: &str, depth: usize) {
    let bytes = source::package(shape, depth);
    let session = session();
    session.open_docx(&bytes, true, None, None).unwrap();
    let layout = session.layout_document_with_regions_json(REQUEST).unwrap();
    docx_parse::nesting::with_nesting_stack(depth, || {
        let layout = reparse_output(&layout);
        assert!(!layout["layout"]["pages"].as_array().unwrap().is_empty());
        for text in ["Top", "Hello"] {
            if let Some((story, id)) = paragraph(&session, text) {
                session
                    .insert_text(&story, &id, 0, "Edited ", None, None)
                    .unwrap();
            } else {
                assert!(shape_text(&session, text, Some(&format!("Edited {text}"))));
            }
        }

        let package = docx_parse::parse_docx_s9_wire(&bytes, docx_parse::S9ParseOptions::default())
            .unwrap()
            .document
            .package;
        let mut document = serde_json::to_value(package.document).unwrap();
        for text in ["Top", "Hello"] {
            let edited = format!("Edited {text}");
            assert!(paragraph(&session, &edited).is_some() || shape_text(&session, &edited, None));
            text_node(&mut document["content"], text).unwrap()["text"] = json!(edited);
        }
        let sections = document["sections"].as_array().map(|sections| {
            sections
                .iter()
                .map(|section| {
                    let start = section["contentStart"].as_u64().unwrap() as usize;
                    let end = section["contentEnd"].as_u64().unwrap() as usize;
                    json!({
                        "id": section["id"],
                        "properties": section["properties"],
                        "content": &document["content"].as_array().unwrap()[start..end],
                    })
                })
                .collect::<Vec<_>>()
        });
        document["sections"] = json!(sections);

        let plan: Value = serde_json::from_str(&session.paragraph_save_plan().unwrap()).unwrap();
        let mut splices = plan["splicedParts"].as_array().unwrap().clone();
        for part in &mut splices {
            part.as_object_mut().unwrap().remove("sectionOnly");
            part["paragraphs"] = json!(
                part["paragraphs"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .map(|entry| &entry[0])
                    .collect::<Vec<_>>()
            );
        }
        let request = json!({
            "determinism": {"seed": "0".repeat(64), "now": "2026-01-01T00:00:00.000Z"},
            "document": document,
            "relationshipEntries": package.relationship_entries,
            "options": {"updateModifiedDate": false},
            "paragraphIds": {
                "assignments": plan["assignments"],
                "patchedParts": plan["patchedParts"],
                "splicedParts": splices,
            },
        });
        let request = serde_json::from_value(request).unwrap();
        let saved = docx_parse::write_docx_s13(request, &bytes).unwrap();
        let reopened = self::session();
        reopened.open_docx(&saved, true, None, None).unwrap();
        for text in ["Edited Top", "Edited Hello"] {
            assert!(
                paragraph(&reopened, text).is_some() || shape_text(&reopened, text, None),
                "{shape} at {depth}: missing {text}",
            );
        }
    });
}

#[test]
fn fixed_depth_open_layout_edit_save_and_reopen() {
    for shape in source::SHAPES {
        for depth in source::depths() {
            open_edit_save(shape, depth);
        }
    }
}

#[test]
fn a_drawing_group_around_nested_tables_is_laid_out() {
    for depth in [1, 22, 31] {
        let session = session();
        let bytes = source::package("group", depth);
        session.open_docx(&bytes, true, None, None).unwrap();
        let layout = session.layout_document_with_regions_json(REQUEST).unwrap();
        assert!(layout.contains("Hello"), "{depth}");
    }
}

#[test]
fn refusal_keeps_the_session_usable() {
    for shape in source::SHAPES {
        let session = session();
        let error = session
            .open_docx(
                &source::package(shape, MAX_NESTING_DEPTH + 1),
                true,
                None,
                None,
            )
            .unwrap_err();
        assert_eq!(error.kind, EngineErrorKind::Message);
        assert_eq!(
            error.message,
            "resource limit nestingDepth exceeded in word/document.xml",
        );
        session
            .open_docx(&source::package(shape, 1), true, None, None)
            .unwrap();
        assert!(paragraph(&session, "Hello").is_some() || shape_text(&session, "Hello", None));
    }
}

#[test]
fn font_preflight_accepts_a_level_past_the_bound() {
    for shape in source::SHAPES {
        assert!(
            ooxml_font_preflight::docx_font_preflight(&source::package(
                shape,
                MAX_NESTING_DEPTH + 1
            ))
            .is_ok()
        );
    }
}

#[test]
fn caller_layout_request_keeps_serde_recursion_limit() {
    let session = session();
    session
        .open_docx(&source::package("tbl", 1), true, None, None)
        .unwrap();
    let input = format!(
        r#"{{"bodyStory":"body","renderEnv":{{"extra":{}null{}}}}}"#,
        "[".repeat(200),
        "]".repeat(200),
    );
    let expected = serde_json::from_str::<Value>(&input)
        .unwrap_err()
        .to_string();
    assert!(expected.starts_with("recursion limit exceeded"));
    let error = session
        .layout_document_with_regions_json(&input)
        .unwrap_err();
    assert_eq!(error.message, format!("parse: {expected}"));
}

#[test]
fn session_models_save_through_s13_json_at_depth_64() {
    for shape in ["sdt", "txbx"] {
        let bytes = source::package(shape, 64);
        let session = session();
        session.open_docx(&bytes, true, None, None).unwrap();
        docx_parse::nesting::with_nesting_stack(64, || {
            let package =
                docx_parse::parse_docx_s9_wire(&bytes, docx_parse::S9ParseOptions::default())
                    .unwrap()
                    .document
                    .package;
            let mut document = serde_json::to_value(package.document).unwrap();
            document.as_object_mut().unwrap().remove("sections");

            if let Some((story, id)) = paragraph(&session, "Hello") {
                session
                    .insert_text(&story, &id, 0, "Edited ", None, None)
                    .unwrap();
                let paragraphs: Vec<Value> =
                    serde_json::from_str(&session.paragraphs(&story).unwrap()).unwrap();
                let edited = paragraphs
                    .iter()
                    .find(|entry| entry["paraId"] == id)
                    .unwrap();
                text_node(&mut document["content"], "Hello").unwrap()["text"] =
                    edited["text"].clone();
            } else {
                assert!(shape_text(&session, "Hello", Some("Edited Hello")));
                let segments: Vec<Value> =
                    serde_json::from_str(&session.story_segments("body").unwrap()).unwrap();
                let edited = segments
                    .iter()
                    .find_map(|entry| entry["payload"]["shapeJson"].as_str())
                    .unwrap();
                let run_content = &mut document["content"][1]["content"][0]["content"][0];
                assert_eq!(run_content["type"], "shape");
                run_content["shape"] = reparse_output(edited);
            }

            let request = json!({
                "determinism": {"seed": "0".repeat(64), "now": "2026-01-01T00:00:00.000Z"},
                "document": document,
                "relationshipEntries": package.relationship_entries,
                "options": {"updateModifiedDate": false},
            });
            let saved = docx_parse::write_docx_s13_json(&request.to_string(), &bytes)
                .unwrap_or_else(|error| panic!("{shape}: {error}"));
            let reopened = self::session();
            reopened.open_docx(&saved, true, None, None).unwrap();
            assert!(
                paragraph(&reopened, "Edited Hello").is_some()
                    || shape_text(&reopened, "Edited Hello", None),
                "{shape}: missing the edited innermost text",
            );
        });
    }

    let bytes = source::package("tbl", 1);
    let request = format!(
        concat!(
            r#"{{"determinism":{{"seed":"{}","now":"2026-01-01T00:00:00.000Z"}},"#,
            r#""document":{{"content":[{{"type":"paragraph","formatting":{{}},"#,
            r#""content":[],"extra":{}null{}}}]}}}}"#,
        ),
        "0".repeat(64),
        "[".repeat(200),
        "]".repeat(200),
    );

    let expected = serde_json::from_str::<S13SaveRequest>(&request)
        .unwrap_err()
        .to_string();
    assert!(expected.starts_with("recursion limit exceeded"));
    assert_eq!(
        docx_parse::write_docx_s13_json(&request, &bytes).unwrap_err(),
        expected,
    );
}

fn with_unreferenced_header(source: &[u8], header: Vec<u8>) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(source).unwrap();
    let relationships = concat!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rIdHeader" Target="header1.xml" "#,
        r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"/>"#,
        "</Relationships>",
    );
    parts.push((
        "word/_rels/document.xml.rels".to_owned(),
        relationships.as_bytes().to_vec(),
    ));
    parts.push(("word/header1.xml".to_owned(), header));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn opens_a_related_header_without_a_section_reference() {
    let source = source::package("tbl", 0);
    let header = concat!(
        r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
        "<w:p><w:r><w:t>Unreferenced header</w:t></w:r></w:p></w:hdr>",
    );
    let package = with_unreferenced_header(&source, header.as_bytes().to_vec());
    let session = session();
    session.open_docx(&package, true, None, None).unwrap();

    let story = "hf:rIdHeader";
    assert!(session.story_ids().iter().any(|id| id == story));
    let paragraphs: Vec<Value> = serde_json::from_str(&session.paragraphs(story).unwrap()).unwrap();
    assert!(
        paragraphs
            .iter()
            .any(|paragraph| paragraph["text"] == "Unreferenced header")
    );
}

#[test]
fn font_preflight_skips_an_unreferenced_oversized_header() {
    use ooxml_font_preflight::docx_font_preflight;

    let source = source::package("tbl", 1);
    let header_xml =
        r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#;
    let mut header = header_xml.as_bytes().to_vec();
    header.resize(32 * 1024 * 1024, b' ');
    header.extend_from_slice(b"</w:hdr>");
    let package = with_unreferenced_header(&source, header);
    assert_eq!(
        docx_font_preflight(&package).unwrap(),
        docx_font_preflight(&source).unwrap(),
    );
}
