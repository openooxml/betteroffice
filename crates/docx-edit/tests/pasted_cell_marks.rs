//! Tables whose cells carry a tracked change, pasted into a document.

use docx_edit::{EditCtx, EngineSession, Position, seed_from_docx};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn package() -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/document.xml",
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>"#,
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, value)| (name.to_owned(), value.as_bytes().to_vec()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The text of the cell in column `at`.
fn letter(at: usize) -> char {
    ['R', 'S', 'T'][at]
}

/// The pages of a document with one pasted row, a cell for each of `marks`.
fn drawn(marks: &[Value]) -> Value {
    let bytes = package();
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let properties = docx_parse::parse_docx_s9_wire(&bytes, Default::default())
        .unwrap()
        .document
        .package
        .document
        .final_section_properties;
    let engine = EngineSession::new(75301);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let cells: Vec<Value> = marks
        .iter()
        .enumerate()
        .map(|(at, mark)| {
            json!({
                "tcPr": {"rowspan": 1, "colspan": 1, "cellMarker": mark},
                "content": [
                    {"kind": "text", "text": letter(at), "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ],
            })
        })
        .collect();
    engine
        .doc()
        .insert_table_fragment(
            &EditCtx::local("", ""),
            Position::new("body", 0),
            &json!({
                "tblPr": {"width": 2000 * marks.len(), "widthType": "dxa"},
                "grid": vec![2000; marks.len()],
                "rows": [{"trPr": {}, "cells": cells}],
            }),
        )
        .unwrap();
    let output = engine
        .layout_document_with_regions_json(
            &json!({
                "bodyStory": "body", "renderEnv": {},
                "regions": {"sections": [{"properties": properties}]},
                "measurement": {"fontChains": {"calibri|0|0": [font]}, "defaults": {"fontFamily": "Calibri", "fontSize": 11}},
            })
            .to_string(),
        )
        .unwrap();
    serde_json::from_str(&engine.build_display_list_json(&output).unwrap()).unwrap()
}

/// The column, kind and author of each cell mark, and whether it names a revision.
fn marked(value: &Value, found: &mut Vec<(u64, String, String, bool)>) {
    match value {
        Value::Object(map) => {
            if let Some(mark) = map.get("structuralRevision")
                && mark["scope"] == "cell"
            {
                let text = |key: &str| mark[key].as_str().unwrap().to_owned();
                let named = !text("revisionId").is_empty();
                let mark = (
                    mark["colIndex"].as_u64().unwrap(),
                    text("kind"),
                    text("author"),
                    named,
                );
                if !found.contains(&mark) {
                    found.push(mark);
                }
            }
            map.values().for_each(|value| marked(value, found));
        }
        Value::Array(items) => items.iter().for_each(|value| marked(value, found)),
        _ => {}
    }
}

fn check(marks: &[Value], expected: &[(u64, &str, &str, bool)]) {
    let pages = drawn(marks);
    let text = pages.to_string();
    for at in 0..marks.len() {
        let drawn = format!(r#""text":"{}""#, letter(at));
        assert!(text.contains(&drawn), "{drawn} {marks:?}");
    }
    let mut found = Vec::new();
    marked(&pages, &mut found);
    found.sort();
    let expected: Vec<_> = expected
        .iter()
        .map(|(at, kind, author, named)| (*at, (*kind).to_owned(), (*author).to_owned(), *named))
        .collect();
    assert_eq!(found, expected, "{marks:?}");
}

#[test]
fn a_pasted_table_with_tracked_cells_is_drawn_with_its_marks() {
    let info = json!({"revisionId": 7, "author": "Ann", "date": null});
    check(
        &[
            json!({"kind": "ins", "info": info}),
            json!({"kind": "merge", "info": info, "vMerge": "cont"}),
            Value::Null,
        ],
        &[(0, "ins", "Ann", true), (1, "merge", "Ann", true)],
    );
    check(
        &[json!({"kind": "del", "info": info})],
        &[(0, "del", "Ann", true)],
    );
}

#[test]
fn a_cell_mark_that_says_less_leaves_its_table_drawn() {
    check(
        &[
            json!({"kind": "other", "info": {"revisionId": 7, "author": "Ann"}}),
            json!({"kind": "ins", "info": {"revisionId": 7, "author": 3}, "vMerge": 1}),
            json!("ins"),
        ],
        &[(1, "ins", "", true)],
    );
}
