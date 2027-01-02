//! Changing the indent, position, title and description of a table.

#[allow(dead_code)]
#[path = "support/page_fixture.rs"]
mod fixture;

use std::collections::HashMap;

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{EditCtx, EditingDoc, OpError, Position, TableLocator, seed_from_docx};
use docx_layout::types::LayoutBlock;
use serde_json::{Value, json};
use yrs::Any;

fn open(properties: &str) -> EditingDoc {
    let doc = EditingDoc::new(1);
    let body = format!(
        concat!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>{}</w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>"#,
            r#"<w:p w14:paraId="20000001"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
            r#"<w:p w14:paraId="10000001"/>"#,
        ),
        properties
    );
    seed_from_docx(&doc, &fixture::with_body(&body)).unwrap();
    doc
}

fn patch(doc: &EditingDoc, key: &str, value: Value) -> Result<(), OpError> {
    doc.set_table_properties(
        &EditCtx::local("Ada", "2026-07-14T10:00:00Z"),
        &TableLocator::new("body", 0),
        &HashMap::from([(
            key.to_owned(),
            serde_json::from_value::<Any>(value).unwrap(),
        )]),
    )
    .map(|_| ())
}

fn laid_out(doc: &EditingDoc) -> Value {
    let blocks = yrs_doc_to_layout_blocks(doc, "body", &RenderEnv::default()).unwrap();
    let table = blocks
        .iter()
        .find(|block| matches!(block, LayoutBlock::Table(_)))
        .unwrap();
    serde_json::to_value(table).unwrap()
}

fn property(doc: &EditingDoc, key: &str) -> [Value; 2] {
    let payload = doc.table_payload(&TableLocator::new("body", 0)).unwrap();
    let table = serde_json::to_value(&payload["tblPr"]).unwrap();
    [
        table[key].clone(),
        table["_originalFormatting"][key].clone(),
    ]
}

#[test]
fn an_indent_of_either_sign_replaces_the_one_the_table_was_opened_with() {
    let indented = |twips: i32| open(&format!(r#"<w:tblInd w:w="{twips}" w:type="dxa"/>"#));
    for doc in [open(""), indented(300)] {
        for twips in [-567, 1134] {
            patch(&doc, "indent", json!(twips)).unwrap();
            assert_eq!(laid_out(&doc), laid_out(&indented(twips)));
        }
        patch(&doc, "indent", Value::Null).unwrap();
        assert_eq!(laid_out(&doc), laid_out(&open("")));
    }
}

#[test]
fn a_title_and_description_replace_the_old_ones_and_empty_ones_are_removed() {
    let described = r#"<w:tblCaption w:val="Old"/><w:tblDescription w:val="Old"/>"#;
    for doc in [open(""), open(described)] {
        for key in ["caption", "description"] {
            patch(&doc, key, json!("Orders\u{1} by month")).unwrap();
            assert_eq!(property(&doc, key), [Value::Null, json!("Orders by month")]);
            patch(&doc, key, json!("")).unwrap();
            assert_eq!(property(&doc, key), [Value::Null, Value::Null]);
        }
    }
}

#[test]
fn an_inserted_table_gains_no_original_formatting() {
    let doc = open("");
    let ctx = EditCtx::local("Ada", "2026-07-14T10:00:00Z");
    doc.insert_table(&ctx, Position::new("body", 0), 1, 1)
        .unwrap();
    patch(&doc, "caption", json!("Orders")).unwrap();
    assert_eq!(property(&doc, "caption"), [json!("Orders"), Value::Null]);
}

#[test]
fn an_invalid_indent_position_or_title_is_refused() {
    let doc = open(r#"<w:tblInd w:w="300" w:type="dxa"/>"#);
    let before = laid_out(&doc);
    for (key, value) in [
        ("indent", json!(1.5)),
        ("indent", json!(31681)),
        ("indent", json!(-31681)),
        ("indent", json!("300")),
        ("floating", json!({})),
        ("floating", json!({"tblpX": 0.5})),
        ("floating", json!({"tblpY": -31681})),
        ("floating", json!({"leftFromText": -1})),
        ("floating", json!({"horzAnchor": "column"})),
        ("caption", json!(1)),
        ("description", json!(true)),
    ] {
        assert!(patch(&doc, key, value.clone()).is_err(), "{key} {value}");
    }
    assert_eq!(laid_out(&doc), before);
}

#[test]
fn text_wrapping_replaces_the_position_the_table_was_opened_with_and_can_be_removed() {
    let around = concat!(
        r#"<w:tblpPr w:leftFromText="141" w:rightFromText="0" w:vertAnchor="page" "#,
        r#"w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="-300"/>"#
    );
    let old = r#"<w:tblpPr w:horzAnchor="page" w:tblpX="99" w:topFromText="20"/>"#;
    for doc in [open(""), open(old)] {
        let floating = json!({
            "horzAnchor": "margin", "vertAnchor": "page", "tblpXSpec": "right", "tblpY": -300,
            "leftFromText": 141, "rightFromText": 0,
        });
        patch(&doc, "floating", floating).unwrap();
        assert_ne!(laid_out(&doc), laid_out(&open("")));
        assert_eq!(laid_out(&doc), laid_out(&open(around)));
        patch(&doc, "floating", Value::Null).unwrap();
        assert_eq!(laid_out(&doc), laid_out(&open("")));
    }
}

/// `tblpPr` with `attributes` as the layout gets it.
fn position(attributes: &str) -> Value {
    laid_out(&open(&format!("<w:tblpPr {attributes}/>")))["floating"].clone()
}

#[test]
fn a_position_is_read_as_word_reads_it() {
    assert_eq!(
        position(r#"w:tblpX="150" w:tblpY="300""#),
        json!({"horzAnchor": "text", "vertAnchor": "margin", "tblpX": 10.0, "tblpY": 20.0})
    );
    assert_eq!(
        position(
            r#"w:horzAnchor="page" w:vertAnchor="page" w:tblpX="0" w:tblpXSpec="center" w:tblpY="0" w:tblpYSpec="bottom""#
        ),
        json!({
            "horzAnchor": "page", "vertAnchor": "page", "tblpXSpec": "center", "tblpYSpec": "bottom",
        })
    );
    let in_line = r#"w:horzAnchor="text" w:tblpX="0" w:tblpY="0""#;
    for anchor in ["", r#"w:vertAnchor="margin""#, r#"w:vertAnchor="page""#] {
        assert_eq!(position(&format!("{in_line} {anchor}")), Value::Null);
    }
    for floats in [
        r#"w:vertAnchor="text" w:horzAnchor="text" w:tblpX="0" w:tblpY="0""#,
        r#"w:vertAnchor="page" w:horzAnchor="page" w:tblpX="0" w:tblpY="0""#,
        r#"w:vertAnchor="page" w:horzAnchor="text" w:tblpX="0" w:tblpY="1""#,
    ] {
        assert_ne!(position(floats), Value::Null, "{floats}");
    }
}

#[test]
fn an_offset_of_zero_is_written_as_one_so_that_the_table_keeps_floating() {
    let doc = open("");
    let corner = json!({"horzAnchor": "text", "vertAnchor": "page", "tblpX": 0, "tblpY": 0});
    patch(&doc, "floating", corner).unwrap();
    let [floating, _] = property(&doc, "floating");
    assert_eq!([&floating["tblpX"], &floating["tblpY"]], [1.0, 1.0]);
    assert_ne!(laid_out(&doc)["floating"], Value::Null);
}
