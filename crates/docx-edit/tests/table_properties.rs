//! Changing the indent, cell spacing, title and description of a table.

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
fn an_invalid_indent_cell_spacing_or_title_is_refused() {
    let doc = open(r#"<w:tblInd w:w="300" w:type="dxa"/>"#);
    let before = laid_out(&doc);
    for (key, value) in [
        ("indent", json!(1.5)),
        ("indent", json!(31681)),
        ("indent", json!(-31681)),
        ("indent", json!("300")),
        ("cellSpacing", json!(-1)),
        ("cellSpacing", json!(0.5)),
        ("cellSpacing", json!(15841)),
        ("caption", json!(1)),
        ("description", json!(true)),
    ] {
        assert!(patch(&doc, key, value.clone()).is_err(), "{key} {value}");
    }
    assert_eq!(laid_out(&doc), before);
}

const LINES: &str = concat!(
    r#"<w:tblBorders><w:top w:val="single" w:sz="8" w:color="0070C0"/>"#,
    r#"<w:left w:val="single" w:sz="8" w:color="0070C0"/>"#,
    r#"<w:bottom w:val="single" w:sz="8" w:color="0070C0"/>"#,
    r#"<w:right w:val="single" w:sz="8" w:color="0070C0"/>"#,
    r#"<w:insideH w:val="single" w:sz="4" w:color="C00000"/>"#,
    r#"<w:insideV w:val="single" w:sz="4" w:color="00B050"/></w:tblBorders>"#,
);

fn spacing(twips: u32) -> String {
    format!(r#"<w:tblCellSpacing w:w="{twips}" w:type="dxa"/>"#)
}

/// Two rows of two cells. `rows` goes into the properties of every row, `first` into those of the
/// first cell, `styles` into the style sheet.
fn grid(table: &str, rows: &str, first: &str, styles: &str) -> EditingDoc {
    let cell = |id: u32, own: &str| {
        format!(
            concat!(
                r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{}</w:tcPr>"#,
                r#"<w:p w14:paraId="2000000{}"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>"#,
            ),
            own, id
        )
    };
    let row = |cells: String| format!("<w:tr><w:trPr>{rows}</w:trPr>{cells}</w:tr>");
    let body = format!(
        concat!(
            r#"<w:tbl><w:tblPr>{}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>"#,
            r#"<w:gridCol w:w="2000"/></w:tblGrid>{}{}</w:tbl><w:p w14:paraId="10000001"/>"#,
        ),
        table,
        row(cell(1, first) + &cell(2, "")),
        row(cell(3, "") + &cell(4, "")),
    );
    let mut parts = ooxml_opc::unzip_parts(&fixture::with_body(&body)).unwrap();
    for (name, bytes) in &mut parts {
        if name == "word/styles.xml" {
            let old = String::from_utf8(bytes.clone()).unwrap();
            *bytes = old
                .replace("</w:styles>", &format!("{styles}</w:styles>"))
                .into_bytes();
        }
    }
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    doc
}

/// The colors of the top, right, bottom and left border.
fn colors(borders: &Value) -> [&str; 4] {
    ["top", "right", "bottom", "left"].map(|side| borders[side]["color"].as_str().unwrap_or(""))
}

const OUTER: &str = "#0070C0";
const ACROSS: &str = "#C00000";
const DOWN: &str = "#00B050";

#[test]
fn with_cell_spacing_the_outer_borders_form_an_outline_and_the_inner_ones_go_around_every_cell() {
    let changed = grid(LINES, "", "", "");
    let before = laid_out(&changed);
    assert_eq!(colors(&before["rows"][0]["cells"][0]["borders"])[0], OUTER);
    assert_eq!(before["borders"], Value::Null);
    patch(&changed, "cellSpacing", json!(60)).unwrap();
    let opened = grid(&(spacing(60) + LINES), "", "", "");
    for doc in [&changed, &opened] {
        let table = laid_out(doc);
        assert_eq!(colors(&table["borders"]), [OUTER; 4]);
        for row in 0..2 {
            for cell in 0..2 {
                let cell = &table["rows"][row]["cells"][cell];
                assert_eq!(colors(&cell["borders"]), [ACROSS, DOWN, ACROSS, DOWN]);
            }
        }
        // 60 twips are 4 pixels, twice that beside the edge of the table.
        assert_eq!(
            table["rows"][0]["cells"][0]["spacing"],
            json!({"top": 8.0, "right": 4.0, "bottom": 4.0, "left": 8.0})
        );
    }
    patch(&changed, "cellSpacing", Value::Null).unwrap();
    assert_eq!(laid_out(&changed), before);
}

#[test]
fn a_cell_keeps_its_own_border_on_the_edge_of_a_spaced_table() {
    let own = r#"<w:tcBorders><w:top w:val="single" w:sz="8" w:color="0070C0"/></w:tcBorders>"#;
    let table = laid_out(&grid(&(spacing(60) + LINES), "", own, ""));
    let borders = &table["rows"][0]["cells"][0]["borders"];
    assert_eq!(colors(borders), [OUTER, DOWN, ACROSS, DOWN]);
}

#[test]
fn the_cell_spacing_of_a_row_counts_until_the_table_gets_a_new_one() {
    let doc = grid(&spacing(60), &spacing(30), "", "");
    let top = || laid_out(&doc)["rows"][1]["cells"][1]["spacing"]["top"].clone();
    assert_eq!(top(), json!(2.0));
    patch(&doc, "cellSpacing", json!(120)).unwrap();
    assert_eq!(top(), json!(8.0));
}

#[test]
fn the_cell_spacing_of_a_style_counts_until_the_table_has_its_own() {
    let style = format!(
        r#"<w:style w:type="table" w:styleId="Web"><w:name w:val="Web"/><w:tblPr>{}{LINES}</w:tblPr></w:style>"#,
        spacing(30)
    );
    let doc = grid(r#"<w:tblStyle w:val="Web"/>"#, "", "", &style);
    let locator = TableLocator::new("body", 0);
    assert_eq!(doc.style_cell_spacing(&locator).unwrap(), 30.0);
    let styled = laid_out(&doc);
    assert_eq!(styled["rows"][0]["cells"][0]["spacing"]["left"], json!(4.0));
    assert_eq!(colors(&styled["borders"]), [OUTER; 4]);
    patch(&doc, "cellSpacing", json!(0)).unwrap();
    assert_eq!(
        laid_out(&doc)["rows"][0]["cells"][0]["spacing"],
        Value::Null
    );
    patch(&doc, "cellSpacing", Value::Null).unwrap();
    assert_eq!(laid_out(&doc), styled);
}
