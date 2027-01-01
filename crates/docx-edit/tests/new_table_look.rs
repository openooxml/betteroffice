//! The cell margins, row heights and text places of a new table.

use std::collections::{BTreeMap, HashMap};

use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{
    CellLoc, EditCtx, EngineSession, FormatPolicy, ParaAttrDelta, ParaSelector, Patch, Position,
    ResolvedStyleProjection, TableLocator, TableRange, seed_from_docx,
};
use docx_layout::types::LayoutBlock;
use serde_json::{Value, json};
use yrs::Any;

const FONT: &[u8] = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
/// Ascent and descent of Carlito at 11 points.
const ASCENT: f64 = 13.965;
const LINE: f64 = 17.904;
/// A row of one such line between single 0.5 point borders.
const ROW: f64 = 18.904;
const BORDER: f64 = 0.667;
/// 108 twips.
const MARGIN: f64 = 7.2;

const NORMAL_TABLE: &str = concat!(
    r#"<w:style w:type="table" w:default="1" w:styleId="Standardowy"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>"#,
    r#"<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>"#,
);
const TABLE_GRID: &str = concat!(
    r#"<w:style w:type="table" w:styleId="Tabela-Siatka"><w:name w:val="Table Grid"/><w:basedOn w:val="Standardowy"/>"#,
    r#"<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>"#,
    r#"<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>"#,
    r#"<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr></w:style>"#,
);

fn ctx() -> EditCtx {
    EditCtx::local("Owner", "2026-12-25T12:00:00Z")
}

/// `body` with loose paragraph defaults, 140 twips after and 1.15 lines, and `styles`.
fn document(styles: &str, body: &str) -> Vec<u8> {
    let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{w}"><w:body>{body}</w:body></w:document>"#)),
        ("word/styles.xml", format!(concat!(
            r#"<w:styles xmlns:w="{w}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>"#,
            r#"<w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>"#,
            r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Loose"><w:name w:val="Loose"/><w:pPr><w:spacing w:after="400"/></w:pPr></w:style>{styles}</w:styles>"#), w = w, styles = styles)),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(name, value)| (name.to_owned(), value.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

/// `package` with a new table of two rows and three columns, aligned top, center and bottom.
fn new_table(package: &[u8]) -> (EngineSession, Vec<String>) {
    let engine = EngineSession::new(99001);
    seed_from_docx(engine.doc(), package).unwrap();
    let doc = engine.doc();
    let made = doc
        .insert_table(&ctx(), Position::new("body", 0), 2, 3)
        .unwrap();
    for story in &made.created_story_ids {
        doc.insert_text(&ctx(), Position::new(story, 0), "Xx", FormatPolicy::Inherit)
            .unwrap();
    }
    for (column, align) in (0..).zip(["top", "center", "bottom"]) {
        let cell = TableRange::cell(CellLoc::new("body", 0, 0, column));
        let align = HashMap::from([("verticalAlign".to_owned(), Any::from(align))]);
        doc.set_cell_text_format(&ctx(), &cell, &align).unwrap();
    }
    (engine, made.created_story_ids)
}

#[derive(Debug)]
struct Look {
    rows: Vec<f64>,
    /// From the left edge of each cell of the first row to its text.
    left: Vec<f64>,
    /// The room above and below the text line of each cell of the first row, the line at single
    /// spacing.
    gaps: Vec<[f64; 2]>,
}

#[track_caller]
fn assert_close(actual: &[f64], expected: &[f64]) {
    assert_eq!(actual.len(), expected.len(), "{actual:?}");
    for (at, (actual_at, expected_at)) in actual.iter().zip(expected).enumerate() {
        assert!(
            (actual_at - expected_at).abs() < 0.01,
            "{at}: {actual:?} instead of {expected:?}"
        );
    }
}

fn look(engine: &EngineSession) -> Look {
    let font = docx_layout::register_measure_font(FONT).unwrap();
    let output = engine
        .layout_document_with_regions_json(
            &json!({
                "bodyStory": "body", "options": {}, "renderEnv": {},
                "measurement": {
                    "fontChains": {"calibri|0|0": [font], "calibri|1|0": [font]},
                    "defaults": {"fontFamily": "Calibri", "fontSize": 11}
                }
            })
            .to_string(),
        )
        .unwrap();
    let display: Value =
        serde_json::from_str(&engine.build_display_list_json(&output).unwrap()).unwrap();
    let output: Value = serde_json::from_str(&output).unwrap();
    let rows: Vec<f64> = output["measured"][0]["measure"]["rows"]
        .as_array()
        .unwrap()
        .iter()
        .map(|row| row["height"].as_f64().unwrap())
        .collect();
    let table = &output["layout"]["pages"][0]["fragments"][0];
    let [x, y] = ["x", "y"].map(|key| table[key].as_f64().unwrap());
    let text: Vec<[f64; 2]> = display["pages"][0]["primitives"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|primitive| {
            primitive["text"]
                .as_str()
                .is_some_and(|text| text.starts_with("X"))
        })
        .take(3)
        .map(|primitive| match &primitive["glyphs"][0] {
            Value::Null => {
                [&primitive["x"], &primitive["baselineY"]].map(|at| at.as_f64().unwrap())
            }
            glyph => [&glyph["x"], &glyph["y"]].map(|at| at.as_f64().unwrap()),
        })
        .collect();
    let width = 624.0 / 3.0;
    let left = (0..)
        .zip(&text)
        .map(|(column, at)| at[0] - x - width * f64::from(column));
    let gaps = text.iter().map(|at| {
        let top = at[1] - ASCENT - y;
        [top, rows[0] - top - LINE]
    });
    Look {
        left: left.collect(),
        gaps: gaps.collect(),
        rows,
    }
}

/// Gives every paragraph of the table `twips` after it.
fn space_after(engine: &EngineSession, cells: &[String], twips: f64) {
    for row in 0..2 {
        for column in 0..3 {
            let story = cells[row * 3 + column].clone();
            let paragraph = engine.doc().paragraphs(&story).unwrap()[0].para_id.clone();
            let delta = ParaAttrDelta {
                space_after: Patch::Set(twips),
                ..Default::default()
            };
            engine
                .doc()
                .set_paragraph_attrs(&ctx(), &ParaSelector::One(paragraph), &delta)
                .unwrap();
        }
    }
}

fn payload(engine: &EngineSession) -> Value {
    let payload = engine
        .doc()
        .table_payload(&TableLocator::new("body", 0))
        .unwrap();
    serde_json::to_value(payload).unwrap()
}

#[test]
fn a_new_table_takes_the_table_grid_of_the_document_under_any_id() {
    let package = document(&format!("{NORMAL_TABLE}{TABLE_GRID}"), "<w:p/>");
    let (engine, _) = new_table(&package);
    let table = payload(&engine);
    assert_eq!(table["tblPr"]["styleId"], "Tabela-Siatka");
    let look = look(&engine);
    assert_close(&look.rows, &[ROW, ROW]);
    assert_close(&look.left, &[MARGIN + BORDER, MARGIN, MARGIN]);
}

#[test]
fn a_new_table_takes_the_table_grid_that_word_writes() {
    let border =
        |side| format!(r#"<w:{side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>"#);
    let styles = format!(
        concat!(
            r#"<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>"#,
            r#"<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>"#,
            r#"<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:rsid w:val="00A12B34"/>"#,
            r#"<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>{}</w:tblBorders></w:tblPr></w:style>"#
        ),
        ["top", "left", "bottom", "right", "insideH", "insideV"]
            .map(border)
            .concat()
    );
    let (engine, _) = new_table(&document(&styles, "<w:p/>"));
    assert_eq!(payload(&engine)["tblPr"]["styleId"], "TableGrid");
    assert_close(&look(&engine).rows, &[ROW, ROW]);
}

fn colored_grid(color: &str) -> String {
    TABLE_GRID.replace(r#"w:sz="4""#, &format!(r#"w:sz="4" w:color="{color}""#))
}

/// A style that also formats text, cells or single rows, sets more than spacing for paragraphs or
/// margins for the table, or does not draw one plain line on all six sides, itself or through a
/// parent.
#[test]
fn a_new_table_leaves_out_a_table_grid_that_is_not_plain() {
    let (without, _) = new_table(&document(NORMAL_TABLE, "<w:p/>"));
    let plain = look(&without);
    let with = |xml: &str| TABLE_GRID.replace("</w:style>", &format!("{xml}</w:style>"));
    let font = r#"<w:rPr><w:b/><w:sz w:val="20"/></w:rPr>"#;
    let parent = format!(
        r#"<w:style w:type="table" w:styleId="Bold"><w:name w:val="Bold"/><w:basedOn w:val="Standardowy"/>{font}</w:style>{}"#,
        TABLE_GRID.replace(r#"basedOn w:val="Standardowy""#, r#"basedOn w:val="Bold""#)
    );
    let table = |xml: &str| TABLE_GRID.replace("<w:tblPr>", &format!("<w:tblPr>{xml}"));
    let over = |parent: &str, own: &str| {
        let parent = colored_grid(parent)
            .replace("Tabela-Siatka", "Parent")
            .replace("Table Grid", "Parent");
        parent + &colored_grid(own).replace("Standardowy", "Parent")
    };
    for grid in [
        with(font),
        with(r#"<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:tcPr>"#),
        with(r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>"#),
        TABLE_GRID.replace("</w:pPr>", r#"<w:ind w:left="200"/></w:pPr>"#),
        TABLE_GRID.replace("</w:pPr>", r#"<w:autoSpaceDE w:val="0"/></w:pPr>"#),
        TABLE_GRID.replace(r#"<w:bottom w:val="single" w:sz="4"/>"#, ""),
        TABLE_GRID.replace(
            r#"<w:right w:val="single" w:sz="4"/>"#,
            r#"<w:right w:val="double" w:sz="4"/>"#,
        ),
        TABLE_GRID.replace(
            r#"w:sz="4""#,
            r#"w:sz="4" w:color="C00000" w:themeColor="accent2""#,
        ),
        TABLE_GRID.replace("single", "nil"),
        TABLE_GRID.replace(
            "</w:tblBorders>",
            r#"<w:tl2br w:val="single" w:sz="4"/></w:tblBorders>"#,
        ),
        table(r#"<w:tblInd w:w="720" w:type="dxa"/>"#),
        table(r#"<w:jc w:val="center"/>"#),
        table(r#"<w:tblCellSpacing w:w="40" w:type="dxa"/>"#),
        table(r#"<w:tblLayout w:type="fixed"/>"#),
        table("<w:bidiVisual/>"),
        table(r#"<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>"#),
        over("auto", "C00000"),
        over("C00000", "auto"),
        TABLE_GRID
            .replace("<w:left ", "<w:start ")
            .replace("<w:right ", "<w:end "),
        parent,
    ] {
        let (engine, _) = new_table(&document(&format!("{NORMAL_TABLE}{grid}"), "<w:p/>"));
        assert!(payload(&engine)["tblPr"]["styleId"].is_null(), "{grid}");
        assert_eq!(borders(&engine), borders(&without), "{grid}");
        let look = look(&engine);
        assert_close(&look.rows, &plain.rows);
        assert_close(&look.left, &plain.left);
    }
}

/// A table the agent tools insert has a look beside its style.
#[test]
fn a_dropped_line_of_a_table_with_a_look_is_not_stored() {
    let engine = EngineSession::new(99002);
    let package = document(&format!("{NORMAL_TABLE}{TABLE_GRID}"), "<w:p/>");
    seed_from_docx(engine.doc(), &package).unwrap();
    let cell = json!({"tcPr": {"rowspan": 1, "colspan": 1}, "content": [{"kind": "pilcrow"}]});
    let table = json!({
        "tblPr": {"styleId": "Tabela-Siatka", "look": {"firstRow": true}},
        "grid": [4680],
        "rows": [{"trPr": {}, "cells": [cell]}]
    });
    engine
        .doc()
        .insert_table_fragment(&ctx(), Position::new("body", 0), &table)
        .unwrap();
    let range = TableRange::cell(CellLoc::new("body", 0, 0, 0));
    let dropped = HashMap::from([("top".to_owned(), Any::Null)]);
    engine
        .doc()
        .set_cell_borders(&ctx(), &range, &dropped)
        .unwrap();
    assert!(payload(&engine)["rows"][0]["cells"][0]["tcPr"]["borders"]["top"].is_null());
}

/// A program can insert a table with a style that the document does not have.
#[test]
fn an_inserted_table_with_an_unknown_style_gets_no_line_of_its_own() {
    let engine = EngineSession::new(99002);
    seed_from_docx(engine.doc(), &document(NORMAL_TABLE, "<w:p/>")).unwrap();
    let red = json!({"style": "single", "size": 4, "color": {"rgb": "C00000"}});
    let cell = json!({
        "tcPr": {"rowspan": 1, "colspan": 1, "borders": {"top": red}},
        "content": [{"kind": "pilcrow"}]
    });
    let table = json!({
        "tblPr": {"styleId": "Unknown"},
        "grid": [4680],
        "rows": [{"trPr": {}, "cells": [cell]}]
    });
    engine
        .doc()
        .insert_table_fragment(&ctx(), Position::new("body", 0), &table)
        .unwrap();
    let red = Some("#C00000".to_owned());
    assert_eq!(borders(&engine), [[red, None, None, None]]);
}

#[test]
fn direct_and_style_spacing_win_in_a_new_table() {
    let package = document(&format!("{NORMAL_TABLE}{TABLE_GRID}"), "<w:p/>");
    let (engine, cells) = new_table(&package);
    space_after(&engine, &cells, 160.0);
    assert_close(
        &look(&engine).rows,
        &[ROW + 160.0 / 15.0, ROW + 160.0 / 15.0],
    );

    let (engine, cells) = new_table(&package);
    let paragraph = ParaSelector::One(
        engine.doc().paragraphs(&cells[0]).unwrap()[0]
            .para_id
            .clone(),
    );
    let loose = ResolvedStyleProjection {
        style_id: "Loose".to_owned(),
        known: true,
        paragraph_attrs: BTreeMap::from([("spaceAfter".to_owned(), Any::Number(400.0))]),
        ..Default::default()
    };
    engine
        .doc()
        .apply_paragraph_style(&ctx(), &paragraph, &loose)
        .unwrap();
    assert_close(&look(&engine).rows, &[ROW + 400.0 / 15.0, ROW]);
}

/// Space after the last paragraph is part of the content a cell aligns.
#[test]
fn a_cell_puts_its_text_at_the_top_middle_and_bottom_of_its_row() {
    let cases = [
        ("", 0, [ROW, 0.667, 0.333, 0.667, 0.333, 0.667, 0.333]),
        (
            "atLeast",
            0,
            [61.0, 0.667, 42.429, 21.548, 21.548, 42.43, 0.666],
        ),
        (
            "exact",
            0,
            [60.0, 0.667, 41.429, 21.048, 21.048, 41.43, 0.666],
        ),
        (
            "atLeast",
            160,
            [61.0, 0.667, 42.429, 16.215, 26.881, 31.763, 11.333],
        ),
        (
            "exact",
            160,
            [60.0, 0.667, 41.429, 15.715, 26.381, 30.763, 11.333],
        ),
    ];
    for (rule, after, expected) in cases {
        let height = if rule.is_empty() {
            String::new()
        } else {
            format!(r#"<w:trPr><w:trHeight w:val="900" w:hRule="{rule}"/></w:trPr>"#)
        };
        let cells = ["top", "center", "bottom"].map(|align| {
            format!(concat!(
                r#"<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/><w:vAlign w:val="{align}"/></w:tcPr><w:p><w:pPr>"#,
                r#"<w:spacing w:after="{after}" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>Xx</w:t></w:r></w:p></w:tc>"#
            ), align = align, after = after)
        });
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Tabela-Siatka"/><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>{1}</w:tblGrid>{0}{0}</w:tbl><w:p/>"#,
            format!("<w:tr>{height}{}</w:tr>", cells.concat()),
            r#"<w:gridCol w:w="3120"/>"#.repeat(3),
        );
        let engine = EngineSession::new(99002);
        let package = document(&format!("{NORMAL_TABLE}{TABLE_GRID}"), &body);
        seed_from_docx(engine.doc(), &package).unwrap();
        let look = look(&engine);
        assert_close(&look.rows[..1], &expected[..1]);
        assert_close(&look.gaps.concat(), &expected[1..]);
    }
}

#[test]
fn a_new_table_without_a_table_grid_in_the_document_has_borders_of_its_own() {
    let (engine, _) = new_table(&document(NORMAL_TABLE, "<w:p/>"));
    let table = payload(&engine);
    assert_eq!(table["tblPr"]["styleId"], Value::Null);
    for cell in table["rows"][0]["cells"].as_array().unwrap() {
        assert_eq!(cell["tcPr"]["borders"]["top"]["style"], "single");
    }
}

#[test]
fn an_automatic_line_of_the_table_grid_is_black_in_the_cells_of_a_new_table() {
    let [auto, red] = ["auto", "C00000"].map(colored_grid);
    let banded = TABLE_GRID.replace(
        "<w:tblPr>",
        r#"<w:tblPr><w:tblStyleRowBandSize w:val="1"/>"#,
    );
    for (grid, color) in [
        (TABLE_GRID, "000000"),
        (auto.as_str(), "000000"),
        (banded.as_str(), "000000"),
        (red.as_str(), "C00000"),
    ] {
        let (engine, _) = new_table(&document(&format!("{NORMAL_TABLE}{grid}"), "<w:p/>"));
        let table = payload(&engine);
        assert_eq!(table["tblPr"]["styleId"], "Tabela-Siatka");
        let edges = &table["rows"][0]["cells"][0]["tcPr"]["borders"];
        assert_eq!(edges["top"]["color"], json!({ "rgb": color }));
    }
}

/// The color of the top, right, bottom and left border of every cell of the first table, if drawn.
fn borders(engine: &EngineSession) -> Vec<[Option<String>; 4]> {
    let blocks = yrs_doc_to_layout_blocks(engine.doc(), "body", &RenderEnv::default()).unwrap();
    let table = blocks
        .iter()
        .find_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .unwrap();
    let cells = table.rows.iter().flat_map(|row| &row.cells);
    cells
        .map(|cell| {
            let sides = cell.borders.as_ref();
            [
                sides.and_then(|sides| sides.top.as_ref()),
                sides.and_then(|sides| sides.right.as_ref()),
                sides.and_then(|sides| sides.bottom.as_ref()),
                sides.and_then(|sides| sides.left.as_ref()),
            ]
            .map(|side| {
                side.filter(|side| side.width.is_some_and(|width| width > 0.0))
                    .and_then(|side| side.color.clone())
            })
        })
        .collect()
}

/// New tables with a black and a red Table Grid, and the borders these draw.
fn grids() -> [(EngineSession, Vec<[Option<String>; 4]>); 2] {
    let red = TABLE_GRID.replace(r#"w:sz="4""#, r#"w:sz="4" w:color="C00000""#);
    [(TABLE_GRID, "#000000"), (red.as_str(), "#C00000")].map(|(grid, color)| {
        let (engine, _) = new_table(&document(&format!("{NORMAL_TABLE}{grid}"), "<w:p/>"));
        let drawn = vec![[(); 4].map(|_| Some(color.to_owned())); 6];
        assert_eq!(borders(&engine), drawn);
        (engine, drawn)
    })
}

#[test]
fn a_peer_without_the_file_draws_the_borders_of_a_new_table() {
    for (engine, drawn) in grids() {
        let peer = EngineSession::new(99003);
        let state = engine.doc().encode_state_as_update_v1();
        peer.doc().apply_update_v1(&state).unwrap();
        assert_eq!(borders(&peer), drawn);
    }
}

#[test]
fn a_copy_of_a_new_table_keeps_its_borders_in_a_document_without_the_style() {
    for (engine, drawn) in grids() {
        let mut copied = payload(&engine);
        for row in copied["rows"].as_array_mut().unwrap() {
            for cell in row["cells"].as_array_mut().unwrap() {
                let end = json!({ "kind": "pilcrow", "properties": {}, "attributes": {} });
                *cell = json!({ "tcPr": cell["tcPr"], "content": [end] });
            }
        }
        let target = EngineSession::new(99004);
        seed_from_docx(target.doc(), &document(NORMAL_TABLE, "<w:p/>")).unwrap();
        target
            .doc()
            .insert_table_fragment(&ctx(), Position::new("body", 0), &copied)
            .unwrap();
        assert_eq!(borders(&target), drawn);
    }
}

#[test]
fn the_name_table_grid_counts_in_any_case_and_with_aliases() {
    for (name, found) in [
        ("table grid", true),
        ("Table Grid,Grid", true),
        ("Table Grid Light", false),
        ("Grid,Table Grid", false),
    ] {
        let grid = TABLE_GRID.replace("Table Grid", name);
        let (engine, _) = new_table(&document(&format!("{NORMAL_TABLE}{grid}"), "<w:p/>"));
        let style = &payload(&engine)["tblPr"]["styleId"];
        assert_eq!(style == "Tabela-Siatka", found, "{name}");
    }
}

/// A Table Grid with outer borders in red and inner ones in blue is not taken, so no cell that
/// leaves or comes to an edge has a line of the wrong color.
#[test]
fn a_new_table_draws_the_same_line_everywhere_after_edits_at_its_edges() {
    let colored = |side: &str| {
        let color = if side.starts_with("inside") {
            "0000C0"
        } else {
            "C00000"
        };
        format!(r#"<w:{side} w:val="single" w:sz="4" w:color="{color}"/>"#)
    };
    let mut grid = TABLE_GRID.to_owned();
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"] {
        let plain = format!(r#"<w:{side} w:val="single" w:sz="4"/>"#);
        grid = grid.replace(&plain, &colored(side));
    }
    let package = document(&format!("{NORMAL_TABLE}{grid}"), "<w:p/>");
    let cell = |row, column| CellLoc::new("body", 0, row, column);
    for edit in 0..6 {
        let (engine, _) = new_table(&package);
        let doc = engine.doc();
        let (rows, columns) = match edit {
            0 => doc
                .delete_row(&ctx(), &TableRange::cell(cell(0, 0)))
                .map(|_| (1, 3)),
            1 => doc.insert_row(&ctx(), &cell(0, 0), false).map(|_| (3, 3)),
            2 => doc.insert_row(&ctx(), &cell(1, 0), true).map(|_| (3, 3)),
            3 => doc
                .delete_column(&ctx(), &TableRange::cell(cell(0, 0)))
                .map(|_| (2, 2)),
            4 => doc
                .insert_column(&ctx(), &cell(0, 0), false)
                .map(|_| (2, 4)),
            _ => doc.insert_column(&ctx(), &cell(0, 2), true).map(|_| (2, 4)),
        }
        .unwrap();
        let expected = vec![[(); 4].map(|_| Some("#000000".to_owned())); rows * columns];
        assert_eq!(borders(&engine), expected, "edit {edit}");
    }
}
