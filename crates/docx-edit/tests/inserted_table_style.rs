use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{EditCtx, EngineSession, Position, seed_from_docx};
use docx_layout::types::{CellBorders, LayoutBlock};
use serde_json::{Value, json};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const ACCENT: &str = "4472C4";

fn table_borders(color: &str) -> String {
    let sides: String = ["top", "left", "bottom", "right", "insideH", "insideV"]
        .map(|side| format!(r#"<w:{side} w:val="single" w:sz="8" w:space="0" w:color="{color}"/>"#))
        .concat();
    format!("<w:tblPr><w:tblBorders>{sides}</w:tblBorders></w:tblPr>")
}

/// `GridAccent` sets its own borders; `HeaderGrid` inherits auto-colored borders from
/// `TableGrid` and shades and bolds its first row; `ThemeHeader` shades it with a tinted accent.
fn styles() -> String {
    format!(
        concat!(
            r#"<w:styles xmlns:w="{w}">"#,
            r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
            r#"<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>"#,
            r#"<w:style w:type="table" w:styleId="GridAccent"><w:name w:val="Grid Accent"/>{accent}</w:style>"#,
            r#"<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/>{auto}</w:style>"#,
            r#"<w:style w:type="table" w:styleId="HeaderGrid"><w:name w:val="Header Grid"/><w:basedOn w:val="TableGrid"/>"#,
            r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr></w:style>"#,
            r#"<w:style w:type="table" w:styleId="ThemeHeader"><w:name w:val="Theme Header"/><w:basedOn w:val="TableGrid"/>"#,
            r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3" w:themeFill="accent1" w:themeFillTint="33"/></w:tcPr></w:tblStylePr></w:style>"#,
            r#"</w:styles>"#
        ),
        w = W,
        accent = table_borders(ACCENT),
        auto = table_borders("auto"),
    )
}

fn theme() -> String {
    let colors: String = [
        ("dk1", "000000"),
        ("lt1", "FFFFFF"),
        ("dk2", "44546A"),
        ("lt2", "E7E6E6"),
        ("accent1", ACCENT),
        ("accent2", "ED7D31"),
        ("accent3", "A5A5A5"),
        ("accent4", "FFC000"),
        ("accent5", "5B9BD5"),
        ("accent6", "70AD47"),
        ("hlink", "0563C1"),
        ("folHlink", "954F72"),
    ]
    .map(|(slot, hex)| format!(r#"<a:{slot}><a:srgbClr val="{hex}"/></a:{slot}>"#))
    .concat();
    format!(
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office">{colors}</a:clrScheme></a:themeElements></a:theme>"#
    )
}

fn package(body: &str) -> Vec<u8> {
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{relationships}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="{relationships}/styles" Target="styles.xml"/><Relationship Id="theme" Type="{relationships}/theme" Target="theme/theme1.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#)),
        ("word/styles.xml", styles()),
        ("word/theme/theme1.xml", theme()),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(name, value)| (name.to_owned(), value.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

/// A cell's text, the grid columns it spans and the color of a double top border it sets itself.
type Cell = (&'static str, usize, Option<&'static str>);

const PLAIN: [[Cell; 2]; 2] = [
    [("Name", 1, None), ("Role", 1, None)],
    [("Ada", 1, None), ("Engineer", 1, None)],
];

fn rows(cells: &[[Cell; 2]]) -> Vec<Vec<Cell>> {
    cells.iter().map(|row| row.to_vec()).collect()
}

type Drawn = Vec<Vec<(Option<CellBorders>, Option<String>)>>;

/// Borders and shading of every cell of the body's first table.
fn cells(engine: &EngineSession, env: &RenderEnv) -> Drawn {
    let blocks = yrs_doc_to_layout_blocks(engine.doc(), "body", env).unwrap();
    let table = blocks
        .iter()
        .find_map(|block| match block {
            LayoutBlock::Table(table) => Some(table),
            _ => None,
        })
        .unwrap();
    table
        .rows
        .iter()
        .map(|row| {
            row.cells
                .iter()
                .map(|cell| (cell.borders.clone(), cell.background.clone()))
                .collect()
        })
        .collect()
}

/// The table as a document saved with it opens.
fn opened(style: &str, grid: &[u32], rows: &[Vec<Cell>]) -> EngineSession {
    let columns: String = grid
        .iter()
        .map(|width| format!(r#"<w:gridCol w:w="{width}"/>"#))
        .collect();
    let rows: String = rows
        .iter()
        .map(|row| {
            let cells: String = row
                .iter()
                .map(|(text, span, top)| {
                    let span = format!(r#"<w:gridSpan w:val="{span}"/>"#);
                    let top = top.map_or(String::new(), |color| {
                        format!(r#"<w:tcBorders><w:top w:val="double" w:sz="4" w:space="0" w:color="{color}"/></w:tcBorders>"#)
                    });
                    format!(r#"<w:tc><w:tcPr>{span}{top}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"#)
                })
                .collect();
            format!("<w:tr>{cells}</w:tr>")
        })
        .collect();
    let width: u32 = grid.iter().sum();
    let engine = EngineSession::new(31710);
    seed_from_docx(
        engine.doc(),
        &package(&format!(
            r#"<w:p/><w:tbl><w:tblPr><w:tblStyle w:val="{style}"/><w:tblW w:w="{width}" w:type="dxa"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>{columns}</w:tblGrid>{rows}</w:tbl><w:p/>"#
        )),
    )
    .unwrap();
    engine
}

/// The same table inserted into the open document by style, as `insert_table` in the agents package does.
fn inserted(style: &str, grid: &[u32], rows: &[Vec<Cell>]) -> EngineSession {
    let engine = EngineSession::new(31711);
    seed_from_docx(engine.doc(), &package("<w:p/>")).unwrap();
    let rows: Vec<Value> = rows
        .iter()
        .map(|row| {
            let cells: Vec<Value> = row
                .iter()
                .map(|(text, span, top)| {
                    let mut tc_pr = json!({"rowspan": 1, "colspan": span});
                    if let Some(color) = top {
                        tc_pr["borders"] =
                            json!({"top": {"style": "double", "size": 4, "color": {"rgb": color}}});
                    }
                    json!({"tcPr": tc_pr, "content": [
                        {"kind": "text", "text": text, "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]})
                })
                .collect();
            json!({"trPr": {}, "cells": cells})
        })
        .collect();
    engine
        .doc()
        .insert_table_fragment(
            &EditCtx::local("Owner", "2026-12-10T12:00:00Z"),
            Position::new("body", 0),
            &json!({
                "tblPr": {
                    "width": grid.iter().sum::<u32>(), "widthType": "dxa", "styleId": style,
                    "look": {"firstRow": true, "lastRow": false, "firstColumn": true, "lastColumn": false, "noHBand": false, "noVBand": true},
                },
                "grid": grid,
                "rows": rows,
            }),
        )
        .unwrap();
    engine
}

fn drawn(borders: &Option<CellBorders>) -> bool {
    borders.as_ref().is_some_and(|borders| {
        [&borders.top, &borders.right, &borders.bottom, &borders.left]
            .into_iter()
            .all(|side| {
                side.as_ref().is_some_and(|side| {
                    side.width.unwrap_or(0.0) > 0.0 && side.style.as_deref() != Some("none")
                })
            })
    })
}

fn same(style: &str, grid: &[u32], rows: &[Vec<Cell>], env: &RenderEnv) -> (Drawn, Drawn) {
    (
        cells(&inserted(style, grid, rows), env),
        cells(&opened(style, grid, rows), env),
    )
}

#[test]
fn a_table_inserted_with_a_bordered_style_draws_the_style_borders_as_when_reopened() {
    let env = RenderEnv::default();
    for style in ["GridAccent", "HeaderGrid"] {
        let (live, reopened) = same(style, &[4680, 4680], &rows(&PLAIN), &env);
        assert!(
            reopened.iter().flatten().all(|(borders, _)| drawn(borders)),
            "{style}: {reopened:?}"
        );
        assert_eq!(live, reopened, "{style}");
    }
}

#[test]
fn a_table_inserted_with_a_style_shades_its_first_row_as_when_reopened() {
    let (live, reopened) = same(
        "HeaderGrid",
        &[4680, 4680],
        &rows(&PLAIN),
        &RenderEnv::default(),
    );
    assert_eq!(reopened[0][0].1.as_deref(), Some("#4472C4"));
    assert_eq!(reopened[1][0].1, None);
    assert_eq!(live, reopened);
}

#[test]
fn a_table_inserted_with_a_theme_tinted_style_shades_it_with_the_theme_as_when_reopened() {
    let mut env = RenderEnv::default();
    env.theme_colors
        .insert("accent1".to_owned(), ACCENT.to_owned());
    let (live, reopened) = same("ThemeHeader", &[4680, 4680], &rows(&PLAIN), &env);
    assert_ne!(reopened[0][0].1.as_deref(), Some("#D9E2F3"));
    assert_eq!(live, reopened);
}

#[test]
fn a_cell_border_of_an_inserted_table_overrides_only_its_side_of_the_style() {
    let cells = [
        [("Name", 1, Some("FF0000")), ("Role", 1, None)],
        [("Ada", 1, None), ("Engineer", 1, None)],
    ];
    let (live, reopened) = same(
        "GridAccent",
        &[4680, 4680],
        &rows(&cells),
        &RenderEnv::default(),
    );
    let corner = reopened[0][0].0.as_ref().unwrap();
    assert_eq!(
        corner.top.as_ref().unwrap().color.as_deref(),
        Some("#FF0000")
    );
    assert_eq!(
        corner.left.as_ref().unwrap().color.as_deref(),
        Some("#4472C4")
    );
    assert_eq!(live, reopened);
}

#[test]
fn an_inserted_table_with_spanning_cells_takes_the_style_edges_of_its_grid() {
    let rows = vec![
        vec![("Heading", 2, None), ("Note", 1, None)],
        vec![("A", 1, None), ("B", 1, None), ("C", 1, None)],
    ];
    let (live, reopened) = same(
        "GridAccent",
        &[3120, 3120, 3120],
        &rows,
        &RenderEnv::default(),
    );
    assert!(reopened.iter().flatten().all(|(borders, _)| drawn(borders)));
    assert_eq!(live, reopened);
}

#[test]
fn an_inserted_table_with_fewer_grid_columns_than_cells_takes_the_style_edges_of_its_cells() {
    for grid in [&[4680][..], &[]] {
        let (live, reopened) = same("GridAccent", grid, &rows(&PLAIN), &RenderEnv::default());
        assert_eq!(live, reopened, "grid {grid:?}");
    }
}
