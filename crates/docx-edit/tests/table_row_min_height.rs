//! Word breaks a table row across pages only inside content that overflows
//! it: a row its `w:trHeight` minimum sizes moves whole to the next page
//! when it does not fit, even where its lines would. Rows whose content is
//! taller than the minimum break at a line as before. Page placement was
//! exported from Word 16.113 (`word.json`).

use std::collections::HashMap;

use docx_edit::{CellLoc, EditCtx, EditingDoc, EngineSession, TableRange, seed_from_docx};
use serde_json::{Value, json};
use yrs::Any;

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const SERIF: &[u8] = include_bytes!("../../../packages/fonts/assets/LiberationSerif-Regular.ttf");

fn fixture_dir() -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/table-row-min-height")
}

fn request(bytes: &[u8], font_bytes: &[u8], family: &str) -> String {
    let font = docx_layout::register_measure_font(font_bytes).unwrap();
    let font_key = format!("{}|0|0", family.to_ascii_lowercase());
    let package = docx_parse::parse_docx_s9_wire(bytes, Default::default())
        .unwrap()
        .document
        .package;
    json!({
        "bodyStory": "body", "renderEnv": {},
        "regions": {"sections": [{"properties": package.document.final_section_properties}], "settings": package.settings},
        "measurement": {"fontChains": {(font_key): [font]}, "defaults": {"fontFamily": family, "fontSize": 12}}
    })
    .to_string()
}

#[test]
fn a_row_its_minimum_height_sizes_moves_whole_to_the_next_page() {
    let word: Value =
        serde_json::from_str(&std::fs::read_to_string(fixture_dir().join("word.json")).unwrap())
            .unwrap();
    for (name, expected) in word.as_object().unwrap() {
        let Some(expected) = expected["testLinesOnPageOne"].as_u64() else {
            continue;
        };
        let bytes = std::fs::read(fixture_dir().join(format!("{name}.docx"))).unwrap();
        let engine = EngineSession::new(76700);
        seed_from_docx(engine.doc(), &bytes).unwrap();
        let output: Value = serde_json::from_str(
            &engine
                .layout_document_with_regions_json(&request(&bytes, FONT, "Arial"))
                .unwrap(),
        )
        .unwrap();
        let first_page_table = output["layout"]["pages"][0]["fragments"]
            .as_array()
            .unwrap()
            .iter()
            .any(|fragment| fragment["kind"] == "table");
        assert_eq!(first_page_table, expected > 0, "{name}");
    }
}

const COLUMN: u32 = 4513;

fn margin_xml(element: &str, sides: &[(&str, u32)]) -> String {
    let sides: String = sides
        .iter()
        .map(|(side, value)| format!(r#"<w:{side} w:w="{value}" w:type="dxa"/>"#))
        .collect();
    format!("<w:{element}>{sides}</w:{element}>")
}

fn vertical_margins(twips: u32) -> String {
    margin_xml("tcMar", &[("top", twips), ("bottom", twips)])
}

fn lines(count: usize) -> String {
    let font = r#"<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>"#;
    let text = std::iter::repeat_n("<w:t>I</w:t>", count)
        .collect::<Vec<_>>()
        .join("<w:br/>");
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>{font}</w:pPr><w:r>{font}{text}</w:r></w:p>"#
    )
}

fn row_xml(width: u32, properties: &str, cells: &[(&str, &str)]) -> String {
    let cells: String = cells
        .iter()
        .map(|(properties, content)| {
            format!(
                r#"<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{properties}</w:tcPr>{content}</w:tc>"#
            )
        })
        .collect();
    format!("<w:tr><w:trPr>{properties}</w:trPr>{cells}</w:tr>")
}

fn table_xml(width: u32, columns: usize, properties: &str, rows: &str) -> String {
    let total = width as usize * columns;
    let grid = format!(r#"<w:gridCol w:w="{width}"/>"#).repeat(columns);
    format!(
        r#"<w:tbl><w:tblPr>{properties}<w:tblW w:w="{total}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>"#
    )
}

fn repeated_rows(width: u32, table_pr: &str, row_pr: &str, cells: &[(&str, &str)]) -> String {
    table_xml(
        width,
        cells.len(),
        table_pr,
        &row_xml(width, row_pr, cells).repeat(6),
    )
}

fn table_bytes(table: &str) -> Vec<u8> {
    let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let table_normal = margin_xml(
        "tblCellMar",
        &[("top", 0), ("left", 108), ("bottom", 0), ("right", 108)],
    );
    let padded = margin_xml("tblCellMar", &[("top", 150), ("bottom", 150)]);
    let styles = format!(
        r#"<w:styles xmlns:w="{ns}"><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr>{table_normal}</w:tblPr></w:style><w:style w:type="table" w:styleId="Padded"><w:name w:val="Padded"/><w:basedOn w:val="TableNormal"/><w:tblPr>{padded}</w:tblPr></w:style></w:styles>"#
    );
    let document = format!(
        r#"<w:document xmlns:w="{ns}"><w:body>{table}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#
    );
    let parts = [
        (
            "[Content_Types].xml".to_owned(),
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#,
        ),
        (
            "_rels/.rels".to_owned(),
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
        ),
        ("word/document.xml".to_owned(), document.as_str()),
        ("word/styles.xml".to_owned(), styles.as_str()),
    ];
    ooxml_opc::rezip_parts_borrowed(&parts).unwrap()
}

fn layout_output(engine: &EngineSession, bytes: &[u8]) -> Value {
    serde_json::from_str(
        &engine
            .layout_document_with_regions_json(&request(bytes, SERIF, "Times New Roman"))
            .unwrap(),
    )
    .unwrap()
}

fn row_layout(table: &str) -> (Value, Value) {
    let bytes = table_bytes(table);
    let engine = EngineSession::new(76701);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let output = layout_output(&engine, &bytes);
    let display = engine.build_display_list_json(&output.to_string()).unwrap();
    (output, serde_json::from_str(&display).unwrap())
}

fn cell_paddings(output: &Value) -> Vec<Vec<[f64; 4]>> {
    output["measured"][0]["block"]["rows"]
        .as_array()
        .unwrap()
        .iter()
        .map(|row| {
            row["cells"]
                .as_array()
                .unwrap()
                .iter()
                .map(|cell| {
                    ["top", "right", "bottom", "left"]
                        .map(|side| cell["padding"][side].as_f64().unwrap())
                })
                .collect()
        })
        .collect()
}

fn operated_layout(
    table: &str,
    expected_table: &str,
    case: &str,
    operate: impl FnOnce(&EditingDoc),
) -> Value {
    let bytes = table_bytes(table);
    let engine = EngineSession::new(76701);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    operate(engine.doc());
    let live = layout_output(&engine, &bytes);
    let expected_bytes = table_bytes(expected_table);
    let fresh = EngineSession::new(76701);
    seed_from_docx(fresh.doc(), &expected_bytes).unwrap();
    let fresh = layout_output(&fresh, &expected_bytes);
    assert_eq!(
        cell_paddings(&live),
        cell_paddings(&fresh),
        "{case}: the live paddings differ from the same table opened fresh"
    );
    live
}

fn ctx() -> EditCtx {
    EditCtx::local("Owner", "2026-11-07T12:00:00Z")
}

fn at(row: u32, column: u32) -> CellLoc {
    CellLoc::new("body", 0, row, column)
}

fn assert_points(actual_px: f64, expected_pt: f64, case: &str) {
    let actual_pt = actual_px * 0.75;
    assert!(
        (actual_pt - expected_pt).abs() <= 0.15,
        "{case}: expected {expected_pt} pt, got {actual_pt} pt"
    );
}

fn assert_row_heights(table: &Value, expected_pt: f64, case: &str) {
    let rows = table["rows"].as_array().unwrap();
    assert_eq!(rows.len(), 6, "{case}");
    for (index, row) in rows.iter().enumerate() {
        assert_points(
            row["height"].as_f64().unwrap(),
            expected_pt,
            &format!("{case}, row {index} height"),
        );
    }
}

fn assert_text_offsets(
    output: &Value,
    display: &Value,
    expected: &[(usize, f64)],
    share: f64,
    case: &str,
) {
    let fragments = output["layout"]["pages"][0]["fragments"]
        .as_array()
        .unwrap();
    let fragment = fragments.iter().find(|f| f["kind"] == "table").unwrap();
    assert_eq!(fragment["rowStart"].as_u64(), Some(0), "{case}");
    assert_eq!(fragment["rowEnd"].as_u64(), Some(6), "{case}");
    let rows = output["measured"][0]["measure"]["rows"].as_array().unwrap();
    let primitives = display["pages"][0]["primitives"].as_array().unwrap();
    for (row_index, row) in rows.iter().enumerate() {
        for &(col, expected_pt) in expected {
            let (baseline, row_top, clip_h) = primitives
                .iter()
                .filter(|primitive| {
                    primitive["cell"]["row"].as_u64() == Some(row_index as u64)
                        && primitive["cell"]["col"].as_u64() == Some(col as u64)
                        && primitive["text"] == "I"
                })
                .filter_map(|primitive| {
                    let baseline = primitive["baselineY"]
                        .as_f64()
                        .or_else(|| primitive["glyphs"][0]["y"].as_f64())?;
                    let row_top = primitive["clipGroup"]["clip"]["y"].as_f64()?;
                    let clip_h = primitive["clipGroup"]["clip"]["h"].as_f64()?;
                    Some((baseline, row_top, clip_h))
                })
                .min_by(|a, b| a.0.total_cmp(&b.0))
                .unwrap_or_else(|| panic!("{case}, row {row_index}, column {col}: missing text"));
            let ascent = row["cells"][col]["blocks"][0]["lines"][0]["ascent"]
                .as_f64()
                .unwrap();
            let measured_h = row["height"].as_f64().unwrap();
            let expected_pt = expected_pt + share * (clip_h - measured_h) * 0.75;
            assert_points(
                baseline - ascent - row_top,
                expected_pt,
                &format!("{case}, row {row_index}, column {col} text inset"),
            );
        }
    }
}

type RowHeightCase<'a> = (&'a str, &'a str, [(&'a str, &'a str); 2], f64);

#[test]
fn auto_rows_share_the_largest_resolved_margin_on_each_side() {
    let short = lines(1);
    let tall = lines(2);
    let both = vertical_margins(115);
    let top = margin_xml("tcMar", &[("top", 200)]);
    let bottom = margin_xml("tcMar", &[("bottom", 200)]);
    let zero = vertical_margins(0);
    let direct = margin_xml("tblCellMar", &[("top", 100), ("bottom", 100)]);
    let large = vertical_margins(300);
    let cases: [RowHeightCase<'_>; 5] = [
        ("padded first", "", [(&both, &short), ("", &tall)], 39.1),
        ("padded second", "", [("", &tall), (&both, &short)], 39.1),
        (
            "separate sides",
            "",
            [(&top, &short), (&bottom, &tall)],
            47.6,
        ),
        (
            "table margins",
            &direct,
            [(&zero, &tall), ("", &short)],
            37.6,
        ),
        (
            "style margins",
            r#"<w:tblStyle w:val="Padded"/>"#,
            [(&large, &short), ("", &tall)],
            57.6,
        ),
    ];
    for (case, table_pr, cells, expected) in cases {
        let (output, _) = row_layout(&repeated_rows(COLUMN, table_pr, "", &cells));
        assert_row_heights(&output["measured"][0]["measure"], expected, case);
    }
}

#[test]
fn shared_top_margin_positions_text_in_each_cell() {
    let (output, display) = row_layout(&repeated_rows(
        COLUMN,
        "",
        "",
        &[(&vertical_margins(300), &lines(1)), ("", &lines(4))],
    ));
    assert_text_offsets(
        &output,
        &display,
        &[(0, 15.0), (1, 15.0)],
        0.0,
        "large margins",
    );
    assert_row_heights(&output["measured"][0]["measure"], 85.2, "large margins");
}

#[test]
fn vertical_alignment_uses_shared_row_margins() {
    let short = lines(1);
    let both = vertical_margins(115);
    let top = margin_xml("tcMar", &[("top", 200)]);
    let bottom = margin_xml("tcMar", &[("bottom", 200)]);
    for (case, a, b_lines, c, height, offsets) in [
        ("symmetric", &both, 2, "", 39.1, [5.75, 12.65, 19.55]),
        (
            "asymmetric",
            &top,
            3,
            bottom.as_str(),
            61.4,
            [10.0, 23.8, 37.6],
        ),
    ] {
        let tall = lines(b_lines);
        for (alignment, offset) in ["top", "center", "bottom"].into_iter().zip(offsets) {
            let share = match alignment {
                "center" => 0.5,
                "bottom" => 1.0,
                _ => 0.0,
            };
            let c_pr = format!(r#"{c}<w:vAlign w:val="{alignment}"/>"#);
            let (output, display) = row_layout(&repeated_rows(
                3008,
                "",
                "",
                &[(a, &short), ("", &tall), (&c_pr, &short)],
            ));
            let label = format!("{case}, {alignment}");
            assert_text_offsets(&output, &display, &[(2, offset)], share, &label);
            assert_row_heights(&output["measured"][0]["measure"], height, &label);
        }
    }
}

#[test]
fn minimum_rows_share_margins_and_exact_rows_keep_cell_padding() {
    let short = lines(1);
    let tall = lines(2);
    let both = vertical_margins(115);
    let top = margin_xml("tcMar", &[("top", 200)]);
    let bottom = margin_xml("tcMar", &[("bottom", 200)]);
    let cases: [RowHeightCase<'_>; 5] = [
        ("no margins", "", [("", &tall), ("", &tall)], 27.6),
        (
            "minimum 600",
            r#"<w:trHeight w:val="600" w:hRule="atLeast"/>"#,
            [("", &tall), (&both, &short)],
            41.5,
        ),
        (
            "minimum 800",
            r#"<w:trHeight w:val="800" w:hRule="atLeast"/>"#,
            [(&both, &short), ("", &tall)],
            51.5,
        ),
        (
            "minimum with separate sides",
            r#"<w:trHeight w:val="600" w:hRule="atLeast"/>"#,
            [(&top, &short), (&bottom, &tall)],
            50.0,
        ),
        (
            "exact 800",
            r#"<w:trHeight w:val="800" w:hRule="exact"/>"#,
            [(&both, &short), ("", &tall)],
            40.0,
        ),
    ];
    for (case, row_pr, cells, expected) in cases {
        let (output, display) = row_layout(&repeated_rows(COLUMN, "", row_pr, &cells));
        assert_row_heights(&output["measured"][0]["measure"], expected, case);
        if case == "exact 800" {
            assert_text_offsets(&output, &display, &[(0, 5.75), (1, 0.0)], 0.0, case);
        }
    }
}

#[test]
fn explicit_auto_height_keeps_per_cell_padding() {
    let short = lines(1);
    let top = margin_xml("tcMar", &[("top", 200)]);
    let bottom = margin_xml("tcMar", &[("bottom", 200)]);
    let (output, _) = row_layout(&repeated_rows(
        COLUMN,
        "",
        r#"<w:trHeight w:hRule="auto" w:val="1000"/>"#,
        &[(&top, &short), (&bottom, &short)],
    ));
    let table = &output["measured"][0];
    assert_row_heights(&table["measure"], 60.0, "explicit auto");
    for (col, expected) in [[10.0, 0.0], [0.0, 10.0]].into_iter().enumerate() {
        let padding = &table["block"]["rows"][0]["cells"][col]["padding"];
        for (side, expected) in ["top", "bottom"].into_iter().zip(expected) {
            assert_points(padding[side].as_f64().unwrap(), expected, side);
        }
        let cell = &table["measure"]["rows"][0]["cells"][col];
        assert_points(cell["height"].as_f64().unwrap(), 23.8, "cell height");
    }
}

#[test]
fn table_property_margin_exceptions_apply_to_one_row() {
    let table_top = margin_xml("tblCellMar", &[("top", 300)]);
    let exception_top = margin_xml("tblCellMar", &[("top", 0), ("left", 160)]);
    let cell_top = margin_xml("tcMar", &[("top", 0), ("left", 80)]);
    let row = row_xml(COLUMN, "", &[(&cell_top, &lines(2)), ("", &lines(1))]);
    let exception = row.replacen(
        "<w:tr>",
        &format!("<w:tr><w:tblPrEx>{exception_top}</w:tblPrEx>"),
        1,
    );
    let (output, _) = row_layout(&table_xml(
        COLUMN,
        2,
        &table_top,
        &format!("{exception}{row}"),
    ));
    let table = &output["measured"][0];
    for (index, top) in [0.0, 15.0].into_iter().enumerate() {
        for col in 0..2 {
            let cell = &table["block"]["rows"][index]["cells"][col];
            assert_points(cell["padding"]["top"].as_f64().unwrap(), top, "top padding");
        }
        let cell = &table["measure"]["rows"][index]["cells"][0];
        assert_points(cell["height"].as_f64().unwrap(), 27.6 + top, "cell height");
    }
    for (col, left) in [4.0, 8.0].into_iter().enumerate() {
        let cell = &table["block"]["rows"][0]["cells"][col];
        assert_points(
            cell["padding"]["left"].as_f64().unwrap(),
            left,
            "left padding",
        );
    }
}

fn assert_cell_padding(table: &Value, row: usize, col: usize, expected_pt: [f64; 4], case: &str) {
    let cell = &table["block"]["rows"][row]["cells"][col];
    for (side, expected) in ["top", "right", "bottom", "left"]
        .into_iter()
        .zip(expected_pt)
    {
        assert_points(
            cell["padding"][side].as_f64().unwrap(),
            expected,
            &format!("{case}, {side} padding"),
        );
    }
}

fn with_exception(row: String, exception: &str) -> String {
    row.replacen(
        "<w:tr>",
        &format!("<w:tr><w:tblPrEx>{exception}</w:tblPrEx>"),
        1,
    )
}

#[test]
fn a_cell_split_below_a_row_margin_exception_takes_the_table_margins() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml("tblCellMar", &[("top", 200), ("left", 180)]);
    let merged = format!(
        "{}{}",
        with_exception(
            row_xml(
                COLUMN,
                "",
                &[(r#"<w:vMerge w:val="restart"/>"#, &short), ("", &short)],
            ),
            &exception,
        ),
        row_xml(COLUMN, "", &[(r#"<w:vMerge/>"#, "<w:p/>"), ("", &short)])
    );
    let split = format!(
        "{}{}",
        with_exception(
            row_xml(COLUMN, "", &[("", &short), ("", &short)]),
            &exception,
        ),
        row_xml(COLUMN, "", &[("", "<w:p/>"), ("", &short)])
    );
    let output = operated_layout(
        &table_xml(COLUMN, 2, &table_margins, &merged),
        &table_xml(COLUMN, 2, &table_margins, &split),
        "split below an upper exception",
        |doc| {
            doc.split_cell(&ctx(), &at(0, 0)).unwrap();
        },
    );
    let table = &output["measured"][0];
    assert_cell_padding(table, 0, 0, [10.0, 5.5, 2.5, 9.0], "split, upper");
    assert_cell_padding(table, 0, 1, [10.0, 5.5, 2.5, 9.0], "split, upper row");
    assert_cell_padding(table, 1, 0, [2.0, 5.5, 2.5, 5.0], "split, lower");
    assert_cell_padding(table, 1, 1, [2.0, 5.5, 2.5, 5.0], "split, lower row");
}

#[test]
fn a_cell_split_into_a_lower_row_margin_exception_takes_the_row_margins() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml("tblCellMar", &[("top", 200), ("left", 180)]);
    let merged = format!(
        "{}{}",
        row_xml(
            COLUMN,
            "",
            &[(r#"<w:vMerge w:val="restart"/>"#, &short), ("", &short)],
        ),
        with_exception(
            row_xml(COLUMN, "", &[(r#"<w:vMerge/>"#, "<w:p/>"), ("", &short)]),
            &exception,
        )
    );
    let split = format!(
        "{}{}",
        row_xml(COLUMN, "", &[("", &short), ("", &short)]),
        with_exception(
            row_xml(COLUMN, "", &[("", "<w:p/>"), ("", &short)]),
            &exception,
        )
    );
    let output = operated_layout(
        &table_xml(COLUMN, 2, &table_margins, &merged),
        &table_xml(COLUMN, 2, &table_margins, &split),
        "split into a lower exception",
        |doc| {
            doc.split_cell(&ctx(), &at(0, 0)).unwrap();
        },
    );
    let table = &output["measured"][0];
    assert_cell_padding(table, 0, 0, [2.0, 5.5, 2.5, 5.0], "split, upper");
    assert_cell_padding(table, 0, 1, [2.0, 5.5, 2.5, 5.0], "split, upper row");
    assert_cell_padding(table, 1, 0, [10.0, 5.5, 2.5, 9.0], "split, lower");
    assert_cell_padding(table, 1, 1, [10.0, 5.5, 2.5, 9.0], "split, lower row");
}

#[test]
fn deleting_the_exception_row_under_a_merged_cell_takes_the_table_margins() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml("tblCellMar", &[("top", 200), ("left", 180)]);
    let merged = format!(
        "{}{}",
        with_exception(
            row_xml(
                COLUMN,
                "",
                &[(r#"<w:vMerge w:val="restart"/>"#, &short), ("", &short)],
            ),
            &exception,
        ),
        row_xml(COLUMN, "", &[(r#"<w:vMerge/>"#, "<w:p/>"), ("", &short)])
    );
    let surviving = row_xml(COLUMN, "", &[("", &short), ("", &short)]);
    let output = operated_layout(
        &table_xml(COLUMN, 2, &table_margins, &merged),
        &table_xml(COLUMN, 2, &table_margins, &surviving),
        "delete the exception row",
        |doc| {
            doc.delete_row(&ctx(), &TableRange::cell(at(0, 1))).unwrap();
        },
    );
    let table = &output["measured"][0];
    assert_eq!(table["block"]["rows"].as_array().unwrap().len(), 1);
    assert_cell_padding(table, 0, 0, [2.0, 5.5, 2.5, 5.0], "moved cell");
    assert_cell_padding(table, 0, 1, [2.0, 5.5, 2.5, 5.0], "surviving row");
}

#[test]
fn a_row_inserted_below_a_row_margin_exception_matches_the_reopened_layout() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml("tblCellMar", &[("top", 200), ("left", 180)]);
    let rows = format!(
        "{}{}",
        with_exception(
            row_xml(COLUMN, "", &[("", &short), ("", &short)]),
            &exception,
        ),
        row_xml(COLUMN, "", &[("", &short), ("", &short)])
    );
    let inserted = format!(
        "{}{}{}",
        with_exception(
            row_xml(COLUMN, "", &[("", &short), ("", &short)]),
            &exception,
        ),
        with_exception(
            row_xml(COLUMN, "", &[("", "<w:p/>"), ("", "<w:p/>")]),
            &exception,
        ),
        row_xml(COLUMN, "", &[("", &short), ("", &short)])
    );
    let output = operated_layout(
        &table_xml(COLUMN, 2, &table_margins, &rows),
        &table_xml(COLUMN, 2, &table_margins, &inserted),
        "insert a row below the exception",
        |doc| {
            doc.insert_row(&ctx(), &at(0, 0), true).unwrap();
        },
    );
    let table = &output["measured"][0];
    assert_eq!(table["block"]["rows"].as_array().unwrap().len(), 3);
    assert_cell_padding(table, 0, 0, [10.0, 5.5, 2.5, 9.0], "exception row");
    assert_cell_padding(table, 1, 0, [10.0, 5.5, 2.5, 9.0], "inserted row");
    assert_cell_padding(table, 2, 0, [2.0, 5.5, 2.5, 5.0], "plain row");
}

#[test]
fn cleared_margins_on_a_row_margin_exception_take_the_row_margins() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml(
        "tblCellMar",
        &[("top", 200), ("right", 220), ("bottom", 160), ("left", 180)],
    );
    let own = margin_xml("tcMar", &[("top", 60), ("left", 60)]);
    let rows = format!(
        "{}{}",
        with_exception(
            row_xml(COLUMN, "", &[(&own, &short), ("", &short)]),
            &exception,
        ),
        row_xml(COLUMN, "", &[("", &short), ("", &short)])
    );
    let cleared = format!(
        "{}{}",
        with_exception(
            row_xml(COLUMN, "", &[("", &short), ("", &short)]),
            &exception,
        ),
        row_xml(COLUMN, "", &[("", &short), ("", &short)])
    );
    let output = operated_layout(
        &table_xml(COLUMN, 2, &table_margins, &rows),
        &table_xml(COLUMN, 2, &table_margins, &cleared),
        "clear the cell margins",
        |doc| {
            doc.set_cell_text_format(
                &ctx(),
                &TableRange::cell(at(0, 0)),
                &HashMap::from([("margins".to_owned(), Any::Null)]),
            )
            .unwrap();
        },
    );
    let table = &output["measured"][0];
    assert_cell_padding(table, 0, 0, [10.0, 11.0, 8.0, 9.0], "cleared");
    assert_cell_padding(table, 0, 1, [10.0, 11.0, 8.0, 9.0], "exception row");
    assert_cell_padding(table, 1, 0, [2.0, 5.5, 2.5, 5.0], "plain row");
}

#[test]
fn cell_margins_on_a_row_margin_exception_override_left_take_row_sides_and_share_top() {
    let short = lines(1);
    let table_margins = margin_xml(
        "tblCellMar",
        &[("top", 40), ("left", 100), ("bottom", 50), ("right", 110)],
    );
    let exception = margin_xml(
        "tblCellMar",
        &[("top", 200), ("right", 220), ("bottom", 160), ("left", 180)],
    );
    let own = margin_xml("tcMar", &[("top", 60), ("left", 60)]);
    let rows = with_exception(
        row_xml(COLUMN, "", &[(&own, &short), ("", &short)]),
        &exception,
    );
    let (output, _) = row_layout(&table_xml(COLUMN, 2, &table_margins, &rows));
    let table = &output["measured"][0];
    assert_cell_padding(table, 0, 0, [10.0, 11.0, 8.0, 3.0], "partial");
    assert_cell_padding(table, 0, 1, [10.0, 11.0, 8.0, 9.0], "unset");
}

#[test]
fn a_right_to_left_row_margin_exception_reads_start_and_end_from_the_row() {
    let short = lines(1);
    let table_margins = format!(
        "<w:bidiVisual/>{}",
        margin_xml("tblCellMar", &[("bottom", 50)])
    );
    let exception = margin_xml("tblCellMar", &[("top", 200), ("start", 180), ("end", 120)]);
    let rows = with_exception(
        row_xml(COLUMN, "", &[("", &short), ("", &short)]),
        &exception,
    );
    let (output, _) = row_layout(&table_xml(COLUMN, 2, &table_margins, &rows));
    assert_cell_padding(
        &output["measured"][0],
        0,
        0,
        [10.0, 9.0, 2.5, 6.0],
        "right to left",
    );
}

#[test]
fn merged_nested_and_rotated_rows_keep_their_per_cell_margins() {
    let short = lines(1);
    let tall = lines(2);
    let both = vertical_margins(115);
    let restart = r#"<w:vMerge w:val="restart"/>"#;
    let start = row_xml(3008, "", &[(restart, &short), ("", &tall), (&both, &short)]);
    let end = row_xml(
        3008,
        "",
        &[(r#"<w:vMerge/>"#, "<w:p/>"), ("", &tall), (&both, &short)],
    );
    let (output, _) = row_layout(&table_xml(3008, 3, "", &format!("{start}{end}").repeat(3)));
    assert_row_heights(&output["measured"][0]["measure"], 27.6, "merged");
    for (case, properties) in [
        ("restart", restart),
        ("continue", "<w:vMerge/>"),
        ("rotated", r#"<w:textDirection w:val="tbRl"/>"#),
    ] {
        let cell_pr = format!("{properties}{both}");
        let (output, _) = row_layout(&repeated_rows(
            COLUMN,
            "",
            "",
            &[(&cell_pr, &short), ("", &tall)],
        ));
        assert_row_heights(&output["measured"][0]["measure"], 27.6, case);
    }

    let inner = repeated_rows(COLUMN, "", "", &[(&both, &short), ("", &tall)]);
    let outer = table_xml(
        2 * COLUMN,
        1,
        "",
        &row_xml(2 * COLUMN, "", &[("", &format!("{inner}{short}"))]),
    );
    let (output, _) = row_layout(&outer);
    let nested = &output["measured"][0]["measure"]["rows"][0]["cells"][0]["blocks"][0];
    assert_row_heights(nested, 27.6, "nested");
}
