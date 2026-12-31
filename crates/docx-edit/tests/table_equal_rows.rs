//! Rows made equal are painted equally high, whatever padding, borders and height rule each has.

use docx_edit::{
    EditCtx, EngineSession, LaidOutTable, RowFormat, RowHeight, TableLocator, seed_from_docx,
};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn cell(properties: &str, lines: usize) -> String {
    let text = vec!["<w:t>I</w:t>"; lines].join("<w:br/>");
    format!("<w:tc><w:tcPr>{properties}</w:tcPr><w:p><w:r>{text}</w:r></w:p></w:tc>")
}

fn row(properties: &str, cells: &[String]) -> String {
    format!(
        "<w:tr><w:trPr>{properties}</w:trPr>{}</w:tr>",
        cells.concat()
    )
}

fn table(rows: &[String]) -> String {
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>{}</w:tbl>"#,
        rows.concat()
    )
}

fn docx(body: &str) -> Vec<u8> {
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#
    );
    let parts = [
        (
            "[Content_Types].xml".to_owned(),
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels".to_owned(),
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        ("word/document.xml".to_owned(), document.as_str()),
    ];
    ooxml_opc::rezip_parts_borrowed(&parts).unwrap()
}

struct Open {
    engine: EngineSession,
    request: String,
}

impl Open {
    fn new(body: &str) -> Self {
        let bytes = docx(body);
        let engine = EngineSession::new(76900);
        seed_from_docx(engine.doc(), &bytes).unwrap();
        let font = docx_layout::register_measure_font(FONT).unwrap();
        let package = docx_parse::parse_docx_s9_wire(&bytes, Default::default())
            .unwrap()
            .document
            .package;
        let request = json!({
            "bodyStory": "body", "renderEnv": {},
            "regions": {"sections": [{"properties": package.document.final_section_properties}], "settings": package.settings},
            "measurement": {"fontChains": {"arial|0|0": [font]}, "defaults": {"fontFamily": "Arial", "fontSize": 12}}
        })
        .to_string();
        let open = Self { engine, request };
        open.lay_out();
        open
    }

    fn lay_out(&self) {
        self.engine
            .layout_document_with_regions_retained(&self.request)
            .unwrap();
    }

    fn measured(&self) -> Value {
        let output = self
            .engine
            .layout_document_with_regions_json(&self.request)
            .unwrap();
        serde_json::from_str::<Value>(&output).unwrap()["measured"][0]["measure"].clone()
    }

    /// Makes the rows equal and returns what was stored for each.
    fn equal(&self, at: &TableLocator, first: u32, last: u32) -> Vec<(u32, RowHeight)> {
        let LaidOutTable::Known(rows) = self.engine.equal_row_heights(at, first, last).unwrap()
        else {
            panic!("the table is laid out");
        };
        let rows: Vec<_> = rows.iter().map(|&(row, height, _)| (row, height)).collect();
        let formats: Vec<_> = rows
            .iter()
            .map(|&(row, height)| {
                let format = RowFormat {
                    height: Some(height),
                    cant_split: None,
                };
                (row, row, format)
            })
            .collect();
        self.engine
            .doc()
            .set_row_formats(&EditCtx::local("", ""), at, &formats)
            .unwrap();
        self.lay_out();
        rows
    }
}

fn heights(measure: &Value) -> Vec<f64> {
    let rows = measure["rows"].as_array().unwrap();
    rows.iter()
        .map(|row| row["height"].as_f64().unwrap())
        .collect()
}

fn assert_equal(heights: &[f64], expected: f64) {
    for height in heights {
        assert!(
            (height - expected).abs() < 0.07,
            "{heights:?} are not {expected}"
        );
    }
}

fn mixed_rows() -> Vec<String> {
    let padded =
        r#"<w:tcMar><w:top w:w="300" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/></w:tcMar>"#;
    let bordered = r#"<w:tcBorders><w:top w:val="single" w:sz="48" w:color="000000"/><w:bottom w:val="single" w:sz="48" w:color="000000"/></w:tcBorders>"#;
    let minimum = r#"<w:trHeight w:val="900" w:hRule="atLeast"/>"#;
    vec![
        row("", &[cell(bordered, 1), cell("", 1)]),
        row("", &[cell("", 4), cell("", 1)]),
        row("", &[cell(padded, 1), cell("", 1)]),
        row(minimum, &[cell(bordered, 1), cell(padded, 1)]),
        row(
            r#"<w:trHeight w:val="400" w:hRule="exact"/>"#,
            &[cell(padded, 1), cell("", 1)],
        ),
        row("", &[cell(bordered, 1), cell("", 1)]),
    ]
}

#[test]
fn rows_with_other_padding_borders_and_rules_are_painted_equally_high_and_stay_so() {
    let open = Open::new(&table(&mixed_rows()));
    let at = TableLocator::new("body", 0);
    let before = heights(&open.measured());
    let tallest = before.iter().copied().fold(0.0, f64::max);
    let stored = open.equal(&at, 0, 5);
    assert_equal(&heights(&open.measured()), tallest);
    assert!(matches!(stored[2].1, RowHeight::AtLeast(_)));
    assert!(matches!(stored[4].1, RowHeight::Exact(_)));

    let version = open.engine.doc().encode_state_vector_v1();
    assert_eq!(open.equal(&at, 0, 5), stored);
    assert_eq!(open.engine.doc().encode_state_vector_v1(), version);
    assert_equal(&heights(&open.measured()), tallest);
}

#[test]
fn a_row_with_an_automatic_height_and_other_padding_in_each_cell_is_equal_at_once() {
    let padding = |side: &str| format!(r#"<w:tcMar><w:{side} w:w="300" w:type="dxa"/></w:tcMar>"#);
    for lines in [1, 4] {
        let automatic = row(
            r#"<w:trHeight w:val="900" w:hRule="auto"/>"#,
            &[
                cell(&padding("top"), lines),
                cell(&padding("bottom"), lines),
            ],
        );
        let rows = [row("", &[cell("", 1), cell("", 1)]), automatic];
        let open = Open::new(&table(&rows));
        let at = TableLocator::new("body", 0);
        let stored = open.equal(&at, 0, 1);
        let after = heights(&open.measured());
        assert_equal(&after, after[1]);
        assert_eq!(open.equal(&at, 0, 1), stored);

        let outer = format!("<w:tc><w:tcPr/>{}<w:p/></w:tc>", table(&rows));
        let open = Open::new(&table(&[row("", &[outer, cell("", 1)])]));
        open.equal(&TableLocator::new("body:t0:r0c0", 0), 0, 1);
        let nested = heights(&open.measured()["rows"][0]["cells"][0]["blocks"][0]);
        assert_equal(&nested, nested[1]);
    }
}

#[test]
fn rows_whose_cells_are_all_merged_are_equal_at_once() {
    let start = |side: &str| {
        format!(
            r#"<w:vMerge w:val="restart"/><w:tcMar><w:{side} w:w="300" w:type="dxa"/></w:tcMar>"#
        )
    };
    let rows = [
        row(
            r#"<w:trHeight w:val="900" w:hRule="auto"/>"#,
            &[cell(&start("top"), 1), cell(&start("bottom"), 1)],
        ),
        row("", &[cell("<w:vMerge/>", 0), cell("<w:vMerge/>", 0)]),
    ];
    let open = Open::new(&table(&rows));
    let at = TableLocator::new("body", 0);
    let tallest = heights(&open.measured()).into_iter().fold(0.0, f64::max);
    let stored = open.equal(&at, 0, 1);
    assert_equal(&heights(&open.measured()), tallest);
    assert_eq!(open.equal(&at, 0, 1), stored);
    assert_equal(&heights(&open.measured()), tallest);
}

#[test]
fn the_exact_height_that_keeps_a_row_leaves_out_the_bottom_border_of_the_table() {
    let thick =
        r#"<w:tcBorders><w:bottom w:val="single" w:sz="96" w:color="000000"/></w:tcBorders>"#;
    let plain = [cell("", 1), cell("", 1)];
    let open = Open::new(&table(&[
        row("", &plain),
        row("", &[cell(thick, 2), cell(thick, 1)]),
    ]));
    let at = TableLocator::new("body", 0);
    let before = heights(&open.measured());
    for index in [0, 1] {
        let LaidOutTable::Known(rows) = open.engine.equal_row_heights(&at, index, index).unwrap()
        else {
            panic!("the table is laid out");
        };
        let format = RowFormat {
            height: Some(RowHeight::Exact(rows[0].2)),
            cant_split: None,
        };
        open.engine
            .doc()
            .set_row_formats(&EditCtx::local("", ""), &at, &[(index, index, format)])
            .unwrap();
        open.lay_out();
    }
    let after = heights(&open.measured());
    assert_equal(&after[..1], before[0]);
    assert_equal(&after[1..], before[1]);
}

#[test]
fn only_the_given_rows_change() {
    let open = Open::new(&table(&mixed_rows()));
    let before = heights(&open.measured());
    open.equal(&TableLocator::new("body", 0), 2, 4);
    let after = heights(&open.measured());
    assert_equal(
        &after[2..=4],
        before[2..=4].iter().copied().fold(0.0, f64::max),
    );
    assert_eq!((&after[..2], after[5]), (&before[..2], before[5]));
}

#[test]
fn a_row_of_merged_cells_and_a_hidden_row_do_not_stop_the_others() {
    let start = r#"<w:vMerge w:val="restart"/>"#;
    let hidden = "<w:tc><w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>I</w:t></w:r></w:p></w:tc>";
    let open = Open::new(&table(&[
        row("", &[cell(start, 5), cell(start, 1)]),
        row("", &[cell("<w:vMerge/>", 0), cell("<w:vMerge/>", 0)]),
        row("<w:hidden/>", &[hidden.to_owned(), hidden.to_owned()]),
        row("", &[cell("", 3), cell("", 1)]),
    ]));
    let before = heights(&open.measured());
    let stored = open.equal(&TableLocator::new("body", 0), 0, 3);
    assert_eq!(
        stored.iter().map(|(row, _)| *row).collect::<Vec<_>>(),
        [0, 1, 3]
    );
    assert_equal(
        &heights(&open.measured()),
        before.iter().copied().fold(0.0, f64::max),
    );
}

#[test]
fn rows_of_a_nested_table_are_measured_in_their_cell() {
    let outer = format!(
        "<w:tc><w:tcPr/>{}<w:p/></w:tc>",
        table(&[
            row("", &[cell("", 1), cell("", 1)]),
            row("", &[cell("", 3), cell("", 1)]),
        ])
    );
    let open = Open::new(&table(&[row("", &[outer, cell("", 1)])]));
    let nested = |open: &Open| heights(&open.measured()["rows"][0]["cells"][0]["blocks"][0]);
    let tallest = nested(&open)[1];
    open.equal(&TableLocator::new("body:t0:r0c0", 0), 0, 1);
    assert_equal(&nested(&open), tallest);
}

#[test]
fn heights_wait_for_the_layout_of_the_current_document() {
    let open = Open::new(&table(&mixed_rows()));
    let at = TableLocator::new("body", 0);
    let format = RowFormat {
        height: Some(RowHeight::AtLeast(2000.0)),
        cant_split: None,
    };
    open.engine
        .doc()
        .set_row_formats(&EditCtx::local("", ""), &at, &[(1, 1, format)])
        .unwrap();
    assert_eq!(
        open.engine.equal_row_heights(&at, 0, 5).unwrap(),
        LaidOutTable::Pending
    );
    open.lay_out();
    let LaidOutTable::Known(rows) = open.engine.equal_row_heights(&at, 0, 5).unwrap() else {
        panic!("the table is laid out");
    };
    assert_eq!(rows.len(), 6);
}

#[test]
fn columns_are_read_at_the_widths_autofit_lays_them_out_at() {
    let wide = "I".repeat(40);
    let rows = format!(
        r#"<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr><w:tr>{}<w:tc><w:p><w:r><w:t>{wide}</w:t></w:r></w:p></w:tc></w:tr>"#,
        cell("", 1)
    );
    let autofit = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{rows}</w:tbl>"#
    );
    let outer = format!("<w:tc><w:tcPr/>{autofit}<w:p/></w:tc>");
    let open = Open::new(&format!(
        "{autofit}<w:p/>{}",
        table(&[row("", &[outer, cell("", 1)])])
    ));
    let widths = |at: &TableLocator| match open.engine.shown_column_widths(at).unwrap() {
        LaidOutTable::Known(widths) => widths,
        other => panic!("the table is laid out, not {other:?}"),
    };
    let body = widths(&TableLocator::new("body", 0));
    let painted: Vec<f64> = open.measured()["columnWidths"]
        .as_array()
        .unwrap()
        .iter()
        .map(|px| (px.as_f64().unwrap() * 15.0).round())
        .collect();
    assert_eq!(body, painted);
    assert!(body[1] > 2000.0 && body[0] < 1000.0, "{body:?}");
    assert_eq!(widths(&TableLocator::new("body", 1)), [3000.0, 3000.0]);
    let nested = widths(&TableLocator::new("body:t1:r0c0", 0));
    assert!(nested[1] > nested[0], "{nested:?}");

    open.engine
        .doc()
        .set_column_widths(
            &EditCtx::local("", ""),
            &TableLocator::new("body", 0),
            &[900.0, 900.0],
        )
        .unwrap();
    assert_eq!(
        open.engine
            .shown_column_widths(&TableLocator::new("body", 0))
            .unwrap(),
        LaidOutTable::Pending
    );
}
