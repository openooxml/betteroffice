//! Fitting a table to its content narrows and widens its columns to what its cells hold.

use docx_edit::{EditCtx, EngineSession, TableLocator, seed_from_docx};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const TEXT_WIDTH: f64 = 9026.0 / 15.0;
const BORDERS: &str = r#"<w:tblBorders><w:left w:val="single" w:sz="8" w:color="000000"/><w:insideV w:val="single" w:sz="8" w:color="000000"/></w:tblBorders>"#;

fn cell(properties: &str, text: &str) -> String {
    format!(
        r#"<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>{properties}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"#
    )
}

fn row(cells: &[String]) -> String {
    format!("<w:tr>{}</w:tr>", cells.concat())
}

fn table(properties: &str, rows: &[String]) -> String {
    format!(
        r#"<w:tbl><w:tblPr>{properties}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>{}</w:tbl>"#,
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
        let engine = EngineSession::new(76901);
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

    fn fit(&self, at: &TableLocator) {
        let widths = self.engine.fitted_column_widths(at).unwrap().unwrap();
        assert!(!widths.is_empty(), "the table is not fitted yet");
        self.engine
            .doc()
            .fit_table_columns(&EditCtx::local("", ""), at, &widths)
            .unwrap();
        self.lay_out();
        assert_eq!(
            self.engine.fitted_column_widths(at).unwrap(),
            Some(Vec::new()),
            "fitting again changes nothing"
        );
    }
}

fn columns(measure: &Value) -> Vec<f64> {
    let widths = measure["columnWidths"].as_array().unwrap();
    widths.iter().map(|width| width.as_f64().unwrap()).collect()
}

fn lines(measure: &Value, row: usize, cell: usize) -> usize {
    measure["rows"][row]["cells"][cell]["blocks"][0]["lines"]
        .as_array()
        .unwrap()
        .len()
}

fn first() -> TableLocator {
    TableLocator::new("body", 0)
}

#[test]
fn columns_take_the_width_of_their_content_whatever_width_was_stated() {
    let rows = [
        row(&[cell("", "I"), cell("", "Two short words")]),
        row(&[cell("", "Word"), cell("", "I")]),
    ];
    let mut shown = Vec::new();
    for width in [
        r#"<w:tblW w:w="6000" w:type="dxa"/>"#,
        r#"<w:tblW w:w="5000" w:type="pct"/>"#,
        r#"<w:tblW w:w="0" w:type="auto"/>"#,
    ] {
        for layout in ["", r#"<w:tblLayout w:type="fixed"/>"#] {
            let open = Open::new(&table(&format!("{width}{BORDERS}{layout}"), &rows));
            let before = columns(&open.measured());
            open.fit(&first());
            let measured = open.measured();
            let after = columns(&measured);
            assert!(after[0] < 60.0 && after[0] < before[0], "{after:?}");
            assert!(after[1] > after[0] && after[1] < before[1], "{after:?}");
            assert_eq!((lines(&measured, 0, 1), lines(&measured, 1, 0)), (1, 1));
            shown.push(after);
        }
    }
    assert!(shown.windows(2).all(|pair| pair[0] == pair[1]), "{shown:?}");
}

#[test]
fn columns_widen_for_their_content_up_to_the_text_width() {
    let long = "word ".repeat(80);
    for borders in ["", BORDERS] {
        let short = Open::new(&table(
            &format!(r#"<w:tblW w:w="6000" w:type="dxa"/>{borders}"#),
            &[row(&[
                cell("", "I"),
                cell(
                    "",
                    "A line of text that needs more room than its column has now",
                ),
            ])],
        ));
        assert!(lines(&short.measured(), 0, 1) > 1);
        short.fit(&first());
        assert_eq!(lines(&short.measured(), 0, 1), 1);

        let open = Open::new(&table(
            &format!(r#"<w:tblW w:w="6000" w:type="dxa"/>{borders}"#),
            &[row(&[cell("", "Heading"), cell("", &long)])],
        ));
        open.fit(&first());
        let measured = open.measured();
        let after = columns(&measured);
        let total: f64 = after.iter().sum();
        assert!((total - TEXT_WIDTH).abs() < 0.2, "{after:?}");
        assert!(after[1] > 4.0 * after[0], "{after:?}");
        assert_eq!(lines(&measured, 0, 0), 1);
    }
}

#[test]
fn merged_cells_fit_across_the_columns_they_cover() {
    let wide = cell(r#"<w:gridSpan w:val="2"/>"#, "A heading over both columns");
    let open = Open::new(&table(
        &format!(r#"<w:tblW w:w="6000" w:type="dxa"/>{BORDERS}"#),
        &[
            row(&[wide]),
            row(&[
                cell(r#"<w:vMerge w:val="restart"/>"#, "Tall"),
                cell("", "I"),
            ]),
            row(&[cell("<w:vMerge/>", ""), cell("", "I")]),
        ],
    ));
    open.fit(&first());
    let measured = open.measured();
    let total: f64 = columns(&measured).iter().sum();
    assert!(total < 300.0, "{total}");
    assert_eq!((lines(&measured, 0, 0), lines(&measured, 1, 0)), (1, 1));
}

#[test]
fn a_nested_table_is_fitted_without_the_table_around_it() {
    let inner = table(
        &format!(r#"<w:tblW w:w="5000" w:type="pct"/>{BORDERS}"#),
        &[row(&[cell("", "I"), cell("", "Word")])],
    );
    let outer =
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{inner}<w:p/></w:tc>"#);
    let open = Open::new(&table(
        &format!(r#"<w:tblW w:w="6000" w:type="dxa"/>{BORDERS}"#),
        &[row(&[outer, cell("", "I")])],
    ));
    let nested = |open: &Open| columns(&open.measured()["rows"][0]["cells"][0]["blocks"][0]);
    let (around, before) = (columns(&open.measured()), nested(&open));
    open.fit(&TableLocator::new("body:t0:r0c0", 0));
    let after = nested(&open);
    assert!(after[0] < before[0] && after[1] < before[1], "{after:?}");
    assert_eq!(columns(&open.measured()), around);

    open.fit(&first());
    let around: f64 = columns(&open.measured()).iter().sum();
    assert!(
        around < 200.0 && around > nested(&open).iter().sum(),
        "{around}"
    );
}

#[test]
fn a_table_autofit_already_shows_at_its_content_needs_no_change() {
    let auto = |text: &str| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"#
        )
    };
    let open = Open::new(&table(
        r#"<w:tblW w:w="0" w:type="auto"/>"#,
        &[row(&[auto("I"), auto("Word")])],
    ));
    assert_eq!(
        open.engine.fitted_column_widths(&first()).unwrap(),
        Some(Vec::new())
    );
}

#[test]
fn fitting_waits_for_the_layout_of_the_current_document() {
    let open = Open::new(&table(
        r#"<w:tblW w:w="6000" w:type="dxa"/>"#,
        &[row(&[cell("", "I"), cell("", "Word")])],
    ));
    open.engine
        .doc()
        .set_table_width(&EditCtx::local("", ""), &first(), 5000.0)
        .unwrap();
    assert_eq!(open.engine.fitted_column_widths(&first()).unwrap(), None);
    open.lay_out();
    assert!(
        open.engine
            .fitted_column_widths(&first())
            .unwrap()
            .is_some()
    );
}

#[test]
fn grid_columns_no_cell_uses_do_not_keep_a_table_from_fitting() {
    let body = table(
        r#"<w:tblW w:w="6000" w:type="dxa"/>"#,
        &[row(&[cell("", "I"), cell("", "Word")])],
    );
    let open = Open::new(&body.replace("</w:tblGrid>", r#"<w:gridCol w:w="500"/></w:tblGrid>"#));
    open.fit(&first());
    let after = columns(&open.measured());
    assert!(
        after.len() == 2 && after.iter().all(|width| *width < 60.0),
        "{after:?}"
    );
}
