//! Fitting a table to its content narrows and widens its columns to what its cells hold.

use docx_edit::{EditCtx, EngineSession, TableLocator, seed_from_docx};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const TEXT_WIDTH: f64 = 9026.0 / 15.0;
const BORDERS: &str = r#"<w:tblBorders><w:left w:val="single" w:sz="8" w:color="000000"/><w:insideV w:val="single" w:sz="8" w:color="000000"/></w:tblBorders>"#;

/// What follows it in a body are the columns of its section.
const COLUMNS: &str = "<!-- columns -->";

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
    let (body, columns) = body.split_once(COLUMNS).unwrap_or((body, ""));
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>{columns}</w:sectPr></w:body></w:document>"#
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

const MARGINS: &str = r#"<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>"#;
const NO_MARGINS: &str =
    r#"<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>"#;
const WIDTH: &str = r#"<w:tblW w:w="6000" w:type="dxa"/>"#;

fn holding(content: &str) -> String {
    format!(r#"<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{content}<w:p/></w:tc>"#)
}

fn indented(indent: &str, text: &str) -> String {
    holding(&format!(
        "<w:p><w:pPr><w:ind {indent}/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"
    ))
}

fn turned(cell: &str, direction: &str) -> String {
    cell.replacen("</w:tcPr>", &format!("{direction}</w:tcPr>"), 1)
}

fn row_with(properties: &str, cells: &[String]) -> String {
    format!(
        "<w:tr><w:trPr>{properties}</w:trPr>{}</w:tr>",
        cells.concat()
    )
}

#[test]
fn fitting_twice_is_the_same_as_fitting_once() {
    let mut changed = Vec::new();
    let long = "word ".repeat(80);
    let word = "Unbreakable".repeat(20);
    let short = || cell("", "Two words");
    let down = r#"<w:textDirection w:val="btLr"/>"#;
    let merged = r#"<w:vMerge w:val="restart"/>"#;
    let height = |rule: &str| format!(r#"<w:trHeight w:val="1000" w:hRule="{rule}"/>"#);
    let skip = r#"<w:gridBefore w:val="1"/><w:wBefore w:w="3000" w:type="dxa"/>"#;
    for (borders, margins) in [
        ("", MARGINS),
        ("", NO_MARGINS),
        (BORDERS, ""),
        (BORDERS, MARGINS),
        (BORDERS, NO_MARGINS),
    ] {
        let style = format!("{borders}{margins}");
        let nested = |width: &str, text: &str| {
            let auto = |text: &str| {
                cell("", text).replace("w:w=\"3000\" w:type=\"dxa\"", "w:w=\"0\" w:type=\"auto\"")
            };
            let rows = [row(&[auto(text), auto("Alpha beta")])];
            holding(&table(&format!("{width}{style}"), &rows).replace("\"3000\"", "\"1300\""))
        };
        let auto = r#"<w:tblW w:w="0" w:type="auto"/>"#;
        let half = r#"<w:tblW w:w="2500" w:type="pct"/>"#;
        let rows = [
            ("plain", vec![row(&[cell("", "I"), short()])]),
            ("long text", vec![row(&[cell("", &long), short()])]),
            ("long words", vec![row(&[cell("", &word), cell("", &word)])]),
            ("empty", vec![row(&[cell("", ""), short()])]),
            (
                "empty beside a long word",
                vec![row(&[cell("", &word), cell("", "")])],
            ),
            (
                "hanging indent",
                vec![row(&[
                    indented(r#"w:left="720" w:hanging="360""#, "Alpha beta"),
                    short(),
                ])],
            ),
            (
                "deep hanging indent",
                vec![row(&[
                    indented(r#"w:left="360" w:hanging="360""#, "Alpha beta"),
                    short(),
                ])],
            ),
            (
                "negative indent",
                vec![row(&[
                    indented(r#"w:left="-300" w:firstLine="200""#, "Alpha beta"),
                    short(),
                ])],
            ),
            (
                "no wrap",
                vec![row(&[cell("<w:noWrap/>", "Alpha beta"), short()])],
            ),
            (
                "long no wrap",
                vec![row(&[cell("<w:noWrap/>", &long), short()])],
            ),
            (
                "rotated",
                vec![row(&[cell(down, "Rotated heading text"), short()])],
            ),
            (
                "rotated, least height",
                vec![row_with(
                    &height("atLeast"),
                    &[cell(down, "Rotated heading text"), short()],
                )],
            ),
            (
                "rotated, exact height",
                vec![row_with(
                    &height("exact"),
                    &[cell(down, "Rotated heading text"), short()],
                )],
            ),
            (
                "rotated over two rows",
                vec![
                    row_with(
                        &height("atLeast"),
                        &[
                            cell(&format!("{merged}{down}"), "Rotated heading text over rows"),
                            cell("", &long),
                        ],
                    ),
                    row(&[cell("<w:vMerge/>", ""), cell("", &long)]),
                ],
            ),
            (
                "rotated, nested",
                vec![row(&[
                    turned(&nested(auto, "Alpha beta gamma delta"), down),
                    short(),
                ])],
            ),
            (
                "rotated, nested, exact height",
                vec![row_with(
                    &height("exact"),
                    &[
                        turned(&nested(auto, "Alpha beta gamma delta"), down),
                        short(),
                    ],
                )],
            ),
            ("nested", vec![row(&[nested(auto, "A"), short()])]),
            (
                "nested, wrapped",
                vec![row(&[nested(auto, "Alpha beta gamma delta"), short()])],
            ),
            ("nested, long", vec![row(&[nested(auto, &long), short()])]),
            (
                "nested, half",
                vec![row(&[nested(half, "Alpha beta gamma delta"), short()])],
            ),
            (
                "nested, stated",
                vec![row(&[nested(WIDTH, "Alpha beta gamma delta"), short()])],
            ),
            (
                "spanned",
                vec![
                    row(&[cell(r#"<w:gridSpan w:val="2"/>"#, "Over both columns")]),
                    row(&[short(), short()]),
                ],
            ),
            (
                "skipped in one row",
                vec![row(&[cell("", "I"), short()]), row_with(skip, &[short()])],
            ),
            (
                "skipped in every row",
                vec![row_with(skip, &[short()]), row_with(skip, &[short()])],
            ),
            (
                "skipped beside a long word",
                vec![row_with(skip, &[cell("", &word)])],
            ),
        ];
        for (name, rows) in rows {
            let open = Open::new(&table(&format!("{WIDTH}{style}"), &rows));
            let widths = open.engine.fitted_column_widths(&first()).unwrap().unwrap();
            assert!(!widths.is_empty(), "{name}, {style}");
            let ctx = EditCtx::local("", "");
            open.engine
                .doc()
                .fit_table_columns(&ctx, &first(), &widths)
                .unwrap();
            open.lay_out();
            let again = open.engine.fitted_column_widths(&first()).unwrap();
            if again != Some(Vec::new()) {
                changed.push(format!("{name}, {style}: {widths:?} then {again:?}"));
            }
        }
    }
    assert!(changed.is_empty(), "{changed:#?}");
}

#[test]
fn a_column_grows_until_its_nested_table_fits_on_one_line() {
    let inner = table(
        &format!(r#"<w:tblW w:w="0" w:type="auto"/>{BORDERS}{MARGINS}"#),
        &[row(&[cell("", "Alpha beta gamma delta"), cell("", "B")])],
    )
    .replace(r#"w:w="3000" w:type="dxa""#, r#"w:w="0" w:type="auto""#)
    .replace("\"3000\"", "\"1300\"");
    let rows = [row(&[holding(&inner), cell("", "Out")])];
    let open = Open::new(&table(&format!("{WIDTH}{BORDERS}{MARGINS}"), &rows));
    let nested = |open: &Open| open.measured()["rows"][0]["cells"][0]["blocks"][0].clone();
    assert_eq!(lines(&nested(&open), 0, 0), 2);
    open.fit(&first());
    assert_eq!(lines(&nested(&open), 0, 0), 1);
    assert!(columns(&open.measured()).iter().sum::<f64>() < TEXT_WIDTH);
}

#[test]
fn a_turned_cell_takes_the_width_of_its_lines() {
    for direction in ["btLr", "tbRl"] {
        let direction = format!(r#"<w:textDirection w:val="{direction}"/>"#);
        let text = "Alpha beta gamma delta";
        let fitted = |properties: &str| {
            let rows = [row(&[cell(properties, text), cell("", text)])];
            let open = Open::new(&table(&format!("{WIDTH}{BORDERS}{MARGINS}"), &rows));
            open.fit(&first());
            columns(&open.measured())
        };
        let (upright, turned) = (fitted(""), fitted(&direction));
        assert!(turned[0] < upright[0] / 3.0, "{turned:?} {upright:?}");
        assert!(
            (turned[1] - upright[1]).abs() < 1.5,
            "{turned:?} {upright:?}"
        );
    }
}

#[test]
fn a_table_in_a_turned_cell_is_fitted_along_the_height_of_the_row() {
    let down = r#"<w:textDirection w:val="btLr"/>"#;
    let style = format!("{WIDTH}{BORDERS}{MARGINS}");
    let text = "Alpha beta gamma delta epsilon zeta";
    let inner = table(&style, &[row(&[cell("", text), cell("", "B")])]);
    let fitted = |properties: &str| {
        let cells = [turned(&holding(&inner), down), cell("", "Out")];
        let open = Open::new(&table(&style, &[row_with(properties, &cells)]));
        open.fit(&TableLocator::new("body:t0:r0c0", 0));
        let nested = open.measured()["rows"][0]["cells"][0]["blocks"][0].clone();
        (columns(&nested).iter().sum::<f64>(), lines(&nested, 0, 0))
    };
    let (width, lines) = fitted("");
    assert!(width > 200.0 && width < TEXT_WIDTH, "{width}");
    assert_eq!(lines, 1);
    let (width, lines) = fitted(r#"<w:trHeight w:val="2400" w:hRule="exact"/>"#);
    assert!(width <= 160.5, "{width}");
    assert!(lines > 1);
}

#[test]
fn a_column_keeps_the_stated_width_of_its_nested_table_beside_long_text() {
    let long = "word ".repeat(80);
    for borders in ["", BORDERS] {
        let style = format!("{WIDTH}{borders}{MARGINS}");
        let inner = table(&style, &[row(&[cell("", "I"), cell("", "Word")])]);
        let open = Open::new(&table(&style, &[row(&[holding(&inner), cell("", &long)])]));
        open.fit(&first());
        let measured = open.measured();
        let nested: f64 = columns(&measured["rows"][0]["cells"][0]["blocks"][0])
            .iter()
            .sum();
        assert!((nested - 400.0).abs() < 0.5, "{nested}");
        let total: f64 = columns(&measured).iter().sum();
        assert!((total - TEXT_WIDTH).abs() < 0.2, "{total}");
    }
}

#[test]
fn a_cell_leaves_a_nested_table_of_half_its_width_room_for_one_line() {
    for (share, layout) in [(2500, "fixed"), (2500, "autofit"), (5000, "fixed")] {
        let inner = table(
            &format!(
                r#"<w:tblW w:w="{share}" w:type="pct"/><w:tblLayout w:type="{layout}"/>{MARGINS}"#
            ),
            &[row(&[cell("", "Alpha beta gamma delta")])],
        )
        .replacen(r#"<w:gridCol w:w="3000"/>"#, "", 1);
        let rows = [row(&[holding(&inner), cell("", "Out")])];
        let outer = table(
            &format!(r#"<w:tblW w:w="8000" w:type="dxa"/>{MARGINS}"#),
            &rows,
        )
        .replacen(
            r#"<w:gridCol w:w="3000"/>"#,
            r#"<w:gridCol w:w="5000"/>"#,
            1,
        )
        .replacen(
            r#"w:w="3000" w:type="dxa""#,
            r#"w:w="5000" w:type="dxa""#,
            1,
        );
        let open = Open::new(&outer);
        let nested = |open: &Open| open.measured()["rows"][0]["cells"][0]["blocks"][0].clone();
        assert_eq!(lines(&nested(&open), 0, 0), 1, "{share} {layout} before");
        open.fit(&first());
        assert_eq!(lines(&nested(&open), 0, 0), 1, "{share} {layout}");
        assert!(columns(&open.measured()).iter().sum::<f64>() < TEXT_WIDTH - 100.0);
    }
}

#[test]
fn a_nested_table_with_long_text_leaves_the_word_beside_it_whole() {
    let prose = "word ".repeat(80);
    for share in [2500, 5000] {
        let inner = table(
            &format!(r#"<w:tblW w:w="{share}" w:type="pct"/>{MARGINS}"#),
            &[row(&[cell("", prose.trim())])],
        )
        .replacen(r#"<w:gridCol w:w="3000"/>"#, "", 1);
        let rows = [row(&[holding(&inner), cell("", "UnbreakableHeaderWord")])];
        let open = Open::new(&table(&format!("{WIDTH}{MARGINS}"), &rows));
        assert_eq!(lines(&open.measured(), 0, 1), 1, "{share} before");
        open.fit(&first());
        assert_eq!(lines(&open.measured(), 0, 1), 1, "{share}");
        let nested = open.measured()["rows"][0]["cells"][0]["blocks"][0].clone();
        assert!(lines(&nested, 0, 0) > 1, "{share}");
    }
}

#[test]
fn an_indent_that_leaves_no_room_keeps_the_table_as_it_is() {
    for (indent, fits) in [(7000, true), (8900, false), (9999, false)] {
        let indent = format!(r#"{WIDTH}<w:tblInd w:w="{indent}" w:type="dxa"/>{BORDERS}"#);
        let open = Open::new(&table(&indent, &[row(&[cell("", "I"), cell("", "Word")])]));
        let widths = open.engine.fitted_column_widths(&first()).unwrap().unwrap();
        assert_eq!(!widths.is_empty(), fits, "{indent}: {widths:?}");
    }
}

#[test]
fn columns_every_row_skips_keep_their_width() {
    let skip = r#"<w:gridBefore w:val="1"/><w:wBefore w:w="3000" w:type="dxa"/>"#;
    let open = Open::new(&table(WIDTH, &[row_with(skip, &[cell("", "Word")])]));
    let widths = open.engine.fitted_column_widths(&first()).unwrap().unwrap();
    assert!(widths[0] == 3000.0 && widths[1] < 1000.0, "{widths:?}");
}

#[test]
fn a_nested_table_in_a_cell_without_room_stays_as_it_is() {
    let inner = table(WIDTH, &[row(&[cell("", "I"), cell("", "Word")])]);
    for (width, fits) in [(1500, true), (100, false)] {
        let outer = table(
            &format!(r#"<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>{MARGINS}"#),
            &[row(&[holding("INNER"), cell("", "Out")])],
        )
        .replacen("\"3000\"", &format!("\"{width}\""), 1)
        .replacen(
            r#"<w:tcW w:w="3000""#,
            &format!(r#"<w:tcW w:w="{width}""#),
            1,
        )
        .replace("INNER", &inner);
        let open = Open::new(&outer);
        let nested = TableLocator::new("body:t0:r0c0", 0);
        let widths = open.engine.fitted_column_widths(&nested).unwrap().unwrap();
        assert_eq!(!widths.is_empty(), fits, "{width}: {widths:?}");
    }
}

#[test]
fn an_empty_column_without_margins_has_the_same_width_wherever_it_is() {
    for cells in [
        [cell("", ""), cell("", "Two words")],
        [cell("", "Two words"), cell("", "")],
    ] {
        let empty = usize::from(cells[1] == cell("", ""));
        for borders in ["", BORDERS] {
            let style = format!("{WIDTH}{borders}{NO_MARGINS}");
            let open = Open::new(&table(&style, &[row(&cells)]));
            let widths = open.engine.fitted_column_widths(&first()).unwrap().unwrap();
            assert_eq!(widths[empty], 210.0, "{style}: {widths:?}");
            open.fit(&first());
        }
    }
}

#[test]
fn a_table_fits_the_column_that_the_text_carries_it_into() {
    let lines = "<w:p><w:r><w:t>Line</w:t></w:r></w:p>";
    let sentence = "A sentence that is about two hundred eighty";
    let rows = [row(&[cell("", "I"), cell("", sentence)])];
    for (left, right) in [(2250, 6000), (6000, 2250)] {
        let columns = format!(
            r#"<w:cols w:num="2" w:equalWidth="0"><w:col w:w="{left}" w:space="720"/><w:col w:w="{right}"/></w:cols>"#
        );
        let table = table(&format!("{WIDTH}{BORDERS}"), &rows);
        for before in [2, 60] {
            let body = format!("{}{table}{COLUMNS}{columns}", lines.repeat(before));
            let open = Open::new(&body);
            let widths = open.engine.fitted_column_widths(&first()).unwrap();
            let total: f64 = widths.unwrap().iter().sum();
            let column = f64::from(if before == 2 { left } else { right });
            assert!(total <= column + 2.0, "{total} in {column}");
            assert!(total > column.min(4000.0) - 200.0, "{total} in {column}");
        }
    }
}
