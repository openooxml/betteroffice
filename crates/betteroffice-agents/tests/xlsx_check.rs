#![cfg(all(feature = "raster", feature = "fonts"))]

use betteroffice_agents::xlsx::Anchor;
use betteroffice_agents::{
    CheckBaseline, CheckRequest, CheckResult, Problem, ProblemKind, Severity, XlsxAgentWorkbook,
    attach_xlsx,
};
use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, CellValue, DefinedName, FreezePane,
    HorizontalAlignment, Hyperlink, NumberFormatMutation, Op, Sheet, SheetId, StylePatch,
    TextWrapping, Workbook, WorkbookModel, viewport_for_range,
};
use serde_json::json;

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const LONG: &str = "A long label that cannot fit in one default column";
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };

fn cell(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn range(a1: &str) -> CellRange {
    CellRange::parse_a1(a1).unwrap()
}

fn text(value: &str) -> Cell {
    Cell {
        value: CellValue::Text {
            value: value.into(),
        },
        ..Cell::default()
    }
}

fn attach(mut workbook: Workbook) -> XlsxAgentWorkbook {
    for bold in [false, true] {
        workbook
            .register_font("Calibri", bold, false, FONT)
            .unwrap();
    }
    attach_xlsx(workbook)
}

fn sheet(cells: &[(&str, &str)]) -> Sheet {
    let mut sheet = Sheet::new("Data");
    for (at, value) in cells {
        sheet.set_cell(cell(at), text(value));
    }
    sheet
}

fn workbook(sheet: Sheet) -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    };
    attach(Workbook::from_model(model).unwrap())
}

fn enter(book: &mut XlsxAgentWorkbook, at: &str, input: &str) {
    book.workbook_mut()
        .edit_cell(SheetId(0), cell(at), input, OPTIONS)
        .unwrap();
}

fn format(book: &mut XlsxAgentWorkbook, at: &str, pattern: &str) {
    let pattern = NumberFormatMutation::Custom {
        pattern: pattern.into(),
    };
    book.workbook_mut()
        .set_range_number_format(SheetId(0), range(at), pattern, OPTIONS)
        .unwrap();
}

fn align(book: &mut XlsxAgentWorkbook, at: &str, alignment: HorizontalAlignment) {
    let patch = StylePatch {
        horizontal_alignment: Some(alignment),
        ..StylePatch::default()
    };
    book.workbook_mut()
        .patch_range_style(SheetId(0), range(at), patch, OPTIONS)
        .unwrap();
}

fn check(book: &XlsxAgentWorkbook) -> CheckResult<Anchor> {
    book.check(&CheckRequest::default()).unwrap()
}

fn since(
    book: &XlsxAgentWorkbook,
    baseline: CheckBaseline<Anchor>,
) -> Vec<(ProblemKind, String, bool)> {
    let result = book
        .check(&CheckRequest {
            since: Some(baseline),
            ..CheckRequest::default()
        })
        .unwrap();
    let problems = result.problems.into_iter();
    problems
        .map(|it| (it.kind, it.reference.unwrap(), it.preexisting))
        .collect()
}

fn found(book: &XlsxAgentWorkbook) -> Vec<(ProblemKind, String)> {
    let problems = check(book).problems.into_iter();
    problems
        .map(|it| (it.kind, it.reference.unwrap_or_default()))
        .collect()
}

fn cut(cells: &[&str]) -> Vec<(ProblemKind, String)> {
    let cells = cells.iter();
    cells
        .map(|at| (ProblemKind::TextCutOff, format!("sheet:0!{at}")))
        .collect()
}

#[test]
fn an_edit_that_outgrows_its_cell_is_the_one_new_problem() {
    let mut book = workbook(sheet(&[("A1", LONG), ("B1", "x")]));
    enter(&mut book, "B7", "1");
    format(&mut book, "B7", "$#,##0.00");
    let before = check(&book);
    assert_eq!(before.total, 1);

    enter(&mut book, "B7", "12345678901");
    let request = CheckRequest {
        since: Some(before.baseline),
        ..CheckRequest::default()
    };
    let after = book.check(&request).unwrap();
    assert_eq!(after.problems.len(), 1, "{:?}", after.problems);
    let shown = serde_json::to_value(&after.problems[0]).unwrap();
    assert_eq!(shown["kind"], json!({ "type": "cellShowsHashes" }));
    assert_eq!(shown["ref"], "sheet:0!B7");
    assert_eq!(
        shown["anchor"],
        json!({ "sheet": "sheet:0", "range": "B7" })
    );
    assert_eq!(shown["severity"], "error");
    assert!(shown.get("preexisting").is_none() && shown.get("page").is_none());
    let problem: Problem<Anchor> = serde_json::from_value(shown).unwrap();
    assert_eq!(problem, after.problems[0]);

    let stored = serde_json::to_string(&after.baseline).unwrap();
    assert_eq!(since(&book, serde_json::from_str(&stored).unwrap()), []);
}

#[test]
fn a_problem_that_changed_is_reported_as_an_older_one() {
    let mut book = workbook(sheet(&[]));
    enter(&mut book, "B7", "12345678901");
    format(&mut book, "B7", "$#,##0.00");
    let before = check(&book).baseline;
    enter(&mut book, "B7", "22345678901");
    let hashes = ProblemKind::CellShowsHashes;
    assert_eq!(since(&book, before), [(hashes, "sheet:0!B7".into(), true)]);
}

#[test]
fn hashes_are_told_from_text_that_starts_with_one() {
    let mut data = sheet(&[("A1", "###")]);
    // Too narrow for a single `#`.
    data.col_widths.insert(2, 0.5);
    let mut book = workbook(data);
    enter(&mut book, "B1", "123456789012");
    enter(&mut book, "C1", "5");
    format(&mut book, "B1", "\"#\"0");
    // Not a date, and a zero that its format hides.
    enter(&mut book, "D1", "-5");
    format(&mut book, "D1", "m/d/yyyy");
    for (at, pattern) in [("E1", "0;(0);_)"), ("F1", "0;(0);_W_W_W_W_W_W_W_W")] {
        enter(&mut book, at, "0");
        format(&mut book, at, pattern);
    }
    let hashes =
        ["B1", "C1", "D1", "F1"].map(|at| (ProblemKind::CellShowsHashes, format!("sheet:0!{at}")));
    assert_eq!(found(&book), hashes);
}

#[test]
fn only_formulas_end_in_an_error() {
    let mut book = workbook(sheet(&[]));
    for (at, input) in [("A1", "4"), ("B1", "=A1*2"), ("C1", "#N/A")] {
        enter(&mut book, at, input);
    }
    let before = check(&book);
    assert_eq!(before.total, 0, "{:?}", before.problems);
    let delete = Op::DeleteCols {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    book.workbook_mut()
        .apply_ops(vec![delete], OPTIONS)
        .unwrap();
    let error = ProblemKind::FormulaError {
        code: "#REF!".into(),
    };
    assert_eq!(
        since(&book, before.baseline),
        [(error, "sheet:0!A1".into(), false)]
    );
}

#[test]
fn text_is_cut_off_where_it_meets_a_filled_cell() {
    let mut book = workbook(sheet(&[("A1", LONG)]));
    assert_eq!(found(&book), []);
    enter(&mut book, "B1", "x");
    assert_eq!(found(&book), cut(&["A1"]));

    let mut book = workbook(sheet(&[
        ("A1", "x"),
        ("C1", LONG),
        ("E3", "x"),
        ("F3", LONG),
    ]));
    align(&mut book, "C1", HorizontalAlignment::Right);
    align(&mut book, "F3", HorizontalAlignment::Center);
    assert_eq!(found(&book), cut(&["C1", "F3"]));

    let mut book = workbook(sheet(&[
        ("A1", LONG),
        ("B1", "x"),
        ("A2", "x"),
        ("B2", "x"),
    ]));
    let accounting = r##"_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)"##;
    format(&mut book, "A1", accounting);
    format(&mut book, "A2", accounting);
    assert_eq!(found(&book), cut(&["A1"]));
}

#[test]
fn the_label_of_a_link_in_an_empty_cell_can_be_cut_off() {
    let mut data = Sheet::new("Data");
    data.hyperlinks.push(Hyperlink {
        range: range("A1"),
        external_target: None,
        location: Some("Data!B2".into()),
        tooltip: None,
        display: Some(LONG.into()),
    });
    assert_eq!(found(&workbook(data)), cut(&["A1"]));
}

#[test]
fn a_problem_belongs_to_the_sheet_with_its_name() {
    let error = |name: &str| {
        let mut book = workbook(Sheet::new(name));
        enter(&mut book, "A1", "=1/0");
        book
    };
    let before = check(&error("Old")).baseline;
    assert_eq!(since(&error("Old"), before.clone()), []);
    let code = "#DIV/0!".into();
    let new = (
        ProblemKind::FormulaError { code },
        "sheet:0!A1".into(),
        false,
    );
    assert_eq!(since(&error("New"), before), [new]);
}

#[test]
fn a_shrunk_or_wrapped_text_is_not_cut_off() {
    let mut data = sheet(&[("B1", "x"), ("A2", LONG), ("B2", "x")]);
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.resize_with(2, Default::default);
    let alignment = &mut model.styles.cell_xfs[1].alignment;
    alignment.get_or_insert_default().shrink_to_fit = true;
    data.set_cell(
        cell("A1"),
        Cell {
            style: Some(1),
            ..text(LONG)
        },
    );
    model.sheets.push(data);
    let mut book = attach(Workbook::from_model(model).unwrap());
    let wrap = StylePatch {
        text_wrapping: Some(TextWrapping::Wrap),
        ..StylePatch::default()
    };
    book.workbook_mut()
        .patch_range_style(SheetId(0), range("A2"), wrap, OPTIONS)
        .unwrap();
    assert_eq!(found(&book), []);
}

#[test]
fn a_frozen_header_is_reported_once_at_its_own_cell() {
    let mut data = sheet(&[
        ("A1", LONG),
        ("B1", "x"),
        ("A9000", LONG),
        ("B9000", "x"),
        ("XFD9001", "x"),
    ]);
    data.freeze_pane = Some(FreezePane::new(1, 1, cell("B2")));
    let top = f64::from(viewport_for_range(&data, &Default::default(), range("A9000")).y);
    let result = check(&workbook(data));
    let places = result.problems.iter().map(|it| it.reference.as_deref());
    let places: Vec<_> = places.flatten().collect();
    assert_eq!(places, ["sheet:0!A1", "sheet:0!A9000"]);
    assert_eq!(result.problems[0].bounds.unwrap().y, 0.0);
    assert!((result.problems[1].bounds.unwrap().y - top).abs() < 1.0);
    assert_eq!(result.warnings, [""; 0]);
}

#[test]
fn a_merged_cell_is_named_by_its_first_cell() {
    let mut data = sheet(&[("B2", LONG)]);
    data.merges.push(range("B2:C4"));
    assert_eq!(found(&workbook(data.clone())), cut(&["B2"]));
    data.set_cell(cell("B6"), text(&LONG.repeat(8)));
    data.merges.push(range("B6:Z6"));
    data.row_heights.insert(1, 0.0);
    data.hidden_row_heights.insert(1, 15.0);
    let book = workbook(data);
    assert_eq!(found(&book), cut(&["B2", "B6"]));
    let anchor = Anchor {
        sheet: "Data".into(),
        range: "C4".into(),
    };
    let request = CheckRequest {
        anchors: Some(vec![anchor]),
        ..CheckRequest::default()
    };
    assert_eq!(book.check(&request).unwrap().total, 1);
}

#[test]
fn a_merge_past_the_measured_rows_is_named_by_its_first_cell() {
    let mut tall = sheet(&[("A1", LONG), ("D1", LONG), ("E1", "x")]);
    tall.merges.push(range("A1:B900000"));
    assert_eq!(found(&workbook(tall)), cut(&["A1", "D1"]));

    // Rows this wide are measured six at a time, and the frame shows a seventh.
    let mut centred = sheet(&[("A1", "x"), ("XFD6", "x"), ("A7", LONG)]);
    centred.merges.push(range("A7:C7"));
    let mut book = workbook(centred);
    align(&mut book, "A7", HorizontalAlignment::Center);
    assert_eq!(found(&book), cut(&["A7"]));
}

#[test]
fn what_the_check_does_not_look_at_is_said() {
    let unread = |book: &XlsxAgentWorkbook| {
        let mut warnings = check(book).warnings;
        warnings.retain(|it| it.starts_with("Not checked"));
        warnings
    };
    let mut data = sheet(&[("A1", LONG)]);
    data.hyperlinks.push(Hyperlink {
        range: range("B4"),
        external_target: None,
        location: Some("Data!Total".into()),
        tooltip: None,
        display: None,
    });
    let mut book = workbook(data);
    enter(&mut book, "C3", r##"=HYPERLINK("#Gone!A1","x")"##);
    let wrap = StylePatch {
        text_wrapping: Some(TextWrapping::Wrap),
        ..StylePatch::default()
    };
    book.workbook_mut()
        .patch_range_style(SheetId(0), range("A1"), wrap, OPTIONS)
        .unwrap();
    assert_eq!(
        unread(&book),
        [
            "Not checked: links made by formulas (places: 1, first: sheet:0!C3).",
            "Not checked: links to a name or to whole rows and columns of a sheet (places: 1, first: sheet:0!B4).",
            "Not checked: the height of wrapped, rotated, and stacked text (places: 1, first: sheet:0!A1).",
        ]
    );

    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let relationships = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/></Relationships>"#).into_bytes()
    };
    let mut names = parts.iter_mut();
    let types = names
        .find(|(path, _)| path == "[Content_Types].xml")
        .unwrap();
    let xml = String::from_utf8(types.1.clone()).unwrap();
    let drawing = r#"<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#;
    types.1 = xml.replace("</Types>", drawing).into_bytes();
    let part = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml");
    part.unwrap().1 = format!(r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{REL}"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>"#).into_bytes();
    parts.extend([
        (
            "xl/worksheets/_rels/sheet1.xml.rels".into(),
            relationships("rIdDrawing", "drawing", "../drawings/drawing1.xml"),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels".into(),
            relationships("rIdImage", "image", "../media/image1.png"),
        ),
        (
            "xl/drawings/drawing1.xml".into(),
            format!(r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImage"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#).into_bytes(),
        ),
        ("xl/media/image1.png".into(), b"no picture".to_vec()),
    ]);
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let book = attach(Workbook::open(&bytes).unwrap());
    let pictures = "Not checked: whether pictures can be drawn (places: 1, first: sheet \"Data\").";
    assert_eq!(unread(&book), [pictures]);
}

#[test]
fn rich_text_is_measured_in_its_own_size() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let mut names = parts.iter_mut();
    let part = names.find(|(path, _)| path == "xl/worksheets/sheet1.xml");
    part.unwrap().1 = br#"<worksheet><sheetData><row r="1" ht="90" customHeight="1"><c r="A1" t="inlineStr"><is><r><rPr><sz val="72"/></rPr><t>iiii</t></r></is></c><c r="B1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>"#.to_vec();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let book = attach(Workbook::open(&bytes).unwrap());
    assert_eq!(found(&book), cut(&["A1"]));
}

#[test]
fn a_link_is_broken_when_its_place_is_gone() {
    let mut data = sheet(&[("A9", "target")]);
    for (row, location) in [
        "Data!A9",
        "'data'!A9:B9",
        "a9",
        "Old!A1",
        "Data!#REF!",
        "Nowhere",
    ]
    .into_iter()
    .enumerate()
    {
        let at = CellRef::new(row as u32, 0);
        data.hyperlinks.push(Hyperlink {
            range: CellRange::new(at, at),
            external_target: None,
            location: Some(location.into()),
            tooltip: None,
            display: None,
        });
    }
    let broken = ["A4", "A5", "A6"].map(|at| (ProblemKind::BrokenLink, format!("sheet:0!{at}")));
    assert_eq!(found(&workbook(data)), broken);

    let mut data = Sheet::new("Data");
    let mut names = Vec::new();
    for (row, (name, formula, sheet)) in [
        ("Fine", "Data!$A$1", None),
        ("Lost", "#REF!", None),
        ("Elsewhere", "Other!$A$1", Some(SheetId(1))),
        ("Here", "Data!$A$1", Some(SheetId(0))),
        ("Cells", "'My data'!#REF!", None),
        ("Quoted", "'#REF! kept'!$A$1", None),
        ("Text", r##"IF(Data!$A$1="O'Brien",#REF!,Data!$B$1)"##, None),
    ]
    .into_iter()
    .enumerate()
    {
        let at = CellRef::new(row as u32, 0);
        data.hyperlinks.push(Hyperlink {
            range: CellRange::new(at, at),
            external_target: None,
            location: Some(name.to_uppercase()),
            tooltip: None,
            display: None,
        });
        names.push(DefinedName {
            name: name.into(),
            formula: formula.into(),
            local_sheet: sheet,
            hidden: false,
        });
    }
    let model = WorkbookModel {
        sheets: vec![data, Sheet::new("Other"), Sheet::new("#REF! kept")],
        defined_names: names,
        ..WorkbookModel::default()
    };
    let book = attach(Workbook::from_model(model).unwrap());
    let broken = ["A2", "A3", "A5"].map(|at| (ProblemKind::BrokenLink, format!("sheet:0!{at}")));
    assert_eq!(found(&book), broken);
    let unsure = "Not checked: links to names whose formula may have lost its cells (places: 2, first: sheet:0!A6).";
    let warnings = check(&book).warnings;
    assert!(warnings.iter().any(|it| it == unsure), "{warnings:?}");
}

#[test]
fn anchors_and_options_bound_the_check() {
    let cells = [("A1", LONG), ("B1", "x"), ("A5", LONG), ("B5", "x")];
    let book = workbook(sheet(&cells));
    let scoped = |sheet: &str, range: &str| CheckRequest {
        anchors: Some(vec![Anchor {
            sheet: sheet.into(),
            range: range.into(),
        }]),
        ..CheckRequest::default()
    };
    let result = book.check(&scoped("Data", "A3:C9")).unwrap();
    assert_eq!(result.problems.len(), 1);
    assert_eq!(result.problems[0].reference.as_deref(), Some("sheet:0!A5"));
    assert_eq!(result.problems[0].severity, Severity::Warning);

    let code = |request: &CheckRequest<Anchor>| book.check(request).unwrap_err().code;
    assert_eq!(code(&scoped("Gone", "A1")), "UNKNOWN_SHEET");
    assert_eq!(code(&scoped("Data", "9A")), "INVALID_RANGE");

    let mut wide = CheckRequest::default();
    wide.options.bounds_tolerance_pt = 1_000.0;
    let relaxed = book.check(&wide).unwrap();
    assert_eq!(relaxed.total, 0);
    let mut later = CheckRequest {
        since: Some(relaxed.baseline),
        ..CheckRequest::default()
    };
    assert_eq!(code(&later), "INVALID_ARGUMENT");
    later.since = Some(result.baseline);
    assert_eq!(code(&later), "INVALID_ARGUMENT");
    wide.options.bounds_tolerance_pt = f64::NAN;
    assert_eq!(code(&wide), "INVALID_ARGUMENT");
    let unknown = json!({ "options": { "tolerance": 1 } });
    assert!(serde_json::from_value::<CheckRequest<Anchor>>(unknown).is_err());
}

#[test]
fn a_pending_proposal_changes_nothing_in_the_check() {
    let mut book = workbook(sheet(&[("A1", LONG), ("B1", "x")]));
    let before = check(&book);
    let request = json!({
        "author": "Agent",
        "edits": [{ "sheet": "Data", "cell": "A1", "input": "short" }]
    });
    book.propose_cells(serde_json::from_value(request).unwrap())
        .unwrap();
    let after = check(&book);
    assert_eq!(after.problems, before.problems);
    assert_eq!(after.version, before.version);
}

#[test]
fn a_stand_in_font_is_named_once_with_a_warning() {
    let mut book = workbook(sheet(&[("A1", "one"), ("A3", "three")]));
    let patch = StylePatch {
        font_family: Some("No Such Face".into()),
        ..StylePatch::default()
    };
    book.workbook_mut()
        .patch_range_style(SheetId(0), range("A1:A3"), patch, OPTIONS)
        .unwrap();
    let result = check(&book);
    let fonts = result.problems.iter().filter(|problem| {
        matches!(&problem.kind, ProblemKind::FontSubstituted { requested, .. } if requested == "No Such Face")
    });
    assert_eq!(fonts.count(), 1, "{:?}", result.problems);
    assert_eq!(result.warnings.len(), 1);
}
