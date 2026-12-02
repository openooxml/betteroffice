#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, CheckError, CheckScope, Error, NumberFormatMutation,
    Op, ProblemKind, SheetId, Workbook, WorkbookModel, XlsxAnchor,
};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn workbook() -> Workbook {
    let mut sheet = betteroffice_xlsx::Sheet::new("Data");
    sheet.set_cell(CellRef::new(0, 0), betteroffice_xlsx::Cell::default());
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    for bold in [false, true] {
        workbook
            .register_font("Calibri", bold, false, FONT)
            .unwrap();
    }
    workbook
}

fn a1(anchor: &XlsxAnchor) -> &str {
    match anchor {
        XlsxAnchor::Cell { a1, .. } => a1,
        other => panic!("{other:?}"),
    }
}

#[test]
fn an_edit_that_widens_b7_reports_hashes_for_b7() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    let b7 = CellRef::parse_a1("B7").unwrap();
    workbook.edit_cell(SheetId(0), b7, "1", options).unwrap();
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(b7, b7),
            NumberFormatMutation::Custom {
                pattern: "$#,##0.00".into(),
            },
            options,
        )
        .unwrap();
    let before = workbook.version();
    assert!(workbook.check(CheckScope::All).unwrap().is_empty());

    workbook
        .edit_cell(SheetId(0), b7, "12345678901", options)
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::CellShowsHashes);
    assert_eq!(a1(&found[0].anchor), "B7");
    assert!(!found[0].preexisting);
}

#[test]
fn deleting_a_referenced_column_reports_each_dependent() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    for (cell, input) in [("A1", "4"), ("B1", "=A1*2"), ("B2", "=A1+5")] {
        workbook
            .edit_cell(SheetId(0), CellRef::parse_a1(cell).unwrap(), input, options)
            .unwrap();
    }
    let before = workbook.version();
    assert!(workbook.check(CheckScope::All).unwrap().is_empty());

    workbook
        .apply_ops(
            vec![Op::DeleteCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert_eq!(found.len(), 2, "{found:?}");
    for problem in &found {
        assert_eq!(
            problem.kind,
            ProblemKind::NewFormulaError {
                code: "#REF!".into()
            }
        );
    }
    let mut cells: Vec<_> = found.iter().map(|problem| a1(&problem.anchor)).collect();
    cells.sort();
    assert_eq!(cells, ["A1", "A2"]);
    assert!(
        workbook
            .check(CheckScope::All)
            .unwrap()
            .iter()
            .all(|problem| matches!(problem.kind, ProblemKind::FormulaError { .. }))
    );
}

#[test]
fn text_beside_a_filled_cell_is_cut_off() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(
            SheetId(0),
            CellRef::parse_a1("A1").unwrap(),
            "A long label that cannot fit in one default column",
            options,
        )
        .unwrap();
    assert!(workbook.check(CheckScope::All).unwrap().is_empty());
    workbook
        .edit_cell(SheetId(0), CellRef::parse_a1("B1").unwrap(), "x", options)
        .unwrap();
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "A1");
}

#[test]
fn checking_leaves_the_version_alone_and_unknown_versions_are_refused() {
    let workbook = workbook();
    let version = workbook.version();
    workbook.check(CheckScope::All).unwrap();
    assert_eq!(workbook.version(), version);
    let error = workbook
        .check(CheckScope::ChangedSince("nope".into()))
        .unwrap_err();
    assert!(matches!(
        error,
        Error::Check(CheckError::UnknownVersion { .. })
    ));
}
