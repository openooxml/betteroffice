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

fn cell(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

fn hashed_money(workbook: &mut Workbook, at: &str, input: &str) {
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SheetId(0), cell(at), input, options)
        .unwrap();
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(cell(at), cell(at)),
            NumberFormatMutation::Custom {
                pattern: "$#,##0.00".into(),
            },
            options,
        )
        .unwrap();
}

#[test]
fn a_right_aligned_spill_names_the_cell_that_holds_the_text() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "x", options)
        .unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "A long label that cannot fit in the free columns to its left",
            options,
        )
        .unwrap();
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("D1"), cell("D1")),
            betteroffice_xlsx::StylePatch {
                horizontal_alignment: Some(betteroffice_xlsx::HorizontalAlignment::Right),
                ..Default::default()
            },
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "D1");
}

#[test]
fn a_narrower_column_reports_the_hashes_it_already_had() {
    let mut workbook = workbook();
    hashed_money(&mut workbook, "B7", "12345678901");
    let before = workbook.version();
    assert_eq!(workbook.check(CheckScope::All).unwrap().len(), 1);
    workbook
        .apply_ops(
            vec![Op::SetColWidth {
                sheet: SheetId(0),
                col: 1,
                width: Some(3.0),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::CellShowsHashes);
    assert!(found[0].preexisting);
}

#[test]
fn renaming_a_sheet_does_not_make_old_errors_new() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "=1/0", options)
        .unwrap();
    let before = workbook.version();
    assert_eq!(workbook.check(CheckScope::All).unwrap().len(), 1);
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed".into(),
            }],
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(
        found[0].kind,
        ProblemKind::FormulaError {
            code: "#DIV/0!".into()
        }
    );
    assert!(found[0].preexisting);
}

#[test]
fn formatting_one_sheet_leaves_the_other_untouched() {
    let mut first = betteroffice_xlsx::Sheet::new("First");
    first.set_cell(CellRef::new(0, 0), betteroffice_xlsx::Cell::default());
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![first, betteroffice_xlsx::Sheet::new("Second")],
        ..WorkbookModel::default()
    })
    .unwrap();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "=1/0", options)
        .unwrap();
    let before = workbook.version();
    assert_eq!(workbook.check(CheckScope::All).unwrap().len(), 1);
    workbook
        .edit_cell(SheetId(1), cell("A1"), "1", options)
        .unwrap();
    workbook
        .patch_range_style(
            SheetId(1),
            CellRange::new(cell("A1"), cell("A1")),
            betteroffice_xlsx::StylePatch {
                bold: Some(true),
                font_size: Some(17.0),
                ..Default::default()
            },
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert!(found.is_empty(), "{found:?}");
}

fn frozen(rows: u32, cols: u32, cells: &[(&str, &str)]) -> Workbook {
    let mut sheet = betteroffice_xlsx::Sheet::new("Data");
    sheet.freeze_pane = Some(betteroffice_xlsx::FreezePane::new(
        rows,
        cols,
        CellRef::new(rows, cols),
    ));
    for (at, text) in cells {
        sheet.set_cell(
            cell(at),
            betteroffice_xlsx::Cell {
                value: betteroffice_xlsx::CellValue::Text {
                    value: (*text).into(),
                },
                ..Default::default()
            },
        );
    }
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    workbook
        .register_font("Calibri", false, false, FONT)
        .unwrap();
    workbook
}

#[test]
fn a_frozen_header_on_a_tall_sheet_is_reported_once_at_its_own_cell() {
    let workbook = frozen(
        1,
        0,
        &[
            ("A1", "A long label that cannot fit in one default column"),
            ("B1", "x"),
            ("A400", "y"),
        ],
    );
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "A1");
}

#[test]
fn a_frozen_column_right_of_the_used_start_keeps_its_own_cells() {
    let workbook = frozen(
        0,
        2,
        &[
            ("B1", "A long label that cannot fit in one default column"),
            ("C1", "x"),
            ("D2", "A long label that cannot fit in one default column"),
            ("E2", "x"),
        ],
    );
    let found = workbook.check(CheckScope::All).unwrap();
    let mut cells: Vec<_> = found.iter().map(|problem| a1(&problem.anchor)).collect();
    cells.sort();
    assert_eq!(cells, ["B1", "D2"], "{found:?}");
}

#[test]
fn moving_a_cell_to_another_used_style_reports_its_problem_again() {
    let mut workbook = workbook();
    hashed_money(&mut workbook, "B7", "12345678901");
    let options = CalculationOptions::default();
    for at in ["A1", "C1"] {
        workbook
            .edit_cell(SheetId(0), cell(at), "1", options)
            .unwrap();
    }
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("C1"), cell("C1")),
            betteroffice_xlsx::StylePatch {
                bold: Some(true),
                ..Default::default()
            },
            options,
        )
        .unwrap();
    let sheet = workbook.sheet(SheetId(0)).unwrap();
    let a1_cell = betteroffice_xlsx::CellState {
        style: sheet.cell(cell("C1")).unwrap().style,
        ..sheet.cell(cell("A1")).unwrap().into()
    };
    let before = workbook.version();
    assert_eq!(workbook.check(CheckScope::All).unwrap().len(), 1);
    workbook
        .apply_ops(
            vec![Op::SetCell {
                sheet: SheetId(0),
                at: cell("A1"),
                cell: a1_cell,
            }],
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::ChangedSince(before)).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert!(found[0].preexisting);
}

#[test]
fn a_pending_proposal_leaves_the_committed_hashes_reported() {
    let mut workbook = workbook();
    hashed_money(&mut workbook, "B7", "12345678901");
    workbook
        .propose(
            betteroffice_xlsx::ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![betteroffice_xlsx::ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("B7"),
                    input: "1".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::CellShowsHashes);
    assert_eq!(a1(&found[0].anchor), "B7");
}

fn rich(sheet_data: &str) -> Workbook {
    let model = WorkbookModel {
        sheets: vec![betteroffice_xlsx::Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let sheet = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    sheet.1 = format!("<worksheet><sheetData>{sheet_data}</sheetData></worksheet>").into_bytes();
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    workbook
        .register_font("Calibri", false, false, FONT)
        .unwrap();
    workbook
}

#[test]
fn a_large_rich_text_run_is_measured_in_its_own_size() {
    let workbook = rich(
        r#"<row r="1" ht="90" customHeight="1"><c r="A1" t="inlineStr"><is><r><rPr><sz val="72"/></rPr><t>iiii</t></r></is></c><c r="B1" t="inlineStr"><is><t>x</t></is></c></row>"#,
    );
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "A1");
}

#[test]
fn a_cell_on_a_band_boundary_is_reported_once() {
    for (first_row_pt, row) in [(15.0, "101"), (22.5, "100")] {
        let label = format!("A{row}");
        let neighbour = format!("B{row}");
        let mut workbook = frozen(
            0,
            0,
            &[
                ("A1", "y"),
                (&label, "A long label that cannot fit in one default column"),
                (&neighbour, "x"),
                ("A400", "y"),
            ],
        );
        workbook
            .apply_ops(
                vec![Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 0,
                    height: Some(first_row_pt),
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        let found = workbook.check(CheckScope::All).unwrap();
        let cells: Vec<_> = found.iter().map(|problem| a1(&problem.anchor)).collect();
        assert_eq!(cells, [label.as_str()], "{found:?}");
    }
}

#[test]
fn a_wide_sheet_checks_every_row_of_a_band() {
    let mut cells = vec![
        ("A80", "A long label that cannot fit in one default column"),
        ("B80", "x"),
        ("A150", "y"),
    ];
    let far = CellRef::new(0, 4000).to_a1();
    cells.push((&far, "x"));
    let workbook = frozen(0, 0, &cells);
    let found = workbook.check(CheckScope::All).unwrap();
    let cells: Vec<_> = found.iter().map(|problem| a1(&problem.anchor)).collect();
    assert_eq!(cells, ["A80"], "{found:?}");
}

#[test]
fn centred_text_cut_off_on_its_blocked_side_is_reported() {
    let mut workbook = workbook();
    let options = CalculationOptions::default();
    workbook
        .edit_cell(SheetId(0), cell("B1"), "x", options)
        .unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("C1"),
            "A centred label wider than its column",
            options,
        )
        .unwrap();
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("C1"), cell("C1")),
            betteroffice_xlsx::StylePatch {
                horizontal_alignment: Some(betteroffice_xlsx::HorizontalAlignment::Center),
                ..Default::default()
            },
            options,
        )
        .unwrap();
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "C1");
}

#[test]
fn indented_text_pushed_past_its_cell_is_reported() {
    use xlsx_model::{Alignment, HAlign, Xf};
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        alignment: Some(Alignment {
            h: Some(HAlign::Left),
            indent: Some(15),
            ..Alignment::default()
        }),
        ..Xf::default()
    });
    let mut sheet = betteroffice_xlsx::Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        betteroffice_xlsx::Cell {
            value: betteroffice_xlsx::CellValue::Text {
                value: "Label".into(),
            },
            style: Some(1),
            ..Default::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        betteroffice_xlsx::Cell {
            value: betteroffice_xlsx::CellValue::Text { value: "x".into() },
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook
        .register_font("Calibri", false, false, FONT)
        .unwrap();
    let found = workbook.check(CheckScope::All).unwrap();
    assert_eq!(found.len(), 1, "{found:?}");
    assert_eq!(found[0].kind, ProblemKind::TextCutOff);
    assert_eq!(a1(&found[0].anchor), "A1");
}
