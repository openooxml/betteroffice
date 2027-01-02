//! SUBTOTAL/AGGREGATE ignore cells in their references whose own formula
//! contains a SUBTOTAL or AGGREGATE call, so a grand total over group
//! subtotals does not double count. both leave out rows that are not visible.

use xlsx_calc::{EvalContext, evaluate, parse_formula, rebuild_and_recalc_all, recalc_after};
use xlsx_model::{
    AutoFilter, Cell, CellRange, CellRef, CellValue, DefinedName, ErrorValue, Sheet, SheetId,
    Table, Workbook,
};

fn n(v: f64) -> CellValue {
    CellValue::Number { value: v }
}

fn e(v: ErrorValue) -> CellValue {
    CellValue::Error { value: v }
}

fn a1(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn plain(value: CellValue) -> Cell {
    Cell {
        value,
        ..Cell::default()
    }
}

/// a formula cell carrying the cached value excel would have stored for it.
fn formula(cached: CellValue, src: &str) -> Cell {
    Cell {
        value: cached,
        formula: Some(src.into()),
        ..Cell::default()
    }
}

fn workbook(sheet: &str, cells: &[(&str, Cell)]) -> Workbook {
    let mut wb = Workbook::default();
    let mut s = Sheet::new(sheet);
    for (address, cell) in cells {
        s.set_cell(a1(address), cell.clone());
    }
    wb.sheets.push(s);
    wb
}

fn eval_in(wb: &Workbook, src: &str) -> CellValue {
    evaluate(
        &parse_formula(src).expect("parse"),
        &EvalContext::new(wb, SheetId(0)),
    )
}

fn check_in(wb: &Workbook, cases: &[(&str, CellValue)]) {
    for (src, want) in cases {
        assert_eq!(eval_in(wb, src), *want, "formula {src:?}");
    }
}

/// the workbook from the report: detail rows summing to 1,608, with a group
/// subtotal after each group also summing to 1,608. a grand total that reads
/// every cell therefore reports 3,216 instead of 1,608.
fn grouped() -> Workbook {
    workbook(
        "Sheet1",
        &[
            ("A1", plain(n(500.0))),
            ("A2", plain(n(300.0))),
            ("A3", plain(n(200.0))),
            ("A4", formula(n(1000.0), "SUBTOTAL(9,A1:A3)")),
            ("A5", plain(n(100.0))),
            ("A6", plain(n(200.0))),
            ("A7", plain(n(8.0))),
            ("A8", formula(n(308.0), "SUBTOTAL(9,A5:A7)")),
            ("A9", plain(n(300.0))),
            ("A10", formula(n(300.0), "SUBTOTAL(9,A9:A9)")),
        ],
    )
}

#[test]
fn a_grand_subtotal_skips_the_group_subtotals_it_covers() {
    let wb = grouped();
    let detail_total = 500.0 + 300.0 + 200.0 + 100.0 + 200.0 + 8.0 + 300.0;
    assert_eq!(detail_total, 1608.0);
    check_in(
        &wb,
        &[
            ("SUBTOTAL(9,A1:A10)", n(detail_total)),
            ("SUBTOTAL(109,A1:A10)", n(detail_total)),
            ("SUBTOTAL(9,A1:A4)", n(1000.0)),
            // a single nested cell read through a 1x1 reference is skipped too
            ("SUBTOTAL(9,A4)", n(0.0)),
            // literal and computed arguments are not cells, so never skipped
            ("SUBTOTAL(9,A1:A3,5)", n(1005.0)),
            ("SUBTOTAL(9,{10,20})", n(30.0)),
        ],
    );
}

#[test]
fn subtotal_109_and_101_average_skip_nested_cells() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            ("A2", plain(n(20.0))),
            ("A3", plain(n(30.0))),
            ("A4", formula(n(60.0), "SUBTOTAL(9,A1:A3)")),
        ],
    );
    check_in(
        &wb,
        &[
            ("SUBTOTAL(109,A1:A4)", n(60.0)),
            ("SUBTOTAL(1,A1:A4)", n(20.0)),
            ("SUBTOTAL(101,A1:A4)", n(20.0)),
        ],
    );
}

#[test]
fn count_and_counta_skip_nested_cells() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            (
                "A2",
                plain(CellValue::Text {
                    value: "label".into(),
                }),
            ),
            ("A3", plain(n(30.0))),
            ("A4", formula(n(40.0), "SUBTOTAL(9,A1:A3)")),
        ],
    );
    check_in(
        &wb,
        &[
            // COUNT sees only the two detail numbers, not the nested result
            ("SUBTOTAL(2,A1:A4)", n(2.0)),
            ("SUBTOTAL(102,A1:A4)", n(2.0)),
            // COUNTA sees the details including the label, not the nested cell
            ("SUBTOTAL(3,A1:A4)", n(3.0)),
            ("SUBTOTAL(103,A1:A4)", n(3.0)),
        ],
    );
}

#[test]
fn a_subtotal_call_anywhere_in_a_formula_marks_the_cell_nested() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            ("A2", plain(n(20.0))),
            // SUBTOTAL under an operator still marks the cell
            ("A3", formula(n(60.0), "SUBTOTAL(9,A1:A2)*2")),
            // and so does SUBTOTAL in a branch, and a nested AGGREGATE
            ("A4", formula(n(30.0), "IF(TRUE,SUBTOTAL(9,A1:A2),0)")),
            ("A5", formula(n(30.0), "AGGREGATE(9,4,A1:A2)")),
            // a plain SUM formula is an ordinary computed cell: it counts
            ("A6", formula(n(30.0), "SUM(A1:A2)")),
        ],
    );
    check_in(
        &wb,
        &[
            ("SUBTOTAL(9,A1:A6)", n(60.0)),
            ("AGGREGATE(9,0,A1:A6)", n(60.0)),
        ],
    );
}

#[test]
fn a_cross_sheet_range_skips_nested_cells_on_that_sheet() {
    let mut wb = workbook("Sheet1", &[]);
    let mut data = Sheet::new("Data");
    for (address, cell) in [
        ("A1", plain(n(5.0))),
        ("A2", plain(n(7.0))),
        ("A3", formula(n(12.0), "SUBTOTAL(9,A1:A2)")),
        ("A4", plain(n(8.0))),
    ] {
        data.set_cell(a1(address), cell);
    }
    wb.sheets.push(data);
    check_in(
        &wb,
        &[
            ("SUBTOTAL(9,Data!A1:A4)", n(20.0)),
            ("AGGREGATE(9,0,Data!A1:A4)", n(20.0)),
            ("AGGREGATE(9,4,Data!A1:A4)", n(32.0)),
        ],
    );
}

#[test]
fn aggregate_options_decide_whether_nested_cells_count() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            ("A2", plain(n(20.0))),
            ("A3", formula(n(30.0), "SUBTOTAL(9,A1:A2)")),
            (
                "A4",
                formula(
                    CellValue::Error {
                        value: ErrorValue::Div0,
                    },
                    "1/0",
                ),
            ),
        ],
    );
    check_in(
        &wb,
        &[
            // options 0-3 ignore nested subtotals
            ("AGGREGATE(9,0,A1:A3)", n(30.0)),
            ("AGGREGATE(9,1,A1:A3)", n(30.0)),
            // an omitted options argument reads as 0
            ("AGGREGATE(9,,A1:A3)", n(30.0)),
            // options 4-7 include them
            ("AGGREGATE(9,4,A1:A3)", n(60.0)),
            ("AGGREGATE(9,5,A1:A3)", n(60.0)),
            // option 6 includes nested cells and ignores the error cell
            ("AGGREGATE(9,6,A1:A4)", n(60.0)),
            ("AGGREGATE(9,7,A1:A4)", n(60.0)),
            // options 2 and 3 ignore nested cells and the error cell
            ("AGGREGATE(9,2,A1:A4)", n(30.0)),
            ("AGGREGATE(9,3,A1:A4)", n(30.0)),
        ],
    );
}

#[test]
fn aggregate_large_over_a_reference_applies_the_same_rule() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            ("A2", plain(n(20.0))),
            ("A3", formula(n(30.0), "SUBTOTAL(9,A1:A2)")),
            ("A4", plain(n(5.0))),
        ],
    );
    check_in(
        &wb,
        &[
            // reference form, option 6: the nested subtotal is the largest cell
            ("AGGREGATE(14,6,A1:A4,1)", n(30.0)),
            // reference form, option 0: it is skipped, so 20 is largest
            ("AGGREGATE(14,0,A1:A4,1)", n(20.0)),
            ("AGGREGATE(15,0,A1:A4,1)", n(5.0)),
            // array form: a computed array has no cells to skip
            ("AGGREGATE(14,6,{10,30,20},1)", n(30.0)),
            ("AGGREGATE(14,0,A1:A4*1,1)", n(30.0)),
        ],
    );
}

#[test]
fn unions_and_defined_names_that_resolve_to_references_skip_nested_cells() {
    let mut wb = grouped();
    wb.defined_names.push(DefinedName {
        name: "Block".into(),
        formula: "Sheet1!$A$1:$A$10".into(),
        local_sheet: None,
        hidden: false,
    });
    check_in(
        &wb,
        &[
            ("SUBTOTAL(9,(A1:A4,A5:A8))", n(1308.0)),
            ("SUBTOTAL(9,Block)", n(1608.0)),
            ("AGGREGATE(9,0,Block)", n(1608.0)),
        ],
    );
}

#[test]
fn editing_a_nested_subtotals_input_updates_the_grand_total() {
    let mut wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(500.0))),
            ("A2", plain(n(300.0))),
            ("A3", plain(n(200.0))),
            ("A4", formula(CellValue::Empty, "SUBTOTAL(9,A1:A3)")),
            ("A5", plain(n(100.0))),
            ("A6", plain(n(200.0))),
            ("A7", plain(n(8.0))),
            ("A8", formula(CellValue::Empty, "SUBTOTAL(9,A5:A7)")),
            ("A9", plain(n(300.0))),
            ("A10", formula(CellValue::Empty, "SUBTOTAL(9,A9:A9)")),
            ("A11", formula(CellValue::Empty, "SUBTOTAL(9,A1:A10)")),
        ],
    );
    let (mut graph, _) = rebuild_and_recalc_all(&mut wb, None);
    let value = |wb: &Workbook, address: &str| {
        wb.sheet(SheetId(0))
            .unwrap()
            .cell(a1(address))
            .unwrap()
            .value
            .clone()
    };
    assert_eq!(value(&wb, "A4"), n(1000.0));
    assert_eq!(value(&wb, "A11"), n(1608.0));

    wb.sheet_mut(SheetId(0))
        .unwrap()
        .set_cell(a1("A1"), plain(n(600.0)));
    recalc_after(&mut wb, &mut graph, &[(SheetId(0), a1("A1"))], None);
    assert_eq!(value(&wb, "A4"), n(1100.0));
    assert_eq!(value(&wb, "A11"), n(1708.0));
}

#[test]
fn aggregate_ranked_codes_need_exactly_an_array_and_a_k() {
    let wb = workbook(
        "Sheet1",
        &[
            ("A1", plain(n(10.0))),
            ("A2", plain(n(20.0))),
            ("B1", plain(n(5.0))),
            ("B2", plain(n(35.0))),
        ],
    );
    check_in(
        &wb,
        &[
            // codes 14-19 take exactly (array, k) after the options, as the
            // standalone LARGE/SMALL/PERCENTILE/QUARTILE do
            ("AGGREGATE(14,0,A1:A2)", e(ErrorValue::Value)),
            ("AGGREGATE(14,0,A1:A2,B1:B2,1)", e(ErrorValue::Value)),
            ("AGGREGATE(15,0,A1:A2,B1:B2,1)", e(ErrorValue::Value)),
            ("AGGREGATE(16,0,A1:A2,B1:B2,0.5)", e(ErrorValue::Value)),
            ("AGGREGATE(17,0,A1:A2,B1:B2,2)", e(ErrorValue::Value)),
            ("AGGREGATE(15,0,A1:A2)", e(ErrorValue::Value)),
            ("AGGREGATE(16,0,A1:A2)", e(ErrorValue::Value)),
            ("AGGREGATE(17,0,A1:A2)", e(ErrorValue::Value)),
        ],
    );
    // an option that ignores errors does not make up for the arguments
    for code in 14..=19 {
        for rest in ["A1:A2", "A1:A2,B1:B2,1"] {
            let formula = format!("AGGREGATE({code},6,{rest})");
            check_in(&wb, &[(&formula, e(ErrorValue::Value))]);
        }
    }
}

/// 1 to 6 in B2:B7 and an error in B8; rows 3, 7 and 8 are hidden.
fn hidden_rows(filter: Option<&str>) -> Workbook {
    let mut wb = workbook(
        "Data",
        &[
            ("B2", plain(n(1.0))),
            ("B3", plain(n(2.0))),
            ("B4", plain(n(3.0))),
            ("B5", plain(n(4.0))),
            ("B6", plain(n(5.0))),
            ("B7", plain(n(6.0))),
            ("B8", plain(e(ErrorValue::Div0))),
        ],
    );
    let sheet = &mut wb.sheets[0];
    for row in [2, 6, 7] {
        sheet.row_heights.insert(row, 0.0);
    }
    sheet.auto_filter = filter.map(|criteria| AutoFilter {
        range: CellRange::parse_a1("A1:B5").unwrap(),
        raw_xml: Some(format!(
            r#"<autoFilter ref="A1:B5">{criteria}</autoFilter>"#
        )),
        source_count: 1,
        filter_columns: vec![1],
        has_sort_state: false,
    });
    wb
}

const CHOSEN: &str =
    r#"<filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn>"#;

#[test]
fn the_100_series_and_odd_options_leave_out_every_hidden_row() {
    for filter in [None, Some(CHOSEN)] {
        check_in(
            &hidden_rows(filter),
            &[
                ("SUBTOTAL(109,B2:B8)", n(13.0)),
                ("SUBTOTAL(101,B2:B8)", n(3.25)),
                ("SUBTOTAL(102,B2:B8)", n(4.0)),
                ("SUBTOTAL(103,B2:B8)", n(4.0)),
                ("SUBTOTAL(104,B2:B8)", n(5.0)),
                ("SUBTOTAL(109,B:B)", n(13.0)),
                ("SUBTOTAL(109,B3,B7:B8)", n(0.0)),
                ("AGGREGATE(9,1,B2:B8)", n(13.0)),
                ("AGGREGATE(9,3,B2:B8)", n(13.0)),
                ("AGGREGATE(9,5,B2:B8)", n(13.0)),
                ("AGGREGATE(9,7,B2:B8)", n(13.0)),
                ("AGGREGATE(14,5,B2:B8,1)", n(5.0)),
                ("AGGREGATE(16,7,B2:B8,1)", n(5.0)),
            ],
        );
    }
}

#[test]
fn even_options_count_hidden_rows() {
    for filter in [None, Some(CHOSEN)] {
        check_in(
            &hidden_rows(filter),
            &[
                ("AGGREGATE(9,4,B2:B7)", n(21.0)),
                ("AGGREGATE(9,0,B2:B7)", n(21.0)),
                ("AGGREGATE(9,6,B2:B8)", n(21.0)),
                ("AGGREGATE(9,4,B2:B8)", e(ErrorValue::Div0)),
            ],
        );
    }
}

#[test]
fn one_to_eleven_leave_out_every_hidden_row_once_a_filter_is_on() {
    let button = r#"<filterColumn colId="1" hiddenButton="1"/>"#;
    let sorted = r#"<sortState ref="A2:B5"><sortCondition ref="B2:B5" customList="filters,top10"/></sortState>"#;
    for filter in [None, Some(button), Some(sorted)] {
        check_in(
            &hidden_rows(filter),
            &[
                ("SUBTOTAL(9,B2:B7)", n(21.0)),
                ("SUBTOTAL(9,B2:B8)", e(ErrorValue::Div0)),
            ],
        );
    }
    check_in(
        &hidden_rows(Some(CHOSEN)),
        &[
            ("SUBTOTAL(9,B2:B5)", n(8.0)),
            ("SUBTOTAL(2,B2:B5)", n(3.0)),
            // row 7 is hidden too, outside the filter's range
            ("SUBTOTAL(9,B2:B7)", n(13.0)),
            ("SUBTOTAL(9,B7)", n(0.0)),
        ],
    );
}

/// what Excel 16.118 answers in one workbook: table Sales over Data!A1:B7, table Costs over
/// Data!A12:B16, two plain numbers between them and two below the list Plain!A1:B5.
const ASKED: [&str; 20] = [
    "SUBTOTAL(9,Sales[Amount])",
    "SUBTOTAL(109,Sales[Amount])",
    "SUBTOTAL(3,Sales[Amount])",
    "SUBTOTAL(103,Sales[Amount])",
    "AGGREGATE(9,4,Sales[Amount])",
    "AGGREGATE(9,5,Sales[Amount])",
    "AGGREGATE(9,7,Sales[Amount])",
    "SUBTOTAL(9,Data!B2:B7)",
    "SUBTOTAL(9,Data!B2:B16)",
    "SUBTOTAL(109,Data!B2:B16)",
    "SUBTOTAL(9,Costs[Cost])",
    "SUBTOTAL(9,Data!B9:B10)",
    "SUBTOTAL(1,Sales[Amount])",
    "SUM(Sales[Amount])",
    "SUBTOTAL(9,Plain!B2:B5)",
    "SUBTOTAL(109,Plain!B2:B5)",
    "SUBTOTAL(9,Plain!B8:B9)",
    "SUBTOTAL(109,Plain!B8:B9)",
    "AGGREGATE(9,4,Data!B9:B10)",
    "AGGREGATE(9,5,Data!B9:B10)",
];

/// the workbook with the filters of Sales, Costs and Plain on or off and these rows hidden.
fn asked([sales, costs, plain]: [bool; 3], data_hidden: &[u32], plain_hidden: &[u32]) -> Workbook {
    let amounts = |cells: &[(u32, f64)]| -> Vec<(String, Cell)> {
        let each = cells
            .iter()
            .map(|&(row, value)| (format!("B{row}"), plain_number(value)));
        each.collect()
    };
    let data = [
        (2, 1.0),
        (3, 2.0),
        (4, 4.0),
        (5, 8.0),
        (6, 16.0),
        (7, 32.0),
        (9, 100.0),
        (10, 200.0),
        (13, 1000.0),
        (14, 2000.0),
        (15, 4000.0),
        (16, 8000.0),
    ];
    let list = [(2, 1.0), (3, 2.0), (4, 4.0), (5, 8.0), (8, 10.0), (9, 20.0)];
    let mut wb = Workbook::default();
    for (name, cells, hidden) in [
        ("Data", &data[..], data_hidden),
        ("Plain", &list[..], plain_hidden),
    ] {
        let mut sheet = Sheet::new(name);
        for (at, cell) in amounts(cells) {
            sheet.set_cell(a1(&at), cell);
        }
        sheet
            .row_heights
            .extend(hidden.iter().map(|row| (row - 1, 0.0)));
        wb.sheets.push(sheet);
    }
    if plain {
        wb.sheets[1].auto_filter = hidden_rows(Some(CHOSEN)).sheets[0].auto_filter.clone();
    }
    for (name, range, column, filtered) in [
        ("Sales", "A1:B7", "Amount", sales),
        ("Costs", "A12:B16", "Cost", costs),
    ] {
        wb.tables.push(Table {
            name: name.into(),
            sheet: SheetId(0),
            range: CellRange::parse_a1(range).unwrap(),
            header_rows: 1,
            totals_rows: 0,
            columns: vec!["Kind".into(), column.into()],
            style: Vec::new(),
            created: None,
            filtered,
        });
    }
    wb
}

fn plain_number(value: f64) -> Cell {
    plain(n(value))
}

#[test]
fn totals_over_hidden_rows_are_those_of_excel() {
    for (filters, data, list, answers) in [
        (
            [false; 3],
            &[][..],
            &[][..],
            "63 63 6 6 63 63 63 63 15363 15363 15000 300 10.5 63 15 15 30 30 300 300",
        ),
        // rows 10 and 4 hidden by hand, without and with a filter on the sheet
        (
            [false; 3],
            &[10],
            &[],
            "63 63 6 6 63 63 63 63 15363 15163 15000 300 10.5 63 15 15 30 30 300 100",
        ),
        (
            [true, false, false],
            &[3, 5, 7, 10],
            &[],
            "21 21 3 3 63 21 21 21 15121 15121 15000 100 7 63 15 15 30 30 300 100",
        ),
        (
            [false; 3],
            &[4],
            &[],
            "63 59 6 5 63 59 59 63 15363 15359 15000 300 10.5 63 15 15 30 30 300 300",
        ),
        (
            [false, true, false],
            &[4, 14, 16],
            &[],
            "59 59 5 5 63 59 59 59 5359 5359 5000 300 11.8 63 15 15 30 30 300 300",
        ),
        (
            [true, true, false],
            &[3, 5, 7, 14, 16],
            &[],
            "21 21 3 3 63 21 21 21 5321 5321 5000 300 7 63 15 15 30 30 300 300",
        ),
        // a filter that hides nothing
        (
            [true, false, false],
            &[10],
            &[],
            "63 63 6 6 63 63 63 63 15163 15163 15000 100 10.5 63 15 15 30 30 300 100",
        ),
        // the other sheet, without and with a filter of its own
        (
            [false; 3],
            &[],
            &[9],
            "63 63 6 6 63 63 63 63 15363 15363 15000 300 10.5 63 15 15 30 10 300 300",
        ),
        (
            [false, false, true],
            &[10],
            &[3, 5, 9],
            "63 63 6 6 63 63 63 63 15363 15163 15000 300 10.5 63 5 5 10 10 300 100",
        ),
        (
            [true, false, true],
            &[3, 4, 5, 7, 10],
            &[3, 5, 9],
            "17 17 2 2 63 17 17 17 15117 15117 15000 100 8.5 63 5 5 10 10 300 100",
        ),
        // a filter on the one sheet, rows hidden by hand on the other
        (
            [true, false, false],
            &[3, 5, 7],
            &[3, 9],
            "21 21 3 3 63 21 21 21 15321 15321 15000 300 7 63 15 13 30 10 300 300",
        ),
        (
            [false, false, true],
            &[4, 10],
            &[3, 5],
            "63 59 6 5 63 59 59 63 15363 15159 15000 300 10.5 63 5 5 30 30 300 100",
        ),
    ] {
        let wb = asked(filters, data, list);
        let answers = answers.split(' ').map(|answer| n(answer.parse().unwrap()));
        let cases: Vec<_> = ASKED.into_iter().zip(answers).collect();
        assert_eq!(cases.len(), ASKED.len());
        check_in(&wb, &cases);
    }
}

#[test]
fn a_hidden_column_and_a_computed_array_count() {
    let mut wb = hidden_rows(None);
    wb.sheets[0].col_widths.insert(1, 0.0);
    check_in(
        &wb,
        &[
            ("SUBTOTAL(109,B2:B7)", n(13.0)),
            ("AGGREGATE(14,5,B2:B7*1,1)", n(6.0)),
        ],
    );
}

/// one recalculation of many totals reads the hidden rows of a sheet once.
#[test]
fn totals_over_parts_of_a_sheet_leave_out_their_own_hidden_rows() {
    let mut wb = hidden_rows(None);
    let cases = [
        ("D1", "SUBTOTAL(109,B2:B3)", 1.0),
        ("D2", "SUBTOTAL(109,B4:B6)", 12.0),
        ("D3", "SUBTOTAL(109,B6:B8)", 5.0),
        ("D4", "SUBTOTAL(109,B2,B7,B4)", 4.0),
        ("D5", "SUBTOTAL(109,A2:B6)", 13.0),
    ];
    for (at, src, _) in cases {
        wb.sheets[0].set_cell(a1(at), formula(CellValue::Empty, src));
    }
    rebuild_and_recalc_all(&mut wb, None);
    for (at, src, want) in cases {
        assert_eq!(wb.sheets[0].cell(a1(at)).unwrap().value, n(want), "{src}");
    }
}

/// an error in A1, a number in a hidden row below it: nothing is left to add.
#[test]
fn aggregate_over_no_number_answers_as_the_function_itself() {
    let mut wb = workbook(
        "Data",
        &[("A1", plain(e(ErrorValue::NA))), ("A2", plain(n(5.0)))],
    );
    wb.sheets[0].row_heights.insert(1, 0.0);
    for (code, want) in [
        (1, e(ErrorValue::Div0)),
        (4, n(0.0)),
        (5, n(0.0)),
        (6, n(0.0)),
        (7, e(ErrorValue::Div0)),
        (9, n(0.0)),
        (11, e(ErrorValue::Div0)),
        (12, e(ErrorValue::Num)),
        (13, e(ErrorValue::NA)),
    ] {
        check_in(&wb, &[(&format!("AGGREGATE({code},7,A1:A2)"), want)]);
    }
    for code in 14..=19 {
        let formula = format!("AGGREGATE({code},7,A1:A2,1)");
        check_in(&wb, &[(&formula, e(ErrorValue::Num))]);
    }
    // a range nobody can read is not an empty one, a list without a hit is
    check_in(
        &wb,
        &[
            ("AGGREGATE(9,7,Missing!A1:A2)", e(ErrorValue::Div0)),
            ("AGGREGATE(14,7,Missing!A1:A2,1)", e(ErrorValue::Div0)),
            ("AGGREGATE(9,6,A1:A2/0)", e(ErrorValue::Div0)),
            ("AGGREGATE(15,6,A1:A2/(A1:A2=\"x\"),1)", e(ErrorValue::Num)),
        ],
    );
}

/// codes 18 and 19 are PERCENTILE.EXC and QUARTILE.EXC over what the options
/// leave: 2, 4, 9 and 15 without the hidden 6 and the error.
#[test]
fn aggregate_calculates_the_exclusive_percentile_and_quartile() {
    let mut wb = workbook(
        "Data",
        &[
            ("A1", plain(n(9.0))),
            ("A2", plain(n(2.0))),
            ("A3", plain(n(6.0))),
            ("A4", plain(e(ErrorValue::Div0))),
            ("A5", plain(n(15.0))),
            ("A6", plain(n(4.0))),
        ],
    );
    wb.sheets[0].row_heights.insert(2, 0.0);
    check_in(
        &wb,
        &[
            ("AGGREGATE(18,6,A1:A6,0.5)", n(6.0)),
            ("AGGREGATE(18,7,A1:A6,0.5)", n(6.5)),
            ("AGGREGATE(18,4,A1:A6,0.5)", e(ErrorValue::Div0)),
            ("AGGREGATE(18,4,A1:A3,0.5)", n(6.0)),
            ("AGGREGATE(18,6,{2,4,9,15},0.5)", n(6.5)),
            ("AGGREGATE(15,6,\"5\",1)", n(5.0)),
            ("AGGREGATE(15,6,1=1,1)", n(1.0)),
            ("AGGREGATE(19,6,A1:A6,1)", n(3.0)),
            ("AGGREGATE(19,7,A1:A6,1)", n(2.5)),
            ("AGGREGATE(19,6,A1:A6,3.9)", n(12.0)),
            ("AGGREGATE(19,5,A1:A3,2)", n(5.5)),
        ],
    );
    for (code, k) in [(18, 0.0), (18, 0.1), (18, 1.0), (19, 0.0), (19, 4.0)] {
        let formula = format!("AGGREGATE({code},6,A1:A6,{k})");
        check_in(&wb, &[(&formula, e(ErrorValue::Num))]);
    }
    for code in 18..=19 {
        let formula = format!("AGGREGATE({code},0,A1:A3,A5:A6,1)");
        check_in(&wb, &[(&formula, e(ErrorValue::Value))]);
    }
    for code in 16..=19 {
        for options in [4, 6] {
            let formula = format!("AGGREGATE({code},{options},A1:A3,NA())");
            check_in(&wb, &[(&formula, e(ErrorValue::Value))]);
        }
        let formula = format!("AGGREGATE({code},6,A4:A4,NA())");
        check_in(&wb, &[(&formula, e(ErrorValue::Num))]);
    }
}

/// the rank here reads more cells than one formula may. an error among the
/// values is the answer without it.
#[test]
fn aggregate_does_not_read_a_rank_behind_an_error() {
    let rank = "COUNTIF(D1:D600000,1)+COUNTIF(E1:E600000,1)";
    let mut wb = workbook(
        "Data",
        &[
            ("A1", plain(e(ErrorValue::NA))),
            ("A2", plain(n(5.0))),
            ("D600000", plain(n(1.0))),
            ("E600000", plain(n(1.0))),
            (
                "C1",
                formula(n(7.0), &format!("AGGREGATE(14,4,A1:A2,{rank})")),
            ),
        ],
    );
    let (_, result) = rebuild_and_recalc_all(&mut wb, None);
    assert_eq!(result.limited_cells, []);
    let shown = &wb.sheets[0].cell(a1("C1")).unwrap().value;
    assert_eq!(*shown, e(ErrorValue::NA));
}

/// one formula may read 1,100,000 cells. with errors to skip the range is read
/// once, and the rank only when a number is left.
#[test]
fn aggregate_that_skips_errors_reads_its_range_once() {
    let last_of_none = "AGGREGATE(15,6,A1:A400000,SUM(D1:D800000))";
    let mut wb = workbook(
        "Data",
        &[
            ("A1", plain(e(ErrorValue::NA))),
            ("D1", plain(n(1.0))),
            ("D800000", plain(n(1.0))),
            ("F1", plain(e(ErrorValue::NA))),
            ("F2", plain(n(2.0))),
            ("F3", plain(n(4.0))),
            ("F600000", plain(n(6.0))),
            ("C1", formula(n(7.0), &format!("IFERROR({last_of_none},0)"))),
        ],
    );
    for (formula, want, most) in [
        (last_of_none, e(ErrorValue::Num), 400_000),
        ("AGGREGATE(14,6,F1:F600000,1)", n(6.0), 600_000),
        ("AGGREGATE(16,6,F1:F600000,0.5)", n(4.0), 600_000),
        ("AGGREGATE(18,6,F1:F600000,0.5)", n(4.0), 600_000),
        ("AGGREGATE(19,6,F1:F600000,2)", n(4.0), 600_000),
        (
            "AGGREGATE(15,6,F1:F200000,SUM(D1:D800000))",
            n(4.0),
            1_000_000,
        ),
    ] {
        let context = EvalContext::new(&wb, SheetId(0));
        let before = context.remaining_cells();
        let value = evaluate(&parse_formula(formula).expect("parse"), &context);
        assert_eq!(value, want, "{formula}");
        let read = before - context.remaining_cells();
        assert!(read <= most, "{formula} read {read} cells");
    }
    let (_, result) = rebuild_and_recalc_all(&mut wb, None);
    assert_eq!(result.limited_cells, []);
    assert_eq!(wb.sheets[0].cell(a1("C1")).unwrap().value, n(0.0));
}
