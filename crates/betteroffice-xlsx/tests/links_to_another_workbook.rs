use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, CellValue, Op, Sheet, SheetId, Workbook,
    WorkbookModel,
};

const SHEET: SheetId = SheetId(0);

fn at(a1: &str) -> CellRef {
    CellRef::parse_a1(a1).unwrap()
}

/// A2 holds 3; each formula was saved as 42. The second sheet is called like the linked one.
fn package(formulas: &[(&str, &str)]) -> Vec<u8> {
    let mut sheet = Sheet::new("Data");
    let input = CellValue::Number { value: 3.0 };
    sheet.set_cell(
        at("A2"),
        Cell {
            value: input,
            ..Cell::default()
        },
    );
    for (a1, formula) in formulas {
        sheet.set_cell(
            at(a1),
            Cell {
                value: CellValue::Number { value: 42.0 },
                formula: Some((*formula).to_owned()),
                ..Cell::default()
            },
        );
    }
    let model = WorkbookModel {
        sheets: vec![sheet, Sheet::new("Budget")],
        ..WorkbookModel::default()
    };
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn formulas(workbook: &Workbook) -> Vec<(String, String, CellValue)> {
    let cells = workbook.model().sheets[0].iter_cells();
    let mut found = cells
        .filter_map(|(at, cell)| Some((at.to_a1(), cell.formula.clone()?, cell.value.clone())))
        .collect::<Vec<_>>();
    found.sort_by(|a, b| a.0.cmp(&b.0));
    found
}

#[test]
fn links_keep_their_text_and_saved_result_through_edits_history_and_saving() {
    let options = CalculationOptions::default();
    let written = [
        ("C1", "[1]Budget!A2*A2"),
        ("C2", "SUM([1]Jan:Mar!$A$2:$B$3,A2)"),
        ("C3", "[1]!Rate*Budget!A2"),
    ];
    let expect = |cells: [&str; 3], own: &str| {
        let texts = written.map(|(_, formula)| formula.replacen("A2*A2", &format!("A2*{own}"), 1));
        let texts = texts.map(|formula| formula.replace(",A2)", &format!(",{own})")));
        let value = CellValue::Number { value: 42.0 };
        let mut rows = Vec::new();
        for (cell, text) in cells.into_iter().zip(texts) {
            rows.push((cell.to_owned(), text, value.clone()));
        }
        rows
    };
    let mut workbook = Workbook::open(&package(&written)).unwrap();
    let original = expect(["C1", "C2", "C3"], "A2");
    assert_eq!(formulas(&workbook), original);

    let insert = Op::InsertRows {
        sheet: SHEET,
        at: 1,
        count: 1,
    };
    workbook.apply_ops(vec![insert], options).unwrap();
    let inserted = expect(["C1", "C3", "C4"], "A3");
    assert_eq!(formulas(&workbook), inserted);
    workbook.undo(options).unwrap();
    assert_eq!(formulas(&workbook), original);
    workbook.redo(options).unwrap();
    assert_eq!(formulas(&workbook), inserted);

    let source = CellRange::parse_a1("A3").unwrap();
    workbook
        .move_range(SHEET, source, at("E7"), options)
        .unwrap();
    let moved = expect(["C1", "C3", "C4"], "E7");
    assert_eq!(formulas(&workbook), moved);

    let mut again = Workbook::open(&workbook.save().unwrap()).unwrap();
    again.recalculate_all(options);
    assert_eq!(formulas(&again), moved);
}
