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

/// A1:A3 filled by an array formula, and `formula` in C9.
fn beside_an_array(formula: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&package(&[("C9", formula)])).unwrap();
    let (_, sheet) = parts
        .iter_mut()
        .find(|(path, _)| path.ends_with("sheet1.xml"))
        .unwrap();
    let xml = String::from_utf8(std::mem::take(sheet)).unwrap();
    let (head, rest) = xml.split_once("<sheetData>").unwrap();
    let last = &rest[rest.find(r#"<row r="9""#).unwrap()..];
    let array = r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">_xlfn.SEQUENCE(3)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>"#;
    *sheet = format!("{head}<sheetData>{array}{last}").into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// 0.8.1 refused these edits. The ones taken now lose nothing beside an array formula.
#[test]
fn an_array_beside_a_link_keeps_its_results() {
    let options = CalculationOptions::default();
    let column = |workbook: &Workbook| {
        let sheet = &workbook.model().sheets[0];
        ["A1", "A2", "A3", "A4"].map(|a1| sheet.cell(at(a1)).map(|cell| cell.value.clone()))
    };
    let delete = Op::DeleteRows {
        sheet: SHEET,
        at: 0,
        count: 3,
    };
    let inside = Op::InsertRows {
        sheet: SHEET,
        at: 1,
        count: 1,
    };
    for (formula, taken) in [
        ("[1]Budget!$A$1", true),
        ("SUM([1]!Rate,1)", true),
        ("[1]Macro1!Tax(D1)", false),
    ] {
        let mut workbook = Workbook::open(&beside_an_array(formula)).unwrap();
        let before = column(&workbook);
        assert_eq!(before[2], Some(CellValue::Number { value: 3.0 }));
        workbook
            .apply_ops(vec![inside.clone()], options)
            .unwrap_err();
        assert_eq!(column(&workbook), before, "{formula}");
        let deleted = workbook.apply_ops(vec![delete.clone()], options);
        assert_eq!(deleted.is_ok(), taken, "{formula}");
        if taken {
            workbook.undo(options).unwrap();
        }
        assert_eq!(column(&workbook), before, "{formula}");
    }
}
