use betteroffice_xlsx::{
    CalculationOptions, Cell, CellInput, CellRef, CellValue, DefinedName, Op, Sheet, SheetId,
    Workbook, WorkbookModel,
};

const SHEET: SheetId = SheetId(0);

/// B1 multiplies A2 by A1, which it reads through the name `Rate`.
fn package() -> Vec<u8> {
    let mut sheet = Sheet::new("Data");
    for (cell, value, formula) in [
        ("A1", 5.0, None),
        ("A2", 7.0, None),
        ("B1", 35.0, Some("[0]!Rate*A2")),
    ] {
        sheet.set_cell(
            CellRef::parse_a1(cell).unwrap(),
            Cell {
                value: CellValue::Number { value },
                formula: formula.map(str::to_owned),
                ..Cell::default()
            },
        );
    }
    let model = WorkbookModel {
        sheets: vec![sheet],
        defined_names: vec![DefinedName {
            name: "Rate".into(),
            formula: "Data!$A$1".into(),
            local_sheet: None,
            hidden: false,
        }],
        ..WorkbookModel::default()
    };
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn shown(workbook: &Workbook, a1: &str) -> (Option<String>, CellValue) {
    let cell = workbook.model().sheets[0].cell(CellRef::parse_a1(a1).unwrap());
    let cell = cell.cloned().unwrap_or_default();
    (cell.formula, cell.value)
}

#[test]
fn a_name_of_the_workbook_itself_follows_edits_undo_a_new_definition_and_saving() {
    let options = CalculationOptions::default();
    let product = |formula: &str, value: f64| {
        let value = CellValue::Number { value };
        (Some(formula.to_owned()), value)
    };
    let mut workbook = Workbook::open(&package()).unwrap();
    let input = CellInput {
        cell: CellRef::new(0, 0),
        input: "6".into(),
    };
    workbook.edit_cells(SHEET, &[input], options).unwrap();
    assert_eq!(shown(&workbook, "B1"), product("[0]!Rate*A2", 42.0));
    workbook.undo(options).unwrap();
    assert_eq!(shown(&workbook, "B1"), product("[0]!Rate*A2", 35.0));
    workbook.redo(options).unwrap();

    let insert = Op::InsertRows {
        sheet: SHEET,
        at: 1,
        count: 1,
    };
    workbook.apply_ops(vec![insert], options).unwrap();
    assert_eq!(shown(&workbook, "B1"), product("[0]!Rate*A3", 42.0));

    let define = Op::SetDefinedName {
        name: "Rate".into(),
        refers_to: "Data!$A$3".into(),
        scope: None,
        hidden: None,
    };
    workbook.apply_ops(vec![define], options).unwrap();
    assert_eq!(shown(&workbook, "B1"), product("[0]!Rate*A3", 49.0));

    let mut again = Workbook::open(&workbook.save().unwrap()).unwrap();
    again.recalculate_all(options);
    assert_eq!(shown(&again, "B1"), product("[0]!Rate*A3", 49.0));
    assert!(again.last_calculation().unevaluated_cells.is_empty());
}
