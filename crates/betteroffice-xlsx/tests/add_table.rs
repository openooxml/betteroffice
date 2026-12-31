use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, CellValue, EditFailureCode, EditOutcome, Error,
    Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};
use xlsx_model::styles::Xf;
use xlsx_model::{AutoFilter, ColStyle, CreatedTable, DefinedName, Table};
use xlsx_ops::{OpError, UndoStack};

fn put(sheet: &mut Sheet, address: &str, value: Value, formula: Option<&str>, style: Option<u32>) {
    let value = match value {
        Value::Number(value) => CellValue::Number {
            value: value.as_f64().unwrap(),
        },
        Value::String(value) => CellValue::Text { value },
        _ => CellValue::Empty,
    };
    sheet.set_cell(
        CellRef::parse_a1(address).unwrap(),
        Cell {
            value,
            formula: formula.map(str::to_owned),
            style,
        },
    );
}

fn model() -> WorkbookModel {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(14),
        ..Xf::default()
    });
    let mut data = Sheet::new("Data");
    for (address, value) in [
        ("A1", json!("Region")),
        ("B1", json!("Amount")),
        ("A2", json!("North")),
        ("B2", json!(10)),
        ("A3", json!("South")),
        ("B3", json!(5)),
        ("A4", json!("Total")),
        ("B4", json!(0)),
    ] {
        put(&mut data, address, value, None, None);
    }
    model.sheets.push(data);
    model.sheets.push(Sheet::new("Other"));
    model
}

fn from_file(model: WorkbookModel) -> Workbook {
    let bytes = Workbook::from_model(model).unwrap().save().unwrap();
    Workbook::open(&bytes).unwrap()
}

fn step(range: &str, name: &str, extra: Value) -> Value {
    let mut step = json!({
        "op": "addTable",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": range } },
        "name": name,
    });
    step.as_object_mut()
        .unwrap()
        .extend(extra.as_object().unwrap().clone());
    step
}

fn input(address: &str, input: &str) -> Value {
    json!({
        "op": "setCellInputs",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": address } },
        "inputs": [[input]],
    })
}

fn apply(workbook: &mut Workbook, steps: Value) -> EditOutcome {
    let request = json!({ "expectVersion": workbook.version(), "steps": steps });
    workbook
        .apply_edits(&serde_json::from_value(request).unwrap())
        .unwrap()
}

fn untracked(workbook: &mut Workbook, steps: Value) -> EditOutcome {
    let request = json!({ "expectVersion": workbook.version(), "steps": steps, "history": "none" });
    workbook
        .apply_edits(&serde_json::from_value(request).unwrap())
        .unwrap()
}

fn value(workbook: &Workbook, address: &str) -> CellValue {
    workbook.model().sheets[0]
        .cell(CellRef::parse_a1(address).unwrap())
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

fn headers(workbook: &Workbook) -> &[String] {
    &workbook.model().tables.last().unwrap().columns
}

fn part(bytes: &[u8], name: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, bytes) = parts.into_iter().find(|(path, _)| path == name).unwrap();
    String::from_utf8(bytes).unwrap()
}

/// What a file says about the tables, without how they came to be.
fn read_back(tables: &[Table]) -> Vec<Table> {
    tables
        .iter()
        .cloned()
        .map(|table| Table {
            created: None,
            ..table
        })
        .collect()
}

fn assert_saves(workbook: &Workbook) -> Vec<u8> {
    let bytes = workbook.save().unwrap();
    let reopened = Workbook::open(&bytes).unwrap();
    assert_eq!(
        reopened.model().tables,
        read_back(&workbook.model().tables),
        "the saved tables read back as they were drawn"
    );
    bytes
}

#[test]
fn a_batch_writes_data_and_makes_it_a_table() {
    for mut workbook in [from_file(model()), Workbook::from_model(model()).unwrap()] {
        apply(
            &mut workbook,
            json!([
                step("A1:B4", "Sales", json!({ "totalsRow": true })),
                input("B2", "20"),
                input("B4", "=SUBTOTAL(109,B2:B3)"),
            ]),
        )
        .unwrap();
        let table = &workbook.model().tables[0];
        assert_eq!(table.range, CellRange::parse_a1("A1:B4").unwrap());
        assert_eq!((table.header_rows, table.totals_rows), (1, 1));
        assert_eq!(table.columns, ["Region", "Amount"]);
        assert_eq!(
            table.created,
            Some(CreatedTable {
                style: Some("TableStyleMedium2".into())
            })
        );
        assert!(!table.style.is_empty());

        apply(&mut workbook, json!([input("D1", "=SUM(Sales[Amount])")])).unwrap();
        assert_eq!(value(&workbook, "D1"), CellValue::Number { value: 25.0 });

        let bytes = assert_saves(&workbook);
        let xml = part(&bytes, "xl/tables/table1.xml");
        for expected in [
            r#"id="1" name="Sales" displayName="Sales" ref="A1:B4" totalsRowCount="1""#,
            r#"<autoFilter ref="A1:B3"/>"#,
            r#"<tableColumn id="1" name="Region" totalsRowLabel="Total"/>"#,
            r#"totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,B2:B3)</totalsRowFormula>"#,
            r#"<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0""#,
        ] {
            assert!(xml.contains(expected), "{expected} in {xml}");
        }
        let reopened = Workbook::open(&bytes).unwrap();
        assert_eq!(value(&reopened, "D1"), CellValue::Number { value: 25.0 });
    }
}

#[test]
fn excels_totals_formula_is_named() {
    let mut workbook = from_file(model());
    apply(
        &mut workbook,
        json!([step("A1:B4", "Sales", json!({ "totalsRow": true }))]),
    )
    .unwrap();
    apply(
        &mut workbook,
        json!([input("B4", "=SUBTOTAL(109,Sales[Amount])")]),
    )
    .unwrap();
    assert_eq!(value(&workbook, "B4"), CellValue::Number { value: 15.0 });
    let xml = part(&assert_saves(&workbook), "xl/tables/table1.xml");
    assert!(xml.contains(r#"totalsRowFunction="sum"/>"#), "{xml}");
}

#[test]
fn tables_join_the_ones_a_file_already_has() {
    let mut workbook = from_file(model());
    apply(&mut workbook, json!([step("A1:B3", "First", json!({}))])).unwrap();
    let mut workbook = Workbook::open(&workbook.save().unwrap()).unwrap();
    apply(
        &mut workbook,
        json!([
            input("F1", "Key"),
            step("F1:F3", "Second", json!({ "style": null })),
            step(
                "H1:H3",
                "Third",
                json!({ "headerRow": false, "style": "TableStyleDark1" })
            ),
        ]),
    )
    .unwrap();
    let bytes = assert_saves(&workbook);
    let sheet = part(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<tableParts count="3">"#), "{sheet}");
    let second = part(&bytes, "xl/tables/table2.xml");
    assert!(second.contains(r#"id="2" name="Second""#), "{second}");
    assert!(!second.contains("tableStyleInfo"), "{second}");
    let third = part(&bytes, "xl/tables/table3.xml");
    assert!(third.contains(r#"id="3" name="Third""#), "{third}");
    assert!(third.contains(r#"headerRowCount="0""#), "{third}");
    assert!(!third.contains("autoFilter"), "{third}");
    let types = part(&bytes, "[Content_Types].xml");
    assert_eq!(types.matches("spreadsheetml.table+xml").count(), 3);

    let again = workbook.save().unwrap();
    assert_eq!(again, bytes, "a second save writes the same file");
}

#[test]
fn headers_become_unique_text() {
    let mut model = model();
    let sheet = &mut model.sheets[0];
    put(sheet, "A1", json!(45_292), None, Some(1));
    put(sheet, "B1", json!("Amount"), None, None);
    put(sheet, "C1", json!("amount"), None, None);
    put(sheet, "E1", json!("Amount2"), None, None);
    put(sheet, "F1", json!(2024), None, None);
    let mut workbook = from_file(model);
    apply(&mut workbook, json!([step("A1:F3", "Sales", json!({}))])).unwrap();
    assert_eq!(
        headers(&workbook),
        ["1/1/24", "Amount", "amount3", "Column1", "Amount2", "2024"]
    );
    assert_eq!(
        value(&workbook, "A1"),
        CellValue::Text {
            value: "1/1/24".into()
        }
    );
    assert_eq!(
        workbook.model().sheets[0]
            .cell(CellRef::new(0, 0))
            .unwrap()
            .style,
        Some(1)
    );
    assert_saves(&workbook);
}

#[test]
fn missing_headers_inherit_column_and_row_styles_until_undo() {
    let mut model = model();
    let sheet = &mut model.sheets[0];
    sheet.col_styles.push(ColStyle {
        first: 2,
        last: 2,
        xf: 1,
    });
    sheet.row_styles.insert(5, 1);
    let mut workbook = from_file(model);
    apply(
        &mut workbook,
        json!([
            step("A1:C3", "Sales", json!({})),
            step("A6:B8", "Orders", json!({})),
        ]),
    )
    .unwrap();
    let reopened = Workbook::open(&assert_saves(&workbook)).unwrap();
    let cells = [CellRef::new(0, 2), CellRef::new(5, 0)];
    for book in [&workbook, &reopened] {
        for at in cells {
            assert_eq!(book.model().sheets[0].cell(at).unwrap().style, Some(1));
        }
    }
    workbook.undo(CalculationOptions::default()).unwrap();
    for at in cells {
        assert!(workbook.model().sheets[0].cell(at).is_none());
    }
    assert_saves(&workbook);
}

#[test]
fn undo_and_redo_take_the_headers_along() {
    let mut model = model();
    put(&mut model.sheets[0], "B1", json!(7), None, None);
    let mut workbook = from_file(model);
    let before = workbook.model().clone();
    apply(&mut workbook, json!([step("A1:C3", "Sales", json!({}))])).unwrap();
    let after = workbook.model().clone();
    assert_eq!(headers(&workbook), ["Region", "7", "Column1"]);
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().tables, before.tables);
    assert_eq!(value(&workbook, "B1"), CellValue::Number { value: 7.0 });
    assert_eq!(value(&workbook, "C1"), CellValue::Empty);
    workbook.redo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().tables, after.tables);
    assert_eq!(headers(&workbook), ["Region", "7", "Column1"]);
    assert_saves(&workbook);
}

fn undone_sales(model: WorkbookModel) -> Workbook {
    let mut workbook = from_file(model);
    apply(
        &mut workbook,
        json!([input("Z9", "1"), step("A1:B3", "Sales", json!({}))]),
    )
    .unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    workbook
}

fn assert_redo_refused(workbook: &mut Workbook, reason: &str) {
    let version = workbook.version();
    let history = workbook.history_state();
    let before = workbook.model().clone();
    let authored = workbook.encode_state_as_update_v1();
    let error = workbook.redo(CalculationOptions::default()).unwrap_err();
    assert!(matches!(
        &error,
        Error::Operation(OpError::TableHeaderUnsupported(_))
    ));
    assert!(error.to_string().contains(reason), "{error}");
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state(), history);
    assert_eq!(workbook.model(), &before);
    assert_eq!(workbook.encode_state_as_update_v1(), authored);
    assert_saves(workbook);
}

#[test]
fn redo_refuses_a_changed_header() {
    let mut workbook = undone_sales(model());
    untracked(&mut workbook, json!([input("A1", "Area")])).unwrap();
    assert_redo_refused(&mut workbook, "A1");
}

#[test]
fn redo_refuses_a_range_or_name_taken_since_undo() {
    let target = |a1| json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } });
    let mut spill = model();
    let sheet = &mut spill.sheets[0];
    put(sheet, "D1", json!(1), None, None);
    put(sheet, "B2", json!(1), Some("_xlfn.SEQUENCE(D1)"), None);
    sheet.set_cell(CellRef::new(2, 1), Cell::default());
    sheet.set_array_formula(CellRef::new(1, 1), CellRange::parse_a1("B2").unwrap());
    for (model, change, reason) in [
        (
            model(),
            json!({ "op": "mergeCells", "target": target("A2:B2") }),
            "merged cells",
        ),
        (
            model(),
            json!({ "op": "setAutoFilter", "target": target("A1:B3"), "enabled": true }),
            "auto filter",
        ),
        (spill, input("D1", "2"), "array formula"),
    ] {
        let mut workbook = undone_sales(model);
        untracked(&mut workbook, json!([change])).unwrap();
        assert_redo_refused(&mut workbook, reason);
    }

    let add = |range: &str, name: &str| Op::AddTable {
        sheet: SheetId(0),
        range: CellRange::parse_a1(range).unwrap(),
        name: name.into(),
        style: None,
        header_row: true,
        totals_row: false,
    };
    for change in [
        add("A1:B3", "OtherSales"),
        add("D1:E3", "sAlEs"),
        Op::SetDefinedName {
            name: "Sales".into(),
            refers_to: "7".into(),
            scope: None,
            hidden: None,
        },
    ] {
        let mut model = model();
        let mut stack = UndoStack::new();
        let inverse = xlsx_ops::apply(&mut model, &add("A1:B3", "Sales")).unwrap();
        stack.record(inverse.0);
        stack.undo(&mut model).unwrap();
        xlsx_ops::apply(&mut model, &change).unwrap();
        let before = model.clone();
        let history = stack.clone();
        let error = stack.redo(&mut model).unwrap_err();
        assert!(matches!(error, OpError::TableHeaderUnsupported(_)));
        assert_eq!(model, before);
        assert_eq!(stack.recovery_stacks(), history.recovery_stacks());
        assert_saves(&Workbook::from_model(model).unwrap());
    }
}

#[test]
fn redo_keeps_an_untracked_edit_elsewhere() {
    let mut workbook = undone_sales(model());
    untracked(&mut workbook, json!([input("F1", "42")])).unwrap();
    workbook.redo(CalculationOptions::default()).unwrap();
    assert_eq!(headers(&workbook), ["Region", "Amount"]);
    assert_eq!(value(&workbook, "F1"), CellValue::Number { value: 42.0 });
    assert_saves(&workbook);
}

#[test]
fn a_header_renames_its_column() {
    let mut workbook = from_file(model());
    apply(&mut workbook, json!([step("A1:B3", "Sales", json!({})),])).unwrap();
    apply(&mut workbook, json!([input("D1", "=SUM(Sales[Amount])")])).unwrap();
    apply(&mut workbook, json!([input("B1", "Revenue")])).unwrap();
    assert_eq!(headers(&workbook), ["Region", "Revenue"]);
    assert_eq!(value(&workbook, "D1"), CellValue::Number { value: 15.0 });
    assert_saves(&workbook);
}

#[test]
fn invalid_tables_are_refused_whole() {
    let mut model = model();
    let sheet = &mut model.sheets[0];
    sheet.merges.push(CellRange::parse_a1("H1:I1").unwrap());
    sheet.auto_filter = Some(AutoFilter {
        range: CellRange::parse_a1("L1:M3").unwrap(),
        raw_xml: None,
        source_count: 0,
        filter_columns: Vec::new(),
        has_sort_state: false,
    });
    put(sheet, "P1", json!(1), Some("1"), None);
    put(sheet, "R1", json!("x".repeat(256)), None, None);
    model.defined_names.push(DefinedName {
        name: "Taken".into(),
        formula: "Data!$A$1".into(),
        local_sheet: None,
        hidden: false,
    });
    let mut workbook = from_file(model);
    apply(&mut workbook, json!([step("A1:B3", "Sales", json!({}))])).unwrap();
    for (range, name, extra, message) in [
        ("D1:E3", "sales", json!({}), "already exists"),
        ("D1:E3", "taken", json!({}), "already a defined name"),
        ("D1:E3", "A1", json!({}), "not a valid table name"),
        ("D1:E3", "TRUE", json!({}), "not a valid table name"),
        ("D1:E3", "false", json!({}), "not a valid table name"),
        ("D1:E3", "My table", json!({}), "not a valid table name"),
        ("D1:E3", "", json!({}), "not a valid table name"),
        ("D1:E1", "Next", json!({}), "at least one data row"),
        (
            "D1:E2",
            "Next",
            json!({ "totalsRow": true }),
            "at least one data row",
        ),
        (
            "D1:E3",
            "Next",
            json!({ "style": "Mine" }),
            "not a built-in",
        ),
        ("B3:C5", "Next", json!({}), "overlaps table"),
        ("G1:H3", "Next", json!({}), "merged cells H1:I1"),
        ("M1:N3", "Next", json!({}), "auto filter"),
        ("P1:P3", "Next", json!({}), "P1 holds a formula"),
        ("R1:R3", "Next", json!({}), "255-character"),
    ] {
        let version = workbook.version();
        let before = workbook.model().clone();
        let refusal = apply(
            &mut workbook,
            json!([input("Z9", "1"), step(range, name, extra)]),
        )
        .unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep, "{name}");
        assert_eq!(refusal.failure.step_index, Some(1), "{name}");
        assert!(
            refusal.failure.message.contains(message),
            "{message}: {}",
            refusal.failure.message
        );
        assert_eq!(workbook.version(), version);
        assert_eq!(*workbook.model(), before);
    }
    apply(
        &mut workbook,
        json!([step("D1:E3", "TRUE_Sales", json!({}))]),
    )
    .unwrap();
    assert_eq!(workbook.model().tables.last().unwrap().name, "TRUE_Sales");
}

#[test]
fn shifting_or_sharing_a_created_table_is_refused() {
    let mut workbook = from_file(model());
    apply(&mut workbook, json!([step("A1:B3", "Sales", json!({}))])).unwrap();
    let insert = |at| {
        vec![Op::InsertRows {
            sheet: SheetId(0),
            at,
            count: 1,
        }]
    };
    let options = CalculationOptions::default();
    let error = workbook.apply_ops(insert(1), options).unwrap_err();
    assert!(error.to_string().contains("Sales"), "{error}");
    workbook.apply_ops(insert(3), options).unwrap();
    assert_saves(&workbook);
    workbook
        .apply_ops(vec![Op::RemoveSheet { index: 1 }], options)
        .unwrap();
    assert_saves(&workbook);

    let bytes = from_file(model()).save().unwrap();
    let mut shared = Workbook::open_collaborative(&bytes, 7).unwrap();
    let refusal = apply(&mut shared, json!([step("A1:B3", "Sales", json!({}))])).unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
}

#[test]
fn undoing_a_table_keeps_untracked_edits_to_others() {
    let mut workbook = from_file(model());
    apply(
        &mut workbook,
        json!([input("F1", "Key"), step("F1:F3", "Other", json!({}))]),
    )
    .unwrap();
    apply(&mut workbook, json!([step("A1:B3", "Sales", json!({}))])).unwrap();
    let refusal = untracked(&mut workbook, json!([step("H1:H3", "Third", json!({}))])).unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
    untracked(&mut workbook, json!([input("F1", "Renamed")])).unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().tables.len(), 1);
    assert_eq!(headers(&workbook), ["Renamed"]);
    assert_saves(&workbook);
}

#[test]
fn written_headers_are_reported() {
    let mut workbook = from_file(model());
    let applied = apply(&mut workbook, json!([step("B1:D3", "Sales", json!({}))])).unwrap();
    assert_eq!(applied.receipts[0].changed_cells.len(), 2);
    let cells = serde_json::to_value(&applied.receipts[0].changed_cells).unwrap();
    assert_eq!(
        (&cells[0]["a1"], &cells[1]["a1"]),
        (&json!("C1"), &json!("D1"))
    );
}

#[test]
fn protected_sheets_refuse_tables_from_raw_ops() {
    let mut parts = ooxml_opc::unzip_parts(&from_file(model()).save().unwrap()).unwrap();
    for (path, bytes) in &mut parts {
        if path == "xl/worksheets/sheet1.xml" {
            *bytes = String::from_utf8(bytes.clone())
                .unwrap()
                .replace(
                    "</sheetData>",
                    r#"</sheetData><sheetProtection sheet="1"/>"#,
                )
                .into_bytes();
        }
    }
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let before = workbook.model().clone();
    let op = Op::AddTable {
        sheet: SheetId(0),
        range: CellRange::parse_a1("C1:D3").unwrap(),
        name: "Sales".into(),
        style: None,
        header_row: true,
        totals_row: false,
    };
    let error = workbook
        .apply_ops(vec![op], CalculationOptions::default())
        .unwrap_err();
    assert!(error.to_string().contains("protected"), "{error}");
    assert_eq!(*workbook.model(), before);
}
