//! an error typed or pasted into a cell is that error, as TRUE is a logical.

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellInput, CellRef, CellValue, EditRequest, ReadRequest, Sheet,
    SheetId, Workbook, WorkbookModel,
};
use serde_json::json;
use xlsx_model::{ErrorValue, Xf};

const SHEET: SheetId = SheetId(0);

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.to_owned(),
    }
}

fn error(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

/// B1 asks whether A1 is an error, C1 holds the word "open", D1 is formatted as text.
fn package() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(49),
        ..Xf::default()
    });
    let mut sheet = Sheet::new("Data");
    for (address, value, formula, style) in [
        ("A1", CellValue::Number { value: 1.0 }, None, None),
        (
            "B1",
            CellValue::Bool { value: false },
            Some("ISERROR(A1)"),
            None,
        ),
        ("C1", text("open"), None, None),
        ("D1", CellValue::Empty, None, Some(1)),
    ] {
        let formula = formula.map(str::to_owned);
        sheet.set_cell(
            at(address),
            Cell {
                value,
                formula,
                style,
            },
        );
    }
    model.sheets.push(sheet);
    Workbook::from_model(model).unwrap().save().unwrap()
}

fn typed(workbook: &mut Workbook, address: &str, input: &str) {
    workbook
        .edit_cell(SHEET, at(address), input, CalculationOptions::default())
        .unwrap();
}

fn held(workbook: &Workbook, address: &str) -> CellValue {
    let sheet = workbook.sheet(SHEET).unwrap();
    sheet
        .cell(at(address))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

/// what the edit line shows for a cell.
fn shown(workbook: &Workbook, address: &str) -> String {
    let request: ReadRequest = serde_json::from_value(json!({
        "ranges": [{ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": address } }],
        "include": ["input"],
    }))
    .unwrap();
    let read = serde_json::to_value(workbook.read_cells(&request).unwrap().unwrap()).unwrap();
    let input = &read["ranges"][0]["cells"][0][0]["input"];
    input.as_str().unwrap().to_owned()
}

#[test]
fn an_error_typed_or_pasted_is_that_error() {
    let options = CalculationOptions::default();
    let mut workbook = Workbook::open(&package()).unwrap();
    for (input, value) in [
        ("#N/A", ErrorValue::NA),
        ("#n/a", ErrorValue::NA),
        ("#REF!", ErrorValue::Ref),
        ("#Ref!", ErrorValue::Ref),
        ("#DIV/0!", ErrorValue::Div0),
        ("#VALUE!", ErrorValue::Value),
        ("#NAME?", ErrorValue::Name),
        ("#NUM!", ErrorValue::Num),
        ("#NULL!", ErrorValue::Null),
    ] {
        typed(&mut workbook, "A1", "1");
        typed(&mut workbook, "A1", input);
        assert_eq!(held(&workbook, "A1"), error(value), "{input}");
        assert_eq!(held(&workbook, "B1"), CellValue::Bool { value: true });
        let pasted = CellInput {
            cell: at("A3"),
            input: input.to_owned(),
        };
        workbook
            .edit_pasted_cells(SHEET, &[pasted], &[false], options)
            .unwrap();
        assert_eq!(held(&workbook, "A3"), error(value), "pasted {input}");
    }
}

#[test]
fn other_words_and_cells_of_text_stay_texts() {
    let mut workbook = Workbook::open(&package()).unwrap();
    for (address, input, value) in [
        ("A1", "'#N/A", "#N/A"),
        ("A1", " #N/A", " #N/A"),
        ("A1", "#N/A!", "#N/A!"),
        ("A1", "N/A", "N/A"),
        ("A1", "#", "#"),
        ("A1", "#SPILL!", "#SPILL!"),
        ("A1", "#CALC!", "#CALC!"),
        ("A1", "#FIELD!", "#FIELD!"),
        ("A1", "#GETTING_DATA", "#GETTING_DATA"),
        ("D1", "#N/A", "#N/A"),
    ] {
        typed(&mut workbook, address, input);
        assert_eq!(held(&workbook, address), text(value), "{address} {input}");
    }
}

#[test]
fn the_edit_line_tells_an_error_from_its_word() {
    let mut workbook = Workbook::open(&package()).unwrap();
    for input in ["#N/A", "'#N/A", "#SPILL!"] {
        typed(&mut workbook, "A1", input);
        let before = held(&workbook, "A1");
        assert_eq!(shown(&workbook, "A1"), input);
        typed(&mut workbook, "A1", "1");
        typed(&mut workbook, "A1", input);
        assert_eq!(held(&workbook, "A1"), before);
    }
}

#[test]
fn a_replaced_text_is_read_as_a_typed_one() {
    let zero = CellValue::Number { value: 0.0 };
    for (address, old, query, replacement, value) in [
        ("C1", "open", "open", "#N/A", error(ErrorValue::NA)),
        ("C1", "#N/A x", " x", "", error(ErrorValue::NA)),
        ("C1", "'#N/A", "#N/A", "0", zero),
        ("C1", "'#N/A", "#N/A", "", CellValue::Empty),
        ("C1", "'#N/A", "#N/A", "open", text("open")),
        ("C1", "'#N/A", "N/A", "REF!", text("#REF!")),
        ("C1", "'007", "7", "8", text("008")),
        ("D1", "#N/A", "#N/A", "0", text("0")),
    ] {
        let mut workbook = Workbook::open(&package()).unwrap();
        typed(&mut workbook, address, old);
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "replaceText",
                "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": address } },
                "query": query,
                "replacement": replacement,
                "lookIn": "values",
            }],
        }))
        .unwrap();
        workbook.apply_edits(&request).unwrap().unwrap();
        let now = held(&workbook, address);
        assert_eq!(now, value, "{old}: {query} to {replacement}");
    }
}

#[test]
fn a_typed_error_is_saved_as_one_and_undone() {
    let mut workbook = Workbook::open(&package()).unwrap();
    typed(&mut workbook, "A1", "#N/A");
    let saved = workbook.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let sheet = parts.iter().find(|(path, _)| path.ends_with("sheet1.xml"));
    let xml = std::str::from_utf8(&sheet.unwrap().1).unwrap();
    assert!(xml.contains(r#"<c r="A1" t="e"><v>#N/A</v></c>"#), "{xml}");
    let again = Workbook::open(&saved).unwrap();
    assert_eq!(held(&again, "A1"), error(ErrorValue::NA));
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(held(&workbook, "A1"), CellValue::Number { value: 1.0 });
}

#[test]
fn a_typed_error_reaches_another_person_as_one() {
    let options = CalculationOptions::default();
    let bytes = package();
    let mut left = Workbook::open_collaborative(&bytes, 101).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 202).unwrap();
    let send = |from: &Workbook, to: &mut Workbook| {
        let update = from.encode_diff_v1(&to.encode_state_vector_v1()).unwrap();
        to.apply_update_v1(&update, options).unwrap();
    };
    typed(&mut left, "A1", "#N/A");
    send(&left, &mut right);
    assert_eq!(held(&right, "A1"), error(ErrorValue::NA));
    assert_eq!(held(&right, "B1"), CellValue::Bool { value: true });
    left.undo(options).unwrap();
    send(&left, &mut right);
    assert_eq!(held(&right, "A1"), CellValue::Number { value: 1.0 });
}
