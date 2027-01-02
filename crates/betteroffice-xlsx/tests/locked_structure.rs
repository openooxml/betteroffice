//! A workbook whose structure is protected (`<workbookProtection lockStructure="1"/>`) keeps its
//! sheets as they are, for every way an edit comes in. Its cells and rows stay editable.

use betteroffice_xlsx::{
    CalculationOptions, CellRef, Error, Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};

const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const LOCK: &str = r#"<workbookProtection workbookPassword="BEEF" lockStructure="1"/>"#;

/// Sheets First, Second and Third, with `protection` in the workbook part.
fn book(protection: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    for name in ["First", "Second", "Third"] {
        model.sheets.push(Sheet::new(name));
    }
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let (_, workbook) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/workbook.xml")
        .unwrap();
    let text = String::from_utf8(std::mem::take(workbook)).unwrap();
    let before = if text.contains("<bookViews") {
        "<bookViews"
    } else {
        "<sheets>"
    };
    assert!(text.contains(before));
    *workbook = text
        .replacen(before, &format!("{protection}{before}"), 1)
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn sheet_edits() -> [(Op, &'static str); 4] {
    [
        (
            Op::AddSheet {
                index: 3,
                name: "New".into(),
            },
            "adding sheets",
        ),
        (Op::RemoveSheet { index: 1 }, "deleting sheets"),
        (Op::MoveSheet { from: 0, to: 2 }, "moving sheets"),
        (
            Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed".into(),
            },
            "renaming sheets",
        ),
    ]
}

fn names(workbook: &Workbook) -> Vec<String> {
    let sheets = &workbook.model().sheets;
    sheets.iter().map(|sheet| sheet.name.clone()).collect()
}

fn workbook_xml(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == "xl/workbook.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

#[test]
fn sheets_of_a_protected_structure_stay_as_they_are() {
    for lock in [
        LOCK,
        r#"<workbookProtection lockStructure="true"/>"#,
        r#"<workbookProtection lockStructure="on"/>"#,
    ] {
        for (op, action) in sheet_edits() {
            let mut workbook = Workbook::open(&book(lock)).unwrap();
            let version = workbook.version();
            let error = workbook.apply_ops(vec![op], OPTIONS).unwrap_err();
            assert!(matches!(error, Error::LockedTarget(_)), "{error:?}");
            assert_eq!(
                error.to_string(),
                format!("the workbook's structure is protected against {action}")
            );
            assert_eq!(workbook.version(), version);
            assert_eq!(names(&workbook), ["First", "Second", "Third"]);
        }
    }
    let mut shared = Workbook::open_collaborative(&book(LOCK), 7).unwrap();
    let [(add, _), ..] = sheet_edits();
    let error = shared.apply_ops(vec![add], OPTIONS).unwrap_err();
    assert!(matches!(error, Error::LockedTarget(_)), "{error:?}");
}

#[test]
fn a_step_that_changes_no_sheet_is_answered_as_in_a_free_workbook() {
    for protection in ["", LOCK] {
        let mut workbook = Workbook::open(&book(protection)).unwrap();
        let same = [
            Op::MoveSheet { from: 1, to: 1 },
            Op::RenameSheet {
                sheet: SheetId(1),
                name: "Second".into(),
            },
        ];
        for op in same {
            let receipt = workbook.apply_ops(vec![op], OPTIONS).unwrap();
            assert!(!receipt.applied, "{protection}");
        }
    }
}

#[test]
fn a_structure_without_a_lock_is_free() {
    for open in [
        "",
        r#"<workbookProtection lockStructure="0"/>"#,
        r#"<workbookProtection lockWindows="1"/>"#,
        r#"<workbookProtection xmlns:e="urn:other" e:lockStructure="1"/>"#,
    ] {
        for (op, _) in sheet_edits() {
            let mut workbook = Workbook::open(&book(open)).unwrap();
            assert!(workbook.apply_ops(vec![op], OPTIONS).unwrap().applied);
        }
    }
}

#[test]
fn cells_and_rows_of_a_protected_structure_stay_editable() {
    let mut workbook = Workbook::open(&book(LOCK)).unwrap();
    workbook
        .edit_cell(SheetId(0), CellRef::new(0, 0), "7", OPTIONS)
        .unwrap();
    let rows = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    workbook.apply_ops(vec![rows], OPTIONS).unwrap();
    assert!(workbook_xml(&workbook.save().unwrap()).contains(LOCK));
}

/// A program is refused with `locked-target`, unless it asks to write through protection as it does
/// for protected sheets. The lock stays in the file, and the step can be undone.
#[test]
fn programs_are_refused_unless_they_ask_to_write_through() {
    let mut workbook = Workbook::open(&book(LOCK)).unwrap();
    let request = |workbook: &Workbook, more: Value| {
        let mut request = json!({
            "expectVersion": workbook.version(),
            "source": "agent",
            "steps": [{"op": "addSheet", "name": "New"}],
        });
        for (field, value) in more.as_object().unwrap() {
            request[field] = value.clone();
        }
        request.to_string()
    };
    for more in [json!({}), json!({"protectedSheets": "refuse"})] {
        let answer = workbook
            .apply_edits_json(&request(&workbook, more))
            .unwrap();
        let answer: Value = serde_json::from_str(&answer).unwrap();
        assert_eq!(answer["ok"], json!(false));
        assert_eq!(answer["failure"]["code"], json!("locked-target"));
        assert_eq!(
            answer["failure"]["message"],
            json!("the workbook's structure is protected against adding sheets")
        );
    }
    let allowed = request(&workbook, json!({"protectedSheets": "allow"}));
    let answer = workbook.apply_edits_json(&allowed).unwrap();
    let answer: Value = serde_json::from_str(&answer).unwrap();
    assert_eq!(answer["ok"], json!(true), "{answer}");
    assert_eq!(names(&workbook).len(), 4);
    assert!(workbook_xml(&workbook.save().unwrap()).contains(LOCK));
    workbook.undo(OPTIONS).unwrap();
    assert_eq!(names(&workbook), ["First", "Second", "Third"]);
    workbook.redo(OPTIONS).unwrap();
    assert_eq!(names(&workbook).len(), 4);
}
