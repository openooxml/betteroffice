//! A byte order mark in front of a part, as many .NET writers put there, changes nothing an edit saves.

use std::collections::BTreeMap;

use betteroffice_xlsx::{CalculationOptions, CellRef, Op, SheetId, Workbook};
use serde_json::{Value, json};

/// A made workbook that holds a table, notes with a thread, a picture, a linked text box, charts, an
/// outside link and rules.
const EVERY_PART: &[u8] = include_bytes!("fixtures/every-part.xlsx");
const MARK: &[u8] = b"\xEF\xBB\xBF";

type Parts = BTreeMap<String, Vec<u8>>;
type Edit = fn(&mut Workbook);

fn input(address: &str, text: &str) -> Value {
    let range = json!({ "kind": "a1", "a1": address });
    json!({
        "op": "setCellInputs",
        "target": { "sheetId": "sheet:0", "range": range },
        "inputs": [[text]],
    })
}

fn steps(workbook: &mut Workbook, step: Value) {
    let request = json!({ "expectVersion": workbook.version(), "steps": [step] });
    let outcome = workbook.apply_edits_json(&request.to_string()).unwrap();
    assert!(outcome.contains(r#""ok":true"#), "{outcome}");
}

fn rows(workbook: &mut Workbook, op: Op) {
    workbook
        .apply_ops(vec![op], CalculationOptions::default())
        .unwrap();
}

const EDITS: [(&str, Edit); 5] = [
    ("a heading that a formula of its table names", |workbook| {
        steps(workbook, input("D1", "Area"));
    }),
    ("the row a table is sorted by goes", |workbook| {
        let (sheet, at, count) = (SheetId(0), 1, 1);
        rows(workbook, Op::DeleteRows { sheet, at, count });
    }),
    ("a row above notes, rules and charts", |workbook| {
        let (sheet, at, count) = (SheetId(0), 2, 1);
        rows(workbook, Op::InsertRows { sheet, at, count });
    }),
    ("bold", |workbook| {
        let range = json!({ "kind": "a1", "a1": "A2" });
        let target = json!({ "sheetId": "sheet:0", "range": range });
        steps(
            workbook,
            json!({ "op": "patchStyle", "target": target, "patch": { "bold": true } }),
        );
    }),
    ("a sheet with another name", |workbook| {
        steps(
            workbook,
            json!({ "op": "renameSheet", "sheetId": "sheet:0", "name": "New & old" }),
        );
    }),
];

/// What `edit` saves, and the text of a cell once that is opened again, with the mark in front of `marked`.
fn saved(source: &Parts, marked: &[&String], edit: Edit) -> (Parts, String) {
    let parts = source
        .iter()
        .map(|(path, bytes)| {
            let mark = if marked.contains(&path) { MARK } else { b"" };
            (path.clone(), [mark, bytes].concat())
        })
        .collect::<Vec<_>>();
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    edit(&mut workbook);
    let bytes = workbook.save().unwrap();
    let again = Workbook::open(&bytes).unwrap();
    let total = again.model().sheets[1].cell(CellRef::parse_a1("C1").unwrap());
    (unmarked(&bytes), format!("{total:?}"))
}

fn unmarked(bytes: &[u8]) -> Parts {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| match bytes.strip_prefix(MARK) {
            Some(rest) => (path, rest.to_vec()),
            None => (path, bytes),
        })
        .collect()
}

#[test]
fn a_byte_order_mark_changes_nothing_an_edit_saves() {
    let source = unmarked(EVERY_PART);
    let xml = source
        .keys()
        .filter(|path| !path.ends_with(".png"))
        .collect::<Vec<_>>();
    assert_eq!(xml.len(), 28);
    let untouched = saved(&source, &[], |_| {});
    for (index, (name, edit)) in EDITS.into_iter().enumerate() {
        let plain = saved(&source, &[], edit);
        assert_ne!(plain.0, untouched.0, "{name} changes nothing");
        let alone = xml.iter().map(std::slice::from_ref);
        for marked in alone
            .skip(index)
            .step_by(EDITS.len())
            .chain([xml.as_slice()])
        {
            let (parts, total) = saved(&source, marked, edit);
            let other = parts
                .keys()
                .chain(plain.0.keys())
                .filter(|path| parts.get(*path) != plain.0.get(*path))
                .collect::<Vec<_>>();
            assert!(other.is_empty(), "{name}, mark in {marked:?}: {other:?}");
            assert_eq!(total, plain.1, "{name}, mark in {marked:?}");
        }
    }
}
