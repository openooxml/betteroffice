use betteroffice_xlsx::{
    CalculationOptions, EditRequest, Op, ReadRequest, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::json;

const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const WORKBOOK: &str = "xl/workbook.xml";

fn source(count: usize, hide_second: bool) -> Vec<u8> {
    let model = WorkbookModel {
        sheets: (0..count).map(|i| Sheet::new(format!("Tab{i}"))).collect(),
        ..Default::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    if hide_second {
        let (_, xml) = parts.iter_mut().find(|(p, _)| p == WORKBOOK).unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replace(r#"name="Tab1""#, r#"name="Tab1" state="hidden""#)
            .into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn active_name(book: &Workbook) -> &str {
    &book.sheet(book.active_sheet()).unwrap().name
}

#[test]
fn sheet_transactions_restore_the_active_sheet_on_undo_and_redo() {
    let add = || Op::AddSheet {
        index: 0,
        name: "New".into(),
    };
    let remove = |index| Op::RemoveSheet { index };
    for (count, hidden) in [(1, false), (2, false), (3, false), (4, false), (3, true)] {
        let bytes = source(count, hidden);
        for active in 0..count {
            let mut cases = vec![vec![add(), remove(active + 1)]];
            if count > 1 {
                cases.push(vec![remove(active), add()]);
                for index in 0..count {
                    cases.push(vec![remove(index)]);
                    if index != active {
                        let move_sheet = Op::MoveSheet {
                            from: active,
                            to: index,
                        };
                        cases.push(vec![move_sheet, remove(index)]);
                    }
                }
            }
            for ops in cases {
                let mut book = Workbook::open(&bytes).unwrap();
                book.set_active_sheet(SheetId(active as u32)).unwrap();
                let original = book.model().clone();
                let before = active_name(&book).to_owned();
                let case = format!("{count} sheets, hidden={hidden}, active={before}, {ops:?}");
                book.apply_ops(ops, OPTIONS).unwrap();
                let after = active_name(&book).to_owned();

                book.undo(OPTIONS).unwrap();
                assert_eq!(active_name(&book), before, "{case}");
                assert_eq!(book.model(), &original, "{case}");
                book.redo(OPTIONS).unwrap();
                assert_eq!(active_name(&book), after, "{case}");
                book.undo(OPTIONS).unwrap();
                assert_eq!(active_name(&book), before, "{case}");
                assert_eq!(book.model(), &original, "{case}");
            }
        }
    }
}

#[test]
fn batch_sheet_ops_activate_the_first_surviving_visible_neighbor() {
    let remove = |index| Op::RemoveSheet { index };
    let cases: Vec<(usize, bool, usize, Vec<Op>, &str)> = vec![
        (3, false, 2, vec![remove(2), remove(0)], "Tab1"),
        (3, false, 0, vec![remove(0), remove(0)], "Tab2"),
        (4, true, 0, vec![remove(3), remove(0)], "Tab2"),
        (
            3,
            false,
            0,
            vec![
                Op::AddSheet {
                    index: 0,
                    name: "New".into(),
                },
                remove(1),
            ],
            "Tab1",
        ),
        (
            3,
            false,
            0,
            vec![remove(0), Op::MoveSheet { from: 0, to: 1 }],
            "Tab1",
        ),
    ];
    for (count, hidden, active, ops, expected) in cases {
        let mut book = Workbook::open(&source(count, hidden)).unwrap();
        book.set_active_sheet(SheetId(active as u32)).unwrap();
        let before = active_name(&book).to_owned();
        let case = format!("{count} sheets, hidden={hidden}, active={before}, {ops:?}");
        book.apply_ops(ops, OPTIONS).unwrap();
        assert_eq!(active_name(&book), expected, "{case} after");
        book.undo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), before, "{case} undo");
        book.redo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), expected, "{case} redo");
    }
}

#[derive(Clone, Copy, Debug)]
enum Step {
    Remove,
    Switch(&'static str),
    Undo,
    Redo,
}

type Steps = &'static [(Step, &'static str)];

fn remove_active(book: &mut Workbook, edits: bool) {
    if edits {
        let read = book.read_cells(&ReadRequest::default()).unwrap().unwrap();
        let sheet_id = read.sheets[book.active_sheet().0 as usize].sheet_id.clone();
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": book.version(),
            "steps": [{ "op": "removeSheet", "sheetId": sheet_id }],
        }))
        .unwrap();
        book.apply_edits(&request).unwrap().unwrap();
    } else {
        let index = book.active_sheet().0 as usize;
        book.apply_ops(vec![Op::RemoveSheet { index }], OPTIONS)
            .unwrap();
    }
}

#[test]
fn active_sheet_removal_sequences_agree_between_apply_ops_and_apply_edits() {
    use Step::*;
    let rows: &[(&str, bool, Steps)] = &[
        (
            "a",
            false,
            &[
                (Remove, "Tab1"),
                (Switch("Tab2"), "Tab2"),
                (Remove, "Tab3"),
                (Undo, "Tab2"),
                (Undo, "Tab0"),
                (Redo, "Tab2"),
                (Redo, "Tab3"),
            ],
        ),
        (
            "b",
            true,
            &[(Remove, "Tab2"), (Undo, "Tab0"), (Redo, "Tab2")],
        ),
        (
            "c",
            false,
            &[
                (Remove, "Tab1"),
                (Undo, "Tab0"),
                (Switch("Tab2"), "Tab2"),
                (Redo, "Tab2"),
                (Undo, "Tab2"),
            ],
        ),
        (
            "d",
            false,
            &[
                (Remove, "Tab1"),
                (Switch("Tab2"), "Tab2"),
                (Undo, "Tab0"),
                (Redo, "Tab2"),
            ],
        ),
    ];
    for (row, hidden, steps) in rows {
        for edits in [false, true] {
            let mut book = Workbook::open(&source(4, *hidden)).unwrap();
            book.set_active_sheet(SheetId(0)).unwrap();
            for (step, expected) in *steps {
                match step {
                    Remove => remove_active(&mut book, edits),
                    Switch(name) => {
                        let index = book
                            .model()
                            .sheets
                            .iter()
                            .position(|sheet| sheet.name == *name)
                            .unwrap();
                        book.set_active_sheet(SheetId(index as u32)).unwrap();
                    }
                    Undo => {
                        book.undo(OPTIONS).unwrap();
                    }
                    Redo => {
                        book.redo(OPTIONS).unwrap();
                    }
                }
                assert_eq!(
                    active_name(&book),
                    *expected,
                    "row {row}, edits={edits}, {step:?}"
                );
            }
        }
    }
}

#[test]
fn undoing_first_sheet_removal_preserves_workbook_and_worksheet_bytes() {
    let bytes = source(2, false);
    let mut book = Workbook::open(&bytes).unwrap();
    book.apply_ops(vec![Op::RemoveSheet { index: 0 }], OPTIONS)
        .unwrap();
    book.undo(OPTIONS).unwrap();

    let saved = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    for (path, xml) in ooxml_opc::unzip_parts(&bytes).unwrap() {
        if path == WORKBOOK {
            assert!(!std::str::from_utf8(&xml).unwrap().contains("bookViews"));
        } else if !path.starts_with("xl/worksheets/") {
            continue;
        }
        let (_, actual) = saved.iter().find(|(p, _)| p == &path).unwrap();
        assert_eq!(actual, &xml, "{path}");
    }
}
