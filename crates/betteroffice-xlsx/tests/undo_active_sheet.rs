use betteroffice_xlsx::{CalculationOptions, Op, Sheet, SheetId, Workbook, WorkbookModel};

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
fn redo_keeps_a_sheet_switched_to_after_undoing_active_sheet_removal() {
    for hidden in [false, true] {
        let bytes = source(3, hidden);
        let mut book = Workbook::open(&bytes).unwrap();
        book.set_active_sheet(SheetId(0)).unwrap();
        book.apply_ops(vec![Op::RemoveSheet { index: 0 }], OPTIONS)
            .unwrap();
        book.undo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), "Tab0", "hidden={hidden}");
        book.set_active_sheet(SheetId(2)).unwrap();
        book.redo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), "Tab2", "hidden={hidden}");
        book.undo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), "Tab0", "hidden={hidden}");

        let mut book = Workbook::open(&bytes).unwrap();
        book.set_active_sheet(SheetId(0)).unwrap();
        book.apply_ops(vec![Op::RemoveSheet { index: 0 }], OPTIONS)
            .unwrap();
        let after = active_name(&book).to_owned();
        book.undo(OPTIONS).unwrap();
        book.redo(OPTIONS).unwrap();
        assert_eq!(active_name(&book), after, "hidden={hidden}");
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
