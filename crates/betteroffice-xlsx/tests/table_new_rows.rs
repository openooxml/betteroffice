//! Rows put into a table take the formulas of its columns in the step that puts them there.

use betteroffice_xlsx::{CalculationOptions, CellRef, CellValue, Op, SheetId, Workbook};
use serde_json::json;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const SHEET: SheetId = SheetId(0);

/// `Sales` in A1:E6: Price, Units, Total from both by name, Twice by address and Note, in four data
/// rows and a totals row, and the sum of Total in H1.
fn book() -> Vec<u8> {
    book_with("")
}

/// [`book`] with `tail` behind its cells.
fn book_with(tail: &str) -> Vec<u8> {
    let total = "Sales[[#This Row],[Price]]*Sales[[#This Row],[Units]]";
    let text =
        |at: &str, text: &str| format!(r#"<c r="{at}" t="inlineStr"><is><t>{text}</t></is></c>"#);
    let mut rows = format!(
        r#"<row r="1">{}{}{}{}{}<c r="H1"><f>SUM(Sales[Total])</f><v>28</v></c></row>"#,
        text("A1", "Price"),
        text("B1", "Units"),
        text("C1", "Total"),
        text("D1", "Twice"),
        text("E1", "Note")
    );
    for row in 2..=5 {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>2</v></c><c r="C{row}" s="1"><f>{total}</f><v>{}</v></c><c r="D{row}"><f>B{row}*2</f><v>4</v></c>{}</row>"#,
            row * 2,
            text(&format!("E{row}"), "kept")
        ));
    }
    rows.push_str(r#"<row r="6"><c r="C6"><f>SUBTOTAL(109,Sales[Total])</f><v>28</v></c></row>"#);
    let columns: String = ["Price", "Units", "Total", "Twice", "Note"]
        .iter()
        .zip(1..)
        .map(|(name, id)| format!(r#"<tableColumn id="{id}" name="{name}"/>"#))
        .collect();
    let relationship = |id: &str, kind: &str, target: &str| {
        format!(
            r#"<Relationships xmlns="{RELS}"><Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/></Relationships>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"#.to_owned(),
        ),
        ("_rels/.rels", relationship("rId1", "officeDocument", "xl/workbook.xml")),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(r#"<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{DOC_RELS}/styles" Target="styles.xml"/></Relationships>"#),
        ),
        (
            "xl/styles.xml",
            format!(r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf numFmtId="4" applyNumberFormat="1" xfId="0"/></cellXfs></styleSheet>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheetData>{rows}</sheetData>{tail}<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#),
        ),
        ("xl/worksheets/_rels/sheet1.xml.rels", relationship("rId1", "table", "../tables/table1.xml")),
        (
            "xl/tables/table1.xml",
            format!(r#"<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A1:E6" totalsRowCount="1"><tableColumns count="5">{columns}</tableColumns></table>"#),
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open() -> Workbook {
    Workbook::open(&book()).unwrap()
}

fn insert(workbook: &mut Workbook, row: u32, count: u32) {
    let at = row - 1;
    let rows = Op::InsertRows {
        sheet: SHEET,
        at,
        count,
    };
    workbook.apply_ops(vec![rows], OPTIONS).unwrap();
}

fn set(workbook: &mut Workbook, at: &str, input: &str) {
    let at = CellRef::parse_a1(at).unwrap();
    workbook.edit_cell(SHEET, at, input, OPTIONS).unwrap();
}

/// What the formula bar shows for `at`, with the `=`, or the value typed there.
fn input(workbook: &Workbook, at: &str) -> String {
    let at = CellRef::parse_a1(at).unwrap();
    workbook.cell(SHEET, at).unwrap().input
}

fn number(workbook: &Workbook, at: &str) -> Option<f64> {
    let at = CellRef::parse_a1(at).unwrap();
    match workbook.sheet(SHEET).unwrap().cell(at)?.value {
        CellValue::Number { value } => Some(value),
        _ => None,
    }
}

#[test]
fn a_new_row_takes_the_formulas_of_its_columns_and_the_total_counts_it() {
    let mut workbook = open();
    let total = input(&workbook, "C3");
    insert(&mut workbook, 4, 1);
    assert_eq!(input(&workbook, "C4"), total);
    // The look of the new cell is that of its row, whose cells are all blank.
    let at = CellRef::parse_a1("C4").unwrap();
    let sheet = workbook.sheet(SHEET).unwrap();
    assert_eq!(sheet.cell(at).unwrap().style, sheet.inherited_style(at));
    assert_eq!(input(&workbook, "D4"), "=B4*2");
    for blank in ["A4", "B4", "E4"] {
        assert_eq!(input(&workbook, blank), "", "{blank}");
    }
    set(&mut workbook, "A4", "100");
    set(&mut workbook, "B4", "3");
    assert_eq!(number(&workbook, "C4"), Some(300.0));
    assert_eq!(number(&workbook, "D4"), Some(6.0));
    assert_eq!(number(&workbook, "H1"), Some(328.0));
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(input(&saved, "C4"), total);
    assert_eq!(number(&saved, "H1"), Some(328.0));
}

#[test]
fn rows_at_either_end_and_several_at_once_are_filled() {
    for (row, count) in [(2, 1), (3, 3), (5, 1), (6, 1), (6, 2)] {
        let mut workbook = open();
        insert(&mut workbook, row, count);
        for new in row..row + count {
            let twice = input(&workbook, &format!("D{new}"));
            assert_eq!(twice, format!("=B{new}*2"), "{count} rows at {row}");
        }
    }
    // Above the table and below it a row is no row of it.
    for row in [1, 7] {
        let mut workbook = open();
        insert(&mut workbook, row, 1);
        assert_eq!(input(&workbook, &format!("D{row}")), "", "{row}");
    }
}

#[test]
fn the_row_and_its_formulas_are_one_step_of_undo() {
    let mut workbook = open();
    let (model, saved) = (workbook.model().clone(), workbook.save().unwrap());
    insert(&mut workbook, 4, 2);
    let filled = workbook.model().clone();
    for at in ["D4", "D5"] {
        assert_eq!(input(&workbook, at), format!("=B{}*2", &at[1..]));
    }
    for _ in 0..2 {
        assert!(workbook.undo(OPTIONS).unwrap().applied);
        assert_eq!(workbook.model(), &model);
        assert!(workbook.redo(OPTIONS).unwrap().applied);
        assert_eq!(workbook.model(), &filled);
    }
    workbook.undo(OPTIONS).unwrap();
    assert!(!workbook.undo(OPTIONS).unwrap().applied);
    let parts = |bytes: &[u8]| ooxml_opc::unzip_parts(bytes).unwrap();
    let sheet = |bytes: &[u8]| {
        let mut parts = parts(bytes).into_iter();
        parts.find(|(name, _)| name == "xl/worksheets/sheet1.xml")
    };
    assert_eq!(sheet(&workbook.save().unwrap()), sheet(&saved));
}

#[test]
fn a_deleted_row_comes_back_as_it_was() {
    let mut workbook = open();
    set(&mut workbook, "D4", "");
    set(&mut workbook, "C4", "7");
    let model = workbook.model().clone();
    let rows = Op::DeleteRows {
        sheet: SHEET,
        at: 3,
        count: 1,
    };
    workbook.apply_ops(vec![rows], OPTIONS).unwrap();
    workbook.undo(OPTIONS).unwrap();
    assert_eq!(workbook.model(), &model);
    assert_eq!(input(&workbook, "D4"), "");
    assert_eq!(input(&workbook, "C4"), "7");
}

#[test]
fn a_column_whose_rows_differ_stays_blank() {
    for (at, other) in [("D3", "5"), ("D3", ""), ("D4", "=B4*3"), ("D4", "=B3*2")] {
        let mut workbook = open();
        set(&mut workbook, at, other);
        insert(&mut workbook, 4, 1);
        assert_eq!(input(&workbook, "D4"), "", "{at} {other}");
        assert_ne!(input(&workbook, "C4"), "", "{at} {other}");
    }
}

fn column(workbook: &mut Workbook, formula: impl Fn(u32) -> String) {
    for row in 2..=5 {
        set(workbook, &format!("D{row}"), &formula(row));
    }
}

/// A wrong formula is worse than a blank cell.
#[test]
fn a_formula_that_reads_other_rows_is_filled_only_where_both_sides_agree() {
    let mut running = open();
    column(&mut running, |row| format!("=SUM($B$2:B{row})"));
    let mut elsewhere = open();
    let other = Op::AddSheet {
        index: 1,
        name: "Other".into(),
    };
    elsewhere.apply_ops(vec![other], OPTIONS).unwrap();
    column(&mut elsewhere, |row| format!("=Other!A{row}"));
    let mut before = open();
    column(&mut before, |row| format!("=D{}+B{row}", row - 1));
    let mut share = open();
    column(&mut share, |row| format!("=B{row}/B$6"));
    for (workbook, between, name) in [
        (&mut running, "=SUM($B$2:B4)", "running total"),
        (&mut elsewhere, "", "another sheet"),
        (&mut before, "", "the row before"),
        (&mut share, "=B4/B$7", "the totals row"),
    ] {
        for (row, expected) in [(4, between), (2, ""), (6, "")] {
            insert(workbook, row, 1);
            assert_eq!(
                input(workbook, &format!("D{row}")),
                expected,
                "{name} {row}"
            );
            workbook.undo(OPTIONS).unwrap();
        }
    }
}

#[test]
fn a_table_with_one_row_gives_only_what_reads_that_row() {
    for (row, formula, expected) in [
        (2, "=B2*2", "=B2*2"),
        (3, "=B2*2", "=B3*2"),
        (2, "=B1", ""),
        (3, "=B1", ""),
        (3, "=B2/B3", ""),
        (3, "=SUM(B:B)", ""),
        (3, "=B2*$B$2", ""),
    ] {
        let mut workbook = open();
        let rows = Op::DeleteRows {
            sheet: SHEET,
            at: 2,
            count: 3,
        };
        workbook.apply_ops(vec![rows], OPTIONS).unwrap();
        set(&mut workbook, "D2", formula);
        let total = input(&workbook, "C2");
        insert(&mut workbook, row, 1);
        let at = |col: &str| format!("{col}{row}");
        assert_eq!(input(&workbook, &at("D")), expected, "{formula} {row}");
        assert_eq!(input(&workbook, &at("C")), total, "{formula} {row}");
    }
}

#[test]
fn a_merged_cell_over_the_new_row_hides_no_formula() {
    let merged = r#"<mergeCells count="1"><mergeCell ref="D3:D4"/></mergeCells>"#;
    let mut workbook = Workbook::open(&book_with(merged)).unwrap();
    insert(&mut workbook, 4, 1);
    assert_eq!(input(&workbook, "D4"), "");
    assert_ne!(input(&workbook, "C4"), "");
}

/// A formula entered as an array reads its cells in another way than the same text without.
#[test]
fn an_array_formula_of_a_column_is_not_filled_as_a_plain_one() {
    let mut parts = ooxml_opc::unzip_parts(&book()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            let mut text = String::from_utf8(std::mem::take(bytes)).unwrap();
            for row in 2..=5 {
                let plain = format!("<f>B{row}*2</f>");
                let array = format!(r#"<f t="array" ref="D{row}">B{row}*2</f>"#);
                assert!(text.contains(&plain));
                text = text.replace(&plain, &array);
            }
            *bytes = text.into_bytes();
        }
    }
    let book = ooxml_opc::rezip_parts(&parts).unwrap();
    for row in [2, 4, 6] {
        let mut workbook = Workbook::open(&book).unwrap();
        insert(&mut workbook, row, 1);
        assert_eq!(input(&workbook, &format!("D{row}")), "", "{row}");
        assert_ne!(input(&workbook, &format!("C{row}")), "", "{row}");
    }
}

/// The look of a blank cell in the new row is the one of its row, else of its column. A number that
/// names no look of the workbook gives none and stops no insert.
#[test]
fn a_new_cell_looks_like_a_blank_one_of_its_row() {
    let looking = |cols: &str, row: &str| {
        let mut parts = ooxml_opc::unzip_parts(&book()).unwrap();
        for (name, bytes) in &mut parts {
            if name == "xl/worksheets/sheet1.xml" {
                let text = String::from_utf8(std::mem::take(bytes)).unwrap();
                assert!(text.contains("<sheetData>") && text.contains(r#"<row r="3">"#));
                *bytes = text
                    .replace("<sheetData>", &format!("{cols}<sheetData>"))
                    .replace(r#"<row r="3">"#, &format!(r#"<row r="3"{row}>"#))
                    .into_bytes();
            }
        }
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        insert(&mut workbook, 4, 2);
        [4, 5].map(|row| {
            assert_eq!(input(&workbook, &format!("D{row}")), format!("=B{row}*2"));
            let at = CellRef::parse_a1(&format!("D{row}")).unwrap();
            workbook.sheet(SHEET).unwrap().cell(at).unwrap().style
        })
    };
    let col =
        |style: u32| format!(r#"<cols><col min="4" max="4" width="9" style="{style}"/></cols>"#);
    assert_eq!(looking("", ""), [None; 2]);
    assert_eq!(looking(&col(1), ""), [Some(1); 2]);
    assert_eq!(looking("", r#" s="1" customFormat="1""#), [Some(1); 2]);
    assert_eq!(looking(&col(99), ""), [None; 2]);
}

/// More cells, or more text, than one insert fills: the rows come in blank.
#[test]
fn a_very_large_insert_leaves_its_rows_blank() {
    let mut workbook = open();
    insert(&mut workbook, 4, 60_000);
    assert_eq!(input(&workbook, "D4"), "");
    assert_eq!(input(&workbook, "D60004"), "=B60004*2");
    let mut workbook = open();
    column(&mut workbook, |row| {
        let sum = format!("SUM({})", vec![format!("B{row}"); 200].join(","));
        format!("={}", vec![sum; 13].join("+"))
    });
    // more than one insert may write, less than a sheet may hold
    insert(&mut workbook, 4, 1_000);
    assert_eq!(input(&workbook, "D4"), "");
    assert_ne!(input(&workbook, "D1004"), "");

    // measured as written: moved down, every reference of this one gets longer
    let mut workbook = open();
    column(&mut workbook, |row| {
        format!("=SUM({})", vec![format!("B{row}"); 32].join(","))
    });
    insert(&mut workbook, 4, 50_000);
    assert_eq!(input(&workbook, "D4"), "");
    assert!(workbook.save().is_ok());
}

/// Many large inserts together stay within what a save can write: the later ones come in blank.
#[test]
fn inserts_one_after_the_other_leave_a_workbook_that_saves() {
    let mut workbook = open();
    let padding = format!(r#"&"{}""#, "x".repeat(250)).repeat(28);
    column(&mut workbook, |row| format!("=B{row}{padding}"));
    let filled = (0..12)
        .take_while(|_| {
            insert(&mut workbook, 4, 1_000);
            !input(&workbook, "D4").is_empty()
        })
        .count();
    assert_eq!(filled, 4);
    assert!(workbook.save().is_ok());
    // a small one still takes its formula
    insert(&mut workbook, 3, 1);
    assert_ne!(input(&workbook, "D3"), "");
}

/// A column that is not filled takes nothing from the room of the others.
#[test]
fn a_column_left_blank_does_not_count() {
    let mut workbook = open();
    set(&mut workbook, "D4", "=B4*3");
    insert(&mut workbook, 4, 60_000);
    assert_eq!(input(&workbook, "D4"), "");
    assert_eq!(input(&workbook, "C4"), input(&workbook, "C3"));
    assert_eq!(input(&workbook, "C60003"), input(&workbook, "C3"));
}

#[test]
fn a_program_and_a_batch_insert_the_same_row() {
    let mut batch = open();
    let request = json!({ "expectVersion": batch.version(), "steps": [{
        "op": "insertRows", "position": "above",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A4" } }
    }] });
    let request = serde_json::from_value(request).unwrap();
    assert!(batch.apply_edits(&request).unwrap().unwrap().applied);
    let mut ops = open();
    insert(&mut ops, 4, 1);
    assert_eq!(batch.model(), ops.model());
    assert_eq!(input(&batch, "D4"), "=B4*2");
    // What a program writes into the new row afterwards stands.
    let mut both = open();
    let rows = Op::InsertRows {
        sheet: SHEET,
        at: 3,
        count: 1,
    };
    let cell = serde_json::from_value(json!({ "value": { "kind": "number", "value": 9.0 } }));
    let write = Op::SetCell {
        sheet: SHEET,
        at: CellRef::parse_a1("D4").unwrap(),
        cell: cell.unwrap(),
    };
    set(&mut both, "H1", "");
    for at in ["C2", "C3", "C4", "C5", "C6"] {
        set(&mut both, at, "");
    }
    both.apply_ops(vec![rows, write], OPTIONS).unwrap();
    assert_eq!(input(&both, "D4"), "9");
    both.undo(OPTIONS).unwrap();
    assert_eq!(input(&both, "D4"), "=B4*2");
}

#[test]
fn a_shared_workbook_still_takes_no_row() {
    let mut shared = Workbook::open_collaborative(&book(), 7).unwrap();
    let (model, state) = (shared.model().clone(), shared.encode_state_vector_v1());
    let rows = Op::InsertRows {
        sheet: SHEET,
        at: 3,
        count: 1,
    };
    assert!(shared.apply_ops(vec![rows], OPTIONS).is_err());
    assert_eq!(shared.model(), &model);
    assert_eq!(shared.encode_state_vector_v1(), state);
}
