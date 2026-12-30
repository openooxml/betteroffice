//! Tables stay on their own sheets when sheets are inserted, deleted or
//! moved, so structured references keep reading the same cells. Deleting a
//! sheet takes its tables with it, and a structured reference to one of them
//! becomes `#REF!`, as Excel saves it. Undo brings the tables and the
//! formulas back.

use betteroffice_xlsx::{
    CalculationOptions, CellRef, CellValue, EditFailureCode, EditHistory, EditOperation,
    EditRequest, EditStep, Op, RangeAddress, RangeTarget, Workbook,
};
use xlsx_model::{CellProvider, ErrorValue, SheetId};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let mut xml =
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{RELS}">"#);
    for (id, kind, target) in entries {
        xml.push_str(&format!(
            r#"<Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/>"#
        ));
    }
    xml + "</Relationships>"
}

fn worksheet(rows: &str, tail: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheetData>{rows}</sheetData>{tail}</worksheet>"#
    )
}

fn table(id: u32, name: &str, range: &str, column: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><table xmlns="{MAIN}" id="{id}" name="{name}" displayName="{name}" ref="{range}"><tableColumns count="1"><tableColumn id="1" name="{column}"/></tableColumns></table>"#
    )
}

const TABLE_PART: &str = r#"<tableParts count="1"><tablePart r:id="rIdT"/></tableParts>"#;

/// `First` (no table), `Data` with table `Amounts` (1, 2), `Later` with
/// table `Prices` (10, 20), and `Other`, whose A1 sums `Amounts[Amt]` and
/// whose A2 sums `Prices[Price]`.
fn book() -> Vec<u8> {
    book_with("")
}

/// [`book`] with `extra` appended to `Other`'s rows.
fn book_with(extra: &str) -> Vec<u8> {
    let other = format!(
        r#"<row r="1"><c r="A1"><f>SUM(Amounts[Amt])</f><v>3</v></c></row><row r="2"><c r="A2"><f>SUM(Prices[Price])</f><v>30</v></c></row>{extra}"#
    );
    let parts = vec![
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"#.to_owned(),
        ),
        ("_rels/.rels", relationships(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        (
            "xl/workbook.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="First" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/><sheet name="Later" sheetId="3" r:id="rId3"/><sheet name="Other" sheetId="4" r:id="rId4"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "worksheet", "worksheets/sheet2.xml"),
                ("rId3", "worksheet", "worksheets/sheet3.xml"),
                ("rId4", "worksheet", "worksheets/sheet4.xml"),
            ]),
        ),
        (
            "xl/worksheets/sheet1.xml",
            worksheet(r#"<row r="1"><c r="A1"><v>100</v></c></row><row r="2"><c r="A2"><v>200</v></c></row><row r="3"><c r="A3"><v>300</v></c></row>"#, ""),
        ),
        (
            "xl/worksheets/sheet2.xml",
            worksheet(
                r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Amt</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>"#,
                TABLE_PART,
            ),
        ),
        ("xl/worksheets/_rels/sheet2.xml.rels", relationships(&[("rIdT", "table", "../tables/table1.xml")])),
        (
            "xl/worksheets/sheet3.xml",
            worksheet(
                r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Price</t></is></c></row><row r="2"><c r="A2"><v>10</v></c></row><row r="3"><c r="A3"><v>20</v></c></row>"#,
                TABLE_PART,
            ),
        ),
        ("xl/worksheets/_rels/sheet3.xml.rels", relationships(&[("rIdT", "table", "../tables/table2.xml")])),
        (
            "xl/worksheets/sheet4.xml",
            worksheet(&other, ""),
        ),
        ("xl/tables/table1.xml", table(1, "Amounts", "A1:A3", "Amt")),
        ("xl/tables/table2.xml", table(2, "Prices", "A1:A3", "Price")),
    ];
    let parts = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn remove(workbook: &mut Workbook, index: usize) {
    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index }],
            CalculationOptions::default(),
        )
        .unwrap();
}

/// Each table's name with the name of the sheet it now sits on.
fn tables(workbook: &Workbook) -> Vec<(String, Option<String>)> {
    let model = workbook.model();
    model
        .tables
        .iter()
        .map(|table| {
            let sheet = model
                .sheets
                .get(table.sheet.0 as usize)
                .map(|sheet| sheet.name.clone());
            (table.name.clone(), sheet)
        })
        .collect()
}

fn other(workbook: &Workbook) -> SheetId {
    SheetId(workbook.model().sheets.len() as u32 - 1)
}

fn formula(workbook: &Workbook, address: &str) -> Option<String> {
    let sheet = &workbook.model().sheets[other(workbook).0 as usize];
    sheet
        .cell(at(address))
        .and_then(|cell| cell.formula.clone())
}

fn value(workbook: &Workbook, address: &str) -> CellValue {
    workbook.model().value(other(workbook), at(address))
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn named(entries: &[(&str, &str)]) -> Vec<(String, Option<String>)> {
    entries
        .iter()
        .map(|(table, sheet)| ((*table).to_owned(), Some((*sheet).to_owned())))
        .collect()
}

/// Deleting the sheet that holds `Amounts` drops the table, and the
/// structured reference to it becomes `#REF!` and evaluates to `#REF!`;
/// `Prices`, on a later sheet, stays where it was and keeps its sum.
#[test]
fn deleting_a_tables_sheet_drops_the_table_and_its_references_become_ref() {
    let mut workbook = Workbook::open(&book()).unwrap();
    assert_eq!(
        tables(&workbook),
        named(&[("Amounts", "Data"), ("Prices", "Later")])
    );
    remove(&mut workbook, 1);
    assert_eq!(tables(&workbook), named(&[("Prices", "Later")]));
    assert_eq!(formula(&workbook, "A1").as_deref(), Some("SUM(#REF!)"));
    assert_eq!(
        value(&workbook, "A1"),
        CellValue::Error {
            value: ErrorValue::Ref
        }
    );
    assert_eq!(
        formula(&workbook, "A2").as_deref(),
        Some("SUM(Prices[Price])")
    );
    assert_eq!(value(&workbook, "A2"), number(30.0));
}

/// Deleting a sheet before both tables leaves each table on its own sheet,
/// so every structured reference reads the cells it read before.
#[test]
fn deleting_an_earlier_sheet_keeps_every_table_on_its_own_sheet() {
    let mut workbook = Workbook::open(&book()).unwrap();
    remove(&mut workbook, 0);
    assert_eq!(
        tables(&workbook),
        named(&[("Amounts", "Data"), ("Prices", "Later")])
    );
    assert_eq!(value(&workbook, "A1"), number(3.0));
    assert_eq!(value(&workbook, "A2"), number(30.0));
}

/// Inserting a sheet before the tables leaves each on its own sheet too.
#[test]
fn inserting_an_earlier_sheet_keeps_every_table_on_its_own_sheet() {
    let mut workbook = Workbook::open(&book()).unwrap();
    workbook
        .apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "New".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        tables(&workbook),
        named(&[("Amounts", "Data"), ("Prices", "Later")])
    );
    assert_eq!(value(&workbook, "A1"), number(3.0));
    assert_eq!(value(&workbook, "A2"), number(30.0));
}

/// Moving sheets around, the tables' own and others, leaves each table on
/// its own sheet.
#[test]
fn moving_sheets_keeps_every_table_on_its_own_sheet() {
    for (from, to) in [(2, 0), (0, 3), (1, 2), (3, 1)] {
        let mut workbook = Workbook::open(&book()).unwrap();
        workbook
            .apply_ops(
                vec![Op::MoveSheet { from, to }],
                CalculationOptions::default(),
            )
            .unwrap();
        assert_eq!(
            tables(&workbook),
            named(&[("Amounts", "Data"), ("Prices", "Later")]),
            "move {from} to {to}"
        );
        let other = workbook
            .model()
            .sheets
            .iter()
            .position(|sheet| sheet.name == "Other")
            .unwrap();
        let read = |address: &str| workbook.model().value(SheetId(other as u32), at(address));
        assert_eq!(read("A1"), number(3.0), "move {from} to {to}");
        assert_eq!(read("A2"), number(30.0), "move {from} to {to}");
    }
}

/// The save writes what the workbook now holds: no part for the dropped
/// table, and on reopening the same tables on the same sheets.
#[test]
fn a_saved_deletion_reopens_with_the_same_tables_on_the_same_sheets() {
    for index in [0, 1] {
        let mut workbook = Workbook::open(&book()).unwrap();
        remove(&mut workbook, index);
        let expected = tables(&workbook);
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(tables(&reopened), expected, "delete #{index}");
        assert_eq!(
            formula(&reopened, "A1"),
            formula(&workbook, "A1"),
            "delete #{index}"
        );
    }
}

/// A reference into another workbook beside a structured reference is
/// rewritten around; a formula naming the dropped table in text the rewrite
/// cannot read refuses the deletion, leaving the workbook as it was.
#[test]
fn a_reference_to_the_dropped_table_that_cannot_be_rewritten_refuses_the_deletion() {
    let mut workbook = Workbook::open(&book_with(
        r#"<row r="3"><c r="A3"><f>[1]Rates!$A$1*SUM(Amounts[Amt])</f><v>0</v></c></row>"#,
    ))
    .unwrap();
    remove(&mut workbook, 1);
    assert_eq!(
        formula(&workbook, "A3").as_deref(),
        Some("[1]Rates!$A$1*SUM(#REF!)")
    );

    let mut workbook = Workbook::open(&book_with(
        r#"<row r="3"><c r="A3"><f>[Rates.xlsx]Rates!$A$1*SUM(Amounts[Amt])</f><v>0</v></c></row>"#,
    ))
    .unwrap();
    let before = workbook.model().clone();
    let error = workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        error.to_string().contains("cannot be safely rewritten"),
        "{error}"
    );
    assert_eq!(workbook.model(), &before);
}

/// Undo brings back the deleted sheet's table and the formula text.
#[test]
fn undo_restores_the_table_and_the_structured_reference() {
    let mut workbook = Workbook::open(&book()).unwrap();
    let opened = workbook.model().clone();
    remove(&mut workbook, 1);
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().tables, opened.tables);
    assert_eq!(
        formula(&workbook, "A1").as_deref(),
        Some("SUM(Amounts[Amt])")
    );
    assert_eq!(value(&workbook, "A1"), number(3.0));
}

fn edit(workbook: &mut Workbook, op: Op) -> Result<(), String> {
    workbook
        .apply_ops(vec![op], CalculationOptions::default())
        .map(|_| ())
        .map_err(|error| error.to_string())
}

fn range(workbook: &Workbook) -> String {
    workbook.model().tables[0].range.to_a1()
}

/// A table follows the rows and columns around it, in the saved part too, and
/// the structured references to it keep their values.
#[test]
fn a_table_follows_inserted_and_deleted_rows_and_columns() {
    let sheet = SheetId(1);
    let cases = [
        (
            Op::InsertRows {
                sheet,
                at: 0,
                count: 2,
            },
            "A3:A5",
            3.0,
        ),
        (
            Op::InsertRows {
                sheet,
                at: 1,
                count: 1,
            },
            "A1:A4",
            3.0,
        ),
        (
            Op::InsertRows {
                sheet,
                at: 3,
                count: 1,
            },
            "A1:A3",
            3.0,
        ),
        (
            Op::DeleteRows {
                sheet,
                at: 1,
                count: 1,
            },
            "A1:A2",
            2.0,
        ),
        (
            Op::DeleteRows {
                sheet,
                at: 2,
                count: 5,
            },
            "A1:A2",
            1.0,
        ),
        (
            Op::InsertCols {
                sheet,
                at: 0,
                count: 1,
            },
            "B1:B3",
            3.0,
        ),
        (
            Op::DeleteCols {
                sheet,
                at: 1,
                count: 1,
            },
            "A1:A3",
            3.0,
        ),
    ];
    for (op, expected, sum) in cases {
        let mut workbook = Workbook::open(&book()).unwrap();
        let opened = workbook.model().tables.clone();
        edit(&mut workbook, op.clone()).unwrap();
        assert_eq!(range(&workbook), expected, "{op:?}");
        assert_eq!(value(&workbook, "A1"), number(sum), "{op:?}");
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(range(&reopened), expected, "saved after {op:?}");
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.model().tables, opened, "undo of {op:?}");
        assert_eq!(value(&workbook, "A1"), number(3.0), "undo of {op:?}");
    }
}

#[test]
fn an_edit_that_would_break_a_table_is_refused() {
    let sheet = SheetId(1);
    for op in [
        Op::DeleteRows {
            sheet,
            at: 0,
            count: 1,
        },
        Op::DeleteRows {
            sheet,
            at: 1,
            count: 2,
        },
        Op::DeleteCols {
            sheet,
            at: 0,
            count: 1,
        },
    ] {
        let mut workbook = Workbook::open(&book()).unwrap();
        let before = workbook.model().clone();
        let error = edit(&mut workbook, op.clone()).unwrap_err();
        assert!(error.contains("Table Amounts"), "{op:?}: {error}");
        assert_eq!(workbook.model(), &before, "{op:?}");
    }
}

/// No save can tell two tables of one name apart, so neither of them moves.
#[test]
fn a_table_that_shares_its_name_stays_where_it_is() {
    let mut parts = ooxml_opc::unzip_parts(&book()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/tables/table2.xml" {
            *bytes = table(2, "AMOUNTS", "A1:A3", "Price").into_bytes();
        }
        if name == "xl/worksheets/sheet4.xml" {
            *bytes = worksheet("", "").into_bytes();
        }
    }
    let book = ooxml_opc::rezip_parts(&parts).unwrap();
    for sheet in [SheetId(1), SheetId(2)] {
        let insert = |at| Op::InsertRows {
            sheet,
            at,
            count: 1,
        };
        let mut workbook = Workbook::open(&book).unwrap();
        let before = workbook.model().clone();
        let error = edit(&mut workbook, insert(1)).unwrap_err();
        assert!(error.contains("shares its name"), "{error}");
        assert_eq!(workbook.model(), &before);
        edit(&mut workbook, insert(3)).unwrap();
        assert_eq!(workbook.model().tables, before.tables);
    }
}

/// Only a table that reaches the last row gives rows up; any other one would lose them unseen.
#[test]
fn a_table_near_the_last_row_keeps_all_its_rows() {
    let book = book_with_table(&table(1, "Amounts", "A1:A1048570", "Amt"));
    let insert = |count| Op::InsertRows {
        sheet: SheetId(1),
        at: 0,
        count,
    };
    let mut workbook = Workbook::open(&book).unwrap();
    let error = edit(&mut workbook, insert(7)).unwrap_err();
    assert!(error.contains("would leave the sheet grid"), "{error}");
    assert_eq!(range(&workbook), "A1:A1048570");
    edit(&mut workbook, insert(6)).unwrap();
    assert_eq!(range(&workbook), "A7:A1048576");
}

/// A table over whole columns still takes rows while the last rows of the sheet are empty.
#[test]
fn a_table_that_reaches_the_last_row_takes_rows() {
    let sheet = SheetId(1);
    let insert = |at| Op::InsertRows {
        sheet,
        at,
        count: 2,
    };
    let book = book_with_table(&table(1, "Amounts", "A1:A1048576", "Amt"));
    for (at_row, expected) in [(3, "A1:A1048576"), (0, "A3:A1048576")] {
        let options = CalculationOptions::default();
        let mut workbook = Workbook::open_recalculated(&book, options).unwrap();
        edit(&mut workbook, insert(at_row)).unwrap();
        assert_eq!(range(&workbook), expected);
        assert_eq!(value(&workbook, "A1"), number(21.0), "{expected}");
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(range(&reopened), expected);
        workbook.undo(options).unwrap();
        assert_eq!(range(&workbook), "A1:A1048576", "undo of {expected}");
        assert_eq!(value(&workbook, "A1"), number(21.0), "undo of {expected}");

        let cell = betteroffice_xlsx::CellState {
            value: number(5.0),
            ..Default::default()
        };
        let last = Op::SetCell {
            sheet,
            at: at("A1048575"),
            cell,
        };
        edit(&mut workbook, last).unwrap();
        let before = workbook.model().clone();
        let error = edit(&mut workbook, insert(at_row)).unwrap_err();
        assert!(error.contains("would discard content"), "{error}");
        assert_eq!(workbook.model(), &before);
    }
}

/// Excel writes `<f ca="1"/>` for a cell filled by the array formula of another cell.
#[test]
fn an_empty_formula_does_not_block_a_row_insert() {
    let mut workbook = Workbook::open(&book_with(
        r#"<row r="3"><c r="A3"><f ca="1"/><v>5</v></c></row>"#,
    ))
    .unwrap();
    let sheet = other(&workbook);
    edit(
        &mut workbook,
        Op::InsertRows {
            sheet,
            at: 0,
            count: 1,
        },
    )
    .unwrap();
    assert_eq!(value(&workbook, "A4"), number(5.0));
}

/// The same beside the array, saved, undone and redone.
#[test]
fn an_empty_formula_does_not_block_a_row_insert_beside_its_array() {
    let book = book_with(
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:A4">{5;6}</f><v>5</v></c></row><row r="4"><c r="A4"><f ca="1"/><v>6</v></c></row>"#,
    );
    let options = CalculationOptions::default();
    for observed in [false, true] {
        for (at_row, second) in [(0, "A5"), (4, "A4")] {
            let mut workbook = Workbook::open(&book).unwrap();
            let observer = observed.then(|| workbook.observe_update_v1(|_| {}).unwrap());
            let sheet = other(&workbook);
            let insert = Op::InsertRows {
                sheet,
                at: at_row,
                count: 1,
            };
            let opened = workbook.model().clone();
            edit(&mut workbook, insert.clone()).unwrap();
            let first = if at_row == 0 { "A4" } else { "A3" };
            let reopened = Workbook::open_recalculated(&workbook.save().unwrap(), options).unwrap();
            for book in [&workbook, &reopened] {
                assert_eq!(value(book, first), number(5.0));
                assert_eq!(value(book, second), number(6.0));
            }
            workbook.encode_state_as_update_v1();
            let edited = workbook.model().clone();
            workbook.undo(options).unwrap();
            assert_eq!(workbook.model(), &opened);
            workbook.redo(options).unwrap();
            assert_eq!(workbook.model(), &edited);
            edit(&mut workbook, insert).unwrap();
            workbook.encode_state_as_update_v1();
            drop(observer);
        }
    }
}

/// The next result would overwrite what such an edit puts among the cells of the array.
#[test]
fn an_edit_through_an_array_with_empty_formulas_is_refused() {
    let book = book_with(concat!(
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:B5">{1,2;3,4;5,6}</f><v>1</v></c><c r="B3"><f ca="1"/><v>2</v></c></row>"#,
        r#"<row r="4"><c r="A4"><f ca="1"/><v>3</v></c><c r="B4"><f ca="1"/><v>4</v></c></row>"#,
        r#"<row r="5"><c r="A5"><f ca="1"/><v>5</v></c><c r="B5"><f ca="1"/><v>6</v></c></row>"#,
        r#"<row r="6"><c r="A6"><v>99</v></c></row>"#,
    ));
    let options = CalculationOptions::default();
    let mut workbook = Workbook::open(&book).unwrap();
    let sheet = other(&workbook);
    let rows = |insert, at, count| match insert {
        true => Op::InsertRows { sheet, at, count },
        false => Op::DeleteRows { sheet, at, count },
    };
    let row = |row, before| Op::MoveRows {
        sheet,
        row,
        count: 1,
        before,
    };
    let opened = workbook.model().clone();
    let mut through = vec![
        rows(true, 3, 1),
        rows(true, 4, 2),
        rows(false, 2, 1),
        rows(false, 3, 1),
        rows(false, 4, 2),
        Op::InsertCols {
            sheet,
            at: 1,
            count: 1,
        },
        Op::DeleteCols {
            sheet,
            at: 0,
            count: 1,
        },
    ];
    if cfg!(feature = "unstable-track-moves") {
        through.extend([row(3, 7), row(7, 3)]);
    }
    for op in through {
        let error = edit(&mut workbook, op.clone()).unwrap_err();
        assert!(
            error.contains("cannot be safely rewritten"),
            "{op:?}: {error}"
        );
        assert_eq!(workbook.model(), &opened, "{op:?}");
    }
    let error = edit(&mut workbook, rows(false, 3, u32::MAX)).unwrap_err();
    assert!(error.contains("exceeds sheet bounds"), "{error}");
    let columns = Op::DeleteCols {
        sheet,
        at: 0,
        count: 2,
    };
    let kept = |workbook: &Workbook| {
        let sheet = workbook.model().sheet(sheet).unwrap();
        let values = sheet
            .iter_cells()
            .map(|(at, cell)| (at, cell.value.clone()));
        (
            sheet.array_formulas().collect::<Vec<_>>(),
            values.collect::<Vec<_>>(),
        )
    };
    for (op, left) in [
        (rows(true, 2, 1), Some("A7")),
        (rows(true, 5, 1), Some("A7")),
        (rows(false, 0, 2), Some("A4")),
        (rows(false, 2, 3), Some("A3")),
        (rows(false, 5, 1), None),
        (columns, None),
    ] {
        edit(&mut workbook, op.clone()).unwrap();
        workbook.recalculate_all(options);
        if let Some(left) = left {
            assert_eq!(value(&workbook, left), number(99.0), "{op:?}");
        }
        let edited = kept(&workbook);
        workbook.undo(options).unwrap();
        assert_eq!(workbook.model(), &opened, "{op:?}");
        workbook.redo(options).unwrap();
        assert_eq!(kept(&workbook), edited, "{op:?}");
        workbook.undo(options).unwrap();
        assert_eq!(workbook.model(), &opened, "{op:?}");
        let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(kept(&saved), kept(&workbook), "{op:?}");
    }
}

/// Two results in `A3:A4`, the second marked with an empty formula, and 99 in column `A` of `row`.
fn growing_array(formula: &str, row: u32) -> Vec<u8> {
    book_with(&format!(
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:A4">{formula}</f><v>1</v></c></row><row r="4"><c r="A4"><f ca="1"/><v>2</v></c></row><row r="{row}"><c r="A{row}"><v>99</v></c></row>"#
    ))
}

/// Inserts or deletes the row below the array of [`growing_array`].
fn shift_below(sheet: SheetId, insert: bool) -> Op {
    let (at, count) = (4, 1);
    match insert {
        true => Op::InsertRows { sheet, at, count },
        false => Op::DeleteRows { sheet, at, count },
    }
}

/// An array can be longer by the time a row edit beside it is undone or redone. The step would
/// then take a row out of its result and move the number below it into its cells.
#[test]
fn undo_and_redo_do_not_cut_an_array_that_has_grown() {
    let step = |workbook: &mut Workbook, redo: bool| match redo {
        true => workbook.redo(OPTIONS),
        false => workbook.undo(OPTIONS),
    };
    let refused = |workbook: &mut Workbook, redo: bool| {
        let before = workbook.model().clone();
        let error = step(workbook, redo).unwrap_err().to_string();
        assert!(error.contains("cannot be safely rewritten"), "{error}");
        assert_eq!(workbook.model(), &before);
        assert_eq!(value(workbook, "A6"), number(99.0));
    };

    // One step that makes room and fills it.
    let mut workbook = Workbook::open(&growing_array("{1;2}", 5)).unwrap();
    let sheet = other(&workbook);
    let longer = formula_cell(sheet, "A3", "{1;2;3}");
    workbook
        .apply_ops(vec![shift_below(sheet, true), longer], OPTIONS)
        .unwrap();
    assert_eq!(value(&workbook, "A5"), number(3.0));
    refused(&mut workbook, false);

    // The length changes outside the history, before the undo of an insertion and the redo of a
    // deletion. Both go through again once the array has its old length, also after a save and in
    // a restored session.
    let length = |workbook: &mut Workbook, rows: &str| {
        write(workbook, at("F1"), &[rows], EditHistory::None);
        workbook.recalculate_all(OPTIONS);
    };
    for (insert, row) in [(true, 5), (false, 6)] {
        let shift = shift_below(sheet, insert);
        let note = text(sheet, "H1", "note");
        for ops in [
            vec![shift.clone()],
            vec![shift.clone(), note.clone()],
            vec![note.clone(), shift.clone()],
        ] {
            let book = growing_array("SEQUENCE(Data!$F$1)", row);
            let mut live = Workbook::open(&book).unwrap();
            length(&mut live, "2");
            let start = live.model().clone();
            live.apply_ops(ops.clone(), OPTIONS).unwrap();
            let edited = live.model().clone();
            if !insert {
                live.undo(OPTIONS).unwrap();
            }
            length(&mut live, "3");
            assert_eq!(value(&live, "A5"), number(3.0), "{ops:?}");

            let saved = live.save().unwrap();
            let state = live
                .recovery_checkpoint_with_history(1, None, true)
                .unwrap();
            let (restored, ..) = Workbook::restore_recovery_checkpoint(&state).unwrap();
            for mut workbook in [live, restored] {
                refused(&mut workbook, !insert);
                length(&mut workbook, "2");
                step(&mut workbook, !insert).unwrap();
                let back = if insert { &start } else { &edited };
                assert_eq!(workbook.model(), back, "{ops:?}");
                assert_eq!(value(&workbook, "A5"), number(99.0), "{ops:?}");
            }

            let mut reopened = Workbook::open(&saved).unwrap();
            assert!(!step(&mut reopened, !insert).unwrap().applied);
            assert_eq!(value(&reopened, "A6"), number(99.0), "{ops:?}");
        }
    }
}

/// An insertion beside an array makes it longer when its formula reads across the new cells. The undo
/// takes them out of the result again, and is refused only if that moved the number into it.
#[test]
fn undo_takes_back_an_insertion_that_made_the_array_beside_it_longer() {
    let down = |row| growing_array("SEQUENCE(ROWS(C4:C5))", row);
    let across = |column| {
        book_with(&format!(
            r#"<row r="3"><c r="A3"><f t="array" ref="A3:B3">SEQUENCE(1,COLUMNS(B5:C5))</f><v>1</v></c><c r="B3"><f ca="1"/><v>2</v></c><c r="{column}3"><v>99</v></c></row>"#
        ))
    };
    for (book, rows, third, through) in [
        (down(6), true, "A5", true),
        (down(5), true, "A5", false),
        (across("D"), false, "C3", true),
        (across("C"), false, "C3", false),
    ] {
        let mut workbook = Workbook::open(&book).unwrap();
        let sheet = other(&workbook);
        workbook.recalculate_all(OPTIONS);
        let start = workbook.model().clone();
        let (at, count) = (2, 1);
        let insertion = match rows {
            true => shift_below(sheet, true),
            false => Op::InsertCols { sheet, at, count },
        };
        workbook.apply_ops(vec![insertion], OPTIONS).unwrap();
        assert_eq!(value(&workbook, third), number(3.0));
        let edited = workbook.model().clone();
        if through {
            // twice round, a result calculated by the first redo is in the way of the second undo
            for round in 0..4 {
                workbook.undo(OPTIONS).unwrap();
                assert_eq!(workbook.model(), &start, "{round}");
                workbook.redo(OPTIONS).unwrap();
                assert_eq!(workbook.model(), &edited, "{round}");
            }
        } else {
            let error = workbook.undo(OPTIONS).unwrap_err().to_string();
            assert!(error.contains("cannot be safely rewritten"), "{error}");
            assert_eq!(workbook.model(), &edited);
        }
    }
}

/// A step can put the row in and fill it: the result there stays one all the same.
#[test]
fn a_new_row_keeps_the_result_of_the_array_beside_it_whatever_the_step_writes() {
    let sheet = SheetId(3);
    let row = || shift_below(sheet, true);
    let format = |from, to| Op::SetRangeNumberFormat {
        sheet,
        range: betteroffice_xlsx::CellRange::new(at(from), at(to)),
        format: betteroffice_xlsx::NumberFormatMutation::Percent,
    };
    let clear = Op::SetCell {
        sheet,
        at: at("A5"),
        cell: Default::default(),
    };
    let across = formula_cell(sheet, "A5", "SUM(First:Data!A1)");
    let rename = || Op::RenameSheet {
        sheet,
        name: "Renamed".into(),
    };
    for (case, ops) in [
        vec![row(), format("A5", "B5")],
        vec![rename(), row(), format("A5", "B5")],
        vec![row(), rename(), format("A5", "B5")],
        vec![format("A5", "B5"), row()],
        vec![row(), across, clear],
        vec![row(), text(sheet, "B5", "note"), format("A5", "B5")],
    ]
    .into_iter()
    .enumerate()
    {
        let mut workbook = Workbook::open(&growing_array("SEQUENCE(ROWS(C4:C5))", 6)).unwrap();
        workbook.recalculate_all(OPTIONS);
        let start = workbook.model().clone();
        workbook.apply_ops(ops, OPTIONS).unwrap();
        assert_eq!(value(&workbook, "A5"), number(3.0), "{case}");
        let edited = workbook.model().clone();
        for round in 0..4 {
            workbook.undo(OPTIONS).unwrap();
            assert_eq!(workbook.model().sheets, start.sheets, "{case} {round}");
            workbook.redo(OPTIONS).unwrap();
            assert_eq!(workbook.model().sheets, edited.sheets, "{case} {round}");
        }
    }
}

/// The same when a program clears every formula that names a table before the step is undone.
#[test]
fn a_new_row_keeps_the_result_of_the_array_beside_it_after_the_last_table_formula_is_gone() {
    let array = r#"<row r="3"><c r="A3"><f t="array" ref="A3:A4">SEQUENCE(ROWS(C4:C5))</f><v>1</v></c></row><row r="4"><c r="A4"><v>2</v></c></row>"#;
    let mut workbook = Workbook::open_recalculated(&book_with(array), OPTIONS).unwrap();
    let sheet = other(&workbook);
    edit(&mut workbook, shift_below(sheet, true)).unwrap();
    for cell in ["A1", "A2"] {
        write_on(&mut workbook, "sheet:3", at(cell), &[""], EditHistory::None);
    }
    let column = |workbook: &Workbook| ["A3", "A4", "A5"].map(|cell| value(workbook, cell));
    for round in 0..3 {
        assert_eq!(column(&workbook), [1.0, 2.0, 3.0].map(number), "{round}");
        workbook.undo(OPTIONS).unwrap();
        let [first, second, third] = column(&workbook);
        assert_eq!([first, second], [1.0, 2.0].map(number), "{round}");
        assert_eq!(third, CellValue::Empty, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }
}

/// The same after a crash.
#[test]
fn a_new_row_keeps_the_result_of_the_array_beside_it_after_a_crash() {
    let mut workbook = Workbook::open(&growing_array("SEQUENCE(ROWS(C4:C5))", 6)).unwrap();
    let sheet = other(&workbook);
    workbook.recalculate_all(OPTIONS);
    let start = workbook.model().sheets.clone();
    edit(&mut workbook, shift_below(sheet, true)).unwrap();
    let edited = workbook.model().sheets.clone();
    for round in 0..3 {
        let saved = workbook.recovery_checkpoint_with_history(1, None, true);
        workbook = Workbook::restore_recovery_checkpoint(&saved.unwrap())
            .unwrap()
            .0;
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model().sheets, start, "{round}");
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(workbook.model().sheets, edited, "{round}");
    }
}

/// The same when both come together: a crash, an undo, and a program that clears the last formula
/// that names a table.
#[test]
fn a_new_row_keeps_the_result_of_the_array_beside_it_after_a_crash_and_the_last_table_formula() {
    let array = r#"<row r="3"><c r="A3"><f t="array" ref="A3:A4">SEQUENCE(ROWS(C4:C5))</f><v>1</v></c></row><row r="4"><c r="A4"><v>2</v></c></row>"#;
    let mut workbook = Workbook::open_recalculated(&book_with(array), OPTIONS).unwrap();
    let sheet = other(&workbook);
    edit(&mut workbook, shift_below(sheet, true)).unwrap();
    let saved = workbook.recovery_checkpoint_with_history(1, None, true);
    let restored = Workbook::restore_recovery_checkpoint(&saved.unwrap());
    let mut workbook = restored.unwrap().0;
    workbook.undo(OPTIONS).unwrap();
    for cell in ["A1", "A2"] {
        write_on(&mut workbook, "sheet:3", at(cell), &[""], EditHistory::None);
    }
    let column = |workbook: &Workbook| ["A3", "A4", "A5"].map(|cell| value(workbook, cell));
    for round in 0..3 {
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(column(&workbook), [1.0, 2.0, 3.0].map(number), "{round}");
        workbook.undo(OPTIONS).unwrap();
    }
    workbook.redo(OPTIONS).unwrap();
    write_on(
        &mut workbook,
        "sheet:3",
        at("A6"),
        &["99"],
        EditHistory::None,
    );
    let error = workbook.undo(OPTIONS).unwrap_err().to_string();
    assert!(error.contains("cannot be safely rewritten"), "{error}");
    assert_eq!(value(&workbook, "A6"), number(99.0));
}

/// A result of the array is taken out of its own sheet only, not a value at the same address of
/// another one, which nobody may be able to calculate again.
#[test]
fn a_kept_value_on_another_sheet_survives_the_redo_beside_an_array() {
    let bytes = growing_array("SEQUENCE(ROWS(C4:C5))", 6);
    let mut workbook = Workbook::open(&bytes).unwrap();
    let sheet = other(&workbook);
    let kept = Op::SetCell {
        sheet: SheetId(0),
        at: at("A5"),
        cell: betteroffice_xlsx::CellState {
            value: number(42.0),
            formula: Some(r#"WEBSERVICE("https://example.com/"&Other!C6)"#.into()),
            style: None,
        },
    };
    workbook.apply_ops(vec![kept], OPTIONS).unwrap();
    let on_first = |workbook: &Workbook| workbook.model().value(SheetId(0), at("A5"));
    let before = on_first(&workbook);
    assert_eq!(before, number(42.0));
    edit(&mut workbook, shift_below(sheet, true)).unwrap();
    for round in 0..3 {
        assert_eq!(on_first(&workbook), before, "{round}");
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(on_first(&workbook), before, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }
}

/// Several row, column or sheet edits in one step stay refused where each used to be, or only one of
/// them. One after the other they go through.
#[test]
fn several_edits_in_one_step_stay_refused() {
    let named = growing_array("SEQUENCE(ROWS(C4:C5))", 6);
    let plain = without_table_formulas(COUNTED, &[]);
    let sheet = SheetId(3);
    let row = || insert_rows(3, 6);
    let column = Op::InsertCols {
        sheet,
        at: 5,
        count: 1,
    };
    let front = Op::AddSheet {
        index: 0,
        name: "New".into(),
    };
    let moved = Op::MoveSheet { from: 3, to: 0 };
    let reads = formula_cell(sheet, "B1", "SUM(Amounts[Amt])");
    for (case, (book, ops)) in [
        (&named, vec![row(), row()]),
        (&named, vec![row(), column]),
        (&named, vec![row(), front]),
        (&named, vec![row(), moved]),
        (&plain, vec![row(), reads, row()]),
    ]
    .into_iter()
    .enumerate()
    {
        let mut workbook = Workbook::open_recalculated(book, OPTIONS).unwrap();
        let start = workbook.model().clone();
        let error = workbook.apply_ops(ops.clone(), OPTIONS).unwrap_err();
        let error = error.to_string();
        assert!(
            error.contains("cannot be safely rewritten"),
            "{case}: {error}"
        );
        assert_eq!(workbook.model(), &start, "{case}");
        for op in ops {
            edit(&mut workbook, op).unwrap();
        }
    }
}

/// What a program writes into rows that an undo brought back goes and returns with them.
#[test]
fn rows_keep_what_was_written_into_them_between_undo_and_redo() {
    let mut workbook = Workbook::open(&growing_array("SEQUENCE(ROWS(C4:C5))", 6)).unwrap();
    let sheet = other(&workbook);
    workbook.recalculate_all(OPTIONS);
    workbook
        .apply_ops(vec![shift_below(sheet, true)], OPTIONS)
        .unwrap();
    workbook.undo(OPTIONS).unwrap();
    workbook.redo(OPTIONS).unwrap();
    write_on(
        &mut workbook,
        "sheet:3",
        at("D5"),
        &["590"],
        EditHistory::None,
    );
    let written = workbook.model().clone();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(value(&workbook, "D5"), CellValue::Empty, "{round}");
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &written, "{round}");
    }
}

/// 1, 2, 3 in `A3:A5` by one formula, without empty ones, and 99 in `A6`.
const COUNTED: &str = concat!(
    r#"<row r="3"><c r="A3"><f t="array" ref="A3:A5">SEQUENCE(3)</f><v>1</v></c></row>"#,
    r#"<row r="4"><c r="A4"><v>2</v></c></row><row r="5"><c r="A5"><v>3</v></c></row>"#,
    r#"<row r="6"><c r="A6"><v>99</v></c></row>"#,
);

/// Every row edit used to be refused in a workbook with a formula that names a table.
#[test]
fn an_edit_through_an_array_is_refused_where_a_formula_names_a_table() {
    let mut workbook = Workbook::open_recalculated(&book_with(COUNTED), OPTIONS).unwrap();
    let sheet = other(&workbook);
    let start = workbook.model().clone();
    let insertion = |at| Op::InsertRows {
        sheet,
        at,
        count: 1,
    };
    let deletion = |at, count| Op::DeleteRows { sheet, at, count };
    for op in [insertion(3), deletion(2, 1), deletion(3, 1), deletion(4, 2)] {
        let error = edit(&mut workbook, op).unwrap_err();
        assert!(error.contains("cannot be safely rewritten"), "{error}");
        assert_eq!(workbook.model(), &start);
    }
    for (op, below) in [
        (insertion(2), "A7"),
        (insertion(5), "A7"),
        (deletion(2, 3), "A3"),
    ] {
        edit(&mut workbook, op.clone()).unwrap();
        assert_eq!(value(&workbook, below), number(99.0), "{op:?}");
        let edited = workbook.model().clone();
        for _ in 0..2 {
            workbook.undo(OPTIONS).unwrap();
            assert_eq!(workbook.model(), &start, "{op:?}");
            workbook.redo(OPTIONS).unwrap();
            assert_eq!(workbook.model(), &edited, "{op:?}");
        }
        workbook.undo(OPTIONS).unwrap();
    }
}

/// The undo of a deletion would push a value off the sheet that a program wrote there since. It
/// changes nothing then, stays the next one, and goes through once the value is gone. Also where the
/// deletion took every formula that names a table, or a program did since, where the undo does
/// something else first, and after a crash.
#[test]
fn an_undo_that_would_push_a_value_off_the_sheet_is_refused() {
    let (row, rows, column) = ((true, 1), (true, 2), (false, 1));
    for ((down, count), also) in [
        (row, ""),
        (rows, ""),
        (rows, "formatted"),
        (rows, "recovered"),
        (rows, "redone and recovered"),
        (row, "cleared"),
        (column, ""),
    ] {
        let case = format!("{down} {count} {also}");
        let formatted = also == "formatted";
        let styled = r#"<row r="4" s="0" customFormat="1"/>"#;
        let book = book_with(if formatted { styled } else { "" });
        let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
        let sheet = other(&workbook);
        let styles = &workbook.model().sheet(sheet).unwrap().row_styles;
        assert_eq!(styles.is_empty(), !formatted);
        let start = workbook.model().value(sheet, at("A1"));
        let (deletion, last) = match down {
            true => (
                Op::DeleteRows {
                    sheet,
                    at: 0,
                    count,
                },
                "A1048576",
            ),
            false => (
                Op::DeleteCols {
                    sheet,
                    at: 0,
                    count,
                },
                "XFD1",
            ),
        };
        edit(&mut workbook, deletion).unwrap();
        let place = "sheet:3";
        if also == "redone and recovered" {
            workbook.undo(OPTIONS).unwrap();
            workbook.redo(OPTIONS).unwrap();
        }
        if also.ends_with("recovered") {
            let saved = workbook.recovery_checkpoint_with_history(1, None, true);
            workbook = Workbook::restore_recovery_checkpoint(&saved.unwrap())
                .unwrap()
                .0;
        }
        if also == "cleared" {
            write_on(&mut workbook, place, at("A1"), &[""], EditHistory::None);
        }
        write_on(&mut workbook, place, at(last), &["590"], EditHistory::None);
        let written = workbook.model().clone();
        let depth = workbook.history_state().undo_depth;
        for _ in 0..2 {
            let error = workbook.undo(OPTIONS).unwrap_err().to_string();
            assert!(error.contains("discard content"), "{case}: {error}");
            assert_eq!(workbook.model(), &written, "{case}");
            assert_eq!(workbook.history_state().undo_depth, depth, "{case}");
        }
        write_on(&mut workbook, place, at(last), &[""], EditHistory::None);
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model().value(sheet, at("A1")), start, "{case}");
    }
}

/// [`book_with`], but no formula names a table, and with `replaced` in its parts.
fn without_table_formulas(extra: &str, replaced: &[(&str, &str)]) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&book_with(extra)).unwrap();
    let formulas = [
        ("SUM(Amounts[Amt])", "1+2"),
        ("SUM(Prices[Price])", "10+20"),
    ];
    for (_, bytes) in &mut parts {
        for (from, to) in formulas.iter().chain(replaced) {
            let xml = String::from_utf8(bytes.clone()).unwrap();
            *bytes = xml.replace(from, to).into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// One batch can change whether a workbook used to refuse row and column edits. Each edit is asked
/// as the workbook stands by then, and its undo as that edit was answered.
#[test]
fn a_batch_is_asked_as_the_workbook_stands_at_each_edit() {
    let column = |workbook: &Workbook| ["A3", "A4", "A5", "A6"].map(|cell| value(workbook, cell));
    let reads = |sheet, address| formula_cell(sheet, address, "SUM(Amounts[Amt])");

    // the first formula that names a table is written after the row
    let book = without_table_formulas(COUNTED, &[]);
    let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
    let sheet = other(&workbook);
    let start = column(&workbook);
    let ops = vec![insert_rows(3, 3), reads(sheet, "A6")];
    workbook.apply_ops(ops, OPTIONS).unwrap();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(column(&workbook), start, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }

    // nor does a recovery make it one the workbook used to refuse
    let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
    let displaced = Op::DeleteRows {
        sheet,
        at: 5,
        count: 1,
    };
    let ops = vec![insert_rows(3, 3), displaced, reads(sheet, "B1")];
    workbook.apply_ops(ops, OPTIONS).unwrap();
    let edited = column(&workbook);
    let saved = workbook.recovery_checkpoint_with_history(1, None, true);
    let restored = Workbook::restore_recovery_checkpoint(&saved.unwrap());
    let mut workbook = restored.unwrap().0;
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(column(&workbook), start, "{round}");
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(column(&workbook), edited, "{round}");
    }

    // the formula goes with the rows of the whole array
    let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
    let start = workbook.model().clone();
    let deletion = Op::DeleteRows {
        sheet,
        at: 0,
        count: 5,
    };
    workbook
        .apply_ops(vec![reads(sheet, "B1"), deletion], OPTIONS)
        .unwrap();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &start, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }

    // the last one goes before it
    let mut workbook = Workbook::open_recalculated(&book_with(COUNTED), OPTIONS).unwrap();
    let write = |address, value| Op::SetCell {
        sheet,
        at: at(address),
        cell: betteroffice_xlsx::CellState {
            value,
            ..Default::default()
        },
    };
    let clear = |address| write(address, CellValue::Empty);
    let ops = vec![
        clear("A1"),
        clear("A2"),
        insert_rows(3, 3),
        write("A6", number(98.0)),
    ];
    workbook.apply_ops(ops, OPTIONS).unwrap();
    assert_eq!(value(&workbook, "A6"), number(98.0));

    // a deletion cannot rewrite this formula, so the undo takes it out before the row goes
    let mut workbook = Workbook::open_recalculated(&book_with(COUNTED), OPTIONS).unwrap();
    let start = workbook.model().clone();
    let across = formula_cell(sheet, "A6", "SUM(First:Data!A1)");
    workbook
        .apply_ops(vec![insert_rows(3, 5), across], OPTIONS)
        .unwrap();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &start, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }

    // so does the redo of an edit that cleared it before the row went
    let extra = r#"<row r="8"><c r="A8"><f>SUM(First:Data!A1)</f><v>0</v></c></row>"#;
    let mut workbook = Workbook::open_recalculated(&book_with(extra), OPTIONS).unwrap();
    let start = workbook.model().clone();
    let deletion = Op::DeleteRows {
        sheet,
        at: 7,
        count: 1,
    };
    workbook
        .apply_ops(vec![clear("A8"), deletion], OPTIONS)
        .unwrap();
    let edited = workbook.model().clone();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &start, "{round}");
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &edited, "{round}");
    }

    // the undo clears it before the row goes, which a table with a formula on cells waits for
    let kept =
        r#"name="Amt"><calculatedColumnFormula>B2*$D$20</calculatedColumnFormula></tableColumn>"#;
    let book = without_table_formulas(COUNTED, &[(r#"name="Amt"/>"#, kept)]);
    let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
    let start = workbook.model().clone();
    let ops = vec![insert_rows(0, 0), reads(SheetId(0), "A1")];
    workbook.apply_ops(ops, OPTIONS).unwrap();
    for round in 0..3 {
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &start, "{round}");
        workbook.redo(OPTIONS).unwrap();
    }
}

/// Moving rows to where they are is no edit of them, whatever the workbook holds by then.
#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_move_to_the_same_place_refuses_nothing() {
    let book = without_table_formulas(COUNTED, &[]);
    let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
    let sheet = other(&workbook);
    let stays = Op::MoveRows {
        sheet,
        row: 0,
        count: 1,
        before: 0,
    };
    let reads = formula_cell(sheet, "B1", "SUM(Amounts[Amt])");
    let ops = vec![insert_rows(3, 3), reads, stays];
    workbook.apply_ops(ops, OPTIONS).unwrap();
    for _ in 0..2 {
        assert!(workbook.undo(OPTIONS).unwrap().applied);
        assert!(workbook.redo(OPTIONS).unwrap().applied);
    }
}

/// Other workbooks have taken edits through an array all along, and their undo answers as it did:
/// a formula that was deleted fills its own cell from then on, so nothing that stands beside it by
/// then is written over.
#[test]
fn an_edit_through_an_array_is_undone_as_before_elsewhere() {
    let book = without_table_formulas(COUNTED, &[]);
    for (count, written, after) in [(1, "A4", "A5"), (3, "A4", "A7")] {
        let mut workbook = Workbook::open_recalculated(&book, OPTIONS).unwrap();
        let sheet = other(&workbook);
        let (at_row, none) = (2, EditHistory::None);
        let deletion = Op::DeleteRows {
            sheet,
            at: at_row,
            count,
        };
        edit(&mut workbook, deletion).unwrap();
        write_on(&mut workbook, "sheet:3", at(written), &["590"], none);
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(value(&workbook, after), number(590.0), "{count}");
        assert_eq!(value(&workbook, "A3"), number(1.0), "{count}");
        let sheet = workbook.model().sheet(sheet).unwrap();
        assert_eq!(sheet.array_formula(at("A3")), None, "{count}");
    }
}

/// A format without a value may move into the array, a formula may not, even one that shows nothing.
/// The refused step stays the next one to undo. Later edits and their undo go on.
#[test]
fn a_refused_undo_stays_the_next_step() {
    let book = growing_array("SEQUENCE(ROWS(C4:C5))", 9);
    let open = || {
        let mut workbook = Workbook::open(&book).unwrap();
        workbook.recalculate_all(OPTIONS);
        workbook
    };

    let mut workbook = open();
    let sheet = other(&workbook);
    let below = betteroffice_xlsx::CellRange::new(at("A5"), at("A5"));
    let percent = betteroffice_xlsx::NumberFormatMutation::Percent;
    workbook
        .set_range_number_format(sheet, below, percent, OPTIONS)
        .unwrap();
    let start = workbook.model().clone();
    let formatted = start.sheet(sheet).unwrap().cell(at("A5")).unwrap();
    assert!(formatted.style.is_some() && formatted.value == CellValue::Empty);
    let insertion = shift_below(sheet, true);
    workbook
        .apply_ops(vec![insertion.clone()], OPTIONS)
        .unwrap();
    assert_eq!(value(&workbook, "A5"), number(3.0));
    workbook.undo(OPTIONS).unwrap();
    assert_eq!(workbook.model(), &start);

    let mut workbook = open();
    let silent = formula_cell(sheet, "A5", r#"IF(TRUE,"")"#);
    workbook.apply_ops(vec![silent], OPTIONS).unwrap();
    let nothing = CellValue::Text { value: "".into() };
    assert_eq!(value(&workbook, "A5"), nothing);
    workbook.apply_ops(vec![insertion], OPTIONS).unwrap();
    assert_eq!(value(&workbook, "A5"), number(3.0));
    let edited = workbook.model().clone();
    let depth = workbook.history_state().undo_depth;
    for _ in 0..2 {
        let error = workbook.undo(OPTIONS).unwrap_err().to_string();
        assert!(error.contains("cannot be safely rewritten"), "{error}");
        assert_eq!(workbook.model(), &edited);
        assert_eq!(workbook.history_state().undo_depth, depth);
        let note = text(sheet, "H1", "note");
        workbook.apply_ops(vec![note], OPTIONS).unwrap();
        workbook.undo(OPTIONS).unwrap();
        assert_eq!(workbook.model(), &edited);
    }
    assert_eq!(value(&workbook, "A6"), nothing);
}

/// No row edit gets into a shared session, so its undo and redo have none to cut an array with.
#[test]
fn a_shared_session_takes_no_row_edit_beside_an_array() {
    let book = growing_array("SEQUENCE(Data!$F$1)", 6);
    let mut people = [7, 8].map(|client| Workbook::open_collaborative(&book, client).unwrap());
    let sheet = other(&people[0]);
    let sync = |people: &mut [Workbook; 2]| {
        for (from, to) in [(0, 1), (1, 0)] {
            let state = people[from].encode_state_as_update_v1();
            people[to].apply_update_v1(&state, OPTIONS).unwrap();
        }
        for workbook in people {
            assert_eq!(value(workbook, "A6"), number(99.0));
        }
    };
    let refused = |people: &mut [Workbook; 2]| {
        for workbook in people {
            for insert in [true, false] {
                let before = workbook.model().clone();
                let longer = formula_cell(sheet, "A3", "{1;2;3}");
                let ops = vec![shift_below(sheet, insert), longer];
                let error = workbook.apply_ops(ops, OPTIONS).unwrap_err();
                let shared = betteroffice_xlsx::Error::CollaborativeStructureOperation;
                assert_eq!(error.to_string(), shared.to_string());
                assert_eq!(workbook.model(), &before);
            }
        }
    };
    refused(&mut people);
    write(&mut people[0], at("F1"), &["3"], EditHistory::Separate);
    sync(&mut people);
    refused(&mut people);
    assert!(people[0].undo(OPTIONS).unwrap().applied);
    sync(&mut people);
    assert!(people[0].redo(OPTIONS).unwrap().applied);
    sync(&mut people);
    for workbook in &people {
        let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(value(&saved, "A6"), number(99.0));
    }
}

/// The reader keeps no range of more than 262,144 cells, so such an array cannot move.
#[test]
fn an_array_too_large_to_keep_refuses_a_row_edit() {
    let mut workbook = Workbook::open(&book_with(
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:A300000">{5;6}</f><v>5</v></c></row><row r="4"><c r="A4"><f ca="1"/><v>6</v></c></row>"#,
    ))
    .unwrap();
    let above = Op::InsertRows {
        sheet: other(&workbook),
        at: 0,
        count: 1,
    };
    let error = edit(&mut workbook, above).unwrap_err();
    assert!(error.contains("cannot be safely rewritten"), "{error}");
}

/// The empty formula of an array stays behind when its result gets shorter.
#[test]
fn an_empty_formula_left_by_an_array_blocks_neither_undo_nor_edits() {
    let book = book_with(
        r#"<row r="3"><c r="A3"><f t="array" ref="A3:A4">{5;6}</f><v>5</v></c></row><row r="4"><c r="A4"><f ca="1"/><v>6</v></c></row>"#,
    );
    let options = CalculationOptions::default();
    let mut workbook = Workbook::open(&book).unwrap();
    let sheet = other(&workbook);
    let count = 1;
    edit(&mut workbook, formula_cell(sheet, "A3", "{5}")).unwrap();
    let shorter = workbook.model().clone();
    let above = Op::InsertRows {
        sheet,
        at: 0,
        count,
    };
    edit(&mut workbook, above).unwrap();
    assert_eq!(value(&workbook, "A4"), number(5.0));
    workbook.undo(options).unwrap();
    assert_eq!(workbook.model(), &shorter);
    workbook.encode_state_as_update_v1();
}

/// A what-if data table reads as an empty formula. Its cells are attributes no edit rewrites.
#[test]
fn a_what_if_data_table_refuses_a_row_or_column_edit() {
    let book = book_with(
        r#"<row r="3"><c r="A3"><v>2</v></c><c r="C3"><v>7</v></c></row><row r="5"><c r="A5"><f t="dataTable" ref="A5:A6" dt2D="0" dtr="0" r1="C3"/><v>4</v></c></row><row r="6"><c r="A6"><v>5</v></c></row>"#,
    );
    let options = CalculationOptions::default();
    let count = 1;
    for observed in [false, true] {
        let mut workbook = Workbook::open(&book).unwrap();
        let observer = observed.then(|| workbook.observe_update_v1(|_| {}).unwrap());
        let sheet = other(&workbook);
        let clear = Op::SetCell {
            sheet,
            at: at("A5"),
            cell: Default::default(),
        };
        let shifts = [
            Op::InsertRows {
                sheet,
                at: 0,
                count,
            },
            Op::DeleteRows {
                sheet,
                at: 3,
                count,
            },
            Op::InsertCols {
                sheet,
                at: 1,
                count,
            },
            Op::DeleteCols {
                sheet,
                at: 1,
                count,
            },
        ];
        let opened = workbook.model().clone();
        for shift in shifts {
            let error = edit(&mut workbook, shift.clone()).unwrap_err();
            assert!(error.contains("cannot be safely rewritten"), "{error}");
            assert_eq!(workbook.model(), &opened);

            edit(&mut workbook, clear.clone()).unwrap();
            edit(&mut workbook, shift).unwrap();
            workbook.undo(options).unwrap();
            workbook.undo(options).unwrap();
            assert_eq!(workbook.model(), &opened);
        }
        drop(observer);
    }
}

/// [`book`] with six amounts, 1 to 6, on `Data` and with `part` for its table.
fn book_with_table(part: &str) -> Vec<u8> {
    let rows = (2..8)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>{}</v></c></row>"#,
                row - 1
            )
        })
        .collect::<String>();
    let header = r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Amt</t></is></c></row>"#;
    let mut parts = ooxml_opc::unzip_parts(&book()).unwrap();
    for (name, bytes) in &mut parts {
        match name.as_str() {
            "xl/worksheets/sheet2.xml" => {
                *bytes = worksheet(&format!("{header}{rows}"), TABLE_PART).into_bytes();
            }
            "xl/tables/table1.xml" => *bytes = part.as_bytes().to_vec(),
            _ => {}
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn table_part(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, part) = parts
        .into_iter()
        .find(|(name, _)| name == "xl/tables/table1.xml")
        .unwrap();
    String::from_utf8(part).unwrap()
}

/// A sort covers fewer rows than its table once rows were added below it.
#[test]
fn a_sort_range_keeps_its_own_rows() {
    let sheet = SheetId(1);
    let delete = |at, count| Op::DeleteRows { sheet, at, count };
    let insert = |at, count| Op::InsertRows { sheet, at, count };
    let sorted = |range: &str, sort: &str| {
        table(1, "Amounts", range, "Amt").replace(
            "<tableColumns",
            &format!(r#"<autoFilter ref="{range}"/>{sort}<tableColumns"#),
        )
    };
    let sort = |range: &str| {
        format!(r#"<sortState ref="{range}"><sortCondition ref="{range}"/></sortState>"#)
    };
    for (op, range, expected) in [
        (delete(4, 1), "A1:A6", sort("A3:A4")),
        (delete(6, 1), "A1:A6", sort("A3:A4")),
        (delete(1, 1), "A1:A6", sort("A2:A3")),
        (delete(2, 1), "A1:A6", sort("A3")),
        (delete(2, 2), "A1:A5", String::new()),
        (insert(5, 1), "A1:A8", sort("A3:A4")),
        (insert(3, 1), "A1:A8", sort("A3:A5")),
        (insert(1, 1), "A1:A8", sort("A4:A5")),
        (insert(0, 2), "A3:A9", sort("A5:A6")),
    ] {
        let source = sorted("A1:A7", &sort("A3:A4"));
        let mut workbook = Workbook::open(&book_with_table(&source)).unwrap();
        edit(&mut workbook, op.clone()).unwrap();
        let saved = table_part(&workbook.save().unwrap());
        assert_eq!(saved, sorted(range, &expected), "{op:?}");
        workbook.undo(CalculationOptions::default()).unwrap();
        let undone = table_part(&workbook.save().unwrap());
        assert_eq!(undone, source, "undo of {op:?}");
    }
}

/// A save leaves the formula a table keeps for new rows as it is. While another formula reads the
/// table, an edit that would strand its addresses is refused, as every such edit was before.
#[test]
fn a_table_that_keeps_a_formula_on_cells_stays_while_a_formula_reads_it() {
    let part = |formula: &str| {
        table(1, "Amounts", "A1:A7", "Amt").replace(
            r#"name="Amt"/>"#,
            &format!(r#"name="Amt">{formula}</tableColumn>"#),
        )
    };
    let calculated = |formula: &str| {
        part(&format!(
            "<calculatedColumnFormula>{formula}</calculatedColumnFormula>"
        ))
    };
    let insert = |sheet| Op::InsertRows {
        sheet: SheetId(sheet),
        at: 0,
        count: 1,
    };
    for source in [
        calculated("B2*$D$20"),
        calculated("SUM(B:B)"),
        calculated("B2*("),
        part("<totalsRowFormula>SUM(Later!2:2)</totalsRowFormula>"),
    ] {
        let mut workbook = Workbook::open(&book_with_table(&source)).unwrap();
        let before = workbook.model().clone();
        for sheet in [0, 1] {
            let error = edit(&mut workbook, insert(sheet)).unwrap_err();
            assert!(
                error.contains("keeps a formula that names cells"),
                "{error}"
            );
            assert_eq!(workbook.model(), &before);
        }
        assert_eq!(table_part(&workbook.save().unwrap()), source);
        let step = serde_json::json!({
            "expectVersion": workbook.version(),
            "steps": [{ "op": "insertRows", "position": "above", "target": {
                "sheetId": "sheet:1", "range": { "kind": "a1", "a1": "A1" } } }]
        });
        let refused = workbook
            .apply_edits(&serde_json::from_value(step).unwrap())
            .unwrap()
            .unwrap_err();
        assert_eq!(refused.failure.code, EditFailureCode::Unsupported);

        let later = other(&workbook);
        let write = |address, formula: Option<&str>| Op::SetCell {
            sheet: later,
            at: at(address),
            cell: betteroffice_xlsx::CellState {
                formula: formula.map(str::to_owned),
                ..Default::default()
            },
        };
        let clear = [write("A1", None), write("A2", None)];
        let read = write("A1", Some("SUM(Amounts[Amt])"));
        let shift = [clear.to_vec(), vec![insert(1), read.clone()]].concat();
        let options = CalculationOptions::default();
        workbook.apply_ops(clear.to_vec(), options).unwrap();
        let late = workbook.apply_ops(vec![read, insert(1)], options);
        assert!(late.is_err());
        workbook.undo(options).unwrap();
        workbook.apply_ops(shift, options).unwrap();
        assert_eq!(range(&workbook), "A2:A8");

        for undone in [false, true] {
            let mut workbook = Workbook::open(&book_with_table(&source)).unwrap();
            workbook.apply_ops(clear.to_vec(), options).unwrap();
            edit(&mut workbook, insert(1)).unwrap();
            if undone {
                workbook.undo(options).unwrap();
            }
            let request = EditRequest {
                expect_version: workbook.version(),
                source: Default::default(),
                history: EditHistory::None,
                calculation: Default::default(),
                steps: vec![EditStep::new(EditOperation::SetFormulas {
                    target: RangeTarget {
                        sheet_id: "sheet:3".into(),
                        range: RangeAddress::A1 { a1: "A1".into() },
                    },
                    formulas: vec![vec!["SUM(Amounts[Amt])".into()]],
                })],
            };
            workbook.apply_edits(&request).unwrap().unwrap();
            let before = workbook.model().clone();
            let step = if undone {
                workbook.redo(options)
            } else {
                workbook.undo(options)
            };
            assert!(step.is_err());
            assert_eq!(workbook.model(), &before);
        }
    }
    let source = calculated("Amounts[[#This Row],[Amt]]*2");
    let mut workbook = Workbook::open(&book_with_table(&source)).unwrap();
    edit(&mut workbook, insert(1)).unwrap();
    let saved = table_part(&workbook.save().unwrap());
    assert_eq!(saved, source.replace("A1:A7", "A2:A8"));
}

const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };

/// Writes `inputs` into the cells of `Data` from `from` to the right.
fn write(workbook: &mut Workbook, from: CellRef, inputs: &[&str], history: EditHistory) {
    write_on(workbook, "sheet:1", from, inputs, history);
}

fn write_on(
    workbook: &mut Workbook,
    sheet: &str,
    from: CellRef,
    inputs: &[&str],
    history: EditHistory,
) {
    let to = CellRef::new(from.row, from.col + inputs.len() as u32 - 1);
    let request = EditRequest {
        expect_version: workbook.version(),
        source: Default::default(),
        history,
        calculation: Default::default(),
        steps: vec![EditStep::new(EditOperation::SetCellInputs {
            target: RangeTarget {
                sheet_id: sheet.into(),
                range: RangeAddress::A1 {
                    a1: format!("{}:{}", from.to_a1(), to.to_a1()),
                },
            },
            inputs: vec![inputs.iter().map(|input| (*input).into()).collect()],
        })],
    };
    workbook.apply_edits(&request).unwrap().unwrap();
}

fn insert_rows(sheet: u32, at: u32) -> Op {
    Op::InsertRows {
        sheet: SheetId(sheet),
        at,
        count: 1,
    }
}

fn text(sheet: SheetId, address: &str, text: &str) -> Op {
    Op::SetCell {
        sheet,
        at: at(address),
        cell: betteroffice_xlsx::CellState {
            value: CellValue::Text { value: text.into() },
            ..Default::default()
        },
    }
}

fn formula_cell(sheet: SheetId, address: &str, formula: &str) -> Op {
    Op::SetCell {
        sheet,
        at: at(address),
        cell: betteroffice_xlsx::CellState {
            formula: Some(formula.into()),
            ..Default::default()
        },
    }
}

/// A step holds the column names, and the formulas that use them, from when it was recorded. After
/// a rename outside the history, no row or column edit from before it is undone or redone.
#[test]
fn a_row_edit_from_before_a_rename_outside_the_history_is_refused() {
    let columns = r#"count="1"><tableColumn id="1" name="Amt"/>"#;
    let part = table(1, "Amounts", "A1:B7", "Amt").replace(
        columns,
        r#"count="2"><tableColumn id="1" name="Amt"/><tableColumn id="2" name="Qty"/>"#,
    );
    let source = book_with_table(&part);
    let insert_column = Op::InsertCols {
        sheet: SheetId(1),
        at: 0,
        count: 1,
    };
    let rename_sheet = Op::RenameSheet {
        sheet: SheetId(0),
        name: "Erste".into(),
    };
    for (step, names) in [
        (vec![insert_rows(1, 0)], ["Quiet", "Qty"]),
        (vec![insert_rows(1, 3)], ["Amt", "Quiet"]),
        (vec![insert_column], ["Amt", "Quiet"]),
        (vec![insert_rows(0, 0)], ["Quiet", "Qty"]),
        (vec![insert_rows(0, 0)], ["Qty", "Amt"]),
        (vec![rename_sheet, insert_rows(0, 50)], ["Quiet", "Qty"]),
    ] {
        for undone in [false, true] {
            let case = format!("{step:?} {names:?} {undone}");
            let mut workbook = Workbook::open_recalculated(&source, OPTIONS).unwrap();
            edit(&mut workbook, text(SheetId(1), "B1", "Qty")).unwrap();
            let sum = "SUM(Amounts[Amt])+First!A3";
            edit(&mut workbook, formula_cell(SheetId(3), "A3", sum)).unwrap();
            workbook.apply_ops(step.clone(), OPTIONS).unwrap();
            if undone {
                workbook.undo(OPTIONS).unwrap();
            }
            let start = workbook.model().tables[0].range.start;
            write(&mut workbook, start, &names, EditHistory::None);
            let before = workbook.model().clone();
            let refused = match undone {
                true => workbook.redo(OPTIONS),
                false => workbook.undo(OPTIONS),
            };
            let error = refused.unwrap_err().to_string();
            let expected = "renamed outside the undo history";
            assert!(error.contains(expected), "{case}: {error}");
            assert_eq!(workbook.model(), &before, "{case}");

            let saved = workbook.recovery_checkpoint_with_history(1, None, true);
            let mut restored = Workbook::restore_recovery_checkpoint(&saved.unwrap())
                .unwrap()
                .0;
            let refused = match undone {
                true => restored.redo(OPTIONS),
                false => restored.undo(OPTIONS),
            };
            assert_eq!(refused.unwrap_err().to_string(), error, "{case}");

            edit(&mut workbook, insert_rows(1, 0)).unwrap();
            assert!(workbook.undo(OPTIONS).unwrap().applied, "{case}");
            assert_eq!(workbook.model().tables, before.tables, "{case}");
            assert_eq!(formula(&workbook, "A3"), {
                let cells = &before.sheets[3];
                cells.cell(at("A3")).and_then(|cell| cell.formula.clone())
            });
            if !undone {
                assert!(workbook.undo(OPTIONS).is_err(), "{case}");
            }
        }
    }
}

/// Only a rename closes a step, and only a row or column edit: a value written outside the history,
/// a formula whose column never existed and an older cell edit leave undo as it is.
#[test]
fn a_step_stays_open_without_a_rename_outside_the_history() {
    let source = book_with_table(&table(1, "Amounts", "A1:A7", "Amt"));
    let mut workbook = Workbook::open_recalculated(&source, OPTIONS).unwrap();
    let broken = "SUM(Amounts[Nope])";
    edit(&mut workbook, formula_cell(SheetId(0), "B2", broken)).unwrap();
    let before = workbook.model().sheets[0].clone();
    let delete = Op::DeleteRows {
        sheet: SheetId(0),
        at: 1,
        count: 1,
    };
    edit(&mut workbook, delete).unwrap();
    write(&mut workbook, at("A2"), &["5"], EditHistory::None);
    let saved = workbook.recovery_checkpoint_with_history(1, None, true);
    let (mut restored, _, _, reset) =
        Workbook::restore_recovery_checkpoint(&saved.unwrap()).unwrap();
    assert!(!reset);
    for workbook in [&mut workbook, &mut restored] {
        assert!(workbook.undo(OPTIONS).unwrap().applied);
        assert_eq!(workbook.model().sheets[0], before);
        assert_eq!(value(workbook, "A1"), number(25.0));
    }

    edit(&mut workbook, text(SheetId(0), "C1", "note")).unwrap();
    write(&mut workbook, at("A1"), &["Quiet"], EditHistory::None);
    assert!(workbook.undo(OPTIONS).unwrap().applied);
    assert_eq!(workbook.model().sheets[0], before);
    assert_eq!(workbook.model().tables[0].columns, ["Quiet"]);
    assert_eq!(value(&workbook, "A1"), number(25.0));
}

/// A rename in the history is undone with its step, also after a checkpoint, which keeps the whole
/// table list for it, and also where the header differs from the column name in case.
#[test]
fn a_recorded_rename_next_to_a_row_edit_is_undone_with_it() {
    let sheet = SheetId(1);
    let source = book_with_table(&table(1, "Amounts", "A1:A7", "AMT"));
    for step in [
        vec![insert_rows(1, 0), text(sheet, "A2", "Total")],
        vec![text(sheet, "A1", "Total"), insert_rows(1, 0)],
    ] {
        for restored in [false, true] {
            let mut workbook = Workbook::open_recalculated(&source, OPTIONS).unwrap();
            workbook.apply_ops(step.clone(), OPTIONS).unwrap();
            for (undo, expected) in [(true, "AMT"), (false, "Total"), (true, "AMT")] {
                if restored {
                    let saved = workbook.recovery_checkpoint_with_history(1, None, true);
                    let saved = saved.unwrap();
                    workbook = Workbook::restore_recovery_checkpoint(&saved).unwrap().0;
                }
                if undo {
                    workbook.undo(OPTIONS).unwrap();
                } else {
                    workbook.redo(OPTIONS).unwrap();
                }
                assert_eq!(workbook.model().tables[0].columns, [expected]);
                assert_eq!(value(&workbook, "A1"), number(21.0));
            }
        }
    }
}

/// Only the names of the columns need the column list, so a part that lists its columns twice, for
/// two kinds of readers, still follows a row.
#[test]
fn a_table_with_alternate_column_lists_follows_its_rows() {
    let source = table(1, "Amounts", "A1:A7", "Amt");
    let start = source.find("<tableColumns").unwrap();
    let end = source.find("</table>").unwrap();
    let columns = &source[start..end];
    let source = source.replace(
        columns,
        &format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:x"><mc:Choice Requires="x">{columns}</mc:Choice><mc:Fallback>{columns}</mc:Fallback></mc:AlternateContent>"#
        ),
    );
    let mut workbook = Workbook::open(&book_with_table(&source)).unwrap();
    edit(
        &mut workbook,
        Op::DeleteRows {
            sheet: SheetId(1),
            at: 2,
            count: 1,
        },
    )
    .unwrap();
    let saved = workbook.save().unwrap();
    assert_eq!(table_part(&saved), source.replace("A1:A7", "A1:A6"));
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(range(&reopened), "A1:A6");
    assert_eq!(value(&workbook, "A1"), number(19.0));
}

const CANNOT_BE_SHARED: &str = "this workbook cannot be shared: a formula names a table that \
    inserted or deleted rows or columns have moved; save the file and share the saved file instead";

/// Six numbers in `Amounts`, and [`book`]'s formulas and sheet list with `replaced` in them.
fn book_naming(replaced: &[(&str, &str)]) -> Vec<u8> {
    let book = book_with_table(&table(1, "Amounts", "A1:A7", "Amt"));
    let mut parts = ooxml_opc::unzip_parts(&book).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/worksheets/sheet4.xml" || name == "xl/workbook.xml" {
            let mut xml = String::from_utf8(bytes.clone()).unwrap();
            for (from, to) in replaced {
                xml = xml.replace(from, to);
            }
            *bytes = xml.into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Who opens `file` to share it and takes over the state of `workbook`.
fn taken_over(workbook: &Workbook, file: &[u8]) -> Result<Workbook, String> {
    let error = |error: betteroffice_xlsx::Error| error.to_string();
    let state = workbook.try_encode_state_as_update_v1().map_err(error);
    let since_nothing = workbook.encode_diff_v1(&[0]).map_err(error);
    assert_eq!(since_nothing.map(drop), state.clone().map(drop));
    let mut joiner = Workbook::open_collaborative_recalculated(file, 7, OPTIONS).unwrap();
    joiner.apply_update_v1(&state?, OPTIONS).map_err(error)?;
    Ok(joiner)
}

/// The end of a sheet list, with `names` as (attributes, formula).
fn defining(names: &[(&str, &str)]) -> String {
    let names = names
        .iter()
        .map(|(name, formula)| format!(r#"<definedName name="{name}">{formula}</definedName>"#));
    format!(
        "</sheets><definedNames>{}</definedNames>",
        names.collect::<String>()
    )
}

fn through_amounts() -> [Op; 5] {
    let (sheet, count) = (SheetId(1), 1);
    [
        insert_rows(1, 0),
        insert_rows(1, 3),
        Op::DeleteRows {
            sheet,
            at: 3,
            count,
        },
        Op::InsertCols {
            sheet,
            at: 0,
            count,
        },
        Op::DeleteRows {
            sheet,
            at: 5,
            count: 2,
        },
    ]
}

/// A state does not say where rows and columns moved a table, so whoever takes it over would see a
/// total over other rows. The saved file says it.
#[test]
fn a_workbook_with_a_moved_table_that_a_formula_names_is_not_shared() {
    let total = "SUM(amounts[Amt])";
    let by_name = |formula, names: &[_]| {
        let names = defining(names);
        book_naming(&[("SUM(Amounts[Amt])", formula), ("</sheets>", &names)])
    };
    let twice = [("Twice", "2*Total"), ("Total", total)];
    let on_other = [("Total\" localSheetId=\"3", total), ("Total", "7")];
    let colored = r#"</sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>total&gt;5</formula></cfRule></conditionalFormatting>"#;
    let named = defining(&[("Total", total)]);
    let colors = [
        ("SUM(Amounts[Amt])", "SUM(Data!A1:A9)"),
        ("</sheets>", &named),
        ("</sheetData>", colored),
    ];
    for file in [
        book_naming(&[]),
        by_name("total", &[("Total", total)]),
        by_name("Twice/2", &twice),
        by_name("Total", &on_other),
        by_name("Other!Total", &on_other),
        book_naming(&colors),
    ] {
        for op in through_amounts() {
            let mut workbook = Workbook::open_recalculated(&file, OPTIONS).unwrap();
            for _ in 0..2 {
                let joiner = taken_over(&workbook, &file).unwrap();
                assert_eq!(value(&joiner, "A1"), number(21.0));
                edit(&mut workbook, op.clone()).unwrap();
                let refused = taken_over(&workbook, &file).err();
                assert_eq!(refused.as_deref(), Some(CANNOT_BE_SHARED), "{op:?}");
                workbook.undo(OPTIONS).unwrap();
            }
            workbook.redo(OPTIONS).unwrap();
            assert!(taken_over(&workbook, &file).is_err(), "redo of {op:?}");

            let file = workbook.save().unwrap();
            let saved = Workbook::open_recalculated(&file, OPTIONS).unwrap();
            let joiner = taken_over(&saved, &file).unwrap();
            assert_eq!(value(&joiner, "A1"), value(&workbook, "A1"), "{op:?}");
            assert_eq!(joiner.model().tables, workbook.model().tables, "{op:?}");
        }
    }
}

/// Everything else is shared as before: a table that stays, one that no formula names, and one
/// that only a text or a name no cell calculates with names.
#[test]
fn a_workbook_whose_cells_calculate_with_no_moved_table_is_shared() {
    let by_cells = "SUM(Data!A1:A9)";
    let back = Op::DeleteRows {
        sheet: SheetId(1),
        at: 3,
        count: 1,
    };
    let fewer = Op::SetCell {
        sheet: SheetId(1),
        at: at("A4"),
        cell: betteroffice_xlsx::CellState {
            value: number(50.0),
            ..Default::default()
        },
    };
    let named = book_naming(&[]);
    let mut cases = [
        vec![insert_rows(1, 9)],
        vec![insert_rows(0, 0)],
        vec![insert_rows(3, 5)],
        vec![insert_rows(1, 3), back],
        vec![insert_rows(1, 3), formula_cell(SheetId(3), "A1", by_cells)],
        vec![fewer],
    ]
    .map(|ops| (named.clone(), ops))
    .to_vec();
    let quoted = r#"IF("Amounts[Amt]"="",0,SUM(Data!A1:A9))"#;
    let total = ("Total", "SUM(Amounts[Amt])");
    for (formula, end) in [
        (by_cells, "</sheets>".to_string()),
        (quoted, "</sheets>".to_string()),
        (by_cells, defining(&[total, ("Twice", "2*Total")])),
        (by_cells, defining(&[("Sum", total.1)])),
        (
            "Total",
            defining(&[total, ("Total\" localSheetId=\"3", "21")]),
        ),
    ] {
        let file = book_naming(&[("SUM(Amounts[Amt])", formula), ("</sheets>", &end)]);
        // no session takes over a header cell that moved
        for op in through_amounts().into_iter().filter(keeps_header) {
            cases.push((file.clone(), vec![op]));
        }
    }
    for (file, ops) in cases {
        let mut workbook = Workbook::open_recalculated(&file, OPTIONS).unwrap();
        for op in &ops {
            edit(&mut workbook, op.clone()).unwrap();
        }
        let joiner =
            taken_over(&workbook, &file).unwrap_or_else(|error| panic!("{ops:?}: {error}"));
        for address in ["A1", "A2"] {
            assert_eq!(
                value(&joiner, address),
                value(&workbook, address),
                "{ops:?}"
            );
        }
    }
}

fn keeps_header(op: &Op) -> bool {
    !matches!(op, Op::InsertRows { at: 0, .. } | Op::InsertCols { .. })
}

/// What the engine does not read, or not calculate, may still read the table.
#[test]
fn a_formula_that_may_read_a_moved_table_is_not_shared() {
    let names = defining(&[
        ("Total", "LAMBDA(SUM(Amounts[Amt]))"),
        ("Other", "2"),
        ("Über", "SUM(Amounts[Amt])"),
        ("Own\" localSheetId=\"3", "SUM(Amounts[Amt])"),
    ]);
    let file = book_naming(&[("SUM(Amounts[Amt])", "1"), ("</sheets>", &names)]);
    for (formula, shared) in [
        ("Total()", false),
        ("Total(", false),
        ("SUM(Amounts[Amt", false),
        ("Total&\"open", false),
        ("Other&\"open", true),
        ("Other(", true),
        ("SUM(", true),
        ("über+Über", false),
        ("Other!Own", false),
        ("Own", true),
    ] {
        let mut workbook = Workbook::open_recalculated(&file, OPTIONS).unwrap();
        edit(&mut workbook, insert_rows(1, 3)).unwrap();
        taken_over(&workbook, &file).unwrap();
        edit(&mut workbook, formula_cell(SheetId(0), "C1", formula)).unwrap();
        assert_eq!(taken_over(&workbook, &file).is_ok(), shared, "{formula}");
    }
}
