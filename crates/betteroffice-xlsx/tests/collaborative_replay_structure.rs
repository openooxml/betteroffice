use std::collections::BTreeMap;

use betteroffice_xlsx::{
    CalculationOptions, CellRef, Error, Op, Sheet, SheetId, Workbook, WorkbookModel,
};

const SHEET: SheetId = SheetId(0);
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const SHEET_XML: &str = "xl/worksheets/sheet1.xml";
const STRINGS_XML: &str = "xl/sharedStrings.xml";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const INSERT_FIRST_ROW: Op = Op::InsertRows {
    sheet: SHEET,
    at: 0,
    count: 1,
};

const GRID: &str = concat!(
    r#"<cols><col min="2" max="2" width="27" customWidth="1" outlineLevel="2"/></cols>"#,
    r#"<sheetData><row r="1"><c r="A1"><v>11</v></c></row>"#,
    r#"<row r="2" outlineLevel="1" spans="1:3" ht="37" customHeight="1">"#,
    r#"<c r="A2"><v>21</v></c><c r="B2"><v>22</v></c><c r="C2"><v>23</v></c></row>"#,
    r#"<row r="3"><c r="A3"><v>31</v></c></row>"#,
    r#"<row r="4"><c r="A4"><v>41</v></c></row></sheetData>"#,
);

const EQUAL_TEXT_GRID: &str = concat!(
    r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Echo again</t></is></c></row>"#,
    r#"<row r="2"><c r="A2" t="s"><v>0</v></c></row></sheetData>"#,
);
const RICH_RUNS: &str = concat!(
    "<r><rPr><b/></rPr><t>Echo</t></r>",
    r#"<r><rPr><i/></rPr><t xml:space="preserve"> again</t></r>"#,
);

fn package(grid: &str, rich_entry: Option<(&str, &str)>) -> Vec<u8> {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        shared_strings: rich_entry
            .iter()
            .map(|(text, _)| (*text).to_owned())
            .collect(),
        ..Default::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let sheet = parts
        .iter_mut()
        .find(|(path, _)| path == SHEET_XML)
        .unwrap();
    sheet.1 = format!(r#"<worksheet xmlns="{MAIN}">{grid}</worksheet>"#).into_bytes();
    if let Some((_, runs)) = rich_entry {
        let strings = parts
            .iter_mut()
            .find(|(path, _)| path == STRINGS_XML)
            .unwrap();
        strings.1 = format!(r#"<sst xmlns="{MAIN}"><si>{runs}</si></sst>"#).into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn structural_snapshot(source: &[u8], op: Op) -> Vec<u8> {
    let mut donor = Workbook::open(source).unwrap();
    assert!(donor.apply_ops(vec![op], OPTIONS).unwrap().applied);
    donor.encode_state_as_update_v1()
}

fn assert_same_save(before: &[u8], after: &[u8]) {
    assert_eq!(parts(after)[SHEET_XML], parts(before)[SHEET_XML]);
    assert_eq!(after, before);
}

fn adopt_snapshot(source: &[u8], op: Op) -> Option<Vec<u8>> {
    let mut receiver = Workbook::open_collaborative(source, 1).unwrap();
    let update = structural_snapshot(source, op);
    let before = receiver.save().unwrap();
    match receiver.apply_update_v1(&update, OPTIONS) {
        Ok(result) => {
            assert!(result.applied);
            Some(receiver.save().unwrap())
        }
        Err(Error::CollaborativeStructureChanged) => {
            assert_same_save(&before, &receiver.save().unwrap());
            None
        }
        Err(error) => panic!("unexpected snapshot error: {error}"),
    }
}

fn attribute<'a>(tag: &'a str, name: &str) -> Option<&'a str> {
    tag.trim_end_matches('/')
        .split_ascii_whitespace()
        .find_map(|pair| {
            let (key, value) = pair.split_once('=')?;
            (key == name).then_some(value.trim_matches('"'))
        })
}

fn cell_markup<'a>(sheet: &'a str, address: &str) -> &'a str {
    sheet
        .split("<c ")
        .skip(1)
        .find_map(|cell| {
            let (tag, _) = cell.split_once('>')?;
            (attribute(tag, "r") == Some(address)).then(|| cell.split_once("</c>").unwrap().0)
        })
        .unwrap_or_else(|| panic!("missing cell {address} in {sheet}"))
}

fn text_markup<'a>(cell: &'a str, strings: &'a str) -> &'a str {
    let (tag, body) = cell.split_once('>').unwrap();
    if attribute(tag, "t") == Some("s") {
        let index = body
            .strip_prefix("<v>")
            .and_then(|value| value.strip_suffix("</v>"))
            .unwrap()
            .parse::<usize>()
            .unwrap();
        strings
            .split("<si>")
            .nth(index + 1)
            .unwrap()
            .split_once("</si>")
            .unwrap()
            .0
    } else {
        body
    }
}

fn outlined_rows(sheet: &str) -> impl Iterator<Item = &str> {
    sheet
        .split("<row ")
        .skip(1)
        .map(|row| row.split_once('>').unwrap().0)
        .filter(|tag| attribute(tag, "outlineLevel") == Some("1"))
}

fn assert_row_snapshot(op: Op, destination: &str) {
    let Some(saved) = adopt_snapshot(&package(GRID, None), op) else {
        return;
    };
    let parts = parts(&saved);
    let sheet = std::str::from_utf8(&parts[SHEET_XML]).unwrap();
    assert!(cell_markup(sheet, &format!("B{destination}")).contains("<v>22</v>"));
    let outlined: Vec<_> = outlined_rows(sheet).collect();
    let outlined_rows: Vec<_> = outlined
        .iter()
        .map(|tag| attribute(tag, "r").unwrap())
        .collect();
    assert!(
        outlined_rows.iter().all(|r| *r == destination),
        "{outlined_rows:?}"
    );
    for row in outlined {
        assert_eq!(attribute(row, "spans"), Some("1:3"));
        assert_eq!(attribute(row, "ht"), Some("37"));
        assert_eq!(attribute(row, "customHeight"), Some("1"));
    }
}

#[test]
fn snapshot_adoption_of_a_row_insert_does_not_misplace_row_markup() {
    assert_row_snapshot(INSERT_FIRST_ROW, "3");
}

#[test]
fn snapshot_adoption_of_a_row_delete_does_not_misplace_row_markup() {
    assert_row_snapshot(
        Op::DeleteRows {
            sheet: SHEET,
            at: 0,
            count: 1,
        },
        "1",
    );
}

#[test]
fn snapshot_adoption_of_a_column_insert_does_not_misplace_column_markup() {
    let Some(saved) = adopt_snapshot(
        &package(GRID, None),
        Op::InsertCols {
            sheet: SHEET,
            at: 0,
            count: 1,
        },
    ) else {
        return;
    };
    let parts = parts(&saved);
    let sheet = std::str::from_utf8(&parts[SHEET_XML]).unwrap();
    assert!(cell_markup(sheet, "C2").contains("<v>22</v>"));
    let columns: Vec<_> = sheet
        .split("<col ")
        .skip(1)
        .map(|col| col.split_once('>').unwrap().0)
        .collect();
    let width_columns: Vec<_> = columns
        .iter()
        .filter(|tag| attribute(tag, "width") == Some("27"))
        .map(|tag| (attribute(tag, "min"), attribute(tag, "max")))
        .collect();
    assert!(
        width_columns
            .iter()
            .all(|range| *range == (Some("3"), Some("3"))),
        "{width_columns:?}"
    );
    let outlined_columns: Vec<_> = columns
        .iter()
        .filter(|tag| attribute(tag, "outlineLevel") == Some("2"))
        .map(|tag| (attribute(tag, "min"), attribute(tag, "max")))
        .collect();
    assert!(
        outlined_columns
            .iter()
            .all(|range| *range == (Some("3"), Some("3"))),
        "{outlined_columns:?}"
    );
}

#[cfg(feature = "unstable-track-moves")]
#[test]
fn snapshot_adoption_of_a_row_move_does_not_misplace_row_markup() {
    assert_row_snapshot(
        Op::MoveRows {
            sheet: SHEET,
            row: 1,
            count: 1,
            before: 4,
        },
        "4",
    );
}

#[test]
fn equal_text_cells_do_not_inherit_a_rich_entry_after_a_shifting_snapshot() {
    let source = package(EQUAL_TEXT_GRID, Some(("Echo again", RICH_RUNS)));
    let Some(saved) = adopt_snapshot(&source, INSERT_FIRST_ROW) else {
        return;
    };
    let parts = parts(&saved);
    let sheet = std::str::from_utf8(&parts[SHEET_XML]).unwrap();
    let strings = parts
        .get(STRINGS_XML)
        .map(|xml| std::str::from_utf8(xml).unwrap())
        .unwrap_or_default();
    let plain = text_markup(cell_markup(sheet, "A2"), strings);
    assert!(!plain.contains("<r>"), "{plain}");
    assert!(plain.contains(">Echo again</t>"), "{plain}");
    let rich = text_markup(cell_markup(sheet, "A3"), strings);
    let rich_text: String = rich
        .split("<t")
        .skip(1)
        .map(|tag| tag.split_once('>').unwrap().1.split_once("</t>").unwrap().0)
        .collect();
    assert_eq!(rich_text, "Echo again");
}

#[test]
fn value_only_snapshot_adoption_keeps_row_markup() {
    let source = package(GRID, None);
    let mut donor = Workbook::open(&source).unwrap();
    assert!(
        donor
            .edit_cell(SHEET, CellRef::parse_a1("A4").unwrap(), "99", OPTIONS)
            .unwrap()
            .applied
    );
    let update = donor.encode_state_as_update_v1();
    let mut receiver = Workbook::open_collaborative(&source, 1).unwrap();
    assert!(receiver.apply_update_v1(&update, OPTIONS).unwrap().applied);
    let saved = receiver.save().unwrap();
    let parts = parts(&saved);
    let sheet = std::str::from_utf8(&parts[SHEET_XML]).unwrap();
    assert!(cell_markup(sheet, "A4").contains("<v>99</v>"));
    let mut outlined = outlined_rows(sheet);
    let row = outlined.next().unwrap();
    assert_eq!(attribute(row, "r"), Some("2"));
    assert_eq!(attribute(row, "spans"), Some("1:3"));
    assert!(outlined.next().is_none());
}

#[test]
fn non_pristine_receiver_rejects_a_structural_snapshot_without_changing_the_save() {
    let source = package(GRID, None);
    let update = structural_snapshot(&source, INSERT_FIRST_ROW);
    let mut receiver = Workbook::open_collaborative(&source, 1).unwrap();
    let local_edit = receiver
        .edit_cell(SHEET, CellRef::parse_a1("A4").unwrap(), "99", OPTIONS)
        .unwrap();
    assert!(local_edit.applied);
    let before = receiver.save().unwrap();
    assert!(matches!(
        receiver.apply_update_v1(&update, OPTIONS),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_same_save(&before, &receiver.save().unwrap());
}
