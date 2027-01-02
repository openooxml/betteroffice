use betteroffice_xlsx::{
    CalculationOptions, CellInput, CellRef, CellValue, Error, SheetId, Workbook,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";

/// A workbook of numbers, ten in a row.
fn package(rows: u32) -> Vec<u8> {
    let mut data = String::new();
    for row in 1..=rows {
        data.push_str(&format!(r#"<row r="{row}">"#));
        for col in 'A'..='J' {
            data.push_str(&format!(r#"<c r="{col}{row}"><v>{row}</v></c>"#));
        }
        data.push_str("</row>");
    }
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#)),
        ("_rels/.rels", format!(r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{data}</sheetData></worksheet>"#)),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn write(workbook: &mut Workbook, first_row: u32, cells: u32) {
    let edits: Vec<_> = (0..cells)
        .map(|cell| CellInput {
            cell: CellRef::new(first_row + cell / 10, cell % 10),
            input: (cell + 1).to_string(),
        })
        .collect();
    let options = CalculationOptions::default();
    assert!(
        workbook
            .edit_cells(SheetId(0), &edits, options)
            .unwrap()
            .applied
    );
}

fn number(workbook: &Workbook, row: u32, col: u32) -> Option<f64> {
    let sheet = workbook.sheet(SheetId(0)).unwrap();
    match sheet.cell(CellRef::new(row, col))?.value {
        CellValue::Number { value } => Some(value),
        _ => None,
    }
}

fn apply(workbook: &mut Workbook, update: &[u8]) -> Result<(), Error> {
    workbook
        .apply_update_v1(update, CalculationOptions::default())
        .map(|_| ())
}

#[test]
fn a_colleague_joins_a_workbook_of_210_000_cells_with_its_saved_state() {
    let bytes = package(21_000);
    let mut first = Workbook::open_collaborative(&bytes, 101).unwrap();
    write(&mut first, 30_000, 1);
    let mut second = Workbook::open_collaborative(&bytes, 102).unwrap();
    apply(&mut second, &first.encode_state_as_update_v1()).unwrap();
    assert_eq!(number(&second, 30_000, 0), Some(1.0));
    assert_eq!(number(&second, 20_999, 9), Some(21_000.0));
}

#[test]
fn a_colleague_joins_late_when_pastes_have_made_a_small_workbook_large() {
    let bytes = package(1);
    let mut first = Workbook::open_collaborative(&bytes, 101).unwrap();
    for paste in 0..3 {
        write(&mut first, 10 + paste * 10_000, 100_000);
    }
    let mut late = Workbook::open_collaborative(&bytes, 102).unwrap();
    apply(&mut late, &first.encode_state_as_update_v1()).unwrap();
    assert_eq!(number(&late, 30_009, 9), Some(100_000.0));
}

#[test]
fn many_cells_written_at_once_reach_a_colleague_and_so_does_the_next_edit() {
    let bytes = package(1);
    let mut first = Workbook::open_collaborative(&bytes, 101).unwrap();
    let mut second = Workbook::open_collaborative(&bytes, 102).unwrap();
    write(&mut first, 10, 300_000);
    let missing = first
        .encode_diff_v1(&second.encode_state_vector_v1())
        .unwrap();
    apply(&mut second, &missing).unwrap();
    assert_eq!(number(&second, 30_009, 9), Some(300_000.0));
    write(&mut first, 2, 1);
    let missing = first
        .encode_diff_v1(&second.encode_state_vector_v1())
        .unwrap();
    apply(&mut second, &missing).unwrap();
    assert_eq!(number(&second, 2, 0), Some(1.0));
}

fn length(bytes: &mut Vec<u8>, mut value: usize) {
    while value >= 0x80 {
        bytes.push(value as u8 | 0x80);
        value >>= 7;
    }
    bytes.push(value as u8);
}

/// An update whose one block is a list of `count` copies of `value`.
fn list_of(count: usize, value: &[u8]) -> Vec<u8> {
    const ANY_UNDER_A_KEY: u8 = 0x28;
    let mut update = vec![1, 1, 7, 0, ANY_UNDER_A_KEY, 1, 4];
    update.extend_from_slice(b"meta");
    update.extend_from_slice(&[1, b'x', 1, 117]);
    length(&mut update, count);
    for _ in 0..count {
        update.extend_from_slice(value);
    }
    update.push(0);
    update
}

/// Lists inside each other, each of which says that it holds `count` values.
fn nested_lists(depth: usize, count: usize) -> Vec<u8> {
    let mut value = Vec::new();
    for _ in 0..depth {
        value.push(117);
        length(&mut value, count);
    }
    value.resize(value.len() + count, 126);
    list_of(1, &value)
}

#[test]
fn an_update_that_is_small_to_send_and_large_to_keep_is_refused_by_any_receiver() {
    let (null, empty_list, empty_map): (&[u8], &[u8], &[u8]) = (&[126], &[117, 0], &[118, 0]);
    for bytes in [package(1), package(21_000)] {
        let mut receiver = Workbook::open_collaborative(&bytes, 102).unwrap();
        let state = receiver.encode_state_as_update_v1();
        for (name, update) in [
            ("nulls", list_of(1_600_000, null)),
            ("empty lists", list_of(3_100_000, empty_list)),
            ("empty maps", list_of(1_000_001, empty_map)),
            ("lists in lists", nested_lists(2, 900_000)),
        ] {
            match apply(&mut receiver, &update) {
                Err(Error::InvalidUpdate(message)) => {
                    assert_eq!(message, "update contains too many values", "{name}");
                }
                other => panic!("{name}: {other:?}"),
            }
        }
        assert_eq!(receiver.encode_state_as_update_v1(), state);
    }
}
