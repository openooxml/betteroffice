//! Cells that store an ISO 8601 date (`t="d"`) keep it on save until they change.

use betteroffice_xlsx::{CalculationOptions, CellRef, CellValue, Op, SheetId, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DATE: &str = r#" s="1" t="d"><v>2023-03-20</v></c>"#;
const NEXT: &str = r#" s="1" t="d"><f>A1+1</f><v>2023-03-21</v></c>"#;
const OFFSET: &str = r#" t="d"><v>2023-03-20T14:28:07+01:00</v></c>"#;

fn package() -> Vec<u8> {
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"{DATE}<c r="B1"><v>1</v></c><c r="C1"{NEXT}<c r="D1"{OFFSET}</row></sheetData></worksheet>"#
    );
    let workbook = format!(
        r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let relationships = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>"#
    );
    let styles = format!(
        r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>"#
    );
    ooxml_opc::rezip_parts(&[
        ("xl/workbook.xml".into(), workbook.into_bytes()),
        (
            "xl/_rels/workbook.xml.rels".into(),
            relationships.into_bytes(),
        ),
        ("xl/styles.xml".into(), styles.into_bytes()),
        ("xl/worksheets/sheet1.xml".into(), sheet.into_bytes()),
    ])
    .unwrap()
}

fn sheet_xml(saved: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(saved).unwrap();
    assert!(parts.iter().all(|(path, _)| path != "xl/sharedStrings.xml"));
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn values(workbook: &Workbook) -> Vec<(CellRef, CellValue)> {
    workbook.model().sheets[0]
        .iter_cells()
        .map(|(at, cell)| (at, cell.value.clone()))
        .collect()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn edited(address: &str, input: &str) -> (Workbook, String) {
    let mut workbook = Workbook::open(&package()).unwrap();
    let at = CellRef::parse_a1(address).unwrap();
    workbook
        .edit_cell(SheetId(0), at, input, CalculationOptions::default())
        .unwrap();
    let saved = workbook.save().unwrap();
    assert_eq!(values(&Workbook::open(&saved).unwrap()), values(&workbook));
    (workbook, sheet_xml(&saved))
}

#[test]
fn a_workbook_with_iso_dates_opens_and_saves_unchanged() {
    let source = package();
    let workbook = Workbook::open(&source).unwrap();
    let read: Vec<_> = values(&workbook)
        .into_iter()
        .map(|(_, value)| value)
        .collect();
    let offset = CellValue::Text {
        value: "2023-03-20T14:28:07+01:00".into(),
    };
    assert_eq!(
        read,
        [number(45_005.0), number(1.0), number(45_006.0), offset]
    );
    assert_eq!(workbook.save().unwrap(), source);
}

#[test]
fn an_edit_beside_iso_dates_keeps_their_source() {
    let (_, xml) = edited("B1", "2");
    for cell in [
        format!(r#"<c r="A1"{DATE}"#),
        format!(r#"<c r="C1"{NEXT}"#),
        format!(r#"<c r="D1"{OFFSET}"#),
    ] {
        assert!(xml.contains(&cell), "{cell} in {xml}");
    }
}

#[test]
fn an_edited_iso_date_and_its_formula_save_as_numbers() {
    let (workbook, xml) = edited("A1", "3/21/2023");
    let read = values(&workbook);
    assert_eq!(read[0].1, number(45_006.0));
    assert_eq!(read[2].1, number(45_007.0));
    for cell in [
        r#"<c r="A1" s="1"><v>45006</v></c>"#,
        r#"<c r="C1" s="1"><f>A1+1</f><v>45007</v></c>"#,
    ] {
        assert!(xml.contains(cell), "{cell} in {xml}");
    }
}

#[test]
fn iso_dates_move_with_an_inserted_row() {
    let mut workbook = Workbook::open(&package()).unwrap();
    let insert = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    workbook
        .apply_ops(vec![insert], CalculationOptions::default())
        .unwrap();
    let saved = workbook.save().unwrap();
    assert_eq!(values(&Workbook::open(&saved).unwrap()), values(&workbook));
    let xml = sheet_xml(&saved);
    for cell in [
        format!(r#"<c r="A2"{DATE}"#),
        format!(r#"<c r="D2"{OFFSET}"#),
    ] {
        assert!(xml.contains(&cell), "{cell} in {xml}");
    }
}
