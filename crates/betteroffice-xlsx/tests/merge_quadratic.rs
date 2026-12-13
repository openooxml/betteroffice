//! Opening and saving a sheet with many merged ranges must not compare every
//! range with every other one.

use std::fmt::Write as _;
use std::time::{Duration, Instant};

use betteroffice_xlsx::Workbook;

const ROWS: u32 = 1_048_576;

fn package(merges: &[String]) -> Vec<u8> {
    let mut cells = String::new();
    for at in merges {
        write!(cells, r#"<mergeCell ref="{at}"/>"#).unwrap();
    }
    let sheet = format!(
        r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells>{cells}</mergeCells></worksheet>"#
    );
    let parts: Vec<(String, Vec<u8>)> = vec![
        ("xl/workbook.xml".into(), br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec()),
        ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_vec()),
        ("xl/worksheets/sheet1.xml".into(), sheet.into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn column(index: u32) -> String {
    let mut index = index + 1;
    let mut name = String::new();
    while index > 0 {
        index -= 1;
        name.insert(0, char::from(b'A' + (index % 26) as u8));
        index /= 26;
    }
    name
}

fn merge_refs(bytes: &[u8]) -> Vec<String> {
    Workbook::open_for_read(bytes)
        .expect("open workbook")
        .model()
        .sheets[0]
        .merges
        .iter()
        .map(|range| range.to_a1())
        .collect()
}

#[test]
fn an_overlap_among_thousands_of_merges_is_dropped_and_the_workbook_saves() {
    let mut merges: Vec<String> = (1..=5_000).map(|row| format!("A{row}:B{row}")).collect();
    let expected = merges.clone();
    merges.push("B5000:C5001".into());
    let workbook = Workbook::open_for_read(&package(&merges)).expect("open workbook");
    let saved = workbook.save().expect("save workbook");
    assert_eq!(merge_refs(&saved), expected);
}

#[test]
fn many_merges_open_and_save_quickly() {
    let stacked: Vec<String> = (1..=32_000).map(|row| format!("A{row}:B{row}")).collect();
    let mut beside_tall: Vec<String> = (2..12_002)
        .map(|index| format!("{0}1:{0}{ROWS}", column(index)))
        .collect();
    beside_tall.extend(stacked);
    let bytes = package(&beside_tall);

    let started = Instant::now();
    let workbook = Workbook::open_for_read(&bytes).expect("open workbook");
    let saved = workbook.save().expect("save workbook");
    let elapsed = started.elapsed();

    assert_eq!(merge_refs(&saved), beside_tall);
    assert!(
        elapsed < Duration::from_secs(5),
        "{} disjoint merges took {elapsed:?}",
        beside_tall.len()
    );
}
