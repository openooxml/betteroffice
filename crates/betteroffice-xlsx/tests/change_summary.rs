use betteroffice_xlsx::{CalculationOptions, Op, SheetId};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, ChangeItemKind, DocumentVersion, EditFailureCode,
    EditRequest, Sheet, SummaryOptions, Workbook, WorkbookModel,
};
use serde_json::{Value, json};
use xlsx_model::Xf;

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn put(
    sheet: &mut Sheet,
    address: &str,
    value: CellValue,
    formula: Option<&str>,
    style: Option<u32>,
) {
    sheet.set_cell(
        cell(address),
        Cell {
            value,
            formula: formula.map(str::to_owned),
            style,
        },
    );
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.to_owned(),
    }
}

/// Data holds formulas, a Text-formatted E1, a two-decimal D1, a merge F1:G1 and an array
/// formula over E3:E4; Totals reads Data; Locked is protected. Two parts nothing models ride
/// along.
fn fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(49),
        ..Xf::default()
    });
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(2),
        ..Xf::default()
    });
    let mut data = Sheet::new("Data");
    put(&mut data, "A1", number(10.0), None, None);
    put(&mut data, "A2", number(5.0), None, None);
    put(&mut data, "B1", number(15.0), Some("SUM(A1:A2)"), None);
    put(&mut data, "C1", text("hello"), None, None);
    put(&mut data, "C2", text("shell"), None, None);
    put(&mut data, "D1", number(1.5), None, Some(2));
    put(&mut data, "E1", CellValue::Empty, None, Some(1));
    put(&mut data, "F1", text("merged"), None, None);
    put(&mut data, "E3", number(20.0), Some("A1:A2*2"), None);
    put(&mut data, "E4", number(10.0), None, None);
    data.merges.push(CellRange::parse_a1("F1:G1").unwrap());
    data.set_array_formula(cell("E3"), CellRange::parse_a1("E3:E4").unwrap());
    let mut totals = Sheet::new("Totals");
    put(&mut totals, "A1", number(30.0), Some("Data!B1*2"), None);
    let mut locked = Sheet::new("Locked");
    put(&mut locked, "A1", number(1.0), None, None);
    model.sheets.extend([data, totals, locked]);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let protected = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet3.xml")
        .unwrap();
    let xml = String::from_utf8(protected.1.clone()).unwrap().replace(
        "</sheetData>",
        r#"</sheetData><sheetProtection sheet="1"/>"#,
    );
    assert!(xml.contains("sheetProtection"));
    protected.1 = xml.into_bytes();
    let relationships = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/_rels/workbook.xml.rels")
        .unwrap();
    relationships.1 = String::from_utf8(relationships.1.clone())
        .unwrap()
        .replace(
            "</Relationships>",
            r#"<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>"#,
        )
        .into_bytes();
    parts.extend([
        (
            "customXml/item1.xml".to_owned(),
            br#"<custom fidelity="byte-identical">payload</custom>"#.to_vec(),
        ),
        (
            "xl/opaque/extension.bin".to_owned(),
            vec![0, 1, 2, 3, 254, 255],
        ),
    ]);
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn standalone() -> Workbook {
    Workbook::open(&fixture()).unwrap()
}

fn request(version: &DocumentVersion, steps: Value) -> EditRequest {
    serde_json::from_value(json!({ "expectVersion": version, "steps": steps })).unwrap()
}

fn apply(workbook: &mut Workbook, steps: Value) {
    let request = request(&workbook.version(), steps);
    assert!(workbook.apply_edits(&request).unwrap().unwrap().applied);
}

fn target(sheet: &str, a1: &str) -> Value {
    json!({ "sheetId": sheet, "range": { "kind": "a1", "a1": a1 } })
}

fn inputs(sheet: &str, a1: &str, values: Value) -> Value {
    json!({ "op": "setCellInputs", "target": target(sheet, a1), "inputs": values })
}

#[test]
fn a_batch_lists_one_item_per_changed_cell_with_a_label() {
    let mut workbook = standalone();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([
            inputs("sheet:0", "A1", json!([["20"]])),
            inputs("sheet:0", "C1", json!([["goodbye"]])),
            inputs("sheet:1", "B2", json!([["new"]])),
        ]),
    );
    let summary = workbook
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    let item = |location: &str| {
        summary
            .items
            .iter()
            .find(|item| item.location == location)
            .unwrap_or_else(|| panic!("{location}: {:?}", summary.items))
    };
    assert_eq!(summary.items.len(), 3);
    let number = item("Data!A1");
    assert_eq!(number.kind, ChangeItemKind::Modified);
    assert_eq!(number.before.as_deref(), Some("10"));
    assert_eq!(number.after.as_deref(), Some("20"));
    assert_eq!(number.anchor.sheet, "sheet:0");
    assert_eq!(number.anchor.cell.as_deref(), Some("A1"));
    let text = item("Data!C1");
    assert_eq!(text.before.as_deref(), Some("hello"));
    assert_eq!(text.after.as_deref(), Some("goodbye"));
    let added = item("Totals!B2");
    assert_eq!(added.kind, ChangeItemKind::Added);
    assert_eq!(added.after.as_deref(), Some("new"));
    assert_eq!(summary.counts.derived, 3);
    assert!(!summary.truncated);
}

#[test]
fn a_formula_edit_shows_formula_inputs() {
    let mut workbook = standalone();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([{ "op": "setFormulas", "target": target("sheet:0", "B1"), "formulas": [["A1*3"]] }]),
    );
    let summary = workbook
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    let item = &summary.items[0];
    assert_eq!(item.location, "Data!B1");
    assert_eq!(item.before.as_deref(), Some("=SUM(A1:A2)"));
    assert_eq!(item.after.as_deref(), Some("=A1*3"));
}

#[test]
fn an_unknown_version_is_refused_as_stale() {
    let mut workbook = standalone();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["1"]]))]),
    );
    let refusal = workbook
        .changes_since(&DocumentVersion::from("nope"), &SummaryOptions::default())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(refusal.version, workbook.version());
}

#[test]
fn caps_set_truncated_while_counts_stay_whole() {
    let mut workbook = standalone();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([
            inputs("sheet:0", "A1:A2", json!([["1"], ["2"]])),
            inputs("sheet:1", "B2", json!([["x"]]))
        ]),
    );
    let options = SummaryOptions {
        max_items: 2,
        max_text_chars: 8,
    };
    let summary = workbook.changes_since(&before, &options).unwrap().unwrap();
    assert!(summary.truncated);
    assert_eq!(summary.items.len(), 2);
    assert_eq!(summary.counts.total, 3);
}

#[test]
fn every_applied_version_stays_summarisable() {
    let mut workbook = standalone();
    let first = workbook.version();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["1"]]))]),
    );
    let second = workbook.version();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A2", json!([["2"]]))]),
    );
    let one = |version: &DocumentVersion| {
        workbook
            .changes_since(version, &SummaryOptions::default())
            .unwrap()
            .unwrap()
            .counts
            .total
    };
    assert_eq!(
        (one(&first), one(&second), one(&workbook.version())),
        (2, 1, 0)
    );
}

#[test]
fn a_collaborative_workbook_summarises_its_batches() {
    let mut workbook = Workbook::open_collaborative(&fixture(), 12).unwrap();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["7"]]))]),
    );
    let summary = workbook
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(summary.items.len(), 1);
    assert_eq!(summary.items[0].location, "Data!A1");
    assert_eq!(summary.items[0].after.as_deref(), Some("7"));
}

#[test]
fn a_renamed_sheet_reports_the_rename_and_its_cell_edits() {
    let mut workbook = standalone();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["1"]]))]),
    );
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Budget".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A2", json!([["3"]]))]),
    );
    let summary = workbook
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    let locations: Vec<_> = summary
        .items
        .iter()
        .map(|item| item.location.as_str())
        .collect();
    assert!(locations.contains(&"Sheet Budget"), "{locations:?}");
    assert!(locations.contains(&"Budget!A1"), "{locations:?}");
    assert!(locations.contains(&"Budget!A2"), "{locations:?}");
    let rename = summary
        .items
        .iter()
        .find(|item| item.location == "Sheet Budget")
        .unwrap();
    assert_eq!(rename.kind, ChangeItemKind::Modified);
    assert_eq!(rename.before.as_deref(), Some("Data"));
    assert!(
        !summary
            .items
            .iter()
            .any(|item| item.location == "Sheet Data")
    );
}

#[test]
fn the_base_of_the_eighth_most_recent_batch_stays_summarisable() {
    let mut workbook = standalone();
    let mut bases = Vec::new();
    for round in 0..9 {
        bases.push(workbook.version());
        apply(
            &mut workbook,
            json!([inputs("sheet:0", "A1", json!([[round.to_string()]]))]),
        );
    }
    let options = SummaryOptions::default();
    assert!(workbook.changes_since(&bases[1], &options).unwrap().is_ok());
    assert_eq!(
        workbook
            .changes_since(&bases[0], &options)
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::StaleVersion
    );
}

#[test]
fn a_replaced_sheet_is_a_removal_and_an_addition_not_a_rename() {
    let mut workbook = standalone();
    let before = workbook.version();
    apply(
        &mut workbook,
        json!([inputs("sheet:1", "B2", json!([["x"]]))]),
    );
    workbook
        .apply_ops(
            vec![
                Op::RemoveSheet { index: 0 },
                Op::AddSheet {
                    index: 0,
                    name: "Budget".into(),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    apply(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["7"]]))]),
    );
    let summary = workbook
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    let find = |location: &str| {
        summary
            .items
            .iter()
            .find(|item| item.location == location)
            .map(|item| (item.kind, item.before.clone(), item.after.clone()))
    };
    assert_eq!(
        find("Sheet Budget"),
        Some((ChangeItemKind::Added, None, Some("Budget".to_owned())))
    );
    assert_eq!(
        find("Sheet Data"),
        Some((ChangeItemKind::Removed, Some("Data".to_owned()), None))
    );
    assert_eq!(find("Budget!A1").map(|item| item.0), None);
    assert!(summary.items.iter().all(|item| item.location.starts_with("Sheet ") || item.location.starts_with("Totals!")), "{:?}", summary.items);
}
