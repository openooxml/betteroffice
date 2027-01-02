use std::collections::BTreeMap;
use std::sync::{Arc, Mutex};

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, CellTarget, CellValue, DocumentVersion,
    EditApplication, EditFailureCode, EditOperation, EditOutcome, EditRefusal, EditRequest, Error,
    FindRequest, MAX_REQUEST_BYTES, Op, ProposalEditInput, ProposalRequest, ReadRequest, Sheet,
    SheetId, UpdateOrigin, UpdateSubscription, Workbook, WorkbookModel,
};
use serde_json::{Value, json};
use xlsx_model::{AutoFilter, ColStyle, DefinedName, Protection, Table, Xf};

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

fn collaborative(client_id: u64) -> Workbook {
    Workbook::open_collaborative(&fixture(), client_id).unwrap()
}

fn request(version: &DocumentVersion, extra: Value) -> EditRequest {
    let mut value = json!({ "expectVersion": version });
    value
        .as_object_mut()
        .unwrap()
        .extend(extra.as_object().unwrap().clone());
    serde_json::from_value(value).unwrap()
}

fn steps(workbook: &Workbook, steps: Value) -> EditRequest {
    request(&workbook.version(), json!({ "steps": steps }))
}

fn apply(workbook: &mut Workbook, batch: Value) -> EditOutcome {
    let request = steps(workbook, batch);
    workbook.apply_edits(&request).unwrap()
}

fn applied(workbook: &mut Workbook, batch: Value) -> EditApplication {
    apply(workbook, batch).expect("the batch applies")
}

fn refused(workbook: &mut Workbook, batch: Value) -> EditRefusal {
    apply(workbook, batch).expect_err("the batch refuses")
}

fn target(sheet: &str, a1: &str) -> Value {
    json!({ "sheetId": sheet, "range": { "kind": "a1", "a1": a1 } })
}

fn inputs(sheet: &str, a1: &str, values: Value) -> Value {
    json!({ "op": "setCellInputs", "target": target(sheet, a1), "inputs": values })
}

fn copy(source: &str, destination: &str) -> Value {
    json!({
        "op": "copyRange", "source": target("sheet:0", source),
        "target": target("sheet:0", destination)
    })
}

fn input(workbook: &Workbook, sheet: u32, address: &str) -> String {
    workbook.cell(SheetId(sheet), cell(address)).unwrap().input
}

fn value(workbook: &Workbook, sheet: u32, address: &str) -> CellValue {
    workbook
        .sheet(SheetId(sheet))
        .unwrap()
        .cell(cell(address))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

fn display(workbook: &Workbook, sheet: &str, a1: &str) -> String {
    let read = workbook
        .read_cells(&serde_json::from_value(json!({ "ranges": [target(sheet, a1)] })).unwrap())
        .unwrap()
        .unwrap();
    read.ranges[0].cells[0][0].display_text.clone()
}

fn recorded_updates(workbook: &Workbook) -> (Arc<Mutex<Vec<UpdateOrigin>>>, UpdateSubscription) {
    let events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&events);
    let subscription = workbook
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.origin))
        .unwrap();
    (events, subscription)
}

fn structure_refusal(
    workbook: &mut Workbook,
    request: &EditRequest,
    code: EditFailureCode,
) -> EditRefusal {
    let version = workbook.version();
    let history = workbook.history_state();
    let preview = workbook.validate_edits(request).unwrap().unwrap_err();
    assert_eq!(preview.failure.code, code);
    assert_eq!(workbook.apply_edits(request).unwrap().unwrap_err(), preview);
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state(), history);
    preview
}

fn refuse_structure(workbook: &mut Workbook, step: Value, code: EditFailureCode) {
    let request = steps(workbook, json!([step]));
    structure_refusal(workbook, &request, code);
}

fn structure_step(step: Value, op: Op) {
    let options = CalculationOptions::default();
    let mut workbook = standalone();
    let before = workbook.model().clone();
    let before_saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    let mut expected = standalone();
    expected.apply_ops(vec![op], options).unwrap();
    let expected_saved = Workbook::open(&expected.save().unwrap()).unwrap();

    let mixed = steps(
        &workbook,
        json!([inputs("missing", "A1", json!([["x"]])), step]),
    );
    structure_refusal(&mut workbook, &mixed, EditFailureCode::InvalidStep);
    let request = steps(&workbook, json!([step]));
    let history = workbook.history_state();
    let validation = workbook.validate_edits(&request).unwrap().unwrap();
    assert!(validation.would_apply);
    assert_eq!(workbook.version(), request.expect_version);
    assert_eq!(workbook.history_state(), history);
    assert_eq!(workbook.model(), &before);
    let application = workbook.apply_edits(&request).unwrap().unwrap();
    assert!(application.applied);
    let preview = &validation.previews[0];
    let receipt = &application.receipts[0];
    assert_eq!(preview.step_index, receipt.step_index);
    assert_eq!(preview.target, receipt.target);
    assert_eq!(preview.would_change, receipt.changed);
    assert_eq!(
        preview.changed_cell_count as usize,
        receipt.changed_cells.len()
    );
    assert_eq!(workbook.history_state().undo_depth, history.undo_depth + 1);
    assert_eq!(workbook.model(), expected.model());
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model(), expected_saved.model());
    structure_refusal(&mut workbook, &request, EditFailureCode::StaleVersion);
    assert!(workbook.undo(options).unwrap().applied);
    assert_eq!(workbook.model(), &before);
    let undone = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(undone.model(), before_saved.model());
    assert_eq!(workbook.history_state().undo_depth, history.undo_depth);
    assert!(workbook.redo(options).unwrap().applied);
    assert_eq!(workbook.model(), expected.model());
    let redone = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(redone.model(), expected_saved.model());
}

fn grid_refusals(step: Value, edge: &str) {
    let mut workbook = standalone();
    for (sheet, address, code) in [
        ("missing", "A1", EditFailureCode::MissingTarget),
        ("sheet:2", "A1", EditFailureCode::LockedTarget),
        ("sheet:0", edge, EditFailureCode::InvalidStep),
    ] {
        let mut step = step.clone();
        step["target"] = target(sheet, address);
        refuse_structure(&mut workbook, step, code);
    }
    refuse_structure(
        &mut collaborative(91),
        step.clone(),
        EditFailureCode::Unsupported,
    );
    let mut step = step;
    step["target"] = target("sheet:2", "A1");
    refuse_structure(
        &mut workbook_with_chartsheet(),
        step,
        EditFailureCode::Unsupported,
    );
}

fn workbook_with_chartsheet() -> Workbook {
    let mut parts = ooxml_opc::unzip_parts(&fixture()).unwrap();
    for (name, bytes) in &mut parts {
        if name == "xl/_rels/workbook.xml.rels" {
            *bytes = String::from_utf8(bytes.clone())
                .unwrap()
                .replace(
                    "relationships/worksheet\" Target=\"worksheets/sheet3.xml",
                    "relationships/chartsheet\" Target=\"worksheets/sheet3.xml",
                )
                .into_bytes();
        } else if name == "xl/worksheets/sheet3.xml" {
            *bytes = br#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#.to_vec();
        }
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[test]
fn insert_rows_as_a_structure_step() {
    for (position, at) in [("above", 0), ("below", 2)] {
        let step =
            json!({"op":"insertRows", "target":target("sheet:0", "A1:B2"), "position":position});
        structure_step(
            step.clone(),
            Op::InsertRows {
                sheet: SheetId(0),
                at,
                count: 2,
            },
        );
        grid_refusals(step.clone(), "A1048577");
        let mut model = WorkbookModel::default();
        let mut sheet = Sheet::new("Data");
        put(&mut sheet, "A1048576", number(1.0), None, None);
        model.sheets.push(sheet);
        let mut workbook = Workbook::from_model(model).unwrap();
        refuse_structure(&mut workbook, step, EditFailureCode::InvalidStep);
    }
}

#[test]
fn insert_columns_as_a_structure_step() {
    for (position, at) in [("left", 0), ("right", 2)] {
        let step =
            json!({"op":"insertColumns", "target":target("sheet:0", "A1:B2"), "position":position});
        structure_step(
            step.clone(),
            Op::InsertCols {
                sheet: SheetId(0),
                at,
                count: 2,
            },
        );
        grid_refusals(step.clone(), "XFE1");
        let mut model = WorkbookModel::default();
        let mut sheet = Sheet::new("Data");
        put(&mut sheet, "XFD1", number(1.0), None, None);
        model.sheets.push(sheet);
        let mut workbook = Workbook::from_model(model).unwrap();
        refuse_structure(&mut workbook, step, EditFailureCode::InvalidStep);
    }
}

#[test]
fn delete_rows_as_a_structure_step() {
    let step = json!({"op":"deleteRows", "target":target("sheet:0", "A1:B2")});
    structure_step(
        step.clone(),
        Op::DeleteRows {
            sheet: SheetId(0),
            at: 0,
            count: 2,
        },
    );
    grid_refusals(step, "A1048577");
}

#[test]
fn delete_columns_as_a_structure_step() {
    let step = json!({"op":"deleteColumns", "target":target("sheet:0", "A1:B2")});
    structure_step(
        step.clone(),
        Op::DeleteCols {
            sheet: SheetId(0),
            at: 0,
            count: 2,
        },
    );
    grid_refusals(step, "XFE1");
}

#[test]
fn edit_operation_targets_are_total_and_preserve_wire_shape() {
    let workbook = standalone();
    let cell_target = target("sheet:0", "A1");
    let sheet_target = target("sheet:0", "A1:XFD1048576");
    let cases = [
        (inputs("sheet:0", "A1", json!([["x"]])), cell_target.clone()),
        (
            json!({"op":"setCellValues", "target":cell_target, "values":[[{"kind":"empty"}]]}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setFormulas", "target":cell_target, "formulas":[["1"]]}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setNumberFormat", "target":cell_target, "format":{"type":"percent"}}),
            cell_target.clone(),
        ),
        (
            json!({"op":"patchStyle", "target":cell_target, "patch":{}}),
            cell_target.clone(),
        ),
        (
            json!({"op":"replaceText", "target":cell_target, "query":"a", "replacement":"b"}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setColumnWidth", "target":cell_target, "width":12}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setRowHeight", "target":cell_target, "height":15}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setColumnsHidden", "target":cell_target, "hidden":true}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setRowsHidden", "target":cell_target, "hidden":true}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setFreezePanes", "target":cell_target, "rows":1, "columns":1}),
            cell_target.clone(),
        ),
        (
            json!({"op":"mergeCells", "target":cell_target}),
            cell_target.clone(),
        ),
        (
            json!({"op":"unmergeCells", "target":cell_target}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setAutoFilter", "target":cell_target, "enabled":true}),
            cell_target.clone(),
        ),
        (conditional_format("sheet:0", "A1"), cell_target.clone()),
        (
            json!({"op":"removeConditionalFormat", "sheetId":"sheet:0", "ruleId":"rule"}),
            cell_target.clone(),
        ),
        (
            json!({"op":"setDefinedName", "name":"BatchRate", "refersTo":"7", "scope":"sheet:0"}),
            cell_target.clone(),
        ),
        (
            json!({"op":"deleteDefinedName", "name":"BatchRate"}),
            target("", "A1"),
        ),
        (
            json!({"op":"insertRows", "target":cell_target, "position":"above"}),
            cell_target.clone(),
        ),
        (
            json!({"op":"insertColumns", "target":cell_target, "position":"right"}),
            cell_target.clone(),
        ),
        (
            json!({"op":"deleteRows", "target":cell_target}),
            cell_target.clone(),
        ),
        (
            json!({"op":"deleteColumns", "target":cell_target}),
            cell_target,
        ),
        (
            json!({"op":"addSheet", "name":"New", "index":0}),
            target("", ""),
        ),
        (
            json!({"op":"removeSheet", "sheetId":"sheet:0"}),
            sheet_target.clone(),
        ),
        (
            json!({"op":"moveSheet", "sheetId":"sheet:0", "index":1}),
            sheet_target.clone(),
        ),
        (
            json!({"op":"renameSheet", "sheetId":"sheet:0", "name":"New"}),
            sheet_target,
        ),
    ];
    for (wire, expected_target) in cases {
        let request = steps(&workbook, json!([wire]));
        let operation = &request.steps[0].operation;
        assert_eq!(
            serde_json::to_value(operation.target()).unwrap(),
            expected_target
        );
        let encoded = serde_json::to_value(operation).unwrap();
        if wire.get("target").is_none() {
            assert_eq!(encoded, wire);
        }
    }
}

#[test]
fn malformed_structure_numbers_are_invalid_requests() {
    let mut workbook = standalone();
    for number in [Value::Null, json!("0"), json!(-1), json!(1.5)] {
        for step in [
            json!({"op":"addSheet", "index":number}),
            json!({"op":"moveSheet", "sheetId":"sheet:0", "index":number}),
            json!({"op":"deleteRows", "target":{"sheetId":"sheet:0", "range":{
                "kind":"rowCol", "start":{"row":number, "col":0}, "end":{"row":1, "col":0}
            }}}),
            json!({"op":"deleteColumns", "target":{"sheetId":"sheet:0", "range":{
                "kind":"rowCol", "start":{"row":0, "col":0}, "end":{"row":1, "col":number}
            }}}),
        ] {
            let request = json!({"expectVersion":workbook.version(), "steps":[step]}).to_string();
            assert!(matches!(
                workbook.validate_edits_json(&request),
                Err(Error::InvalidRequest(_))
            ));
            assert!(matches!(
                workbook.apply_edits_json(&request),
                Err(Error::InvalidRequest(_))
            ));
        }
    }
}

#[test]
fn mixed_structure_step_precedes_stale_version() {
    let mut workbook = standalone();
    let mut request = steps(
        &workbook,
        json!([
            {"op":"replaceText", "target":target("sheet:0", "A1"), "query":"", "replacement":"x"},
            {"op":"addSheet"}
        ]),
    );
    applied(
        &mut workbook,
        json!([inputs("sheet:0", "D4", json!([["updated"]]))]),
    );
    let refused = workbook.validate_edits(&request).unwrap().unwrap_err();
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
    assert_eq!(refused.failure.step_index, Some(1));
    assert_eq!(
        refused.failure.message,
        "a structure edit must be the only step in its request"
    );
    assert_eq!(
        workbook.apply_edits(&request).unwrap().unwrap_err(),
        refused
    );
    request.expect_version = workbook.version();
    assert_eq!(
        workbook.validate_edits(&request).unwrap().unwrap_err(),
        refused
    );
}

#[test]
fn structure_history_refusal_preserves_undo_and_save() {
    let mut workbook = standalone();
    let original_version = workbook.version();
    let before = Workbook::open(&workbook.save().unwrap()).unwrap();
    applied(
        &mut workbook,
        json!([inputs("sheet:0", "C2", json!([["edited"]]))]),
    );
    for version in [workbook.version(), original_version] {
        let request = request(
            &version,
            json!({"history":"none", "steps":[
                {"op":"insertRows", "target":target("sheet:0", "A1"), "position":"above"}
            ]}),
        );
        let refusal = structure_refusal(&mut workbook, &request, EditFailureCode::InvalidStep);
        assert_eq!(refusal.failure.step_index, Some(0));
        assert_eq!(
            refusal.failure.message,
            "structure edits must be recorded in history"
        );
    }
    assert_eq!(input(&workbook, 0, "C2"), "edited");
    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(saved.model(), before.model());
}

#[test]
fn mixed_structure_requests_check_size_and_decode_first() {
    let mut workbook = standalone();
    let mixed = |step| {
        json!({"expectVersion":"old", "steps":[
            inputs("sheet:0", "A1", json!([["x"]])), step
        ]})
    };
    let oversized =
        mixed(json!({"op":"addSheet", "name":"x".repeat(MAX_REQUEST_BYTES)})).to_string();
    let preview = workbook.validate_edits_json(&oversized).unwrap();
    assert_eq!(workbook.apply_edits_json(&oversized).unwrap(), preview);
    let refusal: Value = serde_json::from_str(&preview).unwrap();
    assert_eq!(refusal["failure"]["code"], "limit-exceeded");

    let malformed = mixed(json!({"op":"addSheet", "index":-1})).to_string();
    assert!(matches!(
        workbook.validate_edits_json(&malformed),
        Err(Error::InvalidRequest(_))
    ));
    assert!(matches!(
        workbook.apply_edits_json(&malformed),
        Err(Error::InvalidRequest(_))
    ));
}

#[test]
fn oversized_structure_indices_are_invalid_steps() {
    let mut workbook = standalone();
    for index in [5_000_000_000_u64, 9_007_199_254_740_991] {
        for step in [
            json!({"op":"addSheet", "index":index}),
            json!({"op":"moveSheet", "sheetId":"sheet:0", "index":index}),
        ] {
            refuse_structure(&mut workbook, step, EditFailureCode::InvalidStep);
        }
    }
}

#[test]
fn calculation_apply_refuses_protection_override_for_all_steps() {
    let mut workbook = standalone();
    for step in [
        inputs("sheet:2", "A1", json!([["x"]])),
        json!({"op":"renameSheet", "sheetId":"sheet:2", "name":"New"}),
    ] {
        let request = json!({"expectVersion":workbook.version(), "source":"agent",
            "protectedSheets":"allow", "steps":[step]})
        .to_string();
        let error = workbook
            .apply_edits_json_with_calculation(&request, CalculationOptions::default())
            .unwrap_err();
        assert!(matches!(
            error,
            Error::InvalidRequest(message) if message.contains("unknown field `protectedSheets`")
        ));
    }
}

#[test]
fn active_sheet_removal_history_survives_recovery() {
    let mut workbook = standalone();
    workbook.set_active_sheet(SheetId(1)).unwrap();
    applied(
        &mut workbook,
        json!([{"op":"removeSheet", "sheetId":"sheet:1"}]),
    );
    assert_eq!(
        workbook.sheet(workbook.active_sheet()).unwrap().name,
        "Locked"
    );
    let checkpoint = workbook
        .recovery_checkpoint_with_history(1, None, true)
        .unwrap();
    let (mut restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    assert!(
        restored
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(
        restored.sheet(restored.active_sheet()).unwrap().name,
        "Totals"
    );
    assert!(
        restored
            .redo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(
        restored.sheet(restored.active_sheet()).unwrap().name,
        "Locked"
    );
}

#[test]
fn agent_sheet_edits_honor_protection_override() {
    for step in [
        json!({"op":"insertRows", "target":target("sheet:2", "A1"), "position":"above"}),
        json!({"op":"renameSheet", "sheetId":"sheet:2", "name":"Unlocked by agent"}),
    ] {
        let mut workbook = standalone();
        refuse_structure(&mut workbook, step.clone(), EditFailureCode::LockedTarget);
        let request = json!({"expectVersion":workbook.version(), "source":"agent",
            "protectedSheets":"allow", "steps":[step]})
        .to_string();
        let validated: Value =
            serde_json::from_str(&workbook.validate_edits_json(&request).unwrap()).unwrap();
        assert_eq!(validated["wouldApply"], true, "{validated}");
        let applied: Value =
            serde_json::from_str(&workbook.apply_edits_json(&request).unwrap()).unwrap();
        assert_eq!(applied["applied"], true, "{applied}");
    }
}

#[test]
fn add_sheet_as_a_structure_step() {
    structure_step(
        json!({"op":"addSheet"}),
        Op::AddSheet {
            index: 3,
            name: "Sheet4".into(),
        },
    );
    structure_step(
        json!({"op":"addSheet", "name":"New", "index":1}),
        Op::AddSheet {
            index: 1,
            name: "New".into(),
        },
    );
    let mut workbook = standalone();
    for step in [
        json!({"op":"addSheet", "name":"data"}),
        json!({"op":"addSheet", "name":"Bad/Name"}),
        json!({"op":"addSheet", "index":4}),
    ] {
        refuse_structure(&mut workbook, step, EditFailureCode::InvalidStep);
    }
    let mut peer = collaborative(91);
    refuse_structure(
        &mut peer,
        json!({"op":"addSheet", "index":1}),
        EditFailureCode::Unsupported,
    );
    let edit = applied(&mut peer, json!([{"op":"addSheet"}]));
    let receipt = serde_json::to_value(&edit.receipts[0]).unwrap();
    assert!(receipt.get("sheetId").is_none());
    let id = peer.sheet_ids()[3].clone();
    assert!(applied(&mut peer, json!([inputs(&id, "A1", json!([["new"]]))])).applied);
    assert_eq!(input(&peer, 3, "A1"), "new");
}

fn sheet_refusals(step: Value) {
    let mut missing = step.clone();
    missing["sheetId"] = json!("missing");
    refuse_structure(&mut standalone(), missing, EditFailureCode::MissingTarget);
    refuse_structure(
        &mut collaborative(91),
        step.clone(),
        EditFailureCode::Unsupported,
    );
    let mut chartsheet = step;
    chartsheet["sheetId"] = json!("sheet:2");
    refuse_structure(
        &mut workbook_with_chartsheet(),
        chartsheet,
        EditFailureCode::Unsupported,
    );
}

#[test]
fn remove_sheet_as_a_structure_step() {
    let step = json!({"op":"removeSheet", "sheetId":"sheet:1"});
    structure_step(step.clone(), Op::RemoveSheet { index: 1 });
    sheet_refusals(step);
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Only"));
    let mut workbook = Workbook::from_model(model).unwrap();
    refuse_structure(
        &mut workbook,
        json!({"op":"removeSheet", "sheetId":"sheet:0"}),
        EditFailureCode::InvalidStep,
    );
}

#[test]
fn move_sheet_as_a_structure_step() {
    let step = json!({"op":"moveSheet", "sheetId":"sheet:1", "index":0});
    structure_step(step.clone(), Op::MoveSheet { from: 1, to: 0 });
    sheet_refusals(step);
    refuse_structure(
        &mut standalone(),
        json!({"op":"moveSheet", "sheetId":"sheet:1", "index":3}),
        EditFailureCode::InvalidStep,
    );
}

#[test]
fn rename_sheet_as_a_structure_step() {
    let step = json!({"op":"renameSheet", "sheetId":"sheet:0", "name":"New"});
    structure_step(
        step.clone(),
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "New".into(),
        },
    );
    sheet_refusals(step);
    refuse_structure(
        &mut standalone(),
        json!({"op":"renameSheet", "sheetId":"sheet:0", "name":"Totals"}),
        EditFailureCode::InvalidStep,
    );
}

#[test]
fn rename_receipt_includes_sheets_with_rewritten_conditional_formulas() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut dashboard = Sheet::new("Dashboard");
    dashboard
        .conditional_formats
        .push(xlsx_model::workbook::ConditionalFormatting {
            sqref: "A1".into(),
            rules: vec![xlsx_model::workbook::ConditionalFormatRule {
                id: "rule1".into(),
                rule_type: "expression".into(),
                operator: None,
                formulas: vec!["Data!A1>0".into()],
                priority: 1,
                dxf_id: None,
                format: Default::default(),
                raw_xml: None,
            }],
        });
    model.sheets.push(dashboard);
    let mut workbook = Workbook::from_model(model).unwrap();
    let result = applied(
        &mut workbook,
        json!([{"op":"renameSheet", "sheetId":"sheet:0", "name":"New"}]),
    );
    assert_eq!(result.changed_sheets, ["sheet:0", "sheet:1"]);
}

#[test]
fn versions_move_only_with_committed_changes() {
    let mut workbook = standalone();
    let opened = workbook.version();
    workbook
        .read_cells(&ReadRequest::default())
        .unwrap()
        .unwrap();
    workbook.set_active_sheet(SheetId(1)).unwrap();
    let id = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("H1"),
                    input: "1".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id;
    workbook.reject_proposal(&id);
    workbook.recalculate_all(CalculationOptions::default());
    assert_eq!(workbook.version(), opened);

    workbook
        .edit_cell(SheetId(0), cell("A1"), "11", CalculationOptions::default())
        .unwrap();
    let edited = workbook.version();
    assert_ne!(edited, opened);
    workbook.undo(CalculationOptions::default()).unwrap();
    let undone = workbook.version();
    assert_ne!(undone, edited);
    assert_ne!(undone, opened, "versions never repeat within a session");
    workbook.redo(CalculationOptions::default()).unwrap();
    assert_ne!(workbook.version(), undone);

    assert_ne!(standalone().version(), standalone().version());
}

#[test]
fn value_changing_recalculation_publishes_without_a_document_update() {
    let mut sheet = Sheet::new("Clock");
    put(&mut sheet, "A1", CellValue::Empty, Some("NOW()"), None);
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&events);
    let _subscription = workbook
        .observe_update_v1(move |event| {
            observed
                .lock()
                .unwrap()
                .push((event.origin, event.update.len()))
        })
        .unwrap();
    let state = workbook.encode_state_as_update_v1();
    let before = workbook.version();
    let now = CalculationOptions {
        now_serial: Some(45_000.5),
    };
    assert!(!workbook.recalculate_all(now).changed.is_empty());
    assert_eq!(value(&workbook, 0, "A1"), number(45_000.5));
    let recalculated = workbook.version();
    assert_ne!(recalculated, before);
    assert_eq!(*events.lock().unwrap(), [(UpdateOrigin::Recalculation, 0)]);
    assert_eq!(workbook.encode_state_as_update_v1(), state);

    assert!(workbook.recalculate_all(now).changed.is_empty());
    assert_eq!(workbook.version(), recalculated);
    assert_eq!(events.lock().unwrap().len(), 1);
}

fn two_sheet_batch() -> Value {
    json!([
        inputs("sheet:0", "A1:A2", json!([["20"], ["30"]])),
        { "op": "setFormulas", "target": target("sheet:0", "C3"), "formulas": [["A1+A2"]] },
        { "op": "patchStyle", "target": target("sheet:1", "B2"), "patch": { "bold": true } },
    ])
}

#[test]
fn a_batch_commits_every_step_as_one_undo_step() {
    for mut workbook in [standalone(), collaborative(7)] {
        let depth = workbook.history_state().undo_depth;
        let base = workbook.version();
        let result = applied(&mut workbook, two_sheet_batch());
        assert!(result.applied);
        assert_eq!(result.base_version, base);
        assert_eq!(result.version, workbook.version());
        assert_ne!(result.version, base);
        assert_eq!(result.changed_sheets, ["sheet:0", "sheet:1"]);
        assert_eq!(result.receipts.len(), 3);
        assert_eq!(
            result.receipts[0]
                .changed_cells
                .iter()
                .map(|cell| cell.a1.as_str())
                .collect::<Vec<_>>(),
            ["A1", "A2"]
        );
        assert_eq!(result.receipts[1].changed_cells[0].a1, "C3");
        assert_eq!(result.receipts[2].target.sheet_id, "sheet:1");
        let dependents = result
            .calculation
            .changed
            .iter()
            .map(|cell| (cell.sheet_id.as_str(), cell.a1.as_str()))
            .collect::<Vec<_>>();
        assert!(dependents.contains(&("sheet:0", "B1")), "{dependents:?}");
        assert!(dependents.contains(&("sheet:1", "A1")), "{dependents:?}");
        assert_eq!(value(&workbook, 0, "B1"), number(50.0));
        assert_eq!(value(&workbook, 0, "C3"), number(50.0));
        assert_eq!(value(&workbook, 1, "A1"), number(100.0));
        assert_eq!(workbook.history_state().undo_depth, depth + 1);

        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(input(&workbook, 0, "A1"), "10");
        assert_eq!(input(&workbook, 0, "C3"), "");
        assert_eq!(value(&workbook, 1, "A1"), number(30.0));
        assert_eq!(
            workbook
                .selection_formatting(SheetId(1), CellRange::parse_a1("B2").unwrap())
                .unwrap()
                .bold,
            Some(false)
        );
    }
}

#[test]
fn a_late_refusal_leaves_everything_untouched() {
    for mut workbook in [standalone(), collaborative(8)] {
        workbook
            .edit_cell(SheetId(0), cell("H1"), "x", CalculationOptions::default())
            .unwrap();
        workbook.undo(CalculationOptions::default()).unwrap();
        let (events, _subscription) = recorded_updates(&workbook);
        let model = workbook.model().clone();
        let state = workbook.encode_state_as_update_v1();
        let history = workbook.history_state();
        let version = workbook.version();
        let refusal = refused(
            &mut workbook,
            json!([
                inputs("sheet:0", "A1", json!([["99"]])),
                {
                    "op": "setCellInputs",
                    "target": target("sheet:1", "A2"),
                    "inputs": [["1"]],
                    "expect": { "cells": [[{ "value": { "kind": "number", "value": 7 } }]] }
                },
            ]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::ContentMismatch);
        assert_eq!(refusal.failure.step_index, Some(1));
        assert_eq!(refusal.version, version);
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.model(), &model);
        assert_eq!(workbook.encode_state_as_update_v1(), state);
        assert_eq!(workbook.history_state(), history);
        assert!(events.lock().unwrap().is_empty());
        workbook.redo(CalculationOptions::default()).unwrap();
        assert_eq!(input(&workbook, 0, "H1"), "x");
    }
}

#[test]
fn stale_versions_are_refused() {
    let mut workbook = standalone();
    let stale = workbook.version();
    workbook
        .edit_cell(SheetId(0), cell("H1"), "x", CalculationOptions::default())
        .unwrap();
    let batch = request(
        &stale,
        json!({ "steps": [inputs("sheet:0", "A1", json!([["1"]]))] }),
    );
    let refusal = workbook.apply_edits(&batch).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(refusal.version, workbook.version());
    let refusal = workbook.validate_edits(&batch).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
}

#[test]
fn targets_resolve_through_the_catalog_and_exact_rectangles() {
    let mut workbook = standalone();
    let refusal = refused(&mut workbook, json!([inputs("Data", "A1", json!([["1"]]))]));
    assert_eq!(refusal.failure.code, EditFailureCode::MissingTarget);
    assert_eq!(refusal.failure.target.unwrap().sheet_id, "Data");
    for address in [
        "Data!A1", "A1,B2", "A:A", "1:1", "Total", "B2:A1", "A1:B2:C3", " A1",
    ] {
        let refusal = refused(
            &mut workbook,
            json!([inputs("sheet:0", address, json!([["1"]]))]),
        );
        assert_eq!(
            refusal.failure.code,
            EditFailureCode::InvalidStep,
            "{address}"
        );
    }
    let refusal = refused(
        &mut workbook,
        json!([{
            "op": "setCellInputs",
            "target": { "sheetId": "sheet:0", "range": { "kind": "rowCol", "start": { "row": 0, "col": 0 }, "end": { "row": 1048576, "col": 0 } } },
            "inputs": [["1"]]
        }]),
    );
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
    let refusal = refused(
        &mut workbook,
        json!([inputs("sheet:0", "A1:B1", json!([["1"]]))]),
    );
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
    assert!(refusal.failure.message.contains("1 rows of 2 cells"));

    let result = applied(
        &mut workbook,
        json!([
            inputs("sheet:1", "$b$2", json!([["lower"]])),
            {
                "op": "setCellInputs",
                "target": { "sheetId": "sheet:1", "range": { "kind": "rowCol", "start": { "row": 2, "col": 1 }, "end": { "row": 2, "col": 2 } } },
                "inputs": [["x", "y"]]
            },
        ]),
    );
    assert_eq!(input(&workbook, 1, "B2"), "lower");
    assert_eq!(input(&workbook, 1, "C3"), "y");
    assert_eq!(
        serde_json::to_value(&result.receipts[0].target).unwrap(),
        target("sheet:1", "B2")
    );
    assert_eq!(
        serde_json::to_value(&result.receipts[1].target).unwrap(),
        target("sheet:1", "B3:C3")
    );
}

#[test]
fn guards_read_the_pre_batch_state() {
    let mut workbook = standalone();
    let guard = |cells: Value| json!({ "cells": [[cells]] });
    let result = applied(
        &mut workbook,
        json!([
            inputs("sheet:0", "A1", json!([["99"]])),
            {
                "op": "patchStyle",
                "target": target("sheet:0", "B1"),
                "patch": { "italic": true },
                "expect": guard(json!({ "value": { "kind": "number", "value": 15 }, "formula": "SUM(A1:A2)", "displayText": "15" }))
            },
            {
                "op": "patchStyle",
                "target": target("sheet:0", "A2"),
                "patch": { "italic": true },
                "expect": guard(json!({ "formula": null }))
            },
            {
                "op": "setCellInputs",
                "target": target("sheet:0", "D1"),
                "inputs": [["2"]],
                "expect": guard(json!({ "displayText": "1.50" }))
            },
        ]),
    );
    assert!(result.applied);
    assert_eq!(value(&workbook, 0, "B1"), number(104.0));

    for (expect, field) in [
        (json!({ "formula": null }), "formula"),
        (json!({ "formula": "SUM(A1:A3)" }), "formula"),
        (json!({ "displayText": "104.0" }), "display text"),
        (
            json!({ "value": { "kind": "text", "value": "104" } }),
            "value",
        ),
    ] {
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "patchStyle", "target": target("sheet:0", "B1"), "patch": { "bold": true }, "expect": guard(expect) }]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::ContentMismatch);
        assert!(
            refusal.failure.message.contains(field),
            "{}",
            refusal.failure.message
        );
    }
    let refusal = refused(
        &mut workbook,
        json!([{ "op": "patchStyle", "target": target("sheet:0", "B1:B2"), "patch": { "bold": true }, "expect": guard(json!({})) }]),
    );
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn a_batch_that_adds_currency_evidence_recalculates_currency_text() {
    let mut sheet = Sheet::new("Data");
    put(&mut sheet, "A1", CellValue::Empty, Some("\"£12\"+0"), None);
    put(&mut sheet, "B1", CellValue::Empty, Some("A1+1"), None);
    put(&mut sheet, "D1", number(1.0), None, None);
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook.recalculate_all(CalculationOptions::default());
    assert_eq!(
        value(&workbook, 0, "A1"),
        CellValue::Error {
            value: xlsx_model::ErrorValue::Value
        }
    );
    applied(
        &mut workbook,
        json!([{ "op": "setNumberFormat", "target": target("sheet:0", "D1"), "format": { "type": "custom", "pattern": "£0.00" } }]),
    );
    assert_eq!(value(&workbook, 0, "A1"), number(12.0));
    assert_eq!(value(&workbook, 0, "B1"), number(13.0));
}

#[test]
fn formulas_bypass_text_format_coercion_and_inputs_parse_before_formatting() {
    let mut workbook = standalone();
    applied(
        &mut workbook,
        json!([
            inputs("sheet:0", "E1", json!([["=1+1"]])),
            inputs("sheet:0", "H1", json!([["=2+2"]])),
            { "op": "setNumberFormat", "target": target("sheet:0", "H1"), "format": "plainText" },
        ]),
    );
    assert_eq!(value(&workbook, 0, "E1"), text("=1+1"));
    assert_eq!(value(&workbook, 0, "H1"), number(4.0));
    assert!(workbook.cell(SheetId(0), cell("H1")).unwrap().is_formula);

    applied(
        &mut workbook,
        json!([{ "op": "setFormulas", "target": target("sheet:0", "E1"), "formulas": [["1+1"]] }]),
    );
    assert_eq!(value(&workbook, 0, "E1"), number(2.0));
    assert_eq!(input(&workbook, 0, "E1"), "=1+1");

    for source in ["=1+1", "", "SUM(", "1+"] {
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "setFormulas", "target": target("sheet:0", "E2"), "formulas": [[source]] }]),
        );
        assert_eq!(
            refusal.failure.code,
            EditFailureCode::InvalidStep,
            "{source:?}"
        );
    }
}

/// Excel 365 for Mac result: a formula holding a literal of 1E+308 or more
/// cannot be entered, and Excel drops one from a file it opens; the largest
/// literal it takes is 9.99999999999999E+307.
#[test]
fn formulas_with_literals_past_excels_range_never_become_formulas() {
    let mut workbook = standalone();
    for source in ["AVERAGE(1E308,1E308)", "1E+308", "-1.5E308*2"] {
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "setFormulas", "target": target("sheet:0", "E2"), "formulas": [[source]] }]),
        );
        assert_eq!(
            refusal.failure.code,
            EditFailureCode::InvalidStep,
            "{source:?}"
        );
    }
    applied(
        &mut workbook,
        json!([inputs("sheet:0", "H2", json!([["=AVERAGE(1E308,1E308)"]]))]),
    );
    assert!(!workbook.cell(SheetId(0), cell("H2")).unwrap().is_formula);
    assert_eq!(value(&workbook, 0, "H2"), text("=AVERAGE(1E308,1E308)"));
    applied(
        &mut workbook,
        json!([{ "op": "setFormulas", "target": target("sheet:0", "E2"), "formulas": [["9.99999999999999E+307"]] }]),
    );
    assert_eq!(value(&workbook, 0, "E2"), number(9.999_999_999_999_99e307));
    let saved =
        String::from_utf8(part(&workbook.save().unwrap(), "xl/worksheets/sheet1.xml")).unwrap();
    assert!(!saved.contains("<f>AVERAGE"));
    assert!(saved.contains("<f>9.99999999999999E+307</f>"));
}

#[test]
fn formatting_composes_with_content_on_the_same_cells() {
    let mut workbook = standalone();
    let result = applied(
        &mut workbook,
        json!([
            inputs("sheet:0", "D1", json!([["2.5"]])),
            { "op": "setNumberFormat", "target": target("sheet:0", "D1"), "format": { "type": "increaseDecimal" } },
            { "op": "patchStyle", "target": target("sheet:0", "D1"), "patch": { "bold": true, "fillColor": "#ffcc00" } },
            { "op": "patchStyle", "target": target("sheet:0", "D1"), "patch": { "italic": true } },
        ]),
    );
    assert!(result.receipts.iter().all(|receipt| receipt.changed));
    assert_eq!(value(&workbook, 0, "D1"), number(2.5));
    assert_eq!(display(&workbook, "sheet:0", "D1"), "2.500");
    let formatting = workbook
        .selection_formatting(SheetId(0), CellRange::parse_a1("D1").unwrap())
        .unwrap();
    assert_eq!(formatting.bold, Some(true));
    assert_eq!(formatting.italic, Some(true));
    assert_eq!(formatting.fill_color.as_deref(), Some("#ffcc00"));

    let refusal = refused(
        &mut workbook,
        json!([{ "op": "patchStyle", "target": target("sheet:0", "D1"), "patch": { "textColor": "red" } }]),
    );
    assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn overlapping_writes_to_one_property_are_refused() {
    let mut workbook = standalone();
    for (first, second) in [
        (
            inputs("sheet:0", "A1:A2", json!([["1"], ["2"]])),
            json!({ "op": "setFormulas", "target": target("sheet:0", "A2"), "formulas": [["1"]] }),
        ),
        (
            json!({ "op": "setNumberFormat", "target": target("sheet:0", "A1:B2"), "format": "percent" }),
            json!({ "op": "setNumberFormat", "target": target("sheet:0", "B2"), "format": "number" }),
        ),
        (
            json!({ "op": "patchStyle", "target": target("sheet:0", "A1"), "patch": { "bold": true } }),
            json!({ "op": "patchStyle", "target": target("sheet:0", "A1"), "patch": { "clear": ["bold"] } }),
        ),
    ] {
        let refusal = refused(&mut workbook, json!([first, second]));
        assert_eq!(refusal.failure.code, EditFailureCode::OverlappingSteps);
        assert_eq!(refusal.failure.step_index, Some(1));
        assert_eq!(refusal.failure.conflicting_step_index, Some(0));
    }
    applied(
        &mut workbook,
        json!([
            { "op": "patchStyle", "target": target("sheet:0", "A1:A2"), "patch": { "bold": true } },
            { "op": "patchStyle", "target": target("sheet:0", "A2"), "patch": { "italic": true } },
            inputs("sheet:1", "A2", json!([["1"]])),
            inputs("sheet:0", "A3", json!([["1"]])),
        ]),
    );
}

#[test]
fn merged_array_and_protected_cells_refuse_writes() {
    for mut workbook in [standalone(), collaborative(9)] {
        let refusal = refused(
            &mut workbook,
            json!([inputs("sheet:0", "G1", json!([["x"]]))]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        assert!(refusal.failure.message.contains("G1"));
        let refusal = refused(
            &mut workbook,
            json!([inputs("sheet:0", "F1:G1", json!([["x", ""]]))]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "setFormulas", "target": target("sheet:0", "E4"), "formulas": [["1"]] }]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "patchStyle", "target": target("sheet:2", "A1"), "patch": { "bold": true } }]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        for (range, format) in [
            (
                "F1:G1",
                json!({ "op": "patchStyle", "patch": { "bold": true } }),
            ),
            (
                "E3",
                json!({ "op": "patchStyle", "patch": { "bold": true } }),
            ),
            (
                "E4",
                json!({ "op": "setNumberFormat", "format": "percent" }),
            ),
        ] {
            let mut step = format;
            step["target"] = target("sheet:0", range);
            let refusal = refused(&mut workbook, json!([step]));
            assert_eq!(
                refusal.failure.code,
                EditFailureCode::LockedTarget,
                "{range}"
            );
        }

        applied(
            &mut workbook,
            json!([
                inputs("sheet:0", "F1", json!([["owner"]])),
                { "op": "patchStyle", "target": target("sheet:0", "F1"), "patch": { "bold": true } },
                { "op": "patchStyle", "target": target("sheet:0", "E5:G6"), "patch": { "bold": true } },
            ]),
        );
        let catalog = workbook
            .read_cells(&ReadRequest::default())
            .unwrap()
            .unwrap();
        assert_eq!(
            catalog
                .sheets
                .iter()
                .map(|sheet| (sheet.name.as_str(), sheet.editable))
                .collect::<Vec<_>>(),
            [("Data", true), ("Totals", true), ("Locked", false)]
        );
    }
}

/// Instructions is a protected form whose J13, K13, merge anchor B15 (of B15:I15), column M and
/// row 20 are unlocked while row 21 is locked; Rows lets users insert and delete rows and leaves
/// C6:C9 unlocked.
fn protected_fixture(protection: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        protection: Some(Protection {
            locked: false,
            hidden: false,
        }),
        ..Xf::default()
    });
    let mut form = Sheet::new("Instructions");
    put(&mut form, "B13", text("Name"), None, None);
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(2),
        ..Xf::default()
    });
    put(&mut form, "C13", number(1.5), None, Some(2));
    for address in ["J13", "K13", "B15"] {
        put(&mut form, address, CellValue::Empty, None, Some(1));
    }
    form.merges.push(CellRange::parse_a1("B15:I15").unwrap());
    form.col_styles.push(ColStyle {
        first: 12,
        last: 12,
        xf: 1,
    });
    form.row_styles.insert(19, 1);
    form.row_styles.insert(20, 0);
    let mut rows = Sheet::new("Rows");
    put(&mut rows, "C5", text("Amount"), None, None);
    for address in ["C6", "C7", "C8", "C9"] {
        put(&mut rows, address, CellValue::Empty, None, Some(1));
    }
    model.sheets.extend([form, rows]);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    for (part, attributes) in [
        ("xl/worksheets/sheet1.xml", protection),
        (
            "xl/worksheets/sheet2.xml",
            r#"sheet="1" insertRows="0" deleteRows="0""#,
        ),
    ] {
        let sheet = parts.iter_mut().find(|(name, _)| name == part).unwrap();
        let xml = String::from_utf8(sheet.1.clone()).unwrap().replace(
            "</sheetData>",
            &format!("</sheetData><sheetProtection {attributes}/>"),
        );
        assert!(xml.contains("sheetProtection"));
        sheet.1 = xml.into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn part(bytes: &[u8], name: &str) -> Vec<u8> {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == name)
        .unwrap()
        .1
}

#[test]
fn protected_sheets_take_content_in_unlocked_cells_only() {
    let protection = r#"<sheetProtection sheet="1" objects="1" scenarios="1"/>"#;
    let source = protected_fixture(r#"sheet="1" objects="1" scenarios="1""#);
    assert!(
        String::from_utf8(part(&source, "xl/worksheets/sheet1.xml"))
            .unwrap()
            .contains(protection)
    );
    for mut workbook in [
        Workbook::open(&source).unwrap(),
        Workbook::open_collaborative(&source, 12).unwrap(),
    ] {
        applied(
            &mut workbook,
            json!([
                inputs("sheet:0", "J13:K13", json!([["Ada", "42"]])),
                inputs("sheet:0", "B15", json!([["notes"]])),
                { "op": "setCellValues", "target": target("sheet:0", "M40"), "values": [[{ "kind": "number", "value": 7 }]] },
                { "op": "setFormulas", "target": target("sheet:0", "A20"), "formulas": [["K13*2"]] },
                inputs("sheet:1", "C6:C9", json!([["1"], ["2"], ["3"], [""]])),
            ]),
        );
        assert_eq!(input(&workbook, 0, "J13"), "Ada");
        assert_eq!(value(&workbook, 0, "B15"), text("notes"));
        assert_eq!(value(&workbook, 0, "M40"), number(7.0));
        assert_eq!(value(&workbook, 0, "A20"), number(84.0));
        assert_eq!(value(&workbook, 1, "C8"), number(3.0));
        applied(
            &mut workbook,
            json!([
                { "op": "setFormulas", "target": target("sheet:0", "M40"), "formulas": [["K13+1"]] },
                { "op": "setCellValues", "target": target("sheet:0", "A20"), "values": [[{ "kind": "number", "value": 5 }]] },
            ]),
        );
        assert_eq!(value(&workbook, 0, "M40"), number(43.0));
        assert_eq!(value(&workbook, 0, "A20"), number(5.0));

        let refusal = refused(
            &mut workbook,
            json!([inputs("sheet:0", "B13", json!([["x"]]))]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        assert_eq!(
            refusal.failure.message,
            r#"B13 is locked on protected sheet "Instructions""#
        );
        for (sheet, range, step, locked) in [
            (
                "sheet:0",
                "J12:K13",
                json!({ "op": "setCellInputs", "inputs": [["", ""], ["", ""]] }),
                "J12",
            ),
            (
                "sheet:0",
                "M21",
                json!({ "op": "setFormulas", "formulas": [["1"]] }),
                "M21",
            ),
            (
                "sheet:0",
                "C15",
                json!({ "op": "setCellValues", "values": [[{ "kind": "empty" }]] }),
                "C15",
            ),
            (
                "sheet:1",
                "C9:C10",
                json!({ "op": "setCellInputs", "inputs": [["4"], ["5"]] }),
                "C10",
            ),
        ] {
            let mut step = step;
            step["target"] = target(sheet, range);
            let refusal = refused(&mut workbook, json!([step]));
            assert_eq!(
                refusal.failure.code,
                EditFailureCode::LockedTarget,
                "{range}"
            );
            assert!(
                refusal
                    .failure
                    .message
                    .starts_with(&format!("{locked} is locked on protected sheet")),
                "{}",
                refusal.failure.message
            );
        }
        let catalog = workbook
            .read_cells(&ReadRequest::default())
            .unwrap()
            .unwrap();
        assert!(catalog.sheets.iter().all(|sheet| !sheet.editable));

        let saved = workbook.save().unwrap();
        assert!(
            String::from_utf8(part(&saved, "xl/worksheets/sheet1.xml"))
                .unwrap()
                .contains(protection)
        );
        assert_eq!(
            part(&saved, "xl/styles.xml"),
            part(&source, "xl/styles.xml")
        );
        let mut reopened = Workbook::open(&saved).unwrap();
        assert_eq!(value(&reopened, 0, "K13"), number(42.0));
        for address in ["M40", "A20"] {
            let sheet = reopened.sheet(SheetId(0)).unwrap();
            assert_eq!(
                sheet.cell(cell(address)).unwrap().style,
                Some(1),
                "{address}"
            );
        }
        applied(
            &mut reopened,
            json!([
                inputs("sheet:0", "K13", json!([["43"]])),
                { "op": "setCellValues", "target": target("sheet:0", "M40"), "values": [[{ "kind": "number", "value": 8 }]] },
                { "op": "setFormulas", "target": target("sheet:0", "A20"), "formulas": [["M40*2"]] },
            ]),
        );
        let refusal = refused(
            &mut reopened,
            json!([inputs("sheet:0", "B13", json!([["x"]]))]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
    }
}

#[test]
fn values_and_formulas_take_the_row_or_column_style_of_a_missing_cell() {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(2),
        ..Xf::default()
    });
    let mut sheet = Sheet::new("Plain");
    sheet.col_styles.push(ColStyle {
        first: 1,
        last: 1,
        xf: 1,
    });
    sheet.row_styles.insert(9, 1);
    model.sheets.push(sheet);
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    for mut workbook in [
        Workbook::open(&source).unwrap(),
        Workbook::open_collaborative(&source, 14).unwrap(),
    ] {
        applied(
            &mut workbook,
            json!([
                { "op": "setCellValues", "target": target("sheet:0", "B5:C5"), "values": [[{ "kind": "number", "value": 1.5 }, { "kind": "number", "value": 4 }]] },
                { "op": "setFormulas", "target": target("sheet:0", "A10"), "formulas": [["B5*2"]] },
            ]),
        );
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        for copy in [&workbook, &reopened] {
            let sheet = copy.sheet(SheetId(0)).unwrap();
            assert_eq!(sheet.cell(cell("B5")).unwrap().style, Some(1));
            assert_eq!(sheet.cell(cell("A10")).unwrap().style, Some(1));
            assert_eq!(sheet.cell(cell("C5")).unwrap().style, None);
            assert_eq!(display(copy, "sheet:0", "B5"), "1.50");
            assert_eq!(display(copy, "sheet:0", "A10"), "3.00");
        }
    }
}

#[test]
fn protected_sheets_take_formats_only_when_they_allow_formatting_cells() {
    let format = json!([
        { "op": "patchStyle", "target": target("sheet:0", "B13:K13"), "patch": { "bold": true } },
        { "op": "setNumberFormat", "target": target("sheet:0", "J13"), "format": "percent" },
    ]);
    let mut workbook = Workbook::open(&protected_fixture(r#"sheet="1""#)).unwrap();
    for step in format.as_array().unwrap() {
        let refusal = refused(&mut workbook, json!([step]));
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        assert_eq!(
            refusal.failure.message,
            r#"sheet "Instructions" is protected"#
        );
    }

    let source = protected_fixture(r#"sheet="1" formatCells="0""#);
    for mut workbook in [
        Workbook::open(&source).unwrap(),
        Workbook::open_collaborative(&source, 13).unwrap(),
    ] {
        applied(&mut workbook, format.clone());
        let range = CellRange::parse_a1("B13").unwrap();
        assert_eq!(
            workbook
                .selection_formatting(SheetId(0), range)
                .unwrap()
                .bold,
            Some(true)
        );
        applied(
            &mut workbook,
            json!([inputs("sheet:0", "J13", json!([["50%"]]))]),
        );
        let refusal = refused(
            &mut workbook,
            json!([inputs("sheet:0", "B13", json!([["x"]]))]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        let refusal = refused(
            &mut workbook,
            json!([{ "op": "patchStyle", "target": target("sheet:1", "C6"), "patch": { "bold": true } }]),
        );
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        assert_eq!(refusal.failure.message, r#"sheet "Rows" is protected"#);
    }
}

fn layout_steps(sheet: &str) -> Value {
    json!([
        { "op": "setColumnWidth", "target": target(sheet, "B2:C3"), "width": 21.5 },
        { "op": "setRowHeight", "target": target(sheet, "A5:B6"), "height": 27.5 },
        { "op": "setColumnsHidden", "target": target(sheet, "J2:K3"), "hidden": true },
        { "op": "setRowsHidden", "target": target(sheet, "B8:C9"), "hidden": true },
        { "op": "setFreezePanes", "target": target(sheet, "Q40"), "rows": 2, "columns": 3 },
        { "op": "mergeCells", "target": target(sheet, "H1:I2"), "across": true },
        { "op": "unmergeCells", "target": target(sheet, "F1:G2") },
        { "op": "setAutoFilter", "target": target(sheet, "A1:B3"), "enabled": true },
    ])
}

#[test]
fn layout_steps_share_previews_receipts_undo_and_save() {
    let bytes = fixture();
    for mut workbook in [
        Workbook::open(&bytes).unwrap(),
        Workbook::open_collaborative(&bytes, 331).unwrap(),
    ] {
        let original = workbook.sheet(SheetId(0)).unwrap().clone();
        let layout = layout_steps("sheet:0");
        let batch = steps(&workbook, layout.clone());
        let validated = workbook.validate_edits(&batch).unwrap().unwrap();
        assert!(validated.would_apply);
        assert_eq!(workbook.version(), batch.expect_version);
        assert_eq!(workbook.history_state().undo_depth, 0);
        let result = workbook.apply_edits(&batch).unwrap().unwrap();
        assert!(result.applied);
        assert_eq!(result.changed_sheets, ["sheet:0"]);
        assert_eq!(result.receipts.len(), 8);
        for (index, (preview, receipt)) in
            validated.previews.iter().zip(&result.receipts).enumerate()
        {
            assert_eq!(preview.step_index, index as u32);
            assert_eq!(receipt.step_index, preview.step_index);
            assert_eq!(receipt.target, preview.target);
            assert!(preview.would_change && receipt.changed);
            assert_eq!(preview.changed_cell_count, 0);
            assert!(receipt.changed_cells.is_empty());
        }
        assert_eq!(workbook.history_state().undo_depth, 1);
        let no_op = steps(&workbook, layout.clone());
        let validated = workbook.validate_edits(&no_op).unwrap().unwrap();
        assert!(!validated.would_apply);
        assert!(
            validated
                .previews
                .iter()
                .all(|preview| !preview.would_change)
        );
        let unchanged = workbook.apply_edits(&no_op).unwrap().unwrap();
        assert!(!unchanged.applied);
        assert!(unchanged.receipts.iter().all(|receipt| !receipt.changed));
        assert_eq!(workbook.version(), result.version);

        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        for copy in [&workbook, &reopened] {
            let sheet = copy.sheet(SheetId(0)).unwrap();
            for col in [1, 2] {
                assert_eq!(sheet.col_widths.get(&col), Some(&21.5));
            }
            for row in [4, 5] {
                assert_eq!(sheet.row_heights.get(&row), Some(&27.5));
            }
            for col in [9, 10] {
                assert_eq!(sheet.col_widths.get(&col), Some(&0.0));
            }
            for row in [7, 8] {
                assert_eq!(sheet.row_heights.get(&row), Some(&0.0));
            }
            let pane = sheet.freeze_pane.unwrap();
            assert_eq!((pane.rows, pane.cols, pane.top_left), (2, 3, cell("D3")));
            assert_eq!(sheet.merges.len(), 2);
            assert!(
                sheet
                    .merges
                    .contains(&CellRange::parse_a1("H1:I1").unwrap())
            );
            assert!(
                sheet
                    .merges
                    .contains(&CellRange::parse_a1("H2:I2").unwrap())
            );
            assert_eq!(
                sheet.auto_filter.as_ref().unwrap().range,
                CellRange::parse_a1("A1:B3").unwrap()
            );
        }
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.history_state().undo_depth, 0);
        let restored = workbook.sheet(SheetId(0)).unwrap();
        assert_eq!(restored.col_widths, original.col_widths);
        assert_eq!(restored.row_heights, original.row_heights);
        assert_eq!(restored.freeze_pane, original.freeze_pane);
        assert_eq!(restored.merges, original.merges);
        assert_eq!(restored.auto_filter, original.auto_filter);
        let mut no_history = steps(&workbook, layout);
        no_history.history = betteroffice_xlsx::EditHistory::None;
        assert!(workbook.apply_edits(&no_history).unwrap().unwrap().applied);
        assert_eq!(workbook.history_state().undo_depth, 0);
    }
}

#[test]
fn layout_steps_reset_dimensions_panes_and_filters_and_compose_with_cells() {
    let mut workbook = standalone();
    applied(
        &mut workbook,
        json!([
            { "op": "setColumnWidth", "target": target("sheet:0", "A1:A1000000"), "width": 20 },
            { "op": "setRowHeight", "target": target("sheet:0", "A1:XFD1"), "height": 25 },
            { "op": "setFreezePanes", "target": target("sheet:0", "B2"), "rows": 1, "columns": 1 },
            { "op": "setAutoFilter", "target": target("sheet:0", "A1:B3"), "enabled": true },
            inputs("sheet:0", "A1", json!([["13"]])),
        ]),
    );
    let batch = json!([
        { "op": "setColumnWidth", "target": target("sheet:0", "A3"), "width": null },
        { "op": "setRowHeight", "target": target("sheet:0", "C1"), "height": null },
        { "op": "setFreezePanes", "target": target("sheet:0", "B2"), "rows": 0, "columns": 0 },
        { "op": "setAutoFilter", "target": target("sheet:0", "Z90"), "enabled": false },
    ]);
    assert!(
        applied(&mut workbook, batch)
            .receipts
            .iter()
            .all(|receipt| receipt.changed)
    );
    let sheet = workbook.sheet(SheetId(0)).unwrap();
    assert!(!sheet.col_widths.contains_key(&0));
    assert!(!sheet.row_heights.contains_key(&0));
    assert!(sheet.freeze_pane.is_none());
    assert!(sheet.auto_filter.is_none());
    assert_eq!(input(&workbook, 0, "A1"), "13");
}

fn assert_layout_refusal(workbook: &mut Workbook, batch: &EditRequest, code: EditFailureCode) {
    let version = workbook.version();
    let history = workbook.history_state();
    let validation = workbook.validate_edits(batch).unwrap().unwrap_err();
    assert_eq!(validation.failure.code, code);
    assert_eq!(
        workbook.apply_edits(batch).unwrap().unwrap_err(),
        validation
    );
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state(), history);
}

#[test]
fn protected_filter_requires_permission_but_freeze_panes_do_not() {
    let mut workbook = standalone();
    let mut filter = layout_steps("sheet:2")[7].clone();
    let batch = steps(&workbook, json!([filter]));
    assert_layout_refusal(&mut workbook, &batch, EditFailureCode::LockedTarget);
    assert!(applied(&mut workbook, json!([layout_steps("sheet:2")[4]])).applied);

    let bytes = protected_fixture(r#"sheet="1" autoFilter="0""#);
    let mut workbook = Workbook::open(&bytes).unwrap();
    filter["target"]["sheetId"] = json!("sheet:0");
    assert!(applied(&mut workbook, json!([filter])).applied);
}

#[test]
fn copy_tiles_formats_blanks_and_contained_merges_across_sheets() {
    use xlsx_model::{BorderEdge, BorderStyle, CellFormat, Color, Fill, NumberFormat};

    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let mut model = WorkbookModel::default();
    let mut data = Sheet::new("Data");
    let mut destination = Sheet::new("Other");
    let mut formats = vec![CellFormat::default(); 5];
    formats[0].font.bold = true;
    formats[1].fill = Fill::Solid(Color::Rgb("#ffcc00".into()));
    formats[2].number_format = NumberFormat::Builtin { id: 2 };
    formats[3].border.bottom = Some(BorderEdge {
        style: BorderStyle::Thin,
        color: None,
    });
    formats[4].alignment.wrap_text = true;
    for (a1, format) in ["A1", "B1", "C1", "D1", "E1"].into_iter().zip(formats) {
        let style = model.styles.intern_cell_format(&format).unwrap();
        let value = if a1 == "A1" {
            number(7.0)
        } else {
            CellValue::Empty
        };
        put(&mut data, a1, value, None, style);
    }
    data.merges.extend([range("C1:D1"), range("F1:G1")]);
    destination.merges.push(range("B3:C3"));
    put(&mut destination, "C3", text("old"), None, None);
    model.sheets.extend([data, destination]);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    for mut book in [
        Workbook::open(&bytes).unwrap(),
        Workbook::open_collaborative(&bytes, 451).unwrap(),
    ] {
        let mut step = copy("A1:F1", "B3:M4");
        step["target"] = target("sheet:1", "B3:M4");
        let batch = steps(&book, json!([step]));
        let before = book.sheet(SheetId(1)).unwrap().clone();
        let preview = book.validate_edits(&batch).unwrap().unwrap();
        assert!(preview.would_apply);
        assert_eq!(book.sheet(SheetId(1)).unwrap(), &before);
        let result = book.apply_edits(&batch).unwrap().unwrap();
        assert_eq!(result.changed_sheets, ["sheet:1"]);
        assert_eq!(book.history_state().undo_depth, 1);
        let check = |book: &Workbook| {
            let sheet = book.sheet(SheetId(1)).unwrap();
            assert_eq!(sheet.merges.len(), 4);
            for a1 in ["D3:E3", "J3:K3", "D4:E4", "J4:K4"] {
                assert!(sheet.merges.contains(&range(a1)));
            }
            for row in 2..4 {
                for col in 1..13 {
                    let origin = CellRef::new(0, (col - 1) % 6);
                    let at = CellRef::new(row, col);
                    let source = book.sheet(SheetId(0)).unwrap();
                    let styles = &book.model().styles;
                    assert_eq!(
                        styles.cell_format(sheet.effective_style(at)),
                        styles.cell_format(source.effective_style(origin)),
                    );
                    assert_eq!(
                        sheet.cell(at).map(|cell| &cell.value),
                        source.cell(origin).map(|cell| &cell.value)
                    );
                }
            }
        };
        check(&book);
        check(&Workbook::open(&book.save().unwrap()).unwrap());
        book.undo(CalculationOptions::default()).unwrap();
        assert_eq!(book.sheet(SheetId(1)).unwrap(), &before);
        book.redo(CalculationOptions::default()).unwrap();
        check(&book);
    }
}

#[test]
fn copy_number_format_recalculates_the_target_and_its_readers_only() {
    let mut model = WorkbookModel {
        full_precision: false,
        ..Default::default()
    };
    let mut data = Sheet::new("Data");
    let format = xlsx_model::CellFormat {
        number_format: xlsx_model::NumberFormat::Builtin { id: 2 },
        ..Default::default()
    };
    let style = model.styles.intern_cell_format(&format).unwrap();
    put(&mut data, "A1", number(1.23), Some("1.234"), style);
    put(&mut data, "B1", number(1.234), Some("1.234"), None);
    put(&mut data, "C1", number(2.468), Some("B1*2"), None);
    put(&mut data, "H1", number(999.0), Some("2+3"), None);
    model.sheets.push(data);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut book = Workbook::open(&bytes).unwrap();
    let mut step = copy("A1", "B1");
    step["expect"] = json!({"sourceInputs": [["=1.234"]]});
    applied(&mut book, json!([step]));
    assert_eq!(value(&book, 0, "B1"), number(1.23));
    assert_eq!(value(&book, 0, "C1"), number(2.46));
    assert_eq!(value(&book, 0, "H1"), number(999.0));
}

#[test]
fn copy_freezes_overlaps_and_translates_each_tile_from_its_origin() {
    let mut book = standalone();
    applied(&mut book, json!([copy("A1:C1", "B1:D1")]));
    assert_eq!(input(&book, 0, "B1"), "10");
    assert_eq!(input(&book, 0, "C1"), "=SUM(B1:B2)");
    assert_eq!(input(&book, 0, "D1"), "hello");
    let mut step = copy("B2", "C3:D4");
    step["expect"] = json!({"sourceInputs": [["=A1+$A1+A$1+$A$1+Totals!A1"]]});
    applied(
        &mut book,
        json!([inputs(
            "sheet:0",
            "B2",
            step["expect"]["sourceInputs"].clone()
        )]),
    );
    applied(&mut book, json!([step]));
    assert_eq!(input(&book, 0, "C3"), "=B2+$A2+B$1+$A$1+Totals!B2");
    assert_eq!(input(&book, 0, "D4"), "=C3+$A3+C$1+$A$1+Totals!C3");
}

fn sync_peer(from: &Workbook, to: &mut Workbook) {
    let update = from.encode_diff_v1(&to.encode_state_vector_v1()).unwrap();
    to.apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
}

#[test]
fn concurrent_copies_converge_through_each_peers_undo() {
    let mut left = collaborative(456);
    let mut right = collaborative(457);
    left.edit_cell(
        SheetId(0),
        cell("H1"),
        "second",
        CalculationOptions::default(),
    )
    .unwrap();
    applied(
        &mut left,
        json!([
            {"op": "patchStyle", "target": target("sheet:0", "H1"), "patch": {"bold": true}},
            {"op": "mergeCells", "target": target("sheet:0", "H1:I1")}
        ]),
    );
    sync_peer(&left, &mut right);
    applied(&mut left, json!([copy("F1:G1", "J1:K1")]));
    applied(&mut right, json!([copy("H1:I1", "J1:K1")]));
    assert_eq!(input(&left, 0, "J1"), "merged");
    assert_eq!(input(&right, 0, "J1"), "second");
    sync_peer(&left, &mut right);
    sync_peer(&right, &mut left);
    assert_eq!(left.model(), right.model());
    left.undo(CalculationOptions::default()).unwrap();
    sync_peer(&left, &mut right);
    assert_eq!(left.model(), right.model());
    right.undo(CalculationOptions::default()).unwrap();
    sync_peer(&right, &mut left);
    assert_eq!(left.model(), right.model());
    assert_eq!(input(&left, 0, "J1"), "");
}

#[test]
fn copy_commits_a_peers_current_format_and_merge_once_when_inputs_match() {
    let mut local = collaborative(452);
    let mut other = collaborative(453);
    let captured = input(&local, 0, "C1");
    let range = |a1| CellRange::parse_a1(a1).unwrap();
    other
        .apply_ops(
            vec![
                Op::PatchRangeStyle {
                    sheet: SheetId(0),
                    range: range("C1"),
                    patch: betteroffice_xlsx::StylePatch {
                        bold: Some(true),
                        ..Default::default()
                    },
                },
                Op::MergeCells {
                    sheet: SheetId(0),
                    range: range("C2:D2"),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    sync_peer(&other, &mut local);
    let (events, _subscription) = recorded_updates(&local);
    let mut step = copy("C1:D2", "J1:K2");
    step["expect"] = json!({"sourceInputs": [[captured, "1.5"], ["shell", ""]]});
    applied(&mut local, json!([step]));
    assert_eq!(*events.lock().unwrap(), [UpdateOrigin::Local]);
    sync_peer(&local, &mut other);
    assert_eq!(other.model(), local.model());
    assert_eq!(input(&other, 0, "C1"), "hello");
    assert_eq!(input(&other, 0, "J1"), "hello");
    let style = other.selection_formatting(SheetId(0), range("J1")).unwrap();
    assert_eq!(style.bold, Some(true));
    assert!(
        other
            .sheet(SheetId(0))
            .unwrap()
            .merges
            .contains(&range("J2:K2"))
    );
}

/// A replica reads a bounded number of merge edits for a sheet, so copies made apart must fit
/// together, however many each person makes.
#[test]
fn merges_four_people_copy_apart_join_into_one_workbook() {
    let mut people = [456, 457, 458, 459].map(collaborative);
    let merge = json!({ "op": "mergeCells", "target": target("sheet:0", "J1:K1") });
    applied(&mut people[0], json!([merge]));
    let (first, rest) = people.split_first_mut().unwrap();
    for person in rest {
        sync_peer(first, person);
    }
    let columns = [["L", "M"], ["N", "O"], ["P", "Q"], ["R", "S"]];
    for (person, [left, right]) in people.iter_mut().zip(columns) {
        let mut row = 1;
        let mut paste = |steps_of: &[u32]| {
            let mut next = row;
            let copies = steps_of
                .iter()
                .map(|rows| {
                    let to = format!("{left}{next}:{right}{}", next + rows - 1);
                    next += rows;
                    copy("J1:K1", &to)
                })
                .collect::<Vec<_>>();
            let refusal = apply(person, json!(copies)).err();
            if refusal.is_none() {
                row = next;
            }
            refusal.map(|refusal| refusal.failure.code)
        };
        let full = Some(EditFailureCode::LimitExceeded);
        assert_eq!(paste(&[2100]), full);
        assert_eq!(paste(&[256; 4]), full);
        assert_eq!(paste(&[256, 256]), None);
        assert_eq!(paste(&[256]), None);
        assert_eq!(paste(&[256]), full);
        assert_eq!(paste(&[255]), None);
        assert_eq!(paste(&[1]), full);
    }
    for from in 0..people.len() {
        for to in 0..people.len() {
            if from != to {
                let update = people[from]
                    .encode_diff_v1(&people[to].encode_state_vector_v1())
                    .unwrap();
                people[to]
                    .apply_update_v1(&update, CalculationOptions::default())
                    .unwrap();
            }
        }
    }
    let merges = |book: &Workbook| book.sheet(SheetId(0)).unwrap().merges.len();
    let alone = merges(&collaborative(460));
    assert_eq!(merges(&people[0]), alone + 1 + 4 * 1023);
    for person in &people[1..] {
        assert_eq!(person.model(), people[0].model());
    }
}

#[test]
fn copy_refuses_changed_source_inputs_before_writing_any_tiles() {
    let mut local = collaborative(454);
    let mut other = collaborative(455);
    let mut step = copy("C1:D1", "J1:M2");
    step["expect"] = json!({"sourceInputs": [["hello", "1.5"]]});
    applied(
        &mut other,
        json!([
            inputs("sheet:0", "D1", json!([["later"]])),
            { "op": "patchStyle", "target": target("sheet:0", "D1"), "patch": { "bold": true } }
        ]),
    );
    let update = other
        .encode_diff_v1(&local.encode_state_vector_v1())
        .unwrap();
    local
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_copy_refusal(&mut local, step, EditFailureCode::ContentMismatch);
}

fn assert_copy_refusal(book: &mut Workbook, step: Value, code: EditFailureCode) {
    let state = book.encode_state_as_update_v1();
    let before = book.save().unwrap();
    let batch = steps(book, json!([step]));
    assert_layout_refusal(book, &batch, code);
    assert_eq!(book.encode_state_as_update_v1(), state);
    assert_eq!(book.save().unwrap(), before);
}

#[test]
fn copy_matches_numeric_inputs_by_bits_only_for_stored_numbers() {
    let mut book = standalone();
    let mut step = copy("A2", "J1");
    step["expect"] = json!({"sourceInputs": [["5.0"]]});
    assert!(applied(&mut book, json!([step])).applied);
    let mut formula = copy("B1", "J1");
    formula["expect"] = json!({"sourceInputs": [["15"]]});
    assert_copy_refusal(&mut book, formula, EditFailureCode::ContentMismatch);
    applied(
        &mut book,
        json!([inputs("sheet:0", "A2:B2", json!([["'5", "0"]]))]),
    );
    step["expect"] = json!({"sourceInputs": [["5"]]});
    assert_copy_refusal(&mut book, step, EditFailureCode::ContentMismatch);
    let mut zero = copy("B2", "J1");
    zero["expect"] = json!({"sourceInputs": [["-0"]]});
    assert_copy_refusal(&mut book, zero, EditFailureCode::ContentMismatch);
}

#[test]
fn copy_does_not_take_an_error_for_the_text_that_spells_it() {
    let mut book = standalone();
    applied(
        &mut book,
        json!([
            inputs("sheet:0", "J1", json!([["'#N/A"]])),
            { "op": "setCellValues", "target": target("sheet:0", "J2"),
              "values": [[{ "kind": "error", "value": "#N/A" }]] }
        ]),
    );
    assert_eq!(value(&book, 0, "J1"), text("#N/A"));
    assert_ne!(value(&book, 0, "J2"), text("#N/A"));
    let mut from_error = copy("J2", "K1");
    assert!(applied(&mut book, json!([from_error.clone()])).applied);
    assert_eq!(value(&book, 0, "K1"), value(&book, 0, "J2"));
    let mut from_text = copy("J1", "K2");
    for (step, shown, other) in [
        (&mut from_error, "#N/A", "'#N/A"),
        (&mut from_text, "'#N/A", "#N/A"),
    ] {
        step["expect"] = json!({"sourceInputs": [[other]]});
        assert_copy_refusal(&mut book, step.clone(), EditFailureCode::ContentMismatch);
        step["expect"] = json!({"sourceInputs": [[shown]]});
    }
    from_error["target"] = target("sheet:0", "K3");
    assert!(applied(&mut book, json!([from_error, from_text])).applied);
    assert_eq!(value(&book, 0, "K2"), text("#N/A"));
    assert_eq!(value(&book, 0, "K3"), value(&book, 0, "J2"));
}

#[test]
fn copy_into_a_counted_column_recalculates_it_past_the_used_range() {
    let mut model = WorkbookModel::default();
    let mut data = Sheet::new("Data");
    put(&mut data, "B1", number(3.0), None, None);
    let blanks = r#"SUMPRODUCT((B:B="")*1)"#;
    put(&mut data, "C1", number(0.0), Some(blanks), None);
    model.sheets.push(data);
    let mut book = Workbook::from_model(model).unwrap();
    applied(&mut book, json!([copy("B1", "B4")]));
    assert_eq!(value(&book, 0, "C1"), number(2.0));
    book.recalculate_all(CalculationOptions::default());
    assert_eq!(value(&book, 0, "C1"), number(2.0));
    book.undo(CalculationOptions::default()).unwrap();
    assert_eq!(value(&book, 0, "C1"), number(0.0));
}

#[test]
fn copy_limits_tiled_text_by_bytes() {
    let mut book = standalone();
    let long = "é".repeat(16_384);
    let tiles = MAX_REQUEST_BYTES / long.len();
    assert_eq!(tiles * long.len(), MAX_REQUEST_BYTES);
    applied(&mut book, json!([inputs("sheet:0", "C1", json!([[long]]))]));
    assert_copy_refusal(
        &mut book,
        copy("C1", &format!("J1:J{}", tiles + 1)),
        EditFailureCode::LimitExceeded,
    );
    let target = format!("J1:J{tiles}");
    assert!(applied(&mut book, json!([copy("C1", &target)])).applied);
    assert_eq!(input(&book, 0, &format!("J{tiles}")), long);
}

#[test]
fn copy_counts_a_formula_and_not_its_result() {
    let mut book = standalone();
    let formula = r#"=REPT("x",32767)"#;
    applied(
        &mut book,
        json!([inputs("sheet:0", "C1", json!([[formula]]))]),
    );
    assert!(applied(&mut book, json!([copy("C1", "J1:J600")])).applied);
    assert_eq!(input(&book, 0, "J600"), formula);
}

#[test]
fn copy_keeps_merges_as_excel_does() {
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let open = |merges: &[&str]| {
        let mut data = Sheet::new("Data");
        put(&mut data, "B2", text("title"), None, None);
        put(&mut data, "E2", number(5.0), None, None);
        put(&mut data, "H8", text("old"), None, None);
        data.merges.extend(merges.iter().map(|merge| range(merge)));
        let mut model = WorkbookModel::default();
        model.sheets.push(data);
        Workbook::from_model(model).unwrap()
    };
    for (name, merges, source, destination, after) in [
        (
            "whole block",
            &["B2:C3"][..],
            "B2:C3",
            "G7:H8",
            &["B2:C3", "G7:H8"][..],
        ),
        (
            "block with its neighbours",
            &["B2:C3"],
            "A1:E4",
            "G7:K10",
            &["B2:C3", "H8:I9"],
        ),
        (
            "over other merges",
            &["B2:C3", "G7:G8", "H7:H8"],
            "B2:C3",
            "G7:H8",
            &["B2:C3", "G7:H8"],
        ),
        (
            "plain cells over a merge",
            &["G7:H8"],
            "D2:E3",
            "G7:H8",
            &[],
        ),
        (
            "several targets",
            &["B2:C3"],
            "B2:C3",
            "G7:J10",
            &["B2:C3", "G7:H8", "I7:J8", "G9:H10", "I9:J10"],
        ),
    ] {
        let mut book = open(merges);
        let before = book.model().clone();
        applied(&mut book, json!([copy(source, destination)]));
        let sorted = |book: &Workbook| {
            let mut merges = book.sheet(SheetId(0)).unwrap().merges.clone();
            merges.sort_by_key(|merge| (merge.start.row, merge.start.col));
            merges
        };
        let expected = after.iter().map(|merge| range(merge)).collect::<Vec<_>>();
        assert_eq!(sorted(&book), expected, "{name}");
        let saved = Workbook::open(&book.save().unwrap()).unwrap();
        assert_eq!(sorted(&saved), expected, "{name}, saved");
        book.undo(CalculationOptions::default()).unwrap();
        assert_eq!(book.model(), &before, "{name}, undone");
    }
    let mut book = open(&["B2:C3"]);
    let before = book.model().clone();
    applied(&mut book, json!([copy("B2:B3", "G7:G8")]));
    assert_eq!(input(&book, 0, "G7"), "title");
    assert_eq!(book.sheet(SheetId(0)).unwrap().merges, [range("B2:C3")]);
    book.undo(CalculationOptions::default()).unwrap();
    assert_eq!(book.model(), &before);
    assert_copy_refusal(
        &mut book,
        copy("D7:E8", "C3:D4"),
        EditFailureCode::InvalidStep,
    );
}

#[test]
fn copy_accepts_the_plain_cell_limit_and_checks_the_destination() {
    let mut data = Sheet::new("Data");
    let mut captured = Vec::new();
    for row in 0..100_000 {
        let value = format!("copied {row:06}");
        data.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: text(&value),
                ..Default::default()
            },
        );
        captured.push(vec![value]);
    }
    let mut book = Workbook::from_model(WorkbookModel {
        sheets: vec![data],
        ..Default::default()
    })
    .unwrap();
    let mut step = copy("A1:A100000", "J1:J100000");
    step["expect"] = json!({"sourceInputs": captured});
    let batch = steps(&book, json!([step]));
    let result = book.apply_edits(&batch).unwrap().unwrap();
    assert!(result.applied);
    assert!(result.receipts[0].changed);
    assert!(result.receipts[0].changed_cells.is_empty());
    let sheet = book.sheet(SheetId(0)).unwrap();
    for row in 0..100_000 {
        assert_eq!(
            sheet.cell(CellRef::new(row, 9)),
            sheet.cell(CellRef::new(row, 0))
        );
    }
}

#[test]
fn copy_checks_destination_and_source_claims() {
    let mut book = standalone();
    for earlier in [
        inputs("sheet:0", "C1", json!([["new"]])),
        json!({"op": "patchStyle", "target": target("sheet:0", "C1"), "patch": {"bold": true}}),
        json!({"op": "mergeCells", "target": target("sheet:0", "C1:D1")}),
    ] {
        let mut step = copy("C1:D1", "J1:K1");
        step["target"] = target("sheet:1", "J1:K1");
        let batch = steps(&book, json!([earlier, step]));
        assert_layout_refusal(&mut book, &batch, EditFailureCode::OverlappingSteps);
        let failure = book.validate_edits(&batch).unwrap().unwrap_err().failure;
        assert_eq!(failure.conflicting_step_index, Some(0));
        assert_eq!(
            serde_json::to_value(failure.target).unwrap(),
            target("sheet:0", "C1:D1")
        );
    }
    let mut guarded = copy("A1", "C1");
    guarded["expect"] = json!({"cells": [[{"displayText": "changed"}]]});
    assert_copy_refusal(&mut book, guarded, EditFailureCode::ContentMismatch);
    for edit in [
        inputs("sheet:0", "J1", json!([["other"]])),
        json!({"op": "patchStyle", "target": target("sheet:0", "J1"), "patch": {"bold": true}}),
        json!({"op": "mergeCells", "target": target("sheet:0", "J1:K1")}),
    ] {
        let batch = steps(&book, json!([copy("A1", "J1"), edit]));
        assert_layout_refusal(&mut book, &batch, EditFailureCode::OverlappingSteps);
    }
    let mut batch = steps(&book, json!([copy("A1", "J1")]));
    batch.history = betteroffice_xlsx::EditHistory::None;
    assert_layout_refusal(&mut book, &batch, EditFailureCode::InvalidStep);
}

#[test]
fn copy_refusals_leave_the_workbook_unchanged() {
    use EditFailureCode::{InvalidStep, LimitExceeded, LockedTarget};
    let mut wrong_shape = copy("A1:B1", "J1:K1");
    wrong_shape["expect"] = json!({"sourceInputs": [["one"]]});
    let mut empty_guard = copy("A1", "J1");
    empty_guard["expect"] = json!({});
    let mut elsewhere = inputs("sheet:0", "J1", json!([["1"]]));
    elsewhere["expect"] = json!({"sourceInputs": [["one"]]});
    let mut moving = json!({
        "op": "moveRange", "source": target("sheet:0", "A1"), "target": target("sheet:0", "J1")
    });
    moving["expect"] = json!({"sourceInputs": [["10"]]});
    let mut locked = copy("A1", "A1");
    locked["target"] = target("sheet:2", "A1");
    let mut book = standalone();
    for (step, code) in [
        (copy("A1:B1", "J1:L1"), InvalidStep),
        (copy("A1:A2", "J1:J3"), InvalidStep),
        (wrong_shape, InvalidStep),
        (empty_guard, InvalidStep),
        (elsewhere, InvalidStep),
        (moving, InvalidStep),
        (locked, LockedTarget),
        (copy("A1", "G1:H1"), InvalidStep),
        (copy("A1", "E4"), LockedTarget),
        (copy("E3", "J1"), LockedTarget),
        (copy("E4", "J1"), LockedTarget),
        (copy("A1", "J1:J100001"), LimitExceeded),
    ] {
        assert_copy_refusal(&mut book, step, code);
    }
    let mut form = Workbook::open(&protected_fixture(r#"sheet="1""#)).unwrap();
    assert_copy_refusal(&mut form, copy("C13", "J13"), LockedTarget);
    let mut form = Workbook::open(&protected_fixture(r#"sheet="1" formatCells="0""#)).unwrap();
    assert_copy_refusal(&mut form, copy("B15:I15", "A20:H20"), LockedTarget);
}

#[test]
fn copy_compares_only_copied_facets_and_keeps_target_protection() {
    for (protection, source, expected) in [
        (r#"sheet="1""#, "B13", "Name"),
        (r#"sheet="1" formatCells="0""#, "C13", "1.50"),
    ] {
        let mut form = Workbook::open(&protected_fixture(protection)).unwrap();
        applied(&mut form, json!([copy(source, "J13")]));
        assert_eq!(display(&form, "sheet:0", "J13"), expected);
        applied(
            &mut form,
            json!([inputs("sheet:0", "J13", json!([["still unlocked"]]))]),
        );
        assert_eq!(input(&form, 0, "J13"), "still unlocked");
    }
    let mut data = Sheet::new("Data");
    put(&mut data, "A1", number(1.0), None, Some(0));
    put(&mut data, "B1", number(1.0), None, None);
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Xf::default());
    model.sheets.push(data);
    let mut book = Workbook::from_model(model).unwrap();
    let result = applied(&mut book, json!([copy("A1", "B1")]));
    assert!(!result.applied);
    assert!(!result.receipts[0].changed);
    assert!(result.receipts[0].changed_cells.is_empty());
}

#[test]
fn merge_steps_refuse_partial_merges_and_tables() {
    let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.merges.push(range("F1:G1"));
    model.sheets.push(sheet);
    model.tables.push(Table {
        name: "Inventory".to_owned(),
        sheet: SheetId(0),
        range: range("J1:K3"),
        header_rows: 1,
        totals_rows: 0,
        columns: vec!["Item".to_owned(), "Count".to_owned()],
        style: Vec::new(),
        filtered: false,
        created: None,
    });
    let mut workbook = Workbook::from_model(model).unwrap();
    for step in [copy("K2", "A2"), copy("A2", "K2")] {
        assert_copy_refusal(&mut workbook, step, EditFailureCode::Unsupported);
    }
    for (a1, across) in [("G1:H1", false), ("G1:H2", true), ("K2:L2", false)] {
        let batch = steps(
            &workbook,
            json!([
                { "op": "mergeCells", "target": target("sheet:0", a1), "across": across },
            ]),
        );
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::InvalidStep);
    }
    assert!(
        applied(
            &mut workbook,
            json!([
                { "op": "mergeCells", "target": target("sheet:0", "F1:H1") },
            ])
        )
        .applied
    );
}

#[test]
fn track_visibility_and_dimensions_claim_the_same_tracks() {
    let mut workbook = standalone();
    for (visibility, dimension) in [
        (
            json!({ "op": "setColumnsHidden", "target": target("sheet:0", "B2:C2"), "hidden": true }),
            json!({ "op": "setColumnWidth", "target": target("sheet:0", "C4"), "width": 20 }),
        ),
        (
            json!({ "op": "setRowsHidden", "target": target("sheet:0", "B2:B3"), "hidden": true }),
            json!({ "op": "setRowHeight", "target": target("sheet:0", "E3"), "height": 20 }),
        ),
    ] {
        let batch = steps(&workbook, json!([visibility, dimension]));
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::OverlappingSteps);
    }
}

#[test]
fn content_writes_conflict_with_merge_and_unmerge_in_both_orders() {
    let mut workbook = standalone();
    for (op, range, cell) in [
        ("mergeCells", "A1:B1", "B1"),
        ("unmergeCells", "F1:G1", "F1"),
    ] {
        let layout = json!({ "op": op, "target": target("sheet:0", range) });
        let content = inputs("sheet:0", cell, json!([["changed"]]));
        for batch in [json!([content, layout]), json!([layout, content])] {
            let batch = steps(&workbook, batch);
            assert_layout_refusal(&mut workbook, &batch, EditFailureCode::OverlappingSteps);
        }
    }
}

#[test]
fn filter_changes_recalculate_the_filter_database_name() {
    let range = CellRange::parse_a1("A1:B3").unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.auto_filter = Some(AutoFilter {
        range,
        raw_xml: None,
        source_count: 1,
        filter_columns: Vec::new(),
        has_sort_state: false,
    });
    put(
        &mut sheet,
        "D1",
        number(3.0),
        Some("ROWS(_xlnm._FilterDatabase)"),
        None,
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    model.defined_names.push(DefinedName {
        name: "_xlnm._FilterDatabase".to_owned(),
        formula: "Data!$A$1:$B$3".to_owned(),
        local_sheet: Some(SheetId(0)),
        hidden: true,
    });
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook.recalculate_all(CalculationOptions::default());
    assert_eq!(value(&workbook, 0, "D1"), number(3.0));
    applied(
        &mut workbook,
        json!([
            { "op": "setAutoFilter", "target": target("sheet:0", "A1:B7"), "enabled": true },
        ]),
    );
    assert_eq!(value(&workbook, 0, "D1"), number(7.0));
}

#[test]
fn layout_step_refusals_match_validation_and_leave_history_untouched() {
    let mut workbook = standalone();
    for mut step in layout_steps("sheet:0").as_array().unwrap().iter().cloned() {
        let mut stale = steps(&workbook, json!([step]));
        stale.expect_version = "stale".into();
        assert_layout_refusal(&mut workbook, &stale, EditFailureCode::StaleVersion);
        let overlap = steps(&workbook, json!([step, step]));
        assert_layout_refusal(&mut workbook, &overlap, EditFailureCode::OverlappingSteps);
        step["expect"] = json!({ "cells": [[{}]] });
        let guarded = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &guarded, EditFailureCode::InvalidStep);
        step.as_object_mut().unwrap().remove("expect");
        step["target"]["sheetId"] = json!("missing");
        let missing = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &missing, EditFailureCode::MissingTarget);
    }

    let area = target("sheet:0", "B2:C3");
    for step in [
        json!({ "op": "setColumnWidth", "target": area, "width": -1 }),
        json!({ "op": "setColumnWidth", "target": area, "width": 256 }),
        json!({ "op": "setRowHeight", "target": area, "height": -1 }),
        json!({ "op": "setRowHeight", "target": area, "height": 410 }),
        json!({ "op": "setFreezePanes", "target": area, "rows": 1048576, "columns": 0 }),
        json!({ "op": "setFreezePanes", "target": area, "rows": 0, "columns": 0.5 }),
        json!({ "op": "setFreezePanes", "target": area, "rows": 0, "columns": 16384 }),
        json!({ "op": "mergeCells", "target": target("sheet:0", "D2") }),
        json!({ "op": "unmergeCells", "target": target("sheet:0", "G1:H2") }),
    ] {
        let batch = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::InvalidStep);
    }
    let mut width = steps(
        &workbook,
        json!([
            { "op": "setColumnWidth", "target": area, "width": null },
        ]),
    );
    if let EditOperation::SetColumnWidth { width, .. } = &mut width.steps[0].operation {
        *width = Some(f64::NAN);
    }
    assert_layout_refusal(&mut workbook, &width, EditFailureCode::InvalidStep);

    for step in [
        json!({ "op": "setRowsHidden", "target": target("sheet:0", "A1:A100001"), "hidden": true }),
        json!({ "op": "mergeCells", "target": target("sheet:0", "A1:B4097"), "across": true }),
    ] {
        let batch = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::LimitExceeded);
    }
    let conflict = steps(
        &workbook,
        json!([
            { "op": "setColumnWidth", "target": target("sheet:0", "B1:C1"), "width": 10 },
            { "op": "setColumnWidth", "target": target("sheet:0", "C4"), "width": 30 },
        ]),
    );
    assert_layout_refusal(&mut workbook, &conflict, EditFailureCode::OverlappingSteps);
    let locked = layout_steps("sheet:2");
    for &index in &[0, 1, 2, 3, 5, 6] {
        let batch = steps(&workbook, json!([locked[index]]));
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::LockedTarget);
    }
    let permitted = layout_steps("sheet:0");
    for (attribute, allow) in [("formatColumns", [0, 2]), ("formatRows", [1, 3])] {
        let mut protected =
            Workbook::open(&protected_fixture(&format!(r#"sheet="1" {attribute}="0""#))).unwrap();
        for index in 0..4 {
            let batch = steps(&protected, json!([permitted[index]]));
            if allow.contains(&index) {
                assert!(protected.apply_edits(&batch).unwrap().unwrap().applied);
            } else {
                assert_layout_refusal(&mut protected, &batch, EditFailureCode::LockedTarget);
            }
        }
    }
}

#[test]
fn layout_steps_refuse_conflicting_source_filters() {
    let mut parts = ooxml_opc::unzip_parts(&fixture()).unwrap();
    let sheet = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    sheet.1 = String::from_utf8(std::mem::take(&mut sheet.1))
        .unwrap()
        .replace(
            "</worksheet>",
            r#"<autoFilter ref="A1:B5"/><autoFilter ref="A1:C5"/></worksheet>"#,
        )
        .into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&bytes).unwrap();
    let filter = steps(
        &workbook,
        json!([
            { "op": "setAutoFilter", "target": target("sheet:0", "A1"), "enabled": false },
        ]),
    );
    assert_layout_refusal(&mut workbook, &filter, EditFailureCode::InvalidStep);
}

fn conditional_format(sheet: &str, a1: &str) -> Value {
    json!({
        "op": "addConditionalFormat",
        "target": target(sheet, a1),
        "rule": { "type": "cellIs", "operator": "greaterThan", "formulas": ["4"], "format": { "bold": true } },
    })
}

fn preview_and_apply(workbook: &mut Workbook, step: Value, sheet_id: &str) -> EditApplication {
    let batch = steps(workbook, json!([step]));
    let encoded = serde_json::to_value(&batch).unwrap();
    assert_eq!(
        serde_json::from_value::<EditRequest>(encoded).unwrap(),
        batch
    );
    let model = workbook.model().clone();
    let validation = workbook.validate_edits(&batch).unwrap().unwrap();
    assert_eq!(workbook.model(), &model);
    assert_eq!(workbook.version(), batch.expect_version);
    let preview = &validation.previews[0];
    let operation = &batch.steps[0].operation;
    assert_eq!(operation.target().sheet_id, sheet_id);
    assert_eq!(&preview.target, operation.target());
    let result = workbook.apply_edits(&batch).unwrap().unwrap();
    let receipt = &result.receipts[0];
    assert_eq!(result.applied, validation.would_apply);
    assert_eq!(receipt.changed, preview.would_change);
    assert_eq!(receipt.target, preview.target);
    assert_eq!(receipt.step_index, preview.step_index);
    assert_eq!(preview.changed_cell_count, 0);
    assert!(receipt.changed_cells.is_empty());
    result
}

#[test]
fn conditional_format_steps_share_previews_receipts_undo_redo_and_save() {
    for mut workbook in [standalone(), collaborative(332)] {
        let catalog = workbook
            .read_cells(&ReadRequest::default())
            .unwrap()
            .unwrap();
        let key = &catalog.sheets[1].sheet_id;
        let added = preview_and_apply(&mut workbook, conditional_format(key, "A1:B2"), key);
        assert!(added.applied);
        assert_eq!(added.changed_sheets, [key.as_str()]);
        let rules = workbook.conditional_formats(SheetId(1)).unwrap();
        assert_eq!(rules.len(), 1);
        assert_eq!(rules[0].range, "A1:B2");
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        let saved = reopened.conditional_formats(SheetId(1)).unwrap();
        assert_eq!(saved[0].range, rules[0].range);
        assert_eq!(saved[0].format, rules[0].format);
        workbook.undo(CalculationOptions::default()).unwrap();
        assert!(workbook.conditional_formats(SheetId(1)).unwrap().is_empty());
        workbook.redo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.conditional_formats(SheetId(1)).unwrap(), rules);

        let removed = preview_and_apply(
            &mut workbook,
            json!({ "op": "removeConditionalFormat", "sheetId": key, "ruleId": rules[0].id }),
            key,
        );
        assert!(removed.applied);
        assert_eq!(removed.changed_sheets, [key.as_str()]);
        assert!(workbook.conditional_formats(SheetId(1)).unwrap().is_empty());
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.conditional_formats(SheetId(1)).unwrap(), rules);
        workbook.redo(CalculationOptions::default()).unwrap();
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert!(reopened.conditional_formats(SheetId(1)).unwrap().is_empty());
    }
}

#[test]
fn defined_name_steps_share_previews_receipts_undo_redo_and_save() {
    for mut workbook in [standalone(), collaborative(333)] {
        let catalog = workbook
            .read_cells(&ReadRequest::default())
            .unwrap()
            .unwrap()
            .sheets;
        let key = &catalog[1].sheet_id;
        let locked = &catalog[2].sheet_id;
        let set = |refers_to, scope| {
            json!({
                "op": "setDefinedName", "name": "BatchRate", "refersTo": refers_to,
                "scope": scope, "hidden": true,
            })
        };
        assert!(preview_and_apply(&mut workbook, set("7", None::<&str>), "").applied);
        let formula = applied(
            &mut workbook,
            json!([
                { "op": "setFormulas", "target": target(key, "B1"), "formulas": [["BatchRate*2"]] }
            ]),
        );
        assert_eq!(formula.changed_sheets, [key.as_str()]);
        let updated = preview_and_apply(&mut workbook, set("9", None::<&str>), "");
        assert_eq!(updated.changed_sheets, [key.as_str()]);
        assert_eq!(value(&workbook, 1, "B1"), number(18.0));
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(value(&workbook, 1, "B1"), number(14.0));
        workbook.redo(CalculationOptions::default()).unwrap();
        assert_eq!(value(&workbook, 1, "B1"), number(18.0));

        assert!(preview_and_apply(&mut workbook, set("20", Some(locked.as_str())), locked).applied);
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(reopened.model().defined_names.len(), 2);
        assert!(
            reopened
                .model()
                .defined_names
                .iter()
                .all(|name| name.hidden)
        );
        let delete = json!({ "op": "deleteDefinedName", "name": "BatchRate", "scope": locked });
        assert!(preview_and_apply(&mut workbook, delete.clone(), locked).applied);
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.model().defined_names.len(), 2);
        workbook.redo(CalculationOptions::default()).unwrap();
        assert_eq!(workbook.model().defined_names.len(), 1);
        let absent = preview_and_apply(&mut workbook, delete, locked);
        assert!(!absent.applied);
        assert!(absent.changed_sheets.is_empty());
        let deleted = preview_and_apply(
            &mut workbook,
            json!({ "op": "deleteDefinedName", "name": "BatchRate" }),
            "",
        );
        assert!(deleted.applied);
        assert_eq!(deleted.changed_sheets, [key.as_str()]);
        assert!(matches!(value(&workbook, 1, "B1"), CellValue::Error { .. }));
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert!(reopened.model().defined_names.is_empty());
    }
}

#[test]
fn defined_name_steps_leave_unchanged_legacy_names_valid_and_allow_deletion() {
    let mut model = standalone().model().clone();
    model.tables.push(Table {
        name: "Inventory".to_owned(),
        sheet: SheetId(0),
        range: CellRange::parse_a1("J1:K3").unwrap(),
        header_rows: 1,
        totals_rows: 0,
        columns: vec!["Item".to_owned(), "Count".to_owned()],
        style: Vec::new(),
        filtered: false,
        created: None,
    });
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let (_, workbook_xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/workbook.xml")
        .unwrap();
    *workbook_xml = String::from_utf8(std::mem::take(workbook_xml))
        .unwrap()
        .replace(
            "</workbook>",
            concat!(
                "<definedNames>",
                r#"<definedName name="A1">7</definedName>"#,
                r#"<definedName name="Inventory">7</definedName>"#,
                r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName>"#,
                "</definedNames></workbook>",
            ),
        )
        .into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    for mut workbook in [
        Workbook::open(&bytes).unwrap(),
        Workbook::open_collaborative(&bytes, 334).unwrap(),
    ] {
        let sheet_id = workbook
            .read_cells(&ReadRequest::default())
            .unwrap()
            .unwrap()
            .sheets[0]
            .sheet_id
            .clone();
        for name in ["A1", "Inventory"] {
            let unchanged = preview_and_apply(
                &mut workbook,
                json!({ "op": "setDefinedName", "name": name, "refersTo": "7" }),
                "",
            );
            assert!(!unchanged.applied);
            assert!(!unchanged.receipts[0].changed);
        }
        for (name, scope, target) in [
            ("A1", None, ""),
            ("Inventory", None, ""),
            (
                "_xlnm.Print_Area",
                Some(sheet_id.as_str()),
                sheet_id.as_str(),
            ),
        ] {
            let step = json!({ "op": "deleteDefinedName", "name": name, "scope": scope });
            assert!(preview_and_apply(&mut workbook, step.clone(), target).applied);
            let absent = preview_and_apply(&mut workbook, step, target);
            assert!(!absent.applied);
            assert!(!absent.receipts[0].changed);
        }
        let absent_builtin = preview_and_apply(
            &mut workbook,
            json!({ "op": "deleteDefinedName", "name": "_xlnm.Print_Area" }),
            "",
        );
        assert!(!absent_builtin.receipts[0].changed);
        assert!(workbook.model().defined_names.is_empty());
    }
}

#[test]
fn format_and_name_steps_refuse_consistently_in_batch_order() {
    let mut workbook = standalone();
    let add = conditional_format("sheet:0", "A1");
    let remove =
        json!({ "op": "removeConditionalFormat", "sheetId": "sheet:0", "ruleId": "unknown" });
    let set = json!({ "op": "setDefinedName", "name": "BatchRate", "refersTo": "7" });
    let delete = json!({ "op": "deleteDefinedName", "name": "BatchRate" });
    for step in [&add, &remove, &set, &delete] {
        let problem = request(
            &"stale".into(),
            json!({ "history": "none", "steps": [step] }),
        );
        assert_layout_refusal(&mut workbook, &problem, EditFailureCode::InvalidStep);
        let failure = workbook
            .validate_edits(&problem)
            .unwrap()
            .unwrap_err()
            .failure;
        assert_eq!(failure.step_index, Some(0));
        assert!(failure.message.contains("history"));
    }
    for step in [&set, &delete] {
        let problem = request(
            &"stale".into(),
            json!({ "history": "none", "steps": [add, step] }),
        );
        assert_layout_refusal(&mut workbook, &problem, EditFailureCode::InvalidStep);
        let failure = workbook
            .validate_edits(&problem)
            .unwrap()
            .unwrap_err()
            .failure;
        assert_eq!(failure.step_index, Some(1));
        assert!(failure.message.contains("only step"));
    }
    let mut bad_rule = add.clone();
    bad_rule["rule"]["formulas"] = json!([]);
    let stale = request(&"stale".into(), json!({ "steps": [bad_rule] }));
    assert_layout_refusal(&mut workbook, &stale, EditFailureCode::StaleVersion);
    let oversized = request(
        &"stale".into(),
        json!({ "history": "none", "steps": vec![set.clone(); 129] }),
    );
    assert_layout_refusal(&mut workbook, &oversized, EditFailureCode::InvalidStep);
    let failure = workbook
        .validate_edits(&oversized)
        .unwrap()
        .unwrap_err()
        .failure;
    assert_eq!(failure.step_index, Some(0));
    assert_eq!(
        failure.message,
        "a defined-name edit must be the only step in its request"
    );
    for (field, invalid) in [
        ("type", json!("dataBar")),
        ("operator", json!("missing")),
        ("formulas", json!(["1\u{1}"])),
        ("format", json!({ "fontColor": "red" })),
    ] {
        let mut step = add.clone();
        step["rule"][field] = invalid;
        let batch = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &batch, EditFailureCode::InvalidStep);
    }
    for (step, code) in [
        (bad_rule, EditFailureCode::InvalidStep),
        (
            conditional_format("sheet:0", "A0"),
            EditFailureCode::InvalidStep,
        ),
        (
            conditional_format("missing", "A1"),
            EditFailureCode::MissingTarget,
        ),
        (
            conditional_format("sheet:2", "A1"),
            EditFailureCode::LockedTarget,
        ),
        (remove.clone(), EditFailureCode::MissingTarget),
        (
            json!({ "op": "removeConditionalFormat", "sheetId": "sheet:0", "ruleId": "" }),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({ "op": "removeConditionalFormat", "sheetId": "sheet:2", "ruleId": "unknown" }),
            EditFailureCode::LockedTarget,
        ),
        (
            json!({ "op": "setDefinedName", "name": "A1", "refersTo": "7" }),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({ "op": "setDefinedName", "name": "BatchRate", "refersTo": "1+" }),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({ "op": "setDefinedName", "name": "_xlnm._FilterDatabase", "refersTo": "7", "scope": "sheet:0" }),
            EditFailureCode::Unsupported,
        ),
        (
            json!({ "op": "deleteDefinedName", "name": "_xlnm._FilterDatabase", "scope": "sheet:0" }),
            EditFailureCode::Unsupported,
        ),
        (
            json!({ "op": "deleteDefinedName", "name": "BatchRate", "scope": "missing" }),
            EditFailureCode::MissingTarget,
        ),
    ] {
        let batch = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &batch, code);
    }

    let batch = steps(&workbook, json!([add, conditional_format("sheet:0", "C4")]));
    assert_layout_refusal(&mut workbook, &batch, EditFailureCode::OverlappingSteps);
    let failure = workbook
        .validate_edits(&batch)
        .unwrap()
        .unwrap_err()
        .failure;
    assert_eq!(failure.step_index, Some(1));
    assert_eq!(failure.conflicting_step_index, Some(0));
    let result = applied(
        &mut workbook,
        json!([
            add,
            inputs("sheet:0", "A1", json!([["18"]])),
            { "op": "setColumnWidth", "target": target("sheet:0", "A1"), "width": 21 },
            conditional_format("sheet:1", "A1"),
        ]),
    );
    assert_eq!(result.changed_sheets, ["sheet:0", "sheet:1"]);
}

#[test]
fn format_and_name_steps_refuse_invalid_or_unpatchable_source_entries() {
    let mut parts = ooxml_opc::unzip_parts(&fixture()).unwrap();
    for (path, closing, fragment) in [
        (
            "xl/worksheets/sheet1.xml",
            "</worksheet>",
            r#"<conditionalFormatting sqref="B1"><cfRule type="dataBar" priority="4294967295"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/></dataBar></cfRule></conditionalFormatting>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            "</worksheet>",
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting></mc:Choice><mc:Fallback/></mc:AlternateContent>"#,
        ),
        (
            "xl/workbook.xml",
            "</workbook>",
            r#"<definedNames><definedName name="BatchRate">1</definedName><definedName name="BATCHRATE">2</definedName></definedNames>"#,
        ),
    ] {
        let (_, bytes) = parts.iter_mut().find(|(part, _)| part == path).unwrap();
        *bytes = String::from_utf8(std::mem::take(bytes))
            .unwrap()
            .replace(closing, &format!("{fragment}{closing}"))
            .into_bytes();
    }
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&bytes).unwrap();
    let non_editable = workbook.conditional_formats(SheetId(0)).unwrap()[0]
        .id
        .clone();
    for (step, code) in [
        (
            conditional_format("sheet:0", "A1"),
            EditFailureCode::InvalidStep,
        ),
        (
            conditional_format("sheet:1", "A1"),
            EditFailureCode::Unsupported,
        ),
        (
            json!({ "op": "removeConditionalFormat", "sheetId": "sheet:0", "ruleId": non_editable }),
            EditFailureCode::Unsupported,
        ),
        (
            json!({ "op": "setDefinedName", "name": "BatchRate", "refersTo": "3" }),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({ "op": "deleteDefinedName", "name": "BatchRate" }),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({ "op": "setDefinedName", "name": "OtherRate", "refersTo": "3" }),
            EditFailureCode::Unsupported,
        ),
    ] {
        let batch = steps(&workbook, json!([step]));
        assert_layout_refusal(&mut workbook, &batch, code);
    }
    assert_eq!(workbook.save().unwrap(), bytes);
}

#[test]
fn history_none_keeps_existing_undo_and_redo_entries() {
    for mut workbook in [standalone(), collaborative(10)] {
        workbook
            .edit_cell(SheetId(0), cell("H1"), "one", CalculationOptions::default())
            .unwrap();
        workbook
            .edit_cell(SheetId(0), cell("H2"), "two", CalculationOptions::default())
            .unwrap();
        workbook.undo(CalculationOptions::default()).unwrap();
        let history = workbook.history_state();
        let batch = request(
            &workbook.version(),
            json!({ "history": "none", "source": "agent", "steps": [inputs("sheet:1", "D4", json!([["quiet"]]))] }),
        );
        let result = workbook.apply_edits(&batch).unwrap().unwrap();
        assert!(result.applied);
        assert_eq!(serde_json::to_value(result.source).unwrap(), "agent");
        assert_eq!(workbook.history_state(), history);
        workbook.redo(CalculationOptions::default()).unwrap();
        assert_eq!(input(&workbook, 0, "H2"), "two");
        assert_eq!(input(&workbook, 1, "D4"), "quiet");
        workbook.undo(CalculationOptions::default()).unwrap();
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_eq!(input(&workbook, 0, "H1"), "");
        assert_eq!(input(&workbook, 1, "D4"), "quiet");
    }
}

#[test]
fn standalone_history_none_does_not_shield_a_cell_from_an_older_undo() {
    let mut workbook = standalone();
    workbook
        .edit_cell(
            SheetId(0),
            cell("H1"),
            "typed",
            CalculationOptions::default(),
        )
        .unwrap();
    let batch = request(
        &workbook.version(),
        json!({ "history": "none", "steps": [inputs("sheet:0", "H1", json!([["batch"]]))] }),
    );
    workbook.apply_edits(&batch).unwrap().unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(input(&workbook, 0, "H1"), "");
}

#[test]
fn a_no_op_batch_changes_nothing() {
    for mut workbook in [standalone(), collaborative(11)] {
        workbook
            .edit_cell(SheetId(0), cell("H1"), "x", CalculationOptions::default())
            .unwrap();
        workbook.undo(CalculationOptions::default()).unwrap();
        let (events, _subscription) = recorded_updates(&workbook);
        let version = workbook.version();
        let history = workbook.history_state();
        let result = applied(
            &mut workbook,
            json!([
                inputs("sheet:0", "A1", json!([["10"]])),
                { "op": "setFormulas", "target": target("sheet:0", "B1"), "formulas": [["SUM(A1:A2)"]] },
                { "op": "patchStyle", "target": target("sheet:0", "A2"), "patch": {} },
            ]),
        );
        assert!(!result.applied);
        assert_eq!(result.version, version);
        assert!(result.receipts.iter().all(|receipt| !receipt.changed));
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.history_state(), history);
        assert!(events.lock().unwrap().is_empty());
        let empty = applied(&mut workbook, json!([]));
        assert!(!empty.applied);
    }
}

#[test]
fn observers_get_one_update_for_the_recalculated_commit() {
    let mut local = collaborative(12);
    let mut peer = collaborative(13);
    let (events, _subscription) = recorded_updates(&local);
    let updates = Arc::new(Mutex::new(Vec::new()));
    let captured = Arc::clone(&updates);
    let _bytes = local
        .observe_update_v1(move |event| captured.lock().unwrap().push(event.update))
        .unwrap();
    applied(&mut local, two_sheet_batch());
    assert_eq!(*events.lock().unwrap(), [UpdateOrigin::Local]);
    let peer_version = peer.version();
    for update in updates.lock().unwrap().iter() {
        peer.apply_update_v1(update, CalculationOptions::default())
            .unwrap();
    }
    assert_ne!(peer.version(), peer_version);
    assert_eq!(input(&peer, 0, "C3"), "=A1+A2");
    assert_eq!(value(&peer, 1, "A1"), number(100.0));
    assert_eq!(peer.model(), local.model());
}

#[test]
fn validation_previews_the_pre_batch_targets_and_reserves_nothing() {
    let mut workbook = standalone();
    let batch = steps(
        &workbook,
        json!([
            inputs("sheet:0", "A1:A2", json!([["10"], ["6"]])),
            { "op": "patchStyle", "target": target("sheet:0", "A1"), "patch": { "bold": true } },
        ]),
    );
    let model = workbook.model().clone();
    let validation = workbook.validate_edits(&batch).unwrap().unwrap();
    assert!(validation.would_apply);
    assert_eq!(validation.base_version, workbook.version());
    assert_eq!(validation.previews[0].changed_cell_count, 1);
    assert!(validation.previews[1].would_change);
    assert_eq!(workbook.model(), &model);
    workbook
        .edit_cell(SheetId(0), cell("H1"), "x", CalculationOptions::default())
        .unwrap();
    let refusal = workbook.apply_edits(&batch).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
}

#[test]
fn remote_updates_and_history_invalidate_versions() {
    let mut local = collaborative(14);
    let mut peer = collaborative(15);
    let read = local.version();
    peer.edit_cell(
        SheetId(0),
        cell("H1"),
        "peer",
        CalculationOptions::default(),
    )
    .unwrap();
    let update = peer
        .encode_diff_v1(&local.encode_state_vector_v1())
        .unwrap();
    local
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_ne!(local.version(), read);

    let before_delete = local.version();
    peer.edit_cell(SheetId(0), cell("H1"), "", CalculationOptions::default())
        .unwrap();
    let deletion = peer
        .encode_diff_v1(&local.encode_state_vector_v1())
        .unwrap();
    local
        .apply_update_v1(&deletion, CalculationOptions::default())
        .unwrap();
    assert_eq!(input(&local, 0, "H1"), "");
    assert_ne!(local.version(), before_delete);

    let batch = steps(&local, json!([inputs("sheet:0", "H2", json!([["mine"]]))]));
    local.apply_edits(&batch).unwrap().unwrap();
    let applied = local.version();
    local.undo(CalculationOptions::default()).unwrap();
    assert_ne!(local.version(), applied);
    assert_eq!(input(&local, 0, "H2"), "");
}

#[test]
fn adopting_a_persisted_snapshot_rotates_the_version() {
    let bytes = fixture();
    let mut peer = Workbook::open_collaborative(&bytes, 21).unwrap();
    peer.edit_cell(
        SheetId(0),
        cell("H1"),
        "persisted",
        CalculationOptions::default(),
    )
    .unwrap();
    let mut fresh = Workbook::open_collaborative(&bytes, 22).unwrap();
    let before = fresh.version();
    fresh
        .apply_update_v1(
            &peer.encode_state_as_update_v1(),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(input(&fresh, 0, "H1"), "persisted");
    let (nonce, _) = before.as_str().split_once('-').unwrap();
    assert!(!fresh.version().as_str().starts_with(nonce));
}

#[test]
fn successive_standalone_batches_keep_the_authority_formats() {
    let colors = [
        "#ff0000", "#00ff00", "#0000ff", "#ffff00", "#00ffff", "#ff00ff", "#123456",
    ];
    let mut workbook = standalone();
    let styled = colors
        .iter()
        .enumerate()
        .map(|(row, color)| {
            json!({ "op": "patchStyle", "target": target("sheet:1", &format!("H{}", row + 1)), "patch": { "fillColor": color } })
        })
        .collect::<Vec<_>>();
    applied(&mut workbook, Value::Array(styled));
    let typed = (0..colors.len())
        .map(|row| {
            inputs(
                "sheet:1",
                &format!("H{}", row + 1),
                json!([[format!("v{row}")]]),
            )
        })
        .collect::<Vec<_>>();
    applied(&mut workbook, Value::Array(typed));
    let check = |workbook: &Workbook| {
        let mut replica = Workbook::open_collaborative(&fixture(), 41).unwrap();
        replica
            .apply_update_v1(
                &workbook.encode_state_as_update_v1(),
                CalculationOptions::default(),
            )
            .unwrap();
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        for (row, color) in colors.iter().enumerate() {
            let address = format!("H{}", row + 1);
            let range = CellRange::parse_a1(&address).unwrap();
            for copy in [workbook, &replica, &reopened] {
                assert_eq!(
                    copy.selection_formatting(SheetId(1), range)
                        .unwrap()
                        .fill_color
                        .as_deref(),
                    Some(*color),
                    "{address}"
                );
                assert_eq!(input(copy, 1, &address), input(workbook, 1, &address));
            }
        }
    };
    workbook
        .edit_cell(
            SheetId(1),
            cell("H1"),
            "typed",
            CalculationOptions::default(),
        )
        .unwrap();
    check(&workbook);
    workbook.undo(CalculationOptions::default()).unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    check(&workbook);
}

#[test]
fn versions_are_scoped_to_one_authority() {
    let bytes = fixture();
    let mut first = Workbook::open_collaborative(&bytes, 1).unwrap();
    let twin = Workbook::open_collaborative(&bytes, 1).unwrap();
    let wide = Workbook::open_collaborative(&bytes, 4_294_967_297).unwrap();
    assert_ne!(first.version(), twin.version());
    assert_ne!(first.version(), wide.version());
    assert_ne!(twin.version(), wide.version());
    for other in [&twin, &wide] {
        let foreign = steps(other, json!([inputs("sheet:0", "H1", json!([["x"]]))]));
        let refusal = first.apply_edits(&foreign).unwrap().unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    }
}

#[test]
fn formats_too_large_to_share_are_refused() {
    for mut workbook in [standalone(), collaborative(23)] {
        let version = workbook.version();
        let state = workbook.encode_state_as_update_v1();
        for step in [
            json!({ "op": "patchStyle", "target": target("sheet:1", "B2"), "patch": { "fontFamily": "F".repeat(70_000) } }),
            json!({ "op": "setNumberFormat", "target": target("sheet:1", "B2"), "format": { "type": "custom", "pattern": "0".repeat(70_000) } }),
        ] {
            let refusal = refused(&mut workbook, json!([step]));
            assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
            assert_eq!(refusal.failure.step_index, Some(0));
        }
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.encode_state_as_update_v1(), state);
    }
}

#[test]
fn changed_sheets_include_recalculated_dependents() {
    for mut workbook in [standalone(), collaborative(24)] {
        let result = applied(
            &mut workbook,
            json!([inputs("sheet:0", "A2", json!([["6"]]))]),
        );
        assert_eq!(result.changed_sheets, ["sheet:0", "sheet:1"]);
        assert!(
            result
                .calculation
                .changed
                .iter()
                .any(|cell| cell.sheet_id == "sheet:1" && cell.a1 == "A1")
        );
        assert_eq!(value(&workbook, 1, "A1"), number(32.0));
    }
}

#[test]
fn cycles_and_calculation_limits_reach_the_result() {
    let mut workbook = standalone();
    let result = applied(
        &mut workbook,
        json!([
            { "op": "setFormulas", "target": target("sheet:0", "H1:H2"), "formulas": [["H2"], ["H1"]] },
            inputs("sheet:1", "XFD1048576", json!([["1"]])),
            { "op": "setFormulas", "target": target("sheet:0", "H3"), "formulas": [["SUM(Totals!A1:XFD1048576)"]] },
        ]),
    );
    let a1s = |cells: &[CellTarget]| cells.iter().map(|cell| cell.a1.clone()).collect::<Vec<_>>();
    let cycles = a1s(&result.calculation.cycle_cells);
    assert!(cycles.contains(&"H1".to_owned()) && cycles.contains(&"H2".to_owned()));
    assert_eq!(a1s(&result.calculation.limited_cells), ["H3"]);
    assert!(!result.calculation.truncated);
    let read = workbook
        .read_cells(&ReadRequest::default())
        .unwrap()
        .unwrap();
    assert_eq!(a1s(&read.calculation.limited_cells), ["H3"]);
}

#[test]
fn calculation_diagnostics_are_capped() {
    let mut workbook = standalone();
    let formulas = vec![vec!["$A$1+1".to_owned()]; 10_001];
    applied(
        &mut workbook,
        json!([{ "op": "setFormulas", "target": target("sheet:1", "B1:B10001"), "formulas": formulas }]),
    );
    let result = applied(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["11"]]))]),
    );
    assert_eq!(result.calculation.changed.len(), 10_000);
    assert!(result.calculation.truncated);
    assert_eq!(value(&workbook, 1, "B10001"), number(33.0));
}

#[test]
fn positional_sheet_ids_follow_the_catalog_version() {
    let mut workbook = standalone();
    let read = workbook
        .read_cells(&ReadRequest::default())
        .unwrap()
        .unwrap();
    assert_eq!(read.sheets[0].name, "Data");
    workbook
        .apply_ops(
            vec![Op::AddSheet {
                index: 0,
                name: "Front".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let stale = request(
        &read.version,
        json!({ "steps": [inputs("sheet:0", "A1", json!([["1"]]))] }),
    );
    assert_eq!(
        workbook
            .apply_edits(&stale)
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::StaleVersion
    );
    let catalog = workbook
        .read_cells(&ReadRequest::default())
        .unwrap()
        .unwrap();
    assert_eq!(
        catalog
            .sheets
            .iter()
            .map(|sheet| (sheet.sheet_id.as_str(), sheet.name.as_str()))
            .collect::<Vec<_>>(),
        [
            ("sheet:0", "Front"),
            ("sheet:1", "Data"),
            ("sheet:2", "Totals"),
            ("sheet:3", "Locked")
        ]
    );
    applied(
        &mut workbook,
        json!([inputs("sheet:0", "A1", json!([["front"]]))]),
    );
    assert_eq!(input(&workbook, 0, "A1"), "front");
    assert_eq!(input(&workbook, 1, "A1"), "10");
}

#[test]
fn every_source_and_history_combination_applies() {
    for collaborative_mode in [false, true] {
        for source in ["host", "agent"] {
            for history in ["separate", "none"] {
                let mut workbook = if collaborative_mode {
                    collaborative(30)
                } else {
                    standalone()
                };
                let depth = workbook.history_state().undo_depth;
                let batch = request(
                    &workbook.version(),
                    json!({ "source": source, "history": history, "steps": [inputs("sheet:1", "D4", json!([["x"]]))] }),
                );
                let result = workbook.apply_edits(&batch).unwrap().unwrap();
                assert_eq!(serde_json::to_value(result.source).unwrap(), source);
                let recorded = history == "separate";
                assert_eq!(
                    workbook.history_state().undo_depth,
                    depth + usize::from(recorded)
                );
                workbook.undo(CalculationOptions::default()).unwrap();
                assert_eq!(input(&workbook, 1, "D4"), if recorded { "" } else { "x" });
            }
        }
    }
}

#[test]
fn json_entry_points_bound_requests_and_decode_strictly() {
    let mut workbook = standalone();
    let version = workbook.version();
    let huge = format!(
        r#"{{"expectVersion":"{version}","steps":[],"padding":"{}"}}"#,
        "x".repeat(MAX_REQUEST_BYTES)
    );
    for response in [
        workbook.apply_edits_json(&huge).unwrap(),
        workbook.validate_edits_json(&huge).unwrap(),
        workbook.read_cells_json(&huge).unwrap(),
        workbook.find_text_json(&huge).unwrap(),
    ] {
        let response: Value = serde_json::from_str(&response).unwrap();
        assert_eq!(response["ok"], false);
        assert_eq!(response["failure"]["code"], "limit-exceeded");
        assert_eq!(response["version"], version.as_str());
    }
    assert!(matches!(
        workbook.apply_edits_json("{"),
        Err(Error::InvalidRequest(_))
    ));
    let request = serde_json::to_string(&steps(
        &workbook,
        json!([inputs("sheet:0", "A1", json!([["12"]]))]),
    ))
    .unwrap();
    let applied: Value =
        serde_json::from_str(&workbook.apply_edits_json(&request).unwrap()).unwrap();
    assert_eq!(applied["ok"], true);
    assert_eq!(applied["version"], workbook.version().as_str());
}

#[test]
fn requests_serialize_to_the_wire_shape() {
    let wire = json!({
        "expectVersion": standalone().version(),
        "source": "agent",
        "history": "none",
        "calculation": { "nowSerial": 45000.5 },
        "steps": [
            {
                "op": "setCellInputs",
                "target": target("sheet:0", "A1"),
                "inputs": [["1"]],
                "expect": { "cells": [[{ "value": { "kind": "number", "value": 10.0 }, "formula": null, "displayText": "10" }]] }
            },
            {
                "op": "setFormulas",
                "target": { "sheetId": "sheet:0", "range": { "kind": "rowCol", "start": { "row": 0, "col": 1 }, "end": { "row": 0, "col": 1 } } },
                "formulas": [["A1*2"]]
            },
            { "op": "setNumberFormat", "target": target("sheet:0", "A2"), "format": { "type": "custom", "pattern": "0.0" } },
            { "op": "patchStyle", "target": target("sheet:0", "A3"), "patch": { "bold": true } },
        ],
    });
    let request: EditRequest = serde_json::from_value(wire.clone()).unwrap();
    let serialized = serde_json::to_value(&request).unwrap();
    assert_eq!(serialized, wire);
    assert_eq!(
        serde_json::from_value::<EditRequest>(serialized).unwrap(),
        request
    );
}

#[test]
fn oversized_batches_are_refused() {
    let mut workbook = standalone();
    let many = (0..129)
        .map(|row| inputs("sheet:1", &format!("A{}", row + 1), json!([["1"]])))
        .collect::<Vec<_>>();
    let refusal = refused(&mut workbook, Value::Array(many));
    assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
    let refusal = refused(
        &mut workbook,
        json!([{ "op": "patchStyle", "target": target("sheet:1", "A1:Z4000"), "patch": { "bold": true } }]),
    );
    assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
    assert_eq!(refusal.failure.step_index, Some(0));
}

#[test]
fn reads_and_searches_carry_their_version() {
    let workbook = standalone();
    let read = workbook
        .read_cells(
            &serde_json::from_value(json!({ "ranges": [target("sheet:0", "B1:D1")] })).unwrap(),
        )
        .unwrap()
        .unwrap();
    assert_eq!(read.version, workbook.version());
    let row = &read.ranges[0].cells[0];
    assert_eq!(row[0].formula.as_deref(), Some("SUM(A1:A2)"));
    assert_eq!(row[0].value, number(15.0));
    assert_eq!(row[1].value, text("hello"));
    assert_eq!(row[2].display_text, "1.50");
    assert_eq!(read.sheets.len(), 3);

    let find = |request: Value| {
        workbook
            .find_text(&serde_json::from_value::<FindRequest>(request).unwrap())
            .unwrap()
    };
    let found = find(json!({ "text": "ell" })).unwrap();
    assert_eq!(
        found
            .matches
            .iter()
            .map(|found| (found.cell.a1.as_str(), found.text.as_str()))
            .collect::<Vec<_>>(),
        [("C1", "hello"), ("C2", "shell")]
    );
    assert!(!found.truncated);
    assert!(
        find(json!({ "text": "Hello", "matchCase": true }))
            .unwrap()
            .matches
            .is_empty()
    );
    let limited = find(json!({ "text": "ell", "limit": 1 })).unwrap();
    assert_eq!(limited.matches.len(), 1);
    assert!(limited.truncated);
    assert!(
        find(json!({ "text": "ell", "sheetIds": ["sheet:1"] }))
            .unwrap()
            .matches
            .is_empty()
    );
    assert_eq!(
        find(json!({ "text": "ell", "sheetIds": ["nope"] }))
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::MissingTarget
    );
    assert_eq!(
        find(json!({ "text": "" })).unwrap_err().failure.code,
        EditFailureCode::InvalidStep
    );
}

#[test]
fn batches_round_trip_through_save_and_reopen() {
    let source = fixture();
    let mut workbook = Workbook::open(&source).unwrap();
    applied(
        &mut workbook,
        json!([
            inputs("sheet:0", "A1", json!([["40"]])),
            { "op": "setFormulas", "target": target("sheet:0", "C3"), "formulas": [["B1/5"]] },
            { "op": "patchStyle", "target": target("sheet:0", "C3"), "patch": { "bold": true } },
        ]),
    );
    let stale = workbook.version();
    let saved = workbook.save().unwrap();
    let reopened = Workbook::open_recalculated(&saved, CalculationOptions::default()).unwrap();
    assert_eq!(input(&reopened, 0, "C3"), "=B1/5");
    assert_eq!(value(&reopened, 0, "C3"), number(9.0));
    assert_eq!(value(&reopened, 1, "A1"), number(90.0));
    assert_eq!(
        reopened
            .selection_formatting(SheetId(0), CellRange::parse_a1("C3").unwrap())
            .unwrap()
            .bold,
        Some(true)
    );
    let parts = |bytes: &[u8]| -> BTreeMap<String, Vec<u8>> {
        ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
    };
    let (before, after) = (parts(&source), parts(&saved));
    for part in [
        "customXml/item1.xml",
        "xl/opaque/extension.bin",
        "xl/worksheets/sheet3.xml",
    ] {
        assert_eq!(before[part], after[part], "{part}");
    }
    assert!(String::from_utf8_lossy(&after["xl/worksheets/sheet1.xml"]).contains("mergeCell"));
    assert!(String::from_utf8_lossy(&after["xl/_rels/workbook.xml.rels"]).contains("rIdCustom"));
    let mut reopened = reopened;
    let refusal = reopened
        .apply_edits(&request(
            &stale,
            json!({ "steps": [inputs("sheet:0", "A1", json!([["1"]]))] }),
        ))
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
}

#[test]
fn requests_decode_strictly() {
    let decode = |value: Value| serde_json::from_value::<EditRequest>(value);
    let version = standalone().version();
    assert!(decode(json!({ "steps": [] })).is_err());
    assert!(decode(json!({ "expectVersion": version, "steps": [], "extra": 1 })).is_err());
    assert!(
        decode(json!({ "expectVersion": version, "steps": [{ "op": "insertRows" }] })).is_err()
    );
    assert!(
        decode(
            json!({ "expectVersion": version, "steps": [inputs("sheet:0", "A1", json!([[1]]))] })
        )
        .is_err()
    );
    assert!(decode(json!({ "expectVersion": version, "history": "later", "steps": [] })).is_err());
    let decoded = decode(json!({
        "expectVersion": version,
        "calculation": { "nowSerial": 45000 },
        "steps": [
            { "op": "setNumberFormat", "target": target("sheet:0", "A1"), "format": "percent" },
            { "op": "setNumberFormat", "target": target("sheet:0", "A2"), "format": { "type": "custom", "pattern": "0.0" } },
            { "op": "patchStyle", "target": target("sheet:0", "A3"), "patch": {}, "expect": { "cells": [[{ "formula": null }]] } },
        ],
    }))
    .unwrap();
    assert_eq!(decoded.calculation.now_serial, Some(45000.0));
    assert_eq!(
        decoded.steps[2].expect.as_ref().unwrap().cells[0][0].formula,
        Some(None)
    );
}
