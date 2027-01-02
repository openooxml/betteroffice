//! What a request may hold, read as this crate reads it and as serde derives it for the wire form:
//! the same is taken, the same is refused, and in the same words but for two.

use serde_json::{Value, json};

use super::*;
use crate::sorted_json::sorted_json;

#[derive(Deserialize)]
#[serde(
    tag = "op",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
enum CopiedTagged {
    SetCellInputs {
        target: RangeTarget,
        inputs: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
    SetFormulas {
        target: RangeTarget,
        formulas: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
}

struct Tagged(EditOperation);

impl<'de> Deserialize<'de> for Tagged {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> std::result::Result<Self, D::Error> {
        EditOperationTagged::deserialize(deserializer).map(Self)
    }
}

fn words(error: impl fmt::Display) -> String {
    error.to_string()
}

fn derived(mut value: Value) -> std::result::Result<EditStep, String> {
    let object = value
        .as_object_mut()
        .ok_or("an edit step must be an object")?;
    let expect = object.remove("expect").unwrap_or(Value::Null);
    let expect = serde_json::from_value(expect).map_err(words)?;
    let copies = matches!(
        object.get("op").and_then(Value::as_str),
        Some("setCellInputs" | "setFormulas")
    );
    let operation = if copies && object.contains_key("copyFrom") {
        match serde_json::from_value(value).map_err(words)? {
            CopiedTagged::SetCellInputs {
                target,
                inputs,
                copy_from,
            } => EditOperation::SetCopiedCellInputs {
                target,
                inputs,
                copy_from,
            },
            CopiedTagged::SetFormulas {
                target,
                formulas,
                copy_from,
            } => EditOperation::SetCopiedFormulas {
                target,
                formulas,
                copy_from,
            },
        }
    } else {
        serde_json::from_value::<Tagged>(value).map_err(words)?.0
    };
    Ok(EditStep { operation, expect })
}

fn read<T: DeserializeOwned>(value: Value) -> std::result::Result<T, String> {
    serde_json::from_value(value).map_err(words)
}

/// Every operation, with every field a request can give it.
fn samples() -> Vec<Value> {
    let b2 = json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2"}});
    let block = json!({"sheetId": "sheet:0", "range": {
        "kind": "rowCol", "start": {"row": 3, "col": 0}, "end": {"row": 4, "col": 1}
    }});
    let copy = json!({"sheetId": "sheet:0", "row": 0, "col": 0, "a1": "A1"});
    let guard = json!({"cells": [[{"value": {"kind": "empty"}, "formula": null}]]});
    let values = json!([
        [{"kind": "number", "value": 0.1}, {"kind": "text", "value": "x"}],
        [{"kind": "bool", "value": true}, {"kind": "error", "value": "#N/A"}],
    ]);
    let patch = json!({
        "bold": true, "italic": false, "fontSize": 11.5, "fontFamily": "Arial",
        "fillColor": "#ffcc00", "horizontalAlignment": "center",
        "border": {"preset": "all", "style": "solid", "color": "#000000"},
    });
    vec![
        json!({"op": "setCellInputs", "target": b2, "inputs": [["=A1"]], "expect": guard}),
        json!({"op": "setCellInputs", "target": b2, "inputs": [["=A1"]], "copyFrom": copy}),
        json!({"op": "setCellValues", "target": block, "values": values}),
        json!({"op": "setFormulas", "target": b2, "formulas": [["A1"]]}),
        json!({"op": "setFormulas", "target": b2, "formulas": [["A1"]], "copyFrom": copy}),
        json!({"op": "setNumberFormat", "target": b2, "format": "percent"}),
        json!({"op": "setNumberFormat", "target": b2, "format": {"type": "custom", "pattern": "0.0"}}),
        json!({"op": "patchStyle", "target": b2, "patch": patch}),
        json!({"op": "applyFormat", "target": b2, "source": block}),
        json!({"op": "fillRange", "source": b2, "target": block}),
        json!({"op": "moveRange", "source": b2, "target": block}),
        json!({"op": "copyRange", "source": b2, "target": block}),
        json!({"op": "copyRange", "source": b2, "target": block, "expect": {"sourceInputs": [["=A1"]]}}),
        json!({"op": "setColumnWidth", "target": b2, "width": 12.5}),
        json!({"op": "setRowHeight", "target": b2, "height": null}),
        json!({"op": "setColumnsHidden", "target": b2, "hidden": true}),
        json!({"op": "setRowsHidden", "target": b2, "hidden": false}),
        json!({"op": "setFreezePanes", "target": b2, "rows": 1, "columns": 2.0}),
        json!({"op": "mergeCells", "target": block, "across": true}),
        json!({"op": "unmergeCells", "target": block}),
        json!({"op": "setAutoFilter", "target": block, "enabled": true}),
        json!({"op": "addTable", "target": block, "name": "Sales", "headerRow": true,
            "totalsRow": false, "style": "TableStyleLight1"}),
        json!({"op": "addConditionalFormat", "target": block, "rule": {
            "type": "cellIs", "operator": "greaterThan", "formulas": ["1"],
            "format": {"bold": true, "fill": "#ffcc00"}
        }}),
        json!({"op": "removeConditionalFormat", "sheetId": "sheet:0", "ruleId": "r"}),
        json!({"op": "addDataValidation", "target": block, "rule": {
            "type": "whole", "operator": "between", "values": ["a"], "formula1": "1",
            "formula2": "9", "allowBlank": false, "inCellDropdown": true,
            "showInputMessage": true, "showErrorMessage": false, "errorStyle": "warning",
            "errorTitle": "T", "error": "E", "promptTitle": "P", "prompt": "Q"
        }}),
        json!({"op": "removeDataValidation", "target": block}),
        json!({"op": "setDefinedName", "name": "N", "refersTo": "Data!$A$1", "scope": "sheet:0",
            "hidden": true}),
        json!({"op": "deleteDefinedName", "name": "N", "scope": null}),
        json!({"op": "replaceText", "target": block, "query": "a", "replacement": "b",
            "entireCell": true, "lookIn": "formulas", "matchCase": true, "within": "workbook"}),
        json!({"op": "insertRows", "target": b2, "position": "before"}),
        json!({"op": "insertColumns", "target": b2, "position": "after"}),
        json!({"op": "deleteRows", "target": b2}),
        json!({"op": "deleteColumns", "target": b2}),
        json!({"op": "addSheet", "name": "New", "index": 1}),
        json!({"op": "removeSheet", "sheetId": "sheet:0"}),
        json!({"op": "moveSheet", "sheetId": "sheet:0", "index": 0}),
        json!({"op": "renameSheet", "sheetId": "sheet:0", "name": "New"}),
    ]
}

/// Every place in `value`, as JSON pointers.
fn places(value: &Value, at: &str, out: &mut Vec<String>) {
    out.push(at.to_owned());
    match value {
        Value::Object(fields) => {
            for (key, value) in fields {
                places(value, &format!("{at}/{key}"), out);
            }
        }
        Value::Array(items) => {
            for (index, value) in items.iter().enumerate() {
                places(value, &format!("{at}/{index}"), out);
            }
        }
        _ => {}
    }
}

fn damages() -> Vec<Option<Value>> {
    let other = json!({"kind": "a1", "a1": "C3"});
    let mut damages: Vec<Option<Value>> = [
        json!(null),
        json!(true),
        json!(""),
        json!("x"),
        json!("7"),
        json!(0),
        json!(7),
        json!(-1),
        json!(1.5),
        json!(1e300),
        json!(u64::MAX),
        json!(i64::MIN),
        json!([]),
        json!([1, "x"]),
        json!({}),
        other,
    ]
    .map(Some)
    .to_vec();
    damages.push(None);
    damages
}

/// `value` with the thing at `place` replaced, or without it and with a stranger beside it.
fn damaged(mut value: Value, place: &str, damage: &Option<Value>) -> Value {
    if let Some(damage) = damage {
        *value.pointer_mut(place).unwrap() = damage.clone();
        return value;
    }
    let (parent, key) = place.rsplit_once('/').unwrap_or(("", ""));
    match value.pointer_mut(parent) {
        Some(Value::Object(fields)) => {
            fields.remove(key);
        }
        Some(Value::Array(items)) => items.push(json!({"stranger": 1})),
        _ => {}
    }
    value
}

/// Checks `readings` on every sample, whole, damaged in one place, and at random in two.
fn compare(samples: &[Value], mut readings: impl FnMut(Value)) -> usize {
    let mut checked = 0;
    let damages = damages();
    let mut state = 0x9e37_79b9_7f4a_7c15u64;
    let mut random = |below: usize| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        (state >> 16) as usize % below
    };
    for sample in samples {
        readings(sample.clone());
        let mut at = Vec::new();
        places(sample, "", &mut at);
        for place in &at {
            for damage in &damages {
                readings(damaged(sample.clone(), place, damage));
                checked += 1;
            }
            if sample.pointer(place).is_some_and(Value::is_object) {
                let mut stranger = sample.clone();
                stranger.pointer_mut(place).unwrap()["stranger"] = json!(1);
                readings(stranger);
                checked += 1;
            }
        }
        for _ in 0..20_000 / samples.len() {
            let mut value = sample.clone();
            for _ in 0..2 {
                let mut at = Vec::new();
                places(&value, "", &mut at);
                let place = &at[random(at.len())];
                value = damaged(value, place, &damages[random(damages.len())]);
            }
            readings(value);
            checked += 1;
        }
    }
    checked
}

/// Demands that `got` takes and refuses what the derived reading does, in the same words but for a
/// number past the last name and several fields where one name should stand.
fn assert_same<T: PartialEq + std::fmt::Debug>(
    got: std::result::Result<T, String>,
    derived: std::result::Result<T, String>,
    value: &Value,
) -> bool {
    let apart = matches!(&derived, Err(words) if words.contains("expected variant index")
        || words == "invalid value: map, expected map with a single key");
    if apart {
        assert!(got.is_err(), "{value}");
    } else {
        assert_eq!(got, derived, "{value}");
    }
    got.is_ok()
}

#[test]
fn a_step_is_read_as_the_derived_reading_reads_it() {
    let samples = samples();
    let names = derived(json!({"op": "nope"})).unwrap_err();
    for name in names.split('`').skip(3).step_by(2) {
        assert!(samples.iter().any(|sample| sample["op"] == name), "{name}");
    }
    for sample in &samples {
        assert_eq!(read::<EditStep>(sample.clone()), derived(sample.clone()));
        read::<EditStep>(sample.clone()).unwrap();
    }
    let (mut taken, mut refused) = (0, 0);
    let checked = compare(&samples, |value| {
        if assert_same(
            read::<EditStep>(value.clone()),
            derived(value.clone()),
            &value,
        ) {
            taken += 1;
        } else {
            refused += 1;
        }
    });
    assert!(
        checked > 25_000 && taken > 1_000 && refused > 10_000,
        "{checked} {taken} {refused}"
    );
}

#[test]
fn a_number_format_and_a_request_are_read_by_way_of_their_text() {
    let formats = [
        json!({"type": "percent"}),
        json!({"type": "custom", "pattern": "0.0"}),
    ];
    compare(&formats, |value| {
        let got = read_value::<NumberFormatMutation>(value.clone());
        assert_same(got, read(value.clone()), &value);
    });
    let mut model = xlsx_model::Workbook::default();
    model.sheets.push(Sheet::new("Data"));
    let workbook = Workbook::from_model(model).unwrap();
    let request = json!({
        "expectVersion": workbook.version(),
        "source": "agent",
        "steps": [samples()[0].clone(), samples()[5].clone()],
    });
    read::<EditRequest>(request.clone()).unwrap();
    compare(&[request], |value| {
        let got = read_value::<EditRequest>(value.clone());
        assert_same(got, read(value.clone()), &value);
    });
}

/// serde takes the number of a kind for its name, and the fields of an operation as a list.
#[test]
fn numbers_and_lists_are_taken_where_the_derived_reading_takes_them() {
    let target = json!({"sheetId": "sheet:0", "range": {"kind": 0, "a1": "B2"}});
    for step in [
        json!({"op": "deleteRows", "target": target}),
        json!({"op": "deleteRows", "target": ["sheet:0", [0, "B2"]]}),
        json!({"op": "fillRange", "target": target, "source": {"sheetId": "sheet:0", "range": {
            "kind": 1, "start": [0, 0], "end": {"row": 0, "col": 1}
        }}}),
        json!({"op": "setCellValues", "target": target, "values": [[
            {"kind": 1, "value": 7}, [2, "x"], {"kind": 0}
        ]]}),
    ] {
        let taken = read::<EditStep>(step.clone()).unwrap();
        assert_eq!(taken, derived(step.clone()).unwrap(), "{step}");
    }
    let corners = json!([1, [0, 0], [0, 1]]);
    for listed in [
        json!(["deleteRows", {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2"}}]),
        json!(["deleteRows", ["sheet:0", [0, "B2"]]]),
        json!(["fillRange", ["sheet:0", corners], {"sheetId": "sheet:0", "range": corners}]),
        json!(["setCellValues", ["sheet:0", [0, "B2"]], [[[1, 7], {"kind": 2, "value": "x"}]]]),
        json!(["setFormulas", ["sheet:0", [0, "B2"]], [["A1", "B1"]]]),
    ] {
        assert_eq!(
            read::<EditOperation>(listed.clone()).unwrap(),
            read::<Tagged>(listed.clone()).unwrap().0,
            "{listed}"
        );
    }
    // a place that a 32-bit number would wrap to the first
    for past in [5, 1 << 32, u64::MAX] {
        let range = json!({"op": "deleteRows", "target": ["sheet:0", [past, "B2"]]});
        let value = json!({"op": "setCellValues", "target": target, "values": [[[past]]]});
        for step in [range, value] {
            let taken = assert_same(read::<EditStep>(step.clone()), derived(step.clone()), &step);
            assert!(!taken, "{step}");
        }
    }
    for refused in [
        json!(7),
        json!("deleteRows"),
        json!(null),
        json!([7]),
        json!({}),
    ] {
        let words = |error: String| error.replace("EditOperationTagged", "EditOperation");
        assert_eq!(
            read::<EditOperation>(refused.clone()).unwrap_err(),
            words(read::<Tagged>(refused.clone()).err().unwrap()),
            "{refused}"
        );
    }
}

/// An operation read straight from text: the same is taken, the same refused, with the place.
#[test]
fn text_is_read_as_the_derived_reading_reads_it() {
    fn both(text: &str) -> [std::result::Result<EditOperation, String>; 2] {
        let tagged = serde_json::from_str::<Tagged>(text).map(|tagged| tagged.0);
        [
            serde_json::from_str(text).map_err(words),
            tagged.map_err(words),
        ]
    }
    let target = r#""target":{"sheetId":"sheet:0","range":{"kind":"a1","a1":"\u00c4\"B2"}}"#;
    for taken in [
        format!(r#"{{"op":"deleteRows",{target}}}"#),
        format!(r#" {{ {target} , "op" : "delete\u0052ows" }} "#),
        r#"["deleteRows",["sheet:0",[0,"B2"]]]"#.to_owned(),
    ] {
        let [got, want] = both(&taken);
        assert_eq!(got.unwrap(), want.unwrap(), "{taken}");
    }
    for refused in [
        "7".to_owned(),
        "null".to_owned(),
        "{}".to_owned(),
        "[]".to_owned(),
        r#"["deleteRows"]"#.to_owned(),
        r#"{"op":7}"#.to_owned(),
        r#"{"op":"nope"}"#.to_owned(),
        r#"{"op":"deleteRows"}"#.to_owned(),
        r#"{"op":"addSheet","op":"addSheet"}"#.to_owned(),
        format!(r#"{{"op":"deleteRows",{target},{target}}}"#),
        format!(r#"{{"op":"deleteRows",{target},"more":1}}"#),
        format!(r#"{{"op":"deleteRows",{target}}} 1"#),
        format!(r#"{{"op":"deleteRows",{target}"#),
    ] {
        let [got, want] = both(&refused).map(|read| read.unwrap_err());
        let (got, place) = got.split_once(" at line 1 column ").unwrap();
        assert!(place.parse::<usize>().is_ok(), "{refused}");
        let want = want.replace("EditOperationTagged", "EditOperation");
        // the derived reading knows no place for what it finds in its buffer
        let want = want.split(" at line 1 column ").next();
        assert_eq!(Some(got), want, "{refused}");
    }
}

/// A request that says how to treat protected sheets is read as one that does not.
#[test]
fn a_request_with_protected_sheets_is_read_as_without() {
    let mut model = xlsx_model::Workbook::default();
    model.sheets.push(Sheet::new("Data"));
    let workbook = Workbook::from_model(model).unwrap();
    let version = workbook.version();
    for (step, told) in [
        (json!({"op": "nope"}), "unknown variant `nope`"),
        (json!({"op": "addSheet", "more": 1}), "unknown field `more`"),
        (json!({"op": "addSheet"}), r#""ok":true"#),
    ] {
        let mut request = json!({"expectVersion": version, "steps": [step]});
        let plain = workbook.validate_edits_json(&request.to_string());
        request["protectedSheets"] = json!("refuse");
        let guarded = workbook.validate_edits_json(&request.to_string());
        let [plain, guarded] = [plain, guarded].map(|answer| match answer {
            Ok(answer) => answer,
            Err(error) => error.to_string(),
        });
        assert!(guarded.contains(told), "{guarded}");
        let words = plain.split(" at line 1 column ").next().unwrap();
        assert!(guarded == plain || guarded == words, "{plain} {guarded}");
    }
}

/// An answer as a map of values writes it, keys in order.
fn written(answer: &impl Serialize) -> String {
    serde_json::to_value(answer).unwrap().to_string()
}

/// An answer sorted in its text is the one a map of values writes, to the last character.
#[test]
fn an_answer_is_the_one_a_map_of_values_writes() {
    let mut model = xlsx_model::Workbook::default();
    let mut sheet = Sheet::new("Data");
    for (row, value) in [0.1, 1.0 / 3.0, 1e300, -5e-324, 12.0]
        .into_iter()
        .enumerate()
    {
        sheet.set_cell(
            CellRef::new(row as u32, 0),
            xlsx_model::Cell {
                value: CellValue::Number { value },
                ..Default::default()
            },
        );
    }
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let export = workbook.export_structured(&Default::default()).unwrap();
    let export = export.unwrap_or_else(|_| panic!("an export"));
    assert_eq!(sorted_json(&export).unwrap(), written(&export));
    for step in samples() {
        let request = json!({"expectVersion": workbook.version(), "steps": [step]});
        let request: EditRequest = serde_json::from_value(request).unwrap();
        match workbook.validate_edits(&request).unwrap() {
            Ok(preview) => assert_eq!(sorted_json(&preview).unwrap(), written(&preview)),
            Err(refusal) => assert_eq!(sorted_json(&refusal).unwrap(), written(&refusal)),
        }
        if let Ok(receipt) = workbook.apply_edits(&request).unwrap() {
            assert_eq!(sorted_json(&receipt).unwrap(), written(&receipt));
            workbook.undo(CalculationOptions::default()).unwrap();
        }
    }
}
