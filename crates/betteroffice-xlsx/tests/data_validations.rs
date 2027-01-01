//! Data validation rules read, added, changed and removed on new and opened
//! workbooks, through undo, saving, snapshots, recovery and collaboration.

use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, DataValidationRule, DataValidationType,
    EditFailureCode, EditOutcome, Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{Any, Doc, Map, MapRef, ReadTxn, Transact, Update};

const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const SHEET: &str = "xl/worksheets/sheet1.xml";
const TAIL: &str = r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" xr:uid="{00000000-0002-0000-0000-000001000000}"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>D1:D5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;

fn package(validations: &str, tail: &str) -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let parts: Vec<(String, Vec<u8>)> = vec![
        (
            "[Content_Types].xml".into(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".into(),
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#).into_bytes(),
        ),
        (
            "xl/workbook.xml".into(),
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Lists" sheetId="2" r:id="rId2"/></sheets></workbook>"#).into_bytes(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#).into_bytes(),
        ),
        (
            SHEET.into(),
            format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><sheetData><row r="1"><c r="A1"><v>5</v></c><c r="F1"><v>2</v></c></row></sheetData>{validations}{tail}</worksheet>"#).into_bytes(),
        ),
        (
            "xl/worksheets/sheet2.xml".into(),
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#).into_bytes(),
        ),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

const WHOLE: &str = r#"<dataValidation type="whole" allowBlank="1" showErrorMessage="1" sqref="A1:A10" custom="kept"><formula1>1</formula1><formula2>9</formula2></dataValidation>"#;

fn source() -> Vec<u8> {
    package(
        &format!(r#"<dataValidations count="1">{WHOLE}</dataValidations>"#),
        TAIL,
    )
}

fn new_workbook() -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Lists"));
    Workbook::from_model(model).unwrap()
}

fn part(bytes: &[u8], name: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, bytes) = parts.iter().find(|(path, _)| path == name).unwrap();
    String::from_utf8(bytes.clone()).unwrap()
}

fn element(xml: &str) -> &str {
    let Some(start) = xml.find("<dataValidations") else {
        return "";
    };
    let end = xml.find("</dataValidations>").unwrap();
    &xml[start..end + "</dataValidations>".len()]
}

fn range(a1: &str) -> CellRange {
    CellRange::parse_a1(a1).unwrap()
}

fn list(values: &[&str]) -> DataValidationRule {
    DataValidationRule {
        values: values.iter().map(|value| value.to_string()).collect(),
        ..DataValidationRule::new(DataValidationType::List)
    }
}

fn add(a1: &str, values: &[&str]) -> Op {
    Op::AddDataValidation {
        sheet: SheetId(0),
        range: range(a1),
        rule: list(values),
    }
}

fn clear(a1: &str) -> Op {
    Op::RemoveDataValidation {
        sheet: SheetId(0),
        range: range(a1),
    }
}

fn step(a1: &str, rule: Value) -> Value {
    json!({
        "op": "addDataValidation",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } },
        "rule": rule,
    })
}

fn removal(a1: &str) -> Value {
    json!({
        "op": "removeDataValidation",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } },
    })
}

fn apply(workbook: &mut Workbook, steps: Value) -> EditOutcome {
    let request = json!({ "expectVersion": workbook.version(), "steps": steps });
    workbook
        .apply_edits(&serde_json::from_value(request).unwrap())
        .unwrap()
}

/// Each rule as its ranges, type and first bound or entries.
fn listed(workbook: &Workbook) -> Vec<(String, String)> {
    let rules = workbook.data_validations(SheetId(0), None).unwrap();
    rules
        .iter()
        .map(|info| {
            let what = info.rule.formula1.clone().unwrap_or_default();
            (
                info.ranges.join(" "),
                format!(
                    "{} {what}{}",
                    info.rule.kind.as_str(),
                    info.rule.values.join("|")
                ),
            )
        })
        .collect()
}

fn pairs(items: &[(&str, &str)]) -> Vec<(String, String)> {
    items
        .iter()
        .map(|(left, right)| (left.to_string(), right.to_string()))
        .collect()
}

#[test]
fn every_type_goes_into_a_new_workbook_and_comes_back() {
    let mut workbook = new_workbook();
    let rules = [
        (
            "A1:A9",
            json!({ "type": "list", "values": ["Yes", "No"], "inCellDropdown": false }),
        ),
        (
            "B1",
            json!({ "type": "list", "formula1": "=Lists!$A$1:$A$3" }),
        ),
        (
            "C1",
            json!({ "type": "whole", "operator": "between", "formula1": "1", "formula2": "9" }),
        ),
        (
            "D1",
            json!({ "type": "decimal", "operator": "notBetween", "formula1": "0.5", "formula2": "F1" }),
        ),
        (
            "E1",
            json!({ "type": "date", "operator": "greaterThan", "formula1": "DATE(2026,1,1)" }),
        ),
        (
            "F1",
            json!({ "type": "time", "operator": "lessThanOrEqual", "formula1": "TIME(17,0,0)" }),
        ),
        (
            "G1",
            json!({ "type": "textLength", "operator": "equal", "formula1": "4", "allowBlank": false }),
        ),
        (
            "H1",
            json!({ "type": "custom", "formula1": "=AND(H1>0,LEN(H1)<4)", "errorStyle": "warning", "errorTitle": "Check", "error": "Is <this> right?" }),
        ),
        (
            "I1",
            json!({ "type": "any", "promptTitle": "Note", "prompt": "First line\nsecond \"line\"" }),
        ),
    ];
    let steps = rules
        .iter()
        .map(|(a1, rule)| step(a1, rule.clone()))
        .collect::<Vec<_>>();
    let outcome = apply(&mut workbook, json!(steps));
    let Ok(success) = outcome else {
        panic!("{outcome:?}")
    };
    assert!(success.receipts.iter().all(|receipt| receipt.changed));
    let read = |workbook: &Workbook| {
        serde_json::from_str::<Value>(&workbook.data_validations_json(SheetId(0), None).unwrap())
            .unwrap()
    };
    let before = read(&workbook);
    assert_eq!(before.as_array().unwrap().len(), rules.len());
    for ((a1, asked), found) in rules.iter().zip(before.as_array().unwrap()) {
        assert_eq!(found["ranges"], json!([a1]));
        assert_eq!(found["extension"], json!(false));
        for (key, value) in asked.as_object().unwrap() {
            let value = match value.as_str() {
                Some(text) if key.starts_with("formula") => json!(text.trim_start_matches('=')),
                _ => value.clone(),
            };
            assert_eq!(found["rule"][key], value, "{a1} {key}");
        }
    }
    let saved = workbook.save().unwrap();
    let xml = part(&saved, SHEET);
    assert!(
        element(&xml).starts_with(r#"<dataValidations count="9">"#),
        "{xml}"
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(read(&reopened), before);
    assert_eq!(part(&reopened.save().unwrap(), SHEET), xml);

    assert!(workbook.undo(OPTIONS).unwrap().applied);
    assert_eq!(read(&workbook), json!([]));
    assert!(!part(&workbook.save().unwrap(), SHEET).contains("dataValidation"));
    assert!(workbook.redo(OPTIONS).unwrap().applied);
    assert_eq!(read(&workbook), before);
}

#[test]
fn a_new_rule_takes_its_cells_and_the_old_one_keeps_the_rest() {
    let bytes = source();
    let mut workbook = Workbook::open(&bytes).unwrap();
    assert_eq!(
        listed(&workbook),
        pairs(&[("A1:A10", "whole 1"), ("D1:D5", "list Lists!$A$1:$A$3")])
    );
    assert_eq!(workbook.save().unwrap(), bytes);

    assert!(
        apply(
            &mut workbook,
            json!([step(
                "A4:A6",
                json!({ "type": "list", "values": ["x", "y"] })
            )])
        )
        .is_ok()
    );
    let expected = pairs(&[
        ("A1:A3 A7:A10", "whole 1"),
        ("A4:A6", "list x|y"),
        ("D1:D5", "list Lists!$A$1:$A$3"),
    ]);
    assert_eq!(listed(&workbook), expected);
    let one = workbook
        .data_validations(SheetId(0), Some(range("A5")))
        .unwrap();
    assert_eq!(one.len(), 1);
    assert_eq!(one[0].ranges, ["A4:A6"]);

    let saved = workbook.save().unwrap();
    let xml = part(&saved, SHEET);
    let kept = WHOLE.replace("A1:A10", "A1:A3 A7:A10");
    assert!(
        element(&xml).starts_with(&format!(r#"<dataValidations count="2">{kept}"#)),
        "{xml}"
    );
    assert!(xml.ends_with(&format!("{TAIL}</worksheet>")), "{xml}");
    assert_eq!(listed(&Workbook::open(&saved).unwrap()), expected);

    assert!(workbook.undo(OPTIONS).unwrap().applied);
    assert_eq!(part(&workbook.save().unwrap(), SHEET), part(&bytes, SHEET));
    assert!(workbook.redo(OPTIONS).unwrap().applied);
    assert_eq!(part(&workbook.save().unwrap(), SHEET), xml);
}

#[test]
fn removing_works_on_part_of_a_rule_and_drops_an_emptied_element() {
    let mut workbook = Workbook::open(&source()).unwrap();
    assert!(apply(&mut workbook, json!([removal("A1:A9")])).is_ok());
    assert_eq!(
        listed(&workbook),
        pairs(&[("A10", "whole 1"), ("D1:D5", "list Lists!$A$1:$A$3")])
    );
    assert!(
        apply(
            &mut workbook,
            json!([removal("A1:A1048576"), removal("D3")])
        )
        .is_ok()
    );
    assert_eq!(
        listed(&workbook),
        pairs(&[("D1:D2 D4:D5", "list Lists!$A$1:$A$3")])
    );
    let saved = workbook.save().unwrap();
    let xml = part(&saved, SHEET);
    assert!(!xml.contains("<dataValidation"), "{xml}");
    assert!(xml.contains("<xm:sqref>D1:D2 D4:D5</xm:sqref>"), "{xml}");
    assert!(apply(&mut workbook, json!([removal("D1:D5")])).is_ok());
    assert!(!part(&workbook.save().unwrap(), SHEET).contains("extLst"));
}

#[test]
fn removing_where_no_rule_is_changes_nothing() {
    let mut workbook = Workbook::open(&source()).unwrap();
    let version = workbook.version();
    let Ok(success) = apply(&mut workbook, json!([removal("H1:H4")])) else {
        panic!("refused");
    };
    assert!(!success.applied && !success.receipts[0].changed);
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state().undo_depth, 0);
}

#[test]
fn a_bad_step_refuses_the_whole_batch() {
    let mut workbook = Workbook::open(&source()).unwrap();
    let model = workbook.model().clone();
    let good = step("C1", json!({ "type": "list", "values": ["ok"] }));
    for bad in [
        json!({ "type": "list", "values": ["a".repeat(256)] }),
        json!({ "type": "list", "values": ["one,two"] }),
        json!({ "type": "list", "formula1": "Missing!A1:A3" }),
        json!({ "type": "list", "formula1": "Yes,No" }),
        json!({ "type": "list" }),
        json!({ "type": "whole", "formula1": "1" }),
        json!({ "type": "whole", "operator": "between", "formula1": "1" }),
        json!({ "type": "whole", "operator": "between", "formula1": "9", "formula2": "1" }),
        json!({ "type": "custom", "formula1": "SUM(" }),
        json!({ "type": "date", "operator": "equal", "formula1": "2026-01-01" }),
        json!({ "type": "any", "promptTitle": "t".repeat(33) }),
        json!({ "type": "any", "error": "e".repeat(256) }),
    ] {
        let Err(refusal) = apply(&mut workbook, json!([good, step("A1", bad.clone())])) else {
            panic!("accepted {bad}");
        };
        assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep, "{bad}");
        assert_eq!(refusal.failure.step_index, Some(1), "{bad}");
        assert_eq!(workbook.model(), &model);
    }
    let overlapping = json!([good, step("C1:C2", json!({ "type": "any" }))]);
    assert!(!apply(&mut workbook, overlapping).is_ok());
    let untracked =
        json!({ "expectVersion": workbook.version(), "history": "none", "steps": [good] });
    assert!(
        !workbook
            .apply_edits(&serde_json::from_value(untracked).unwrap())
            .unwrap()
            .is_ok()
    );
    let internal = Op::SetDataValidations {
        sheet: SheetId(0),
        from: 0,
        edits: Vec::new(),
    };
    assert!(workbook.apply_ops(vec![internal], OPTIONS).is_err());
    assert_eq!(workbook.model(), &model);
}

#[test]
fn rules_follow_rows_and_a_renamed_sheet() {
    let mut workbook = Workbook::open(&source()).unwrap();
    let ranged = Op::AddDataValidation {
        sheet: SheetId(0),
        range: range("A4:A6"),
        rule: DataValidationRule {
            formula1: Some("Lists!$A$1:$A$3".into()),
            ..DataValidationRule::new(DataValidationType::List)
        },
    };
    workbook.apply_ops(vec![ranged], OPTIONS).unwrap();
    let before = listed(&workbook);
    workbook
        .apply_ops(
            vec![
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 4,
                    count: 2,
                },
                Op::RenameSheet {
                    sheet: SheetId(1),
                    name: "My lists".into(),
                },
            ],
            OPTIONS,
        )
        .unwrap();
    let after = pairs(&[
        ("A1:A3 A9:A12", "whole 1"),
        ("A4:A8", "list 'My lists'!$A$1:$A$3"),
        ("D1:D7", "list 'My lists'!$A$1:$A$3"),
    ]);
    assert_eq!(listed(&workbook), after);
    assert_eq!(
        listed(&Workbook::open(&workbook.save().unwrap()).unwrap()),
        after
    );
    assert!(workbook.undo(OPTIONS).unwrap().applied);
    assert_eq!(listed(&workbook), before);
}

fn custom(at: &str, formula: &str) -> (String, Op) {
    let rule = DataValidationRule {
        formula1: Some(formula.into()),
        ..DataValidationRule::new(DataValidationType::Custom)
    };
    let element = format!(
        r#"<dataValidations count="1" disablePrompts="1"><dataValidation type="custom" sqref="{at}"><formula1>{}</formula1></dataValidation></dataValidations>"#,
        formula.replace('>', "&gt;")
    );
    let range = range(at.split(' ').next().unwrap());
    let sheet = SheetId(0);
    (element, Op::AddDataValidation { sheet, range, rule })
}

fn listed_and_saved(workbook: &Workbook) -> Vec<(String, String)> {
    let rules = listed(workbook);
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(listed(&saved), rules);
    rules
}

fn rows(sheet: u32, at: u32, count: u32, insert: bool) -> Op {
    let sheet = SheetId(sheet);
    match insert {
        true => Op::InsertRows { sheet, at, count },
        false => Op::DeleteRows { sheet, at, count },
    }
}

/// Cells taken from a rule, of the file or of this session, are out of it for good, and the others
/// read what they read when it happened, whatever rows went or came before and after.
#[test]
fn cells_taken_from_a_rule_leave_the_others_as_they_read_then() {
    let (first, second) = (clear("B1"), clear("B2"));
    let gone = |at| rows(0, at, 1, false);
    let new = rows(0, 1, 1, true);
    let lists = rows(1, 2, 1, false);
    for (formula, steps, left) in [
        ("A3>0", vec![first.clone(), gone(2)], &[("B2", "A3>0")][..]),
        ("A3>0", vec![gone(2), first.clone()], &[("B2", "#REF!>0")]),
        ("A3>0", vec![gone(3), first.clone()], &[("B2", "A4>0")]),
        ("A3>0", vec![first.clone(), gone(3)], &[("B2", "#REF!>0")]),
        (
            "Lists!A3>0",
            vec![first.clone(), lists],
            &[("B2", "Lists!A3>0")],
        ),
        (
            "$D$1>0",
            vec![new.clone(), first.clone()],
            &[("B2:B3", "$D$1>0")],
        ),
        (
            "$D$1>0",
            vec![first.clone(), new.clone()],
            &[("B3", "$D$1>0")],
        ),
        ("A3>0", vec![first, second, new], &[]),
    ] {
        let (element, add) = custom("B1:B2", formula);
        let mut added = Workbook::open(&package("", "")).unwrap();
        added.apply_ops(vec![add], OPTIONS).unwrap();
        let opened = Workbook::open(&package(&element, "")).unwrap();
        let rule = listed(&opened);
        // all undone, the file has its rule and the other workbook has none yet
        for (mut workbook, first) in [(opened, rule), (added, Vec::new())] {
            for step in &steps {
                workbook.apply_ops(vec![step.clone()], OPTIONS).unwrap();
                listed_and_saved(&workbook);
            }
            let left = left.iter();
            let left: Vec<_> = left
                .map(|(at, rule)| ((*at).to_owned(), format!("custom {rule}")))
                .collect();
            assert_eq!(listed(&workbook), left, "{formula} {steps:?}");
            // rows that hold nothing and move no rule leave no step to undo
            while workbook.undo(OPTIONS).unwrap().applied {}
            assert_eq!(listed_and_saved(&workbook), first, "{formula} {steps:?}");
            while workbook.redo(OPTIONS).unwrap().applied {}
            assert_eq!(listed_and_saved(&workbook), left, "{formula} {steps:?}");
        }
    }

    let mut workbook = Workbook::open(&source()).unwrap();
    for op in [clear("A3"), clear("A4"), rows(0, 3, 1, true)] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    assert_eq!(listed_and_saved(&workbook)[0].0, "A1:A2 A6:A11");
}

/// The last rule of the extension list goes with its list, whichever of its cells went first.
#[test]
fn an_extension_rule_goes_with_its_last_cell() {
    let (gone, cleared) = (rows(0, 1, 4, false), clear("D1"));
    for steps in [[gone.clone(), cleared.clone()], [cleared, gone]] {
        let mut workbook = Workbook::open(&package("", TAIL)).unwrap();
        for step in steps {
            workbook.apply_ops(vec![step], OPTIONS).unwrap();
        }
        assert!(listed_and_saved(&workbook).is_empty());
        let xml = part(&workbook.save().unwrap(), SHEET);
        assert!(!xml.contains("extLst"), "{xml}");
    }
}

/// Two rules are one only while both say the same.
#[test]
fn rules_that_lost_a_reference_do_not_join() {
    let mut workbook = new_workbook();
    let (sheet, at, count) = (SheetId(0), 2, 1);
    for op in [
        custom("A1", "C1>0").1,
        custom("A2", "B1>0").1,
        Op::DeleteCols { sheet, at, count },
    ] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    let apart = pairs(&[("A1", "custom #REF!>0"), ("A2", "custom B1>0")]);
    assert_eq!(listed_and_saved(&workbook), apart);
}

/// The cells of a rule share one formula. So a reference that leaves the sheet for the first of them
/// comes in again on the other side: `#REF!` would take it from the others too.
#[test]
fn a_rule_without_its_first_cell_keeps_what_the_others_read() {
    // the cell on the left, which column A has not
    let (rule, _) = custom("A1:C3", "XFD1>0");
    let mut workbook = Workbook::open(&package(&rule, "")).unwrap();
    for (taken, left) in [
        ("A1:C1", ("A2:C3", "custom XFD2>0")),
        ("A2:A3", ("B2:C3", "custom A2>0")),
        ("B2:B3", ("C2:C3", "custom B2>0")),
    ] {
        workbook.apply_ops(vec![clear(taken)], OPTIONS).unwrap();
        assert_eq!(listed_and_saved(&workbook), pairs(&[left]));
    }
}

/// The formula of a rule on several areas counts from the top left corner of the rectangle around
/// them, in whatever order they stand, also where that corner is in none of them.
#[test]
fn a_rule_on_areas_in_any_order_counts_from_their_corner() {
    let left = |areas: &str, formula: &str, op: Op| {
        let (rules, _) = custom(areas, formula);
        let mut workbook = Workbook::open(&package(&rules, "")).unwrap();
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
        let rules = listed_and_saved(&workbook);
        workbook.undo(OPTIONS).unwrap();
        let text = format!("custom {formula}");
        assert_eq!(listed_and_saved(&workbook), pairs(&[(areas, &text)]));
        rules
    };
    let unique = "COUNTIF($A$1:A1,A1)=1";
    let text = format!("custom {unique}");
    for (areas, left_areas) in [("A2:A5 A1", "A1 A2:A4"), ("A1 A2:A5", "A1 A2:A4")] {
        let kept = left(areas, unique, clear("A5"));
        assert_eq!(kept, pairs(&[(left_areas, &text)]), "{areas}");
    }
    let expected = |areas: &str, formula: &str| pairs(&[(areas, &format!("custom {formula}"))]);
    // the corner of C1 and A2:C2 is A1
    assert_eq!(
        left("C1 A2:C2", "B1>0", clear("C1")),
        expected("A2:C2", "B2>0")
    );
    assert_eq!(left("B4 C2", "F8=1", clear("C2")), expected("B4", "F10=1"));
    // rows that go or come take the corner along
    assert_eq!(
        left("A8:A9 A2:A3", "B2>0", rows(0, 1, 2, false)),
        expected("A6:A7", "B6>0")
    );
    assert_eq!(
        left("A8:A9 A2:A3", "B2>0", rows(0, 0, 1, true)),
        expected("A9:A10 A3:A4", "B3>0")
    );
}

/// New rules in place of all of the file's stay in its element, also once a row was put in.
#[test]
fn an_element_whose_rules_are_all_replaced_keeps_its_attributes() {
    let (rules, _) = custom("B1:B2", "A3>0");
    let mut workbook = Workbook::open(&package(&rules, "")).unwrap();
    for op in [
        clear("B1:B2"),
        add("C1", &["x"]),
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
    ] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    assert_eq!(listed_and_saved(&workbook), pairs(&[("C2", "list x")]));
    let xml = part(&workbook.save().unwrap(), SHEET);
    let start = r#"<dataValidations count="1" disablePrompts="1"><dataValidation "#;
    assert!(element(&xml).starts_with(start), "{xml}");
}

/// No rule edit leaves for shared editing, where one release reads them before the next writes them.
#[test]
fn a_workbook_with_rule_edits_is_not_shared() {
    let refused = |result: Result<Vec<u8>, betteroffice_xlsx::Error>| {
        let error = result.unwrap_err().to_string();
        assert!(
            error.contains("data validation rules were added"),
            "{error}"
        );
    };
    for op in [add("A1:A4", &["x"]), clear("A1")] {
        let mut workbook = Workbook::open(&source()).unwrap();
        let empty = Doc::new().transact().state_vector().encode_v1();
        assert!(workbook.try_encode_state_as_update_v1().is_ok());
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
        refused(workbook.try_encode_state_as_update_v1());
        refused(workbook.encode_diff_v1(&empty));
        let model = workbook.model().clone();
        refused(Workbook::from_model_collaborative(model, 7).map(|_| Vec::new()));
        workbook.undo(OPTIONS).unwrap();
        assert!(workbook.try_encode_state_as_update_v1().is_ok());
    }

    let mut workbook = Workbook::open(&source()).unwrap();
    let removed = Op::RemoveSheet { index: 0 };
    for op in [add("A1:A4", &["x"]), removed] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    refused(workbook.try_encode_state_as_update_v1());
    workbook.undo(OPTIONS).unwrap();
    workbook.undo(OPTIONS).unwrap();
    assert!(workbook.try_encode_state_as_update_v1().is_ok());
}

/// Each end moves for itself, so `B4:B$5` two rows further down is the cells `B$5:B6`.
#[test]
fn an_area_with_one_fixed_end_follows_deleted_rows() {
    let (element, add) = custom("A1:A5", "SUM(B4:B$5)>0");
    let opened = Workbook::open(&package(&element, "")).unwrap();
    let mut added = Workbook::open(&package("", "")).unwrap();
    added.apply_ops(vec![add], OPTIONS).unwrap();
    for mut workbook in [opened, added] {
        for op in [clear("A5"), rows(0, 0, 2, false)] {
            workbook.apply_ops(vec![op], OPTIONS).unwrap();
        }
        let left = pairs(&[("A1:A2", "custom SUM(B$3:B4)>0")]);
        assert_eq!(listed_and_saved(&workbook), left);
        workbook.undo(OPTIONS).unwrap();
        let before = pairs(&[("A1:A4", "custom SUM(B4:B$5)>0")]);
        assert_eq!(listed_and_saved(&workbook), before);
        workbook.redo(OPTIONS).unwrap();
        assert_eq!(listed_and_saved(&workbook), left);
    }
}

#[test]
fn a_rule_we_cannot_read_leaves_the_rows_of_other_sheets_alone() {
    let (element, _) = custom("B1:B5", "$A$1#>0");
    let mut workbook = Workbook::open(&package(&element, "")).unwrap();
    for op in [clear("B5"), rows(1, 0, 1, true), rows(1, 0, 2, false)] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    let left = pairs(&[("B1:B4", "custom $A$1#>0")]);
    assert_eq!(listed_and_saved(&workbook), left);
}

/// The cells after the first would go on reading the link as that one did, so nothing is taken from
/// the rule before it, and a cell after it may go.
#[test]
fn a_link_to_another_workbook_is_not_read_from_another_cell() {
    let (element, _) = custom("B1:B5", "[1]Data!A2>0");
    let mut workbook = Workbook::open(&package(&element, "")).unwrap();
    let opened = listed_and_saved(&workbook);
    assert!(workbook.apply_ops(vec![clear("B1")], OPTIONS).is_err());
    assert_eq!(listed_and_saved(&workbook), opened);
    workbook.apply_ops(vec![clear("B5")], OPTIONS).unwrap();
    let left = pairs(&[("B1:B4", "custom [1]Data!A2>0")]);
    assert_eq!(listed_and_saved(&workbook), left);
    let first = rows(0, 0, 1, false);
    assert!(workbook.apply_ops(vec![first], OPTIONS).is_err());
    assert_eq!(listed_and_saved(&workbook), left);
}

#[test]
fn rules_outlive_the_file_they_were_opened_from() {
    let (element, _) = custom("B1:B5", "$D$1>0");
    let mut workbook = Workbook::open(&package(&element, "")).unwrap();
    for op in [add("A1", &["x"]), clear("B1")] {
        workbook.apply_ops(vec![op], OPTIONS).unwrap();
    }
    let mut left = pairs(&[("A1", "list x"), ("B2:B5", "custom $D$1>0")]);
    left.sort();
    let without_file = Workbook::from_model(workbook.into_model()).unwrap();
    let mut rules = listed_and_saved(&without_file);
    rules.sort();
    assert_eq!(rules, left);
}

#[test]
fn moving_or_filling_part_of_a_new_rule_is_refused() {
    let mut workbook = new_workbook();
    let number = json!({
        "op": "setCellInputs",
        "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A1" } },
        "inputs": [["1"]],
    });
    assert!(
        apply(
            &mut workbook,
            json!([
                number,
                step("A1:A4", json!({ "type": "any", "prompt": "Hi" }))
            ])
        )
        .is_ok()
    );
    let before = workbook.model().clone();
    assert!(
        workbook
            .move_range(SheetId(0), range("A1"), CellRef::new(0, 4), OPTIONS)
            .is_err()
    );
    assert!(
        workbook
            .fill_range(SheetId(0), range("A1"), range("A1:B1"), OPTIONS)
            .is_err()
    );
    assert_eq!(workbook.model(), &before);
}

#[test]
fn recovery_and_snapshots_keep_rules_and_their_undo() {
    let mut workbook = Workbook::open(&source()).unwrap();
    workbook
        .apply_ops(vec![add("A4:A6", &["x", "y"])], OPTIONS)
        .unwrap();
    workbook.apply_ops(vec![clear("A1")], OPTIONS).unwrap();
    let rules = listed(&workbook);
    let saved = workbook.save().unwrap();
    let checkpoint = workbook
        .recovery_checkpoint_with_history(2, None, true)
        .unwrap();
    let (mut restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    assert_eq!(restored.model(), workbook.model());
    assert_eq!(listed(&restored), rules);
    assert_eq!(restored.save().unwrap(), saved);
    assert!(restored.undo(OPTIONS).unwrap().applied);
    assert!(restored.undo(OPTIONS).unwrap().applied);
    assert_eq!(
        part(&restored.save().unwrap(), SHEET),
        part(&source(), SHEET)
    );
    assert!(restored.redo(OPTIONS).unwrap().applied);
    assert!(restored.redo(OPTIONS).unwrap().applied);
    assert_eq!(listed(&restored), rules);
}

fn peers() -> (Workbook, Workbook) {
    let bytes = source();
    let open = |client| Workbook::open_collaborative(&bytes, client).unwrap();
    (open(11), open(22))
}

fn exchange(left: &mut Workbook, right: &mut Workbook) {
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    right.apply_update_v1(&to_right, OPTIONS).unwrap();
    left.apply_update_v1(&to_left, OPTIONS).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(listed(left), listed(right));
    assert_eq!(
        part(&left.save().unwrap(), SHEET),
        part(&right.save().unwrap(), SHEET)
    );
}

#[test]
fn a_shared_workbook_takes_no_new_rule_and_no_removal() {
    let (mut left, _) = peers();
    let (model, state) = (left.model().clone(), left.encode_state_vector_v1());
    for op in [add("A1:A4", &["left"]), clear("A1:A2")] {
        assert!(left.apply_ops(vec![op], OPTIONS).is_err());
        assert_eq!(left.model(), &model);
        assert_eq!(left.encode_state_vector_v1(), state);
    }
}

#[test]
fn a_rule_a_later_version_writes_is_read_passed_on_and_saved() {
    let (mut left, mut right) = peers();
    // a list of "later" on C1:C4
    let entry = b"\x01\0\x02\x03\x02\0\x01\x04\0\x01\x01\x01\x01\x01\x01\x05later\0\0\0\0\0\0";
    let update = with_entry(&left, "dv:0:9:0:0", Any::Buffer(entry[..].into()));
    left.apply_update_v1(&update, OPTIONS).unwrap();
    exchange(&mut left, &mut right);
    assert!(listed(&right).contains(&("C1:C4".into(), "list later".into())));
    assert!(part(&right.save().unwrap(), SHEET).contains("later"));
}

#[test]
#[ignore = "shared workbooks take new rules one release after they read them"]
fn replicas_agree_and_each_undoes_its_own_rule() {
    let (mut left, mut right) = peers();
    left.apply_ops(vec![add("A1:A4", &["left"])], OPTIONS)
        .unwrap();
    right
        .apply_ops(vec![add("A3:A6", &["right"])], OPTIONS)
        .unwrap();
    exchange(&mut left, &mut right);
    let both = listed(&left);
    assert_eq!(both.len(), 4);
    assert!(both.iter().any(|(_, what)| what == "list left"));
    assert!(both.iter().any(|(_, what)| what == "list right"));

    right.apply_ops(vec![clear("A1:A2")], OPTIONS).unwrap();
    exchange(&mut left, &mut right);
    assert!(left.undo(OPTIONS).unwrap().applied);
    exchange(&mut left, &mut right);
    assert_eq!(
        listed(&left),
        pairs(&[
            ("A7:A10", "whole 1"),
            ("A3:A6", "list right"),
            ("D1:D5", "list Lists!$A$1:$A$3")
        ])
    );
    assert!(right.undo(OPTIONS).unwrap().applied);
    assert!(right.undo(OPTIONS).unwrap().applied);
    exchange(&mut left, &mut right);
    assert!(left.model().sheets[0].data_validation_edits.is_empty());
    assert!(left.redo(OPTIONS).unwrap().applied);
    exchange(&mut left, &mut right);
    assert_eq!(listed(&right)[1], pairs(&[("A1:A4", "list left")])[0]);
}

fn with_entry(workbook: &Workbook, key: &str, value: Any) -> Vec<u8> {
    let doc = Doc::with_client_id(99);
    let state = workbook.encode_state_as_update_v1();
    doc.transact_mut()
        .apply_update(Update::decode_v1(&state).unwrap())
        .unwrap();
    let before = doc.transact().state_vector();
    let sheets = doc.get_or_insert_map("xlsx:sheets");
    {
        let mut txn = doc.transact_mut();
        let sheet = &workbook.sheet_info().unwrap().sheet_ids[0];
        let sheet = sheets.get(&txn, sheet).unwrap().cast::<MapRef>().unwrap();
        sheet.insert(&mut txn, key, value);
    }
    doc.transact().encode_diff_v1(&before)
}

#[test]
fn entries_no_replica_writes_are_refused_without_a_change() {
    let (mut left, _) = peers();
    let bytes = |bytes: &[u8]| Any::Buffer(bytes.into());
    // nothing on A1:B2
    let good = [1, 0, 0, 1, 1, 0, 0];
    for (key, value) in [
        ("dv:0:9:0", bytes(&good)),
        ("dv:01:9:0:0", bytes(&good)),
        ("dv:0:9:0:0:0", bytes(&good)),
        ("dv:0:9:0:0", Any::Bool(true)),
        ("dv:0:9:0:0", Any::from(r#"{"range":"A1:B2","rule":null}"#)),
        ("dv:0:9:0:0", bytes(&[])),
        ("dv:0:9:0:0", bytes(&good[..6])),
        ("dv:0:9:0:0", bytes(&[2, 0, 0, 1, 1, 0, 0])),
        ("dv:0:9:0:0", bytes(&[1, 1, 1, 0, 0, 0, 0])),
        ("dv:0:9:0:0", bytes(&[1, 0, 0, 1, 1, 0, 0, 0])),
        // a list without values
        (
            "dv:0:9:0:0",
            bytes(&[
                1, 0, 0, 1, 1, 0, 1, 4, 0, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0,
            ]),
        ),
    ] {
        let update = with_entry(&left, key, value.clone());
        let model = left.model().clone();
        assert!(
            left.apply_update_v1(&update, OPTIONS).is_err(),
            "{key} {value:?}"
        );
        assert_eq!(left.model(), &model);
    }
    let update = with_entry(&left, "dv:0:9:0:0", bytes(&good));
    left.apply_update_v1(&update, OPTIONS).unwrap();
    assert_eq!(listed(&left)[0].0, "A3:A10");
}
