use std::collections::{BTreeMap, HashMap, HashSet};

use betteroffice_xlsx::{
    CalculationOptions, CellInput, CellRange, CellRef, CellState, CellValue, EditRequest, Op,
    SheetId, StylePatch, Workbook,
};
use serde_json::json;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };
const DATA: SheetId = SheetId(0);

type Cells<'a> = &'a [(&'a str, &'a str)];

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn sheet_xml(cells: Cells) -> String {
    let mut rows = BTreeMap::<u32, String>::new();
    for (address, content) in cells {
        let cell = if let Some((filled, formula)) = content
            .strip_prefix('{')
            .and_then(|rest| rest.split_once('}'))
        {
            format!(r#"<c r="{address}"><f t="array" ref="{filled}">{formula}</f></c>"#)
        } else if let Some(formula) = content.strip_prefix('=') {
            format!(r#"<c r="{address}"><f>{formula}</f></c>"#)
        } else if content.parse::<f64>().is_ok() {
            format!(r#"<c r="{address}"><v>{content}</v></c>"#)
        } else {
            format!(r#"<c r="{address}" t="inlineStr"><is><t>{content}</t></is></c>"#)
        };
        rows.entry(at(address).row).or_default().push_str(&cell);
    }
    let rows: String = rows
        .into_iter()
        .map(|(row, cells)| format!(r#"<row r="{}">{cells}</row>"#, row + 1))
        .collect();
    format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)
}

fn package(data: Cells, alternate: bool) -> Vec<u8> {
    let formula = r#"<c r="A1"><f>NOW()</f><v>42</v></c>"#;
    let other = if alternate {
        format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test:ext" mc:Ignorable="x"><sheetData><row r="1"><mc:AlternateContent><mc:Choice Requires="x">{formula}</mc:Choice><mc:Fallback>{formula}</mc:Fallback></mc:AlternateContent></row></sheetData></worksheet>"#
        )
    } else {
        sheet_xml(&[])
    };
    let parts = [
        ("xl/worksheets/sheet1.xml", sheet_xml(data)),
        ("xl/worksheets/sheet2.xml", other),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#
            ),
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(data: Cells) -> Workbook {
    Workbook::open_recalculated(&package(data, false), OPTIONS).unwrap()
}

fn type_in(book: &mut Workbook, address: &str, input: &str) {
    let done = book.edit_cell(DATA, at(address), input, OPTIONS);
    assert!(done.unwrap().applied, "{address} = {input}");
}

fn text(value: &CellValue) -> String {
    match value {
        CellValue::Number { value } => value.to_string(),
        CellValue::Text { value } => format!("'{value}"),
        CellValue::Error { value } => value.as_str().to_owned(),
        CellValue::Bool { value } => value.to_string(),
        CellValue::Empty => String::new(),
    }
}

fn shown(book: &Workbook, address: &str) -> String {
    let cell = book.model().sheets[0].cell(at(address));
    cell.map_or(String::new(), |cell| text(&cell.value))
}

fn column(book: &Workbook) -> [String; 3] {
    ["E6", "E7", "E8"].map(|address| shown(book, address))
}

fn filled(book: &Workbook) -> String {
    let filled = book.model().sheets[0].array_formula(at("E6"));
    filled.unwrap().to_a1()
}

fn type_unrecorded(book: &mut Workbook, address: &str, input: &str) {
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": book.version(),
        "history": "none",
        "steps": [{
            "op": "setCellInputs",
            "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": address } },
            "inputs": [[input]],
        }],
    }))
    .unwrap();
    book.apply_edits(&request).unwrap().unwrap();
}

const BLOCKED: Cells = &[("A1", "3"), ("E6", "{E6}_xlfn.SEQUENCE(A1)"), ("E8", "590")];

fn grow(book: &mut Workbook) {
    type_in(book, "E8", "");
    book.recalculate_all(OPTIONS);
    assert_eq!(filled(book), "E6:E8");
    assert_eq!(column(book), ["1", "2", "3"]);
}

#[test]
fn restored_inputs_block_the_array_through_repeated_undo_redo_and_save() {
    for (input, value) in [("590", "590"), ("text", "'text"), ("=A1+1", "4")] {
        for alternate in [false, true] {
            let bytes = package(&[BLOCKED[0], BLOCKED[1], ("E8", input)], alternate);
            let mut book = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
            assert_eq!(column(&book), ["#SPILL!", "", value]);
            grow(&mut book);
            for _ in 0..3 {
                book.undo(OPTIONS).unwrap();
                assert_eq!(column(&book), ["#SPILL!", "", value]);
                assert_eq!(filled(&book), "E6");
                let saved = book.save().unwrap();
                let mut reopened = Workbook::open(&saved).unwrap();
                assert_eq!(column(&reopened), column(&book));
                assert_eq!(filled(&reopened), "E6");
                reopened.recalculate_all(OPTIONS);
                assert_eq!(column(&reopened), column(&book));
                if input.starts_with('=') {
                    assert_eq!(reopened.cell(DATA, at("E8")).unwrap().input, input);
                }
                book.redo(OPTIONS).unwrap();
                assert_eq!(column(&book), ["1", "2", "3"]);
                assert_eq!(filled(&book), "E6:E8");
            }
        }
    }
}

#[test]
fn redo_restores_an_input_after_an_unrecorded_edit_grew_the_array() {
    let mut book = open(&[("A1", "1"), BLOCKED[1]]);
    type_in(&mut book, "E8", "590");
    book.undo(OPTIONS).unwrap();
    type_unrecorded(&mut book, "A1", "3");
    assert_eq!(column(&book), ["1", "2", "3"]);
    for _ in 0..3 {
        book.redo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["#SPILL!", "", "590"]);
        book.undo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["1", "2", "3"]);
    }
}

#[test]
fn a_matching_value_still_blocks_the_next_calculation() {
    let mut book = open(&[BLOCKED[0], BLOCKED[1], ("E8", "3")]);
    grow(&mut book);
    let result = book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "3"]);
    assert!(result.changed.iter().any(|a| a.cell == at("E8")));
    type_unrecorded(&mut book, "A1", "4");
    assert_eq!(column(&book), ["#SPILL!", "", "3"]);
    book.redo(OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6:E9");
    assert_eq!(shown(&book, "E9"), "4");
}

#[test]
fn shrinking_to_the_same_anchor_value_still_retires_the_results() {
    let mut book = open(&[("A1", "1"), BLOCKED[1], BLOCKED[2]]);
    let edits = [("A1", "3"), ("E8", "")].map(|(address, input)| CellInput {
        cell: at(address),
        input: input.into(),
    });
    book.edit_cells(DATA, &edits, OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "2", "3"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "", "590"]);
    assert_eq!(filled(&book), "E6");
}

#[test]
fn undo_paste_distinguishes_inputs_from_results() {
    let mut book = open(&[
        BLOCKED[0],
        ("B1", "10"),
        BLOCKED[1],
        ("F6", "{F6}_xlfn.SEQUENCE(A1,1,B1)"),
        BLOCKED[2],
        ("G8", "other"),
    ]);
    assert_eq!(shown(&book, "F8"), "12");
    let edits = ["E8", "F8", "G8"].map(|a| CellInput {
        cell: at(a),
        input: String::new(),
    });
    book.edit_pasted_cells(DATA, &edits, &[], OPTIONS).unwrap();
    book.recalculate_all(OPTIONS);
    type_unrecorded(&mut book, "B1", "20");
    assert_eq!(column(&book), ["1", "2", "3"]);
    assert_eq!(shown(&book, "F8"), "22");
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "590"]);
    assert_eq!(shown(&book, "F8"), "22");
    assert_eq!(shown(&book, "G8"), "'other");
}

#[test]
fn a_value_in_the_way_of_two_arrays_blocks_both() {
    let across = ("C8", "{C8}_xlfn.SEQUENCE(1,A1)");
    let mut book = open(&[BLOCKED[0], BLOCKED[1], across, BLOCKED[2]]);
    grow(&mut book);
    assert_eq!(shown(&book, "C8"), "#SPILL!");
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "590"]);
    assert_eq!(shown(&book, "C8"), "#SPILL!");
    assert_eq!(shown(&book, "D8"), "");
}

fn bold(book: &mut Workbook, address: &str) {
    let bold = StylePatch {
        bold: Some(true),
        ..Default::default()
    };
    let cell = CellRange::new(at(address), at(address));
    book.patch_range_style(DATA, cell, bold, OPTIONS).unwrap();
}

#[test]
fn undoing_formatting_keeps_the_current_result() {
    let mut book = open(&[
        BLOCKED[0],
        ("B1", "10"),
        ("E6", "{E6}_xlfn.SEQUENCE(A1,1,B1)"),
    ]);
    bold(&mut book, "E8");
    type_unrecorded(&mut book, "B1", "20");
    assert_eq!(column(&book), ["20", "21", "22"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["20", "21", "22"]);
    book.redo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["20", "21", "22"]);
}

#[test]
fn retired_results_keep_their_format() {
    let mut book = open(BLOCKED);
    bold(&mut book, "E7");
    let style = |book: &Workbook| book.model().sheets[0].cell(at("E7")).unwrap().style;
    let before = style(&book).unwrap();
    grow(&mut book);
    book.undo(OPTIONS).unwrap();
    assert_eq!(shown(&book, "E7"), "");
    assert_eq!(style(&book), Some(before));
    book.redo(OPTIONS).unwrap();
    assert_eq!(style(&book), Some(before));
}

#[test]
fn a_step_that_replaces_the_anchor_controls_its_own_range() {
    let mut book = open(&[("E6", "{E6}7"), ("E7", "8"), ("E8", "9")]);
    let mut ops = vec![Op::RestoreArrayFormula {
        sheet: DATA,
        anchor: at("E6"),
        spill: CellRange::parse_a1("E6:E8").unwrap(),
    }];
    ops.extend(["E6", "E7", "E8"].map(|address| Op::SetCell {
        sheet: DATA,
        at: at(address),
        cell: CellState {
            formula: (address == "E6").then(|| "_xlfn.SEQUENCE(3)".into()),
            ..Default::default()
        },
    }));
    book.apply_ops(ops, OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "2", "3"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6");
    assert_eq!(column(&book), ["7", "8", "9"]);
    book.redo(OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6:E8");
    assert_eq!(column(&book), ["1", "2", "3"]);
}

/// History from a recovery file knows nothing of whose a value was: it steps as without this.
fn steps_like_recovered_history(book: &mut Workbook) {
    let checkpoint = book
        .recovery_checkpoint_with_history(1, None, true)
        .unwrap();
    let (mut reference, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    assert_eq!(book.model().sheets, reference.model().sheets);
    for redo in [false, true, false] {
        for book in [&mut *book, &mut reference] {
            let step = if redo { Workbook::redo } else { Workbook::undo };
            assert!(step(book, OPTIONS).unwrap().applied);
        }
        assert_eq!(book.model().sheets, reference.model().sheets, "redo {redo}");
    }
}

#[test]
fn repeated_writes_restore_only_the_original_input() {
    let mut book = open(BLOCKED);
    let edits = ["42", ""].map(|input| CellInput {
        cell: at("E8"),
        input: input.into(),
    });
    book.edit_cells(DATA, &edits, OPTIONS).unwrap();
    book.recalculate_all(OPTIONS);
    assert_eq!(column(&book), ["1", "2", "3"]);
    for _ in 0..2 {
        let result = book.undo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["#SPILL!", "", "590"]);
        let restored = result.changed.iter().filter(|a| a.cell == at("E8"));
        assert_eq!(restored.count(), 1);
        book.redo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["1", "2", "3"]);
    }
}

#[test]
fn a_formula_inside_the_range_of_an_array_leaves_the_array_alone() {
    for (array, before) in [
        ("{E6:E8}_xlfn.SEQUENCE(3)", ["1", "2", "9"]),
        ("{E6:E8}SUM(A1:A2)", ["4", "4", "9"]),
    ] {
        let mut book = open(&[("A1", "3"), ("A2", "1"), ("B1", "9"), ("E6", array)]);
        type_in(&mut book, "E8", "=B1");
        assert_eq!(column(&book), before);
        steps_like_recovered_history(&mut book);
        book.redo(OPTIONS).unwrap();
        assert_eq!(column(&book), before);
        type_in(&mut book, "E8", "");
        steps_like_recovered_history(&mut book);
        assert_eq!(column(&book), before);
    }
    let mut book = open(&[("E6", "{E6:E8}_xlfn.SEQUENCE(3)"), ("E8", "=10+1")]);
    type_in(&mut book, "E8", "");
    steps_like_recovered_history(&mut book);
    assert_eq!(column(&book), ["1", "2", "11"]);
}

#[test]
fn an_old_result_in_the_same_step_does_not_block_the_array() {
    let mut book = open(&[("A1", "2"), BLOCKED[1], BLOCKED[2]]);
    let edits = [("A1", "3"), ("E7", ""), ("E8", "")].map(|(address, input)| CellInput {
        cell: at(address),
        input: input.into(),
    });
    book.edit_cells(DATA, &edits, OPTIONS).unwrap();
    for _ in 0..3 {
        assert_eq!(column(&book), ["1", "2", "3"]);
        book.undo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["1", "2", "590"]);
        assert_eq!(filled(&book), "E6:E7");
        let mut saved = Workbook::open(&book.save().unwrap()).unwrap();
        saved.recalculate_all(OPTIONS);
        assert_eq!(column(&saved), ["1", "2", "590"]);
        book.redo(OPTIONS).unwrap();
    }
}

#[test]
fn a_paste_that_brings_a_number_format_is_noted_too() {
    let mut book = open(BLOCKED);
    let edits = [("E8", ""), ("F8", "5%")].map(|(address, input)| CellInput {
        cell: at(address),
        input: input.into(),
    });
    book.edit_pasted_cells(DATA, &edits, &[], OPTIONS).unwrap();
    book.recalculate_all(OPTIONS);
    assert_eq!(column(&book), ["1", "2", "3"]);
    assert_eq!(shown(&book, "F8"), "0.05");
    for _ in 0..2 {
        book.undo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["#SPILL!", "", "590"]);
        assert_eq!(shown(&book, "F8"), "");
        book.redo(OPTIONS).unwrap();
        assert_eq!(column(&book), ["1", "2", "3"]);
    }
}

#[test]
fn a_value_cleared_between_format_steps_comes_back() {
    let mut book = open(BLOCKED);
    bold(&mut book, "G1");
    let format = |address, source| {
        let cell = |address| CellRange::new(at(address), at(address));
        Op::ApplyRangeFormat {
            sheet: DATA,
            range: cell(address),
            format: book.capture_format(DATA, cell(source)).unwrap(),
        }
    };
    let clear = Op::SetCell {
        sheet: DATA,
        at: at("E8"),
        cell: CellState::default(),
    };
    let ops = vec![format("D8", "D8"), clear, format("E8", "G1")];
    book.apply_ops(ops, OPTIONS).unwrap();
    book.recalculate_all(OPTIONS);
    assert_eq!(column(&book), ["1", "2", "3"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "590"]);
}

#[test]
fn writing_the_anchor_itself_preserves_the_recorded_range() {
    let mut book = open(&[("E6", "{E6:E8}_xlfn.SEQUENCE(3)"), ("E8", "=10+1")]);
    let edits = [("E6", "=7"), ("E8", "")].map(|(address, input)| CellInput {
        cell: at(address),
        input: input.into(),
    });
    book.edit_cells(DATA, &edits, OPTIONS).unwrap();
    assert_eq!(column(&book), ["7", "7", "7"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "2", "11"]);
    assert_eq!(filled(&book), "E6:E8");
    book.redo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["7", "7", "7"]);
}

#[test]
fn redo_restores_the_full_range_of_a_scalar_array() {
    let mut book = open(&[("E6", "{E6}7"), ("E8", "9")]);
    let ops = vec![
        Op::RestoreArrayFormula {
            sheet: DATA,
            anchor: at("E6"),
            spill: CellRange::parse_a1("E6:E8").unwrap(),
        },
        Op::SetCell {
            sheet: DATA,
            at: at("E8"),
            cell: CellState::default(),
        },
    ];
    book.apply_ops(ops, OPTIONS).unwrap();
    assert_eq!(column(&book), ["7", "7", "7"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6");
    book.redo(OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6:E8");
    assert_eq!(column(&book), ["7", "7", "7"]);
}

#[test]
fn a_recorded_array_over_another_formula_keeps_its_range_both_ways() {
    let mut book = open(&[
        ("E6", "{E6:E8}_xlfn.SEQUENCE(3)"),
        ("E7", "=10+1"),
        ("E8", "=10+2"),
    ]);
    type_in(&mut book, "E8", "");
    book.recalculate_all(OPTIONS);
    assert_eq!(column(&book), ["1", "11", "3"]);
    let checkpoint = book
        .recovery_checkpoint_with_history(1, None, true)
        .unwrap();
    let (mut reference, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    for current in [&mut book, &mut reference] {
        current.undo(OPTIONS).unwrap();
        assert_eq!(column(current), ["1", "11", "12"]);
        assert_eq!(filled(current), "E6:E8");
        current.redo(OPTIONS).unwrap();
        assert_eq!(column(current), ["1", "11", "3"]);
        assert_eq!(filled(current), "E6:E8");
    }
}

#[test]
fn clockless_today_keeps_the_cached_range_and_recalculates_its_reader() {
    let clock = CalculationOptions {
        now_serial: Some(46_000.0),
    };
    let data = [
        BLOCKED[0],
        ("E6", "{E6}_xlfn.SEQUENCE(A1,1,TODAY())"),
        BLOCKED[2],
        ("H9", "=SUM(E6:E8)"),
    ];
    let mut book = Workbook::open_recalculated(&package(&data, false), clock).unwrap();
    book.edit_cell(DATA, at("E8"), "", clock).unwrap();
    book.recalculate_all(clock);
    assert_eq!(column(&book), ["46000", "46001", "46002"]);
    steps_like_recovered_history(&mut book);
    assert_eq!(column(&book), ["46000", "46001", "590"]);
    assert_eq!(shown(&book, "H9"), "92591");
    assert_eq!(filled(&book), "E6:E8");
}

#[test]
fn an_unknown_function_keeps_the_cached_range() {
    let mut book = open(&[
        BLOCKED[0],
        (
            "E6",
            "{E6}IF(A1=3,_xlfn.SEQUENCE(3),REPRO_UNKNOWN_FUNCTION())",
        ),
        BLOCKED[2],
    ]);
    grow(&mut book);
    type_unrecorded(&mut book, "A1", "2");
    assert_eq!(column(&book), ["1", "2", "3"]);
    steps_like_recovered_history(&mut book);
    assert_eq!(column(&book), ["1", "2", "590"]);
    assert_eq!(filled(&book), "E6:E8");
}

#[test]
fn a_recorded_range_without_its_formula_is_left_as_it_was() {
    for typed in ["", "=A6*10"] {
        let mut book = open(&[
            ("A6", "10"),
            ("A7", "20"),
            ("A8", "30"),
            ("C1", "=A6"),
            ("E6", "{E6:E8}A6:A8*2"),
        ]);
        type_in(&mut book, "E6", "5");
        book.recalculate_all(OPTIONS);
        let edits = [("E7", "77"), ("C1", typed)].map(|(address, input)| CellInput {
            cell: at(address),
            input: input.into(),
        });
        book.edit_cells(DATA, &edits, OPTIONS).unwrap();
        steps_like_recovered_history(&mut book);
        assert_eq!(column(&book), ["5", "40", "60"]);
        assert_eq!(filled(&book), "E6:E8");
    }
}

/// `E7` has a formula of its own inside the range the file records for `E6`.
#[test]
fn an_array_around_another_formula_is_left_as_it_was() {
    let around = [
        ("A1", "3"),
        ("E6", "{E6:E8}_xlfn.SEQUENCE(A1)"),
        ("E7", "=10+1"),
        ("E9", "590"),
    ];
    let mut book = open(&around);
    assert_eq!(column(&book), ["1", "11", "3"]);
    type_in(&mut book, "E9", "");
    type_unrecorded(&mut book, "A1", "4");
    assert_eq!(shown(&book, "E9"), "4");
    assert_eq!(filled(&book), "E6:E9");
    steps_like_recovered_history(&mut book);

    // the formula goes and comes back in the same step as a value beside the range
    let mut book = open(&around);
    let edits = [("A1", "4"), ("E7", ""), ("E9", "")].map(|(address, input)| CellInput {
        cell: at(address),
        input: input.into(),
    });
    book.edit_cells(DATA, &edits, OPTIONS).unwrap();
    assert_eq!(filled(&book), "E6:E9");
    steps_like_recovered_history(&mut book);
}

#[test]
fn the_first_cell_of_an_array_blocks_another_array_again() {
    let mut book = open(&[
        BLOCKED[0],
        ("C6", "{C6}_xlfn.SEQUENCE(1,A1)"),
        ("E6", "{E6:E8}_xlfn.SEQUENCE(3)"),
    ]);
    assert_eq!(shown(&book, "C6"), "#SPILL!");
    type_in(&mut book, "E6", "");
    book.recalculate_all(OPTIONS);
    assert_eq!(shown(&book, "C6"), "1");
    assert_eq!(shown(&book, "E6"), "3");
    for _ in 0..2 {
        book.undo(OPTIONS).unwrap();
        assert_eq!(shown(&book, "C6"), "#SPILL!");
        assert_eq!(shown(&book, "D6"), "");
        assert_eq!(column(&book), ["1", "2", "3"]);
        book.redo(OPTIONS).unwrap();
        assert_eq!(shown(&book, "E6"), "3");
    }
}

#[test]
fn a_formula_that_cannot_be_calculated_keeps_the_other_results() {
    for formula in ["{E6:E8}'[1]Data'!A1", "{E6:E8}E6+1", "{E6:E8}1+"] {
        let mut book = open(&[("E6", formula), ("E7", "12"), ("E8", "=10+1")]);
        type_in(&mut book, "E8", "");
        steps_like_recovered_history(&mut book);
        assert_eq!(shown(&book, "E7"), "12");
        assert_eq!(shown(&book, "E8"), "11");
        assert_eq!(filled(&book), "E6:E8");
    }
}

/// The range of an array formula stays on record when a value is typed over the formula.
#[test]
fn what_is_typed_into_the_results_of_a_replaced_formula_survives_undo_and_redo() {
    let mut book = open(&[
        ("A6", "10"),
        ("A7", "20"),
        ("A8", "30"),
        ("E6", "{E6:E8}A6:A8*2"),
    ]);
    type_in(&mut book, "E6", "5");
    assert_eq!(column(&book), ["5", "40", "60"]);
    for (address, input) in [("A6", "11"), ("E7", "77"), ("A7", "21"), ("E8", "")] {
        type_in(&mut book, address, input);
        type_unrecorded(&mut book, "C1", input);
    }
    for back in [1, 2, 3, 4] {
        for _ in 0..back {
            book.undo(OPTIONS).unwrap();
        }
        let results = if back < 3 {
            ["5", "77", "60"]
        } else {
            ["5", "40", "60"]
        };
        assert_eq!(column(&book), results, "{back}");
        for _ in 0..back {
            book.redo(OPTIONS).unwrap();
        }
        assert_eq!(column(&book), ["5", "77", ""], "{back}");
    }
}

#[test]
fn the_range_of_a_replaced_formula_does_not_hide_a_value() {
    let cells: Cells = &[
        ("C1", "{C1:C3}_xlfn.SEQUENCE(3)"),
        ("A2", "{A2}_xlfn.SEQUENCE(1,3)"),
    ];
    let row = |book: &Workbook| ["A2", "B2", "C2"].map(|address| shown(book, address));

    let mut book = open(cells);
    for (address, input) in [("C1", "5"), ("C2", "77"), ("C2", "")] {
        type_in(&mut book, address, input);
    }
    book.recalculate_all(OPTIONS);
    assert_eq!(row(&book), ["1", "2", "3"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(row(&book), ["#SPILL!", "", "77"]);

    let mut book = open(cells);
    type_in(&mut book, "C1", "5");
    book.recalculate_all(OPTIONS);
    type_in(&mut book, "C2", "");
    book.recalculate_all(OPTIONS);
    assert_eq!(row(&book), ["1", "2", "3"]);
    bold(&mut book, "E1");
    book.undo(OPTIONS).unwrap();
    book.undo(OPTIONS).unwrap();
    assert_eq!(row(&book), ["#SPILL!", "", "2"]);
}

#[test]
fn results_in_a_workbook_opened_for_reading_are_not_taken_for_values() {
    let cells = [
        ("A1", "1"),
        ("E6", "{E6:E8}_xlfn.SEQUENCE(3,1,A1)"),
        ("E7", "2"),
        ("E8", "3"),
    ];
    let mut book = Workbook::open_for_read(&package(&cells, false)).unwrap();
    let ops = [("A1", 10.0), ("E7", 77.0)].map(|(address, value)| Op::SetCell {
        sheet: DATA,
        at: at(address),
        cell: CellState {
            value: CellValue::Number { value },
            ..Default::default()
        },
    });
    book.apply_ops(ops.into(), OPTIONS).unwrap();
    assert_eq!(column(&book), ["10", "11", "12"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "2", "3"]);
}

#[test]
fn an_intervening_row_insert_and_its_undo_move_the_whole_array() {
    let mut book = open(BLOCKED);
    grow(&mut book);
    let insert = Op::InsertRows {
        sheet: DATA,
        at: 0,
        count: 1,
    };
    book.apply_ops(vec![insert], OPTIONS).unwrap();
    assert_eq!(shown(&book, "E9"), "3");
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["1", "2", "3"]);
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "590"]);
}

fn values(book: &Workbook) -> HashMap<(SheetId, CellRef), CellValue> {
    let mut values = HashMap::new();
    for (i, sheet) in book.model().sheets.iter().enumerate() {
        for (at, cell) in sheet.iter_cells() {
            values.insert((SheetId(i as u32), at), cell.value.clone());
        }
    }
    values
}

#[test]
fn changed_matches_a_full_read_including_dependents() {
    let mut book = open(&[BLOCKED[0], BLOCKED[1], BLOCKED[2], ("H9", "=E7+E8")]);
    grow(&mut book);
    for redo in [false, true] {
        let before = values(&book);
        let result = if redo {
            book.redo(OPTIONS)
        } else {
            book.undo(OPTIONS)
        }
        .unwrap();
        let after = values(&book);
        let expected: HashSet<_> = before
            .keys()
            .chain(after.keys())
            .copied()
            .filter(|key| before.get(key) != after.get(key))
            .collect();
        let changed: HashSet<_> = result.changed.iter().map(|a| (a.sheet, a.cell)).collect();
        assert_eq!(changed.len(), result.changed.len());
        assert_eq!(changed, expected);
    }
}

#[test]
fn a_refused_preview_keeps_the_results_and_history() {
    let mut book = Workbook::open(&package(BLOCKED, true)).unwrap();
    book.recalculate_all(OPTIONS);
    grow(&mut book);
    type_in(&mut book, "H8", "7");
    book.undo(OPTIONS).unwrap();
    let model = book.model().clone();
    let history = book.history_state();
    let version = book.version();
    let encoded = book.encode_state_as_update_v1();
    let changed_clock = CalculationOptions {
        now_serial: Some(43.0),
    };
    let error = book.undo(changed_clock).unwrap_err();
    assert!(error.to_string().contains("mc:AlternateContent"));
    assert_eq!(book.model(), &model);
    assert_eq!(book.version(), version);
    assert_eq!(book.history_state(), history);
    assert_eq!(book.encode_state_as_update_v1(), encoded);
    book.redo(OPTIONS).unwrap();
    assert_eq!(shown(&book, "H8"), "7");
    book.undo(OPTIONS).unwrap();
    book.undo(OPTIONS).unwrap();
    assert_eq!(column(&book), ["#SPILL!", "", "590"]);
}

#[test]
fn the_encoded_document_contains_the_restored_value() {
    let bytes = package(BLOCKED, false);
    let mut book = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
    grow(&mut book);
    book.undo(OPTIONS).unwrap();
    let mut peer = Workbook::open_collaborative(&bytes, 811).unwrap();
    peer.apply_update_v1(&book.encode_state_as_update_v1(), OPTIONS)
        .unwrap();
    assert_eq!(column(&peer), ["#SPILL!", "", "590"]);
}
