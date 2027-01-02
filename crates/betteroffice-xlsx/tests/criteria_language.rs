//! Criteria such as `">0,5"` are read in the language of the Excel that saved
//! the file, or in the one an application shows formulas in.

use std::sync::{Arc, Mutex};

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, CellValue, ErrorValue, FormatConventions,
    MutationResult, ProposalEditInput, ProposalRequest, ProtectedSheets, Sheet, SheetId,
    SnapshotBudget, Workbook, WorkbookModel, WorkbookSnapshotBuilder, WorkbookSnapshotEncoder,
};
use xlsx_model::Table;

const SHEET: SheetId = SheetId(0);
const OPTIONS: CalculationOptions = CalculationOptions { now_serial: None };

/// How often each criterion holds in `A1:A7`, read in Dutch before English, in
/// English before Dutch, and in English.
const COUNTS: [(&str, [f64; 3]); 24] = [
    (">0,5", [3.0, 3.0, 0.0]),
    (">0.5", [3.0, 3.0, 3.0]),
    ("0,25", [2.0, 2.0, 1.0]),
    ("0.25", [2.0, 2.0, 1.0]),
    ("25%", [2.0, 2.0, 1.0]),
    (">1.000", [2.0, 3.0, 3.0]),
    ("1.500", [1.0, 0.0, 0.0]),
    (">1,500", [3.0, 3.0, 0.0]),
    ("1500", [1.0, 1.0, 1.0]),
    ("WAAR", [1.0, 1.0, 0.0]),
    ("waar", [1.0, 1.0, 0.0]),
    ("TRUE", [1.0, 1.0, 1.0]),
    ("ONWAAR", [0.0, 0.0, 0.0]),
    ("<>WAAR", [6.0, 6.0, 7.0]),
    ("31-7-2023", [1.0, 1.0, 0.0]),
    (">=31-7-2023", [1.0, 1.0, 0.0]),
    (">31/7/2023", [0.0, 0.0, 0.0]),
    (">=7/31/2023", [1.0, 1.0, 1.0]),
    (">=1/8/2023", [0.0, 1.0, 1.0]),
    (">=2023-07-31", [1.0, 1.0, 1.0]),
    ("#N/B", [1.0, 1.0, 0.0]),
    ("#N/A", [1.0, 1.0, 1.0]),
    ("<>#N/B", [6.0, 6.0, 7.0]),
    ("ALS", [0.0, 0.0, 0.0]),
];

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn formula(formula: &str) -> Cell {
    Cell {
        formula: Some(formula.into()),
        ..Default::default()
    }
}

fn model() -> WorkbookModel {
    let number = |value| CellValue::Number { value };
    let text = |value: &str| CellValue::Text {
        value: value.into(),
    };
    let mut sheet = Sheet::new("Blad1");
    let values = [
        ("A1", number(2.0)),
        ("A2", number(0.25)),
        ("A3", CellValue::Bool { value: true }),
        ("A4", number(45138.0)),
        (
            "A5",
            CellValue::Error {
                value: ErrorValue::NA,
            },
        ),
        ("A6", number(1500.0)),
        ("A7", text("0,25")),
        ("C1", text("n")),
        ("C2", number(1.0)),
        ("C3", number(0.25)),
        ("C4", number(3.0)),
        ("E1", text("n")),
        ("E2", text(">0,5")),
        ("F1", text("n")),
        ("F2", text("0,25")),
    ];
    for (address, value) in values {
        sheet.set_cell(
            at(address),
            Cell {
                value,
                ..Default::default()
            },
        );
    }
    for (row, (criterion, _)) in COUNTS.iter().enumerate() {
        sheet.set_cell(
            CellRef::new(row as u32, 7),
            formula(&format!("COUNTIF(A1:A7,\"{criterion}\")")),
        );
    }
    for (address, other) in [
        ("J6", "COUNTIF(A1:A7,0.25)"),
        ("J1", "SUMIF(A1:A2,\">0,5\")"),
        ("J2", "SUMIFS(C2:C4,C2:C4,\">0,5\",C2:C4,\"<2,5\")"),
        ("J3", "AVERAGEIF(C2:C4,\">0,5\")"),
        ("J4", "DSUM(C1:C4,\"n\",E1:E2)"),
        ("J5", "DCOUNT(C1:C4,\"n\",F1:F2)"),
    ] {
        sheet.set_cell(at(address), formula(other));
    }
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    model
}

/// A package whose properties call the list of sheets `heading`.
fn package(heading: &str) -> Vec<u8> {
    packaged(&model(), heading)
}

fn packaged(model: &WorkbookModel, heading: &str) -> Vec<u8> {
    let mut parts = xlsx_parse::serialize_workbook(model).unwrap();
    let (_, relationships) = parts
        .iter_mut()
        .find(|(name, _)| name == "_rels/.rels")
        .unwrap();
    *relationships = String::from_utf8(std::mem::take(relationships))
        .unwrap()
        .replace(
            "</Relationships>",
            r#"<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>"#,
        )
        .into_bytes();
    parts.push((
        "docProps/app.xml".into(),
        format!(
            r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>{heading}</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Blad1</vt:lpstr></vt:vector></TitlesOfParts></Properties>"#
        )
        .into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn dutch() -> FormatConventions {
    FormatConventions {
        formula_locale: Some("nl".into()),
        ..Default::default()
    }
}

fn value(workbook: &Workbook, address: CellRef) -> CellValue {
    let cell = workbook.sheet(SHEET).unwrap().cell(address);
    cell.map_or(CellValue::Empty, |cell| cell.value.clone())
}

fn assert_counts(workbook: &Workbook, reading: usize) {
    for (row, (criterion, counts)) in COUNTS.iter().enumerate() {
        let value = value(workbook, CellRef::new(row as u32, 7));
        let expected = CellValue::Number {
            value: counts[reading],
        };
        assert_eq!(value, expected, "{criterion}");
    }
}

fn set(workbook: &mut Workbook, address: &str, input: &str) {
    workbook
        .edit_cell(SHEET, at(address), input, OPTIONS)
        .unwrap();
}

/// `">0,5"` over `A1:A7` once `A2` is raised to 1.
fn assert_still_dutch(mut workbook: Workbook) {
    set(&mut workbook, "A2", "1");
    let count = value(&workbook, CellRef::new(0, 7));
    assert_eq!(count, CellValue::Number { value: 4.0 });
}

#[test]
fn a_dutch_file_reads_criteria_in_dutch_before_english() {
    let workbook = Workbook::open_recalculated(&package("Werkbladen"), OPTIONS).unwrap();
    assert_counts(&workbook, 0);
    for (address, expected) in [
        ("J1", 2.0),
        ("J2", 1.0),
        ("J3", 2.0),
        ("J4", 4.0),
        ("J5", 1.0),
        ("J6", 2.0),
    ] {
        let expected = CellValue::Number { value: expected };
        assert_eq!(value(&workbook, at(address)), expected, "{address}");
    }
    assert_still_dutch(workbook);
}

#[test]
fn any_other_file_reads_criteria_in_english() {
    for heading in ["Worksheets", "Arbeitsblätter"] {
        let workbook = Workbook::open_recalculated(&package(heading), OPTIONS).unwrap();
        assert_counts(&workbook, 2);
    }
}

fn type_in_dutch(
    workbook: &mut Workbook,
    address: &str,
    input: &str,
) -> betteroffice_xlsx::Result<MutationResult> {
    workbook.edit_cell_with_separators(
        SHEET,
        at(address),
        input,
        OPTIONS,
        ProtectedSheets::Refuse,
        &dutch(),
    )
}

fn enter_in_dutch(workbook: &mut Workbook, address: &str, input: &str) -> Vec<CellRef> {
    let result = type_in_dutch(workbook, address, input).unwrap();
    let changed = result.changed.into_iter();
    changed.map(|address| address.cell).collect()
}

/// `bytes` opened by an application that shows formulas in Dutch.
fn open_in_dutch(bytes: &[u8]) -> Workbook {
    Workbook::open_recalculated_in(bytes, OPTIONS, None, Some("nl")).unwrap()
}

#[test]
fn an_application_showing_formulas_in_dutch_adds_it_to_english() {
    let bytes = package("Worksheets");
    let mut workbook = open_in_dutch(&bytes);
    assert_counts(&workbook, 1);
    set(&mut workbook, "L1", "1");
    let saved = workbook.save().unwrap();
    assert_counts(&open_in_dutch(&saved), 1);
    let stale = Workbook::open_recalculating_stale_in(&saved, OPTIONS, None, Some("nl"));
    assert_counts(&stale.unwrap(), 1);

    let cached = calculated_in_english();
    let stale = Workbook::open_recalculating_stale_in(&cached, OPTIONS, None, Some("nl"));
    assert_counts(&stale.unwrap(), 1);
    let mut shared = Workbook::open_collaborative_recalculated(&bytes, 1, OPTIONS).unwrap();
    shared.show_formulas_in("nl", OPTIONS);
    assert_counts(&shared, 1);
}

#[test]
fn the_first_entry_in_dutch_calculates_every_formula_in_it() {
    let bytes = package("Worksheets");
    let opened = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
    assert_counts(&opened, 2);
    let cached = Workbook::open(&calculated_in_english()).unwrap();
    assert_counts(&cached, 2);
    for mut workbook in [opened, cached] {
        let changed = enter_in_dutch(&mut workbook, "L1", "=AANTAL.ALS(A1:A7;\">0,5\")");
        assert!(changed.contains(&at("H1")) && !changed.contains(&at("L1")));
        let count = value(&workbook, at("L1"));
        assert_eq!(count, CellValue::Number { value: 3.0 });
        assert_counts(&workbook, 1);
        assert_counts(&Workbook::open(&workbook.save().unwrap()).unwrap(), 1);
        workbook.undo(OPTIONS).unwrap();
        assert_counts(&workbook, 1);
        assert_still_dutch(workbook);
    }
}

#[test]
fn a_refused_first_entry_in_dutch_leaves_the_workbook_as_it_was() {
    let mut model = model();
    model.sheets[0].set_cell(
        at("N1"),
        Cell {
            value: CellValue::Text {
                value: "Name".into(),
            },
            ..Default::default()
        },
    );
    model.tables.push(Table {
        name: "Names".into(),
        sheet: SHEET,
        range: CellRange::parse_a1("N1:N2").unwrap(),
        header_rows: 1,
        totals_rows: 0,
        columns: vec!["Name".into()],
        style: Vec::new(),
        filtered: false,
        created: None,
    });
    let mut workbook = Workbook::from_model_collaborative(model, 1).unwrap();
    workbook.recalculate_all(OPTIONS);
    assert_counts(&workbook, 2);
    let version = workbook.version();
    type_in_dutch(&mut workbook, "N1", "Total").unwrap_err();
    assert_eq!(workbook.version(), version);
    assert_counts(&workbook, 2);
    enter_in_dutch(&mut workbook, "L1", "1");
    assert_counts(&workbook, 1);
}

/// A file with every result an English Excel would have saved, and two that
/// depend on a function the engine cannot calculate.
fn calculated_in_english() -> Vec<u8> {
    let mut english = Workbook::from_model(model()).unwrap();
    english.recalculate_all(OPTIONS);
    let mut model = english.model().clone();
    for (address, text, value) in [
        (
            "K1",
            "_xlfn.WEBSERVICE(\"http://x\")",
            CellValue::Text {
                value: "live".into(),
            },
        ),
        ("K2", "LEN(K1)*2", CellValue::Number { value: 9.0 }),
    ] {
        let cell = Cell {
            value,
            ..formula(text)
        };
        model.sheets[0].set_cell(at(address), cell);
    }
    packaged(&model, "Worksheets")
}

#[test]
fn another_language_is_no_edit() {
    let source = calculated_in_english();
    let set_later = |mut workbook: Workbook| {
        assert_counts(&workbook, 2);
        let sent = Arc::new(Mutex::new(Vec::new()));
        let events = Arc::clone(&sent);
        let _subscription = workbook
            .observe_update_v1(move |event| events.lock().unwrap().extend(event.update))
            .unwrap();
        let shared = |workbook: &Workbook| {
            workbook
                .is_collaborative()
                .then(|| workbook.encode_state_vector_v1())
        };
        let state = shared(&workbook);
        workbook.show_formulas_in("nl", OPTIONS);
        assert_eq!(shared(&workbook), state);
        assert!(sent.lock().unwrap().is_empty());
        workbook
    };
    let stale = Workbook::open_recalculating_stale_in(&source, OPTIONS, None, Some("nl"));
    for (way, workbook) in [
        ("opened", open_in_dutch(&source)),
        ("opened, results kept", stale.unwrap()),
        (
            "set later",
            set_later(Workbook::open_recalculated(&source, OPTIONS).unwrap()),
        ),
        (
            "set later, results kept",
            set_later(Workbook::open(&source).unwrap()),
        ),
        (
            "shared",
            set_later(Workbook::open_collaborative_recalculated(&source, 1, OPTIONS).unwrap()),
        ),
    ] {
        assert_counts(&workbook, 1);
        let kept = CellValue::Text {
            value: "live".into(),
        };
        assert_eq!(value(&workbook, at("K1")), kept, "{way}");
        let reader = CellValue::Number { value: 9.0 };
        assert_eq!(value(&workbook, at("K2")), reader, "{way}");
        assert!(!workbook.can_undo() && !workbook.can_redo(), "{way}");
        assert!(workbook.save().unwrap() == source, "{way}");
    }
}

#[test]
fn a_first_entry_in_dutch_sends_only_what_was_typed() {
    let source = calculated_in_english();
    let open = |client| Workbook::open_collaborative_recalculated(&source, client, OPTIONS);
    let (mut left, mut right) = (open(1).unwrap(), open(2).unwrap());
    enter_in_dutch(&mut left, "L1", "1");
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right.apply_update_v1(&update, OPTIONS).unwrap();
    assert_counts(&left, 1);
    assert_counts(&right, 2);
    assert_eq!(value(&right, at("L1")), CellValue::Number { value: 1.0 });
    left.undo(OPTIONS).unwrap();
    assert!(!left.can_undo());
    assert_counts(&left, 1);
}

/// Two sheets, restored from a snapshot, whose package is not read yet.
#[test]
fn the_first_entry_in_dutch_reaches_a_workbook_from_a_snapshot() {
    let mut model = model();
    model.sheets.push(Sheet::new("Blad2"));
    let bytes = packaged(&model, "Worksheets");
    let opened = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
    let mut restored = from_snapshot(&opened);
    assert_counts(&restored, 2);
    enter_in_dutch(&mut restored, "L1", "=AANTAL.ALS(A1:A7;\">0,5\")");
    let count = value(&restored, at("L1"));
    assert_eq!(count, CellValue::Number { value: 3.0 });
    assert_counts(&restored, 1);
    assert_still_dutch(restored);
}

#[test]
fn a_proposal_is_accepted_as_it_was_shown() {
    let mut workbook = open_in_dutch(&package("Worksheets"));
    let edit = |address, input: &str| ProposalEditInput {
        sheet: SHEET,
        cell: at(address),
        input: input.into(),
        number_format: None,
    };
    let request = ProposalRequest {
        agent_id: "agent".into(),
        note: None,
        edits: vec![edit("A2", "1"), edit("L1", "=COUNTIF(A1:A7,\">0,5\")")],
    };
    let proposal = workbook.propose(request, OPTIONS).unwrap();
    assert_eq!(proposal.edits[1].new_text, "4");
    let checkpoint = workbook.recovery_checkpoint(1, None).unwrap();
    let (restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    for mut workbook in [workbook, restored] {
        workbook
            .accept_proposal(&proposal.id, false, OPTIONS)
            .unwrap();
        for address in ["H1", "L1"] {
            let count = value(&workbook, at(address));
            assert_eq!(count, CellValue::Number { value: 4.0 }, "{address}");
        }
    }
}

/// Conditions joined from numbers, and what they give in every language.
const JOINED: [(&str, f64); 24] = [
    ("COUNTIF(A1:A6,\">=\"&B1)", 5.0),
    ("COUNTIF(A1:A6,\">=\"&B2)", 3.0),
    ("COUNTIF(A1:A6,\">=\"&B3)", 2.0),
    ("COUNTIF(A1:A6,\">=\"&B4)", 6.0),
    ("COUNTIF(A1:A6,\">\"&-B2)", 6.0),
    ("COUNTIF(A1:A6,\">\"&B3*1000)", 0.0),
    ("COUNTIF(A1:A6,\">=\"&B5*100&\"%\")", 6.0),
    ("COUNTIF(A1:A6,\">=\"&ROUND(B2,2))", 2.0),
    ("COUNTIF(A1:A6,CONCATENATE(\">=\",B2))", 3.0),
    ("COUNTIF(A1:A6,\"<\"&TEXT(B2,\"0.000\"))", 3.0),
    ("COUNTIF(A1:A6,\">=\"&FIXED(B3*1000,0))", 0.0),
    ("COUNTIF(A1:A6,B2)", 1.0),
    ("COUNTIF(A1:A6,B2&\"\")", 1.0),
    ("COUNTIF(A1:A6,D2)", 3.0),
    ("SUMIF(A1:A6,\"<\"&B2)", 1.625),
    ("COUNTIFS(A1:A6,\">\"&B1,A1:A6,\"<\"&B3)", 2.0),
    ("AVERAGEIF(A1:A6,\"=\"&B2)", 1.125),
    ("DCOUNT(C1:C4,\"n\",D1:D2)", 2.0),
    ("COUNTIF(B6:B7,\">=\"&B6)", 2.0),
    ("COUNTIF(B6:B7,DATE(2023,7,31))", 1.0),
    ("SUMPRODUCT(COUNTIF(A1:A6,\">=\"&B2:B3))", 5.0),
    ("SUM(COUNTIF(A1:A6,\">=\"&FIXED(B6:B7,0)))", 0.0),
    ("SUM(COUNTIF(A1:A6,D2:D3))", 3.0),
    (
        "SUM(COUNTIFS(A1:A6,\">=\"&B2,A1:A6,{\">0\",\">1000\"}))",
        4.0,
    ),
];

/// Conditions on text cells with the same letters, which mean the same in
/// every language.
const LETTERS: [(&str, f64); 11] = [
    ("COUNTIF(A1:A6,\"12.345\")", 1.0),
    ("COUNTIF(A1:A6,A1)", 1.0),
    ("COUNTIF(A1:A6,\"2,125\")", 1.0),
    ("COUNTIF(A1:A6,\"1,500\")", 1.0),
    ("COUNTIF(A1:A6,\"waar\")", 1.0),
    ("COUNTIF(A1:A6,\"#N/B\")", 1.0),
    ("COUNTIF(A1:A6,\"31-7-2023\")", 1.0),
    ("COUNTIF(A1:A6,\"<>12.345\")", 6.0),
    ("COUNTIF(A1:A6,\"<>2,125\")", 5.0),
    ("COUNTIF(A1:A6,\"<>WAAR\")", 5.0),
    ("SUMIF(A1:A6,\"12.345\",B1:B6)", 1.0),
];

fn formulas_in_h(sheet: &mut Sheet, formulas: &[(&str, f64)]) {
    for (row, (text, _)) in formulas.iter().enumerate() {
        sheet.set_cell(CellRef::new(row as u32, 7), formula(text));
    }
}

/// `sheet` in a file of an English Excel, in the same one opened with the
/// setting, and in a file of a Dutch Excel gives `expected` in column H.
fn assert_same_in_every_language(sheet: Sheet, expected: &[(&str, f64)]) {
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    let bytes = packaged(&model, "Worksheets");
    for (reading, workbook) in [
        (
            "English",
            Workbook::open_recalculated(&bytes, OPTIONS).unwrap(),
        ),
        ("the setting", open_in_dutch(&bytes)),
        (
            "a Dutch file",
            Workbook::open_recalculated(&packaged(&model, "Werkbladen"), OPTIONS).unwrap(),
        ),
    ] {
        for (row, (text, value)) in expected.iter().enumerate() {
            let found = self::value(&workbook, CellRef::new(row as u32, 7));
            let value = CellValue::Number { value: *value };
            assert_eq!(found, value, "{reading}: {text}");
        }
    }
}

#[test]
fn the_same_letters_are_the_same_in_every_language() {
    let mut sheet = Sheet::new("Blad1");
    for (row, letters) in ["12.345", "2,125", "1,500", "WAAR", "#N/B", "31-7-2023"]
        .into_iter()
        .enumerate()
    {
        let text = CellValue::Text {
            value: letters.into(),
        };
        for (col, value) in [(0, text), (1, CellValue::Number { value: 1.0 })] {
            let cell = Cell {
                value,
                ..Default::default()
            };
            sheet.set_cell(CellRef::new(row as u32, col), cell);
        }
    }
    formulas_in_h(&mut sheet, &LETTERS);
    assert_same_in_every_language(sheet, &LETTERS);
}

#[test]
fn a_condition_in_an_array_constant_is_written_as_one_alone() {
    let formulas = [
        "COUNTIF(A1:A2,\">=1.500\")",
        "SUM(COUNTIF(A1:A2,{\">=1.500\"}))",
        "SUM(COUNTIF(A1:A2,{\">=1.500\",\">9E9\"}))",
    ];
    let mut sheet = Sheet::new("Blad1");
    for (row, value) in [1.5, 1500.0].into_iter().enumerate() {
        let cell = Cell {
            value: CellValue::Number { value },
            ..Default::default()
        };
        sheet.set_cell(CellRef::new(row as u32, 0), cell);
    }
    formulas_in_h(&mut sheet, &formulas.map(|text| (text, 0.0)));
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    for (heading, expected) in [("Werkbladen", 1.0), ("Worksheets", 2.0)] {
        let bytes = packaged(&model, heading);
        let workbook = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
        for (row, text) in formulas.iter().enumerate() {
            let found = value(&workbook, CellRef::new(row as u32, 7));
            assert_eq!(found, CellValue::Number { value: expected }, "{text}");
        }
    }
}

#[test]
fn an_application_can_go_back_to_english() {
    let bytes = package("Worksheets");
    let mut told = open_in_dutch(&bytes);
    told.show_formulas_in("en", OPTIONS);
    assert_counts(&told, 2);
    let mut typed = open_in_dutch(&bytes);
    set(&mut typed, "L1", "1");
    assert_counts(&typed, 1);
    let english = FormatConventions {
        formula_locale: Some("en".into()),
        ..Default::default()
    };
    let result = typed
        .edit_cell_with_separators(
            SHEET,
            at("L1"),
            "2",
            OPTIONS,
            ProtectedSheets::Refuse,
            &english,
        )
        .unwrap();
    assert_counts(&typed, 2);
    assert!(
        result
            .changed
            .iter()
            .any(|address| address.cell == at("H1"))
    );
}

#[test]
fn a_condition_joined_from_a_number_is_the_same_in_every_language() {
    let mut sheet = Sheet::new("Blad1");
    let columns: [(&str, &[f64]); 3] = [
        ("A1", &[0.25, 0.375, 1.0, 1.125, 1.5, 1500.0]),
        ("B1", &[0.375, 1.125, 1.5, 0.00001, 0.025, 45138.0, 45139.0]),
        ("C2", &[1.0, 1.125, 2.0]),
    ];
    for (first, numbers) in columns {
        let CellRef { row, col, .. } = at(first);
        for (offset, &value) in numbers.iter().enumerate() {
            sheet.set_cell(
                CellRef::new(row + offset as u32, col),
                Cell {
                    value: CellValue::Number { value },
                    ..Default::default()
                },
            );
        }
    }
    for (address, text) in [("C1", "\"n\""), ("D1", "\"n\""), ("D2", "\">=\"&B2")] {
        sheet.set_cell(at(address), formula(text));
    }
    formulas_in_h(&mut sheet, &JOINED);
    assert_same_in_every_language(sheet, &JOINED);
}

#[test]
fn workbooks_of_one_model_do_not_share_the_language_of_an_application() {
    let model = model();
    let [mut typed, mut other] = [0, 1].map(|_| Workbook::from_model(model.clone()).unwrap());
    enter_in_dutch(&mut typed, "L1", "1");
    other.recalculate_all(OPTIONS);
    assert_counts(&typed, 1);
    assert_counts(&other, 2);
}

#[test]
fn peers_of_a_dutch_file_agree() {
    let bytes = package("Werkbladen");
    let mut left = Workbook::open_collaborative_recalculated(&bytes, 1, OPTIONS).unwrap();
    let mut right = Workbook::open_collaborative_recalculated(&bytes, 2, OPTIONS).unwrap();
    set(&mut left, "A2", "1");
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right.apply_update_v1(&update, OPTIONS).unwrap();
    for workbook in [&left, &right] {
        let count = value(workbook, CellRef::new(0, 7));
        assert_eq!(count, CellValue::Number { value: 4.0 });
    }
    left.undo(OPTIONS).unwrap();
    assert_counts(&left, 0);
}

fn from_snapshot(workbook: &Workbook) -> Workbook {
    let budget = SnapshotBudget::new(1_000, 1024 * 1024).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(workbook, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(workbook).unwrap() {
        builder.push(&chunk).unwrap();
        builder.advance(budget).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    builder.finish().unwrap().into_parts().0
}

fn from_checkpoint(mut workbook: Workbook) -> Workbook {
    set(&mut workbook, "L1", "1");
    let checkpoint = workbook.recovery_checkpoint(1, None).unwrap();
    Workbook::restore_recovery_checkpoint(&checkpoint)
        .unwrap()
        .0
}

#[test]
fn a_restored_dutch_file_stays_dutch() {
    let bytes = package("Werkbladen");
    let workbook = Workbook::open_recalculated(&bytes, OPTIONS).unwrap();
    assert_still_dutch(from_snapshot(&workbook));
    let hydration = workbook.peer_hydration_json().unwrap();
    let hydrated = Workbook::open_with_peer_hydration_json(&bytes, &hydration);
    assert_still_dutch(hydrated.unwrap());
    assert_still_dutch(from_checkpoint(workbook));
}

#[test]
fn the_language_of_an_application_goes_to_nobody_else() {
    let workbook = open_in_dutch(&package("Worksheets"));
    let budget = SnapshotBudget::new(1_000, 1024 * 1024).unwrap();
    assert!(WorkbookSnapshotEncoder::new(&workbook, None, budget).is_err());
    assert!(workbook.peer_hydration_json().is_err());
    assert_still_dutch(from_checkpoint(workbook));
}

#[test]
fn a_saved_dutch_file_opens_dutch() {
    let mut workbook = Workbook::open_recalculated(&package("Werkbladen"), OPTIONS).unwrap();
    set(&mut workbook, "L1", "1");
    let saved = workbook.save().unwrap();
    assert_counts(&Workbook::open_recalculated(&saved, OPTIONS).unwrap(), 0);
}
