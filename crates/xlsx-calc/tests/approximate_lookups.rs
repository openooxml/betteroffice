use xlsx_calc::{EvalContext, evaluate, evaluate_array, parse_formula};
use xlsx_model::{Cell, CellProvider, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn na() -> CellValue {
    CellValue::Error {
        value: ErrorValue::NA,
    }
}

fn grid(keys: &[CellValue]) -> Workbook {
    let mut sheet = Sheet::new("Version");
    for (i, value) in keys.iter().enumerate() {
        for at in [CellRef::new(i as u32, 0), CellRef::new(0, i as u32 + 2)] {
            sheet.set_cell(
                at,
                Cell {
                    value: value.clone(),
                    ..Cell::default()
                },
            );
        }
        sheet.set_cell(
            CellRef::new(i as u32, 1),
            Cell {
                value: n(i as f64 + 101.0),
                ..Cell::default()
            },
        );
    }
    for at in [CellRef::new(41, 0), CellRef::new(0, 43)] {
        sheet.set_cell(
            at,
            Cell {
                style: Some(0),
                ..Cell::default()
            },
        );
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    workbook
}

fn check(keys: &[CellValue], cases: &[(&str, CellValue)]) {
    let workbook = grid(keys);
    for (formula, expected) in cases {
        let expression = parse_formula(formula).unwrap();
        assert_eq!(
            evaluate(&expression, &EvalContext::new(&workbook, SheetId(0))),
            *expected,
            "scalar: {formula}"
        );
        assert_eq!(
            evaluate_array(&expression, &EvalContext::new(&workbook, SheetId(0))).into_scalar(),
            *expected,
            "array: {formula}"
        );
    }
}

#[test]
fn vlookup_numeric_keys_before_styled_blanks() {
    check(
        &[n(1.0), n(2.0), n(3.0), n(5.0), n(8.7)],
        &[("VLOOKUP(99999,Version!A:A,1)", n(8.7))],
    );
}

#[test]
fn match_ascending_keys_before_styled_blanks() {
    check(&[n(1.0), n(2.0), n(8.7)], &[("MATCH(99999,A:A,1)", n(3.0))]);
}

#[test]
fn approximate_keys_with_interleaved_blanks_keep_original_positions() {
    check(
        &[CellValue::Empty, n(-3.0), CellValue::Empty, n(2.0), n(8.7)],
        &[
            ("VLOOKUP(3,A1:B5,2)", n(104.0)),
            ("HLOOKUP(3,C1:G1,1)", n(2.0)),
            ("MATCH(-1,A1:A5,1)", n(2.0)),
            ("MATCH(3,A1:A5,1)", n(4.0)),
            ("LOOKUP(3,A1:A5,B1:B5)", n(104.0)),
            ("MATCH(3,VSTACK(A1:A5),1)", n(4.0)),
        ],
    );
}

#[test]
fn approximate_text_keys_before_blanks() {
    check(
        &[t("apple"), t("pear")],
        &[
            ("VLOOKUP(\"zebra\",A:A,1)", t("pear")),
            ("HLOOKUP(\"zebra\",C1:AR1,1)", t("pear")),
            ("MATCH(\"zebra\",A:A,1)", n(2.0)),
            ("LOOKUP(\"zebra\",A1:A42)", t("pear")),
        ],
    );
}

#[test]
fn approximate_value_below_first_key_is_na() {
    check(
        &[CellValue::Empty, n(2.0), n(8.7)],
        &[
            ("VLOOKUP(1,A:A,1)", na()),
            ("HLOOKUP(1,C1:AR1,1)", na()),
            ("MATCH(1,A:A,1)", na()),
            ("LOOKUP(1,A1:A42)", na()),
        ],
    );
}

#[test]
fn match_descending_negative_keys_before_blanks() {
    check(
        &[n(-1.0), CellValue::Empty, n(-3.0), n(-8.7)],
        &[
            ("MATCH(-99999,A:A,-1)", n(4.0)),
            ("MATCH(-2,A:A,-1)", n(1.0)),
            ("MATCH(0,A:A,-1)", na()),
            ("MATCH(-99999,VSTACK(A1:A42),-1)", n(4.0)),
        ],
    );
}

#[test]
fn approximate_all_blank_column_is_na() {
    check(
        &[],
        &[
            ("VLOOKUP(99999,A:A,1)", na()),
            ("HLOOKUP(99999,C1:AR1,1)", na()),
            ("MATCH(99999,A:A,1)", na()),
            ("MATCH(-99999,A:A,-1)", na()),
            ("LOOKUP(99999,A1:A42)", na()),
        ],
    );
}

#[test]
fn approximate_lookups_skip_other_key_types() {
    check(
        &[
            t("header"),
            n(2.0),
            t("text"),
            n(8.7),
            CellValue::Bool { value: true },
        ],
        &[
            ("VLOOKUP(3,A:A,1)", n(2.0)),
            ("MATCH(99999,A:A,1)", n(4.0)),
            ("MATCH(3,VSTACK(A1:A5),1)", n(2.0)),
            ("LOOKUP(99999,A1:A42)", n(8.7)),
            ("MATCH(\"zebra\",A:A,1)", n(3.0)),
            ("MATCH(TRUE(),A:A,1)", n(5.0)),
        ],
    );
    check(
        &[t("header"), n(8.7), t("text"), n(2.0)],
        &[
            ("MATCH(3,A:A,-1)", n(2.0)),
            ("MATCH(3,VSTACK(A1:A5),-1)", n(2.0)),
        ],
    );
}

#[test]
fn binary_xmatch_skips_blanks_and_other_types() {
    check(
        &[t("header"), n(-3.0), CellValue::Empty, n(2.0), t("text")],
        &[
            ("XMATCH(-1,A1:A42,-1,2)", n(2.0)),
            ("XMATCH(0,A1:A42,-1,2)", n(2.0)),
        ],
    );
    check(
        &[t("header"), n(2.0), CellValue::Empty, n(-3.0), t("text")],
        &[("XMATCH(-1,A1:A42,1,-2)", n(2.0))],
    );
}

#[test]
fn binary_xlookup_skips_blanks_and_other_types() {
    let workbook = grid(&[n(-3.0), CellValue::Empty, n(2.0), t("text")]);
    for (formula, expected) in [
        ("XLOOKUP(-1,A1:A42,B1:B42,,-1,2)", n(101.0)),
        ("XLOOKUP(0,A1:A42,B1:B42,,-1,2)", n(101.0)),
        ("XLOOKUP(3,A1:A42,B1:B42,,1,2)", na()),
    ] {
        assert_eq!(
            evaluate_array(
                &parse_formula(formula).unwrap(),
                &EvalContext::new(&workbook, SheetId(0))
            )
            .into_scalar(),
            expected,
            "{formula}"
        );
    }
    let workbook = grid(&[n(2.0), CellValue::Empty, n(-3.0), t("text")]);
    assert_eq!(
        evaluate_array(
            &parse_formula("XLOOKUP(-1,A1:A42,B1:B42,,1,-2)").unwrap(),
            &EvalContext::new(&workbook, SheetId(0))
        )
        .into_scalar(),
        n(101.0)
    );
}

#[test]
fn blank_target_table_lookups_match_zero() {
    check(
        &[CellValue::Empty, n(-3.0), n(0.0), CellValue::Empty, n(2.0)],
        &[
            ("VLOOKUP(Z99,A1:B42,2)", n(103.0)),
            ("HLOOKUP(Z99,C1:AR1,1)", n(0.0)),
        ],
    );
}

#[test]
fn blank_target_match_ascending_keys_below_zero() {
    check(
        &[n(-3.0), CellValue::Empty, n(-1.0), n(2.0)],
        &[
            ("MATCH(Z99,A1:A42,1)", n(3.0)),
            ("MATCH(Z99,VSTACK(A1:A42),1)", n(3.0)),
        ],
    );
}

#[test]
fn blank_target_match_ascending_keys_above_zero_is_na() {
    check(
        &[
            CellValue::Empty,
            n(2.0),
            n(8.7),
            t(""),
            CellValue::Bool { value: false },
        ],
        &[
            ("MATCH(Z99,A1:A42,1)", na()),
            ("MATCH(Z99,VSTACK(A1:A42),1)", na()),
        ],
    );
}

#[test]
fn blank_target_match_descending_keys() {
    check(
        &[n(2.0), CellValue::Empty, n(1.0), n(-3.0)],
        &[
            ("MATCH(Z99,A1:A42,-1)", n(3.0)),
            ("MATCH(Z99,VSTACK(A1:A42),-1)", n(3.0)),
        ],
    );
}

#[test]
fn blank_target_lookup_matches_zero() {
    check(
        &[
            CellValue::Empty,
            n(-3.0),
            n(0.0),
            CellValue::Empty,
            t(""),
            CellValue::Bool { value: false },
        ],
        &[
            ("LOOKUP(Z99,A1:A42,B1:B42)", n(103.0)),
            ("LOOKUP(Z99,A1:B42)", n(103.0)),
        ],
    );
}

#[test]
fn blank_target_approximate_xmatch_finds_explicit_zero() {
    check(
        &[CellValue::Empty, n(-3.0), n(0.0), CellValue::Empty, n(2.0)],
        &[
            ("XMATCH(Z99,A1:A42,-1)", n(3.0)),
            ("XMATCH(Z99,A1:A42,1)", n(3.0)),
            ("XMATCH(Z99,A1:A42,-1,2)", n(3.0)),
        ],
    );
    check(
        &[n(2.0), CellValue::Empty, n(0.0), n(-3.0)],
        &[("XMATCH(Z99,A1:A42,1,-2)", n(3.0))],
    );
}

#[test]
fn blank_target_approximate_array_xlookup_finds_explicit_zero() {
    let workbook = grid(&[CellValue::Empty, n(-3.0), n(0.0), CellValue::Empty, n(2.0)]);
    for formula in [
        "XLOOKUP(Z99,A1:A42,B1:B42,,-1)",
        "XLOOKUP(Z99,A1:A42,B1:B42,,1)",
        "XLOOKUP(Z99,A1:A42,B1:B42,,-1,2)",
    ] {
        assert_eq!(
            evaluate_array(
                &parse_formula(formula).unwrap(),
                &EvalContext::new(&workbook, SheetId(0))
            )
            .into_scalar(),
            n(103.0),
            "{formula}"
        );
    }
}

#[test]
fn blank_target_exact_lookup_skips_blank_cells() {
    check(
        &[CellValue::Empty, n(0.0), n(2.0)],
        &[
            ("VLOOKUP(Z99,A1:B3,2,FALSE)", n(102.0)),
            ("HLOOKUP(Z99,C1:E1,1,FALSE)", n(0.0)),
            ("MATCH(Z99,A1:A3,0)", n(2.0)),
            ("MATCH(Z99,VSTACK(A1:A3),0)", n(1.0)),
            ("XMATCH(Z99,A1:A3,0)", n(2.0)),
            ("XLOOKUP(Z99,A1:A3,B1:B3)", n(102.0)),
        ],
    );
}

#[test]
fn exact_lookup_never_matches_a_blank_cell() {
    check(
        &[CellValue::Empty, n(2.0)],
        &[
            ("VLOOKUP(0,A1:B2,2,FALSE)", na()),
            ("HLOOKUP(0,C1:D1,1,FALSE)", na()),
            ("MATCH(0,A1:A2,0)", na()),
            ("MATCH(0,VSTACK(A1:A2),0)", n(1.0)),
            ("XMATCH(0,A1:A2,0,2)", na()),
            ("XLOOKUP(0,A1:A2,B1:B2)", na()),
        ],
    );
}

#[test]
fn xlookup_over_ranges_honours_its_modes() {
    let workbook = grid(&[
        n(1.0),
        n(3.0),
        n(1.0),
        t("pear"),
        n(3.0),
        CellValue::Empty,
        t("Plum"),
        n(10.0),
        t("10"),
    ]);
    let [refused, divided] =
        [ErrorValue::Value, ErrorValue::Div0].map(|value| CellValue::Error { value });
    for (key, rest, expected) in [
        ("1", ",,0,1", n(101.0)),
        ("1", ",,0,-1", n(103.0)),
        ("2", ",,-1", n(101.0)),
        ("2", ",,-1,-1", n(103.0)),
        ("2", ",,1", n(102.0)),
        ("2", ",,1,-1", n(105.0)),
        ("\"p*\"", ",,2", n(104.0)),
        ("\"p*\"", ",,2,-1", n(107.0)),
        ("\"1*\"", ",,2", n(109.0)),
        ("10", ",,2", n(108.0)),
        ("10", ",,0,2", n(108.0)),
        ("10", ",,0,-2", n(108.0)),
        ("9", ",,0,-1", na()),
        ("9", ",\"none\",0,-1", t("none")),
        ("2", ",,-1.9,\"-1\"", n(103.0)),
        ("1", ",,Z50,Z50", n(101.0)),
        ("9", ",1/0,0,-1", divided.clone()),
        ("1", ",,1/0", divided),
        ("1", ",,3", refused.clone()),
        ("1", ",,0,0", refused),
    ] {
        for ranges in ["A1:A9,B1:B9", "A:A,B:B"] {
            let formula = format!("XLOOKUP({key},{ranges}{rest})");
            let expression = parse_formula(&formula).unwrap();
            let context = EvalContext::new(&workbook, SheetId(0));
            assert_eq!(evaluate(&expression, &context), expected, "{formula}");
            assert_eq!(
                evaluate_array(&expression, &context).into_scalar(),
                expected,
                "{formula} as an array"
            );
        }
    }
}

#[test]
fn xlookup_from_the_end_skips_the_blank_tail_of_a_range() {
    let workbook = grid(&[n(1.0), n(2.0), n(1.0)]);
    let lookup = "XLOOKUP(1,A1:A1000000,B1:B1000000,,0,-1)";
    let expression = parse_formula(&format!("{lookup}+{lookup}")).unwrap();
    let context = EvalContext::new(&workbook, SheetId(0));
    assert_eq!(evaluate(&expression, &context), n(206.0));
}

#[test]
fn xlookup_from_the_end_asks_for_the_used_rows_past_a_long_blank_tail_only() {
    struct Plain {
        last: u32,
        asked: std::cell::Cell<u32>,
    }
    impl CellProvider for Plain {
        // the default answer of a source that cannot tell
        fn used_rows(&self, _sheet: SheetId) -> u32 {
            self.asked.set(self.asked.get() + 1);
            0
        }

        fn value(&self, _sheet: SheetId, at: CellRef) -> CellValue {
            match (at.row, at.col) {
                (1, 0) => n(2.0),
                (row, 0) if row == self.last => n(2.0),
                (row, 1) => n(f64::from(row) + 101.0),
                _ => CellValue::Empty,
            }
        }

        fn formula(&self, _sheet: SheetId, _at: CellRef) -> Option<&str> {
            None
        }

        fn sheet_id(&self, _name: &str) -> Option<SheetId> {
            None
        }
    }
    let expression = parse_formula("XLOOKUP(2,A1:A2000,B1:B2000,,0,-1)").unwrap();
    for (last, asked) in [(1_989, 0), (500, 1)] {
        let source = Plain {
            last,
            asked: Default::default(),
        };
        let context = EvalContext::new(&source, SheetId(0));
        assert_eq!(evaluate(&expression, &context), n(f64::from(last) + 101.0));
        assert_eq!(source.asked.get(), asked, "{last}");
    }

    // 1,100,000 cells, all that one formula may read
    let source = Plain {
        last: 549_999,
        asked: Default::default(),
    };
    let context = EvalContext::new(&source, SheetId(0));
    let ranges = "9,A1:A550000,B1:B550000";
    let formula = format!("XLOOKUP({ranges},XLOOKUP({ranges},\"none\",0,-1),0,-1)");
    let expression = parse_formula(&formula).unwrap();
    assert_eq!(evaluate(&expression, &context), t("none"));
}

#[test]
fn xlookup_wants_one_row_or_column_and_a_result_of_its_shape() {
    let workbook = grid(&[n(1.0), n(3.0), n(1.0), n(4.0)]);
    let context = EvalContext::new(&workbook, SheetId(0));
    for ranges in ["A1:A2,A1:B1", "A1:B1,B1:B2", "A1:B2,A3:B4", "A1:A2,B1:B3"] {
        for rest in ["", ",\"none\"", ",\"none\",-1", ",\"none\",0,-1"] {
            let formula = format!("XLOOKUP(2,{ranges}{rest})");
            let expression = parse_formula(&formula).unwrap();
            let expected = CellValue::Error {
                value: ErrorValue::Value,
            };
            assert_eq!(evaluate(&expression, &context), expected, "{formula}");
            assert_eq!(
                evaluate_array(&expression, &context).into_scalar(),
                expected,
                "{formula} as an array"
            );
        }
    }
}

#[test]
fn a_binary_xlookup_over_a_range_reads_from_the_start() {
    let workbook = grid(&[n(3.0), n(3.0), n(1.0)]);
    let context = EvalContext::new(&workbook, SheetId(0));
    for search in ["2", "-2"] {
        let formula = format!("XLOOKUP(3,A1:A3,B1:B3,,0,{search})");
        let expression = parse_formula(&formula).unwrap();
        assert_eq!(evaluate(&expression, &context), n(101.0), "{formula}");
    }
}

#[test]
fn xlookup_reads_a_mode_from_the_row_of_its_cell() {
    let workbook = grid(&[n(1.0), n(3.0), n(1.0)]);
    let expression = parse_formula("XLOOKUP(2,A1:A3,B1:B3,,A2:A3)").unwrap();
    let mut context = EvalContext::new(&workbook, SheetId(0));
    context.cell = Some(CellRef::new(2, 5));
    assert_eq!(evaluate(&expression, &context), n(102.0));
}

#[test]
fn wildcard_lookups_of_blank_and_error_keys() {
    let error = |value| CellValue::Error { value };
    let workbook = grid(&[
        error(ErrorValue::Div0),
        error(ErrorValue::NA),
        CellValue::Empty,
    ]);
    let context = EvalContext::new(&workbook, SheetId(0));
    let blank = parse_formula("XLOOKUP(,A1:A3,B1:B3,,2)").unwrap();
    assert_eq!(evaluate(&blank, &context), na());
    assert_eq!(evaluate_array(&blank, &context).into_scalar(), n(103.0));
    let failed = parse_formula("XMATCH(A1:A2,A2:A3,2)").unwrap();
    assert_eq!(evaluate_array(&failed, &context).into_scalar(), na());
}
