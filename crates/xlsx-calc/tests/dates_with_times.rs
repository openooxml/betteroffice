//! dates and times written as text, and the parts of TIME. the expected values
//! are what excel stored for these calls, unless a comment says otherwise.

use xlsx_calc::{EvalContext, evaluate, parse_formula};
use xlsx_model::{Cell, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn e(value: ErrorValue) -> CellValue {
    CellValue::Error { value }
}

/// `formula` beside A1, the text `8/8/2018 13:59`.
fn eval(formula: &str) -> CellValue {
    let mut sheet = Sheet::new("S");
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: t("8/8/2018 13:59"),
            ..Cell::default()
        },
    );
    let book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    evaluate(
        &parse_formula(formula).unwrap(),
        &EvalContext::new(&book, SheetId(0)),
    )
}

fn check(cases: &[(&str, CellValue)]) {
    for (formula, want) in cases {
        match (eval(formula), want) {
            (CellValue::Number { value }, CellValue::Number { value: want }) => {
                assert!((value - want).abs() < 1e-9, "{formula}: {value}");
            }
            (got, want) => assert_eq!(got, *want, "{formula}"),
        }
    }
}

#[test]
fn the_time_of_a_date_written_as_text_counts() {
    check(&[
        ("HOUR(\"7/18/2011 7:45\")", n(7.0)),
        ("HOUR(\"2020-01-02 7:45\")", n(7.0)),
        ("MINUTE(\"2020-01-02 7:45\")", n(45.0)),
        ("SECOND(\"2020-01-02 7:45:18\")", n(18.0)),
        ("HOUR(\"4 PM\")", n(16.0)),
        ("TEXT(A1,\"HH:mm\")", t("13:59")),
        ("DATEVALUE(\"2026-01-01 24:00:00\")", n(46_024.0)),
        ("DATEVALUE(\"2026-01-01 25:00:00\")", n(46_024.0)),
        ("DATEVALUE(\"25:00\")", n(1.0)),
        ("DATEVALUE(\"10:11:12\")", n(0.0)),
        ("DATEVALUE(\"4:48:18 PM\")", n(0.0)),
        (
            "DATEDIF(\"2026-01-01\",\"2026-01-01 24:00:00\",\"d\")",
            n(1.0),
        ),
        ("TIMEVALUE(\"2020-01-02\")", n(0.0)),
        ("TIMEVALUE(\"1.25\")", e(ErrorValue::Value)),
        ("TIMEVALUE(\"4 : 35\")", n(0.190_972_222_222_222_2)),
        ("TIMEVALUE(\"12 : 00 : 00\")", n(0.5)),
        ("TIMEVALUE(\"3 : 30 PM\")", n(0.645_833_333_333_333_4)),
        // by the same rules
        ("HOUR(A1)", n(13.0)),
        ("DATEVALUE(A1)", n(43_320.0)),
        ("HOUR(\"7/18/2011 4 PM\")", n(16.0)),
        ("YEAR(\"12/31/2025 24:00\")", n(2026.0)),
        ("TIMEVALUE(\"31/12/2018 3:00 PM\")", e(ErrorValue::Value)),
        ("HOUR(\"7/18/2011 7:75\")", e(ErrorValue::Value)),
        ("HOUR(\"soon PM\")", e(ErrorValue::Value)),
        ("HOUR(\"2024-03-05 12:00 UTC\")", e(ErrorValue::Value)),
        ("YEAR(\"2024-03-05 12:00 UTC\")", n(2024.0)),
        ("DATEVALUE(\"2024-03-05 12:00 UTC\")", n(45_356.0)),
        ("HOUR(\"PM\")", e(ErrorValue::Value)),
    ]);
}

/// the first three and the last are what excel stored.
#[test]
fn a_time_is_digits_and_a_meridiem_after_a_blank() {
    check(&[
        ("TIMEVALUE(\"3:00pm\")", e(ErrorValue::Value)),
        ("TIMEVALUE(\"12:00am\")", e(ErrorValue::Value)),
        ("DATEVALUE(\"2:00pm\")", e(ErrorValue::Value)),
        ("HOUR(\"1e1 PM\")", e(ErrorValue::Value)),
        ("HOUR(\"2024-03-05 1e1:00\")", e(ErrorValue::Value)),
        (
            "TEXT(\"2024-03-05 1e1:00\",\"HH:mm\")",
            t("2024-03-05 1e1:00"),
        ),
        (
            "TEXT(\"2024-03-05 +6:00\",\"HH:mm\")",
            t("2024-03-05 +6:00"),
        ),
        (
            "TEXT(\"2024-03-05\u{a0}6:00\",\"HH:mm\")",
            t("2024-03-05\u{a0}6:00"),
        ),
        ("YEAR(\"2024-03-05\u{a0}6:00\")", n(2024.0)),
        (
            "TIMEVALUE(\"4\"&REPT(\" \",32000)&\":35\")",
            e(ErrorValue::Value),
        ),
    ]);
}

#[test]
fn a_time_needs_no_year_and_no_day_after_the_last() {
    check(&[
        ("TIMEVALUE(\"1/1 12:00\")", n(0.5)),
        ("TIMEVALUE(\"1.1.2020 12:00\")", n(0.5)),
        ("TIMEVALUE(\"2/30 12:00\")", e(ErrorValue::Value)),
        ("DATEVALUE(\"9999-12-31 24:00\")", n(2_958_465.0)),
        ("DATEVALUE(\"1900-01-01 999999999999999999999:00\")", n(1.0)),
        ("TIMEVALUE(\"1/1 12:00\"&REPT(\" \",250))", n(0.5)),
        ("TIMEVALUE(\"9999-12-31 24:00\")", n(0.0)),
        ("YEAR(\"9999-12-31 24:00\")", n(9999.0)),
    ]);
}

#[test]
fn empty_text_is_no_time() {
    check(&[
        ("FLOOR(\"\",2)", e(ErrorValue::Value)),
        ("INT(\"\")", e(ErrorValue::Value)),
        ("GCD(\"\",10)", e(ErrorValue::Value)),
        ("DATEVALUE(\"\")", e(ErrorValue::Value)),
        // by the same rule
        ("INT(\"  \")", e(ErrorValue::Value)),
        ("HOUR(\"\")", e(ErrorValue::Value)),
        ("TIMEVALUE(\"\")", e(ErrorValue::Value)),
        ("TEXT(\"\",\"0\")", t("")),
    ]);
}

#[test]
fn a_time_below_zero_is_no_time() {
    check(&[
        ("HOUR(-1)", e(ErrorValue::Num)),
        ("MINUTE(-1)", e(ErrorValue::Num)),
        ("SECOND(-1)", e(ErrorValue::Num)),
        ("TIME(-12,0,0)", e(ErrorValue::Num)),
        ("TIME(-1,59,0)", e(ErrorValue::Num)),
        ("TIME(0,1,-61)", e(ErrorValue::Num)),
        ("TIME(0,0,-0.9)", e(ErrorValue::Num)),
        ("TIME(48,1439,86400)", e(ErrorValue::Num)),
        // by the same rules
        ("TIME(1,-30,0)", n(0.5 / 24.0)),
        ("TIME(25,0,0)", n(1.0 / 24.0)),
        ("TIME(0,32767,0)", n(32_767.0 / 1440.0 - 22.0)),
        ("TIME(0,32768,0)", e(ErrorValue::Num)),
    ]);
}

#[test]
fn the_parts_of_a_time_go_down_to_whole_numbers() {
    check(&[
        ("TIME(0.9,0,0)", n(0.0)),
        ("TIME(0,0.9,0)", n(0.0)),
        ("TIME(21,0.5,54)", n(0.875_625)),
        ("TIME(3,10,24.99)", n(0.132_222_222_222_222_2)),
        ("TIME(14,30,45.999)", n(0.604_687_5)),
        ("SECOND(TIME(14,30,45.999))", n(45.0)),
    ]);
}

#[test]
fn whole_days_go_after_the_division() {
    for (formula, want) in [
        (
            "TIMEVALUE(\"01/09/2019 08:30:00\")",
            0.354_166_666_664_241_35,
        ),
        (
            "TIMEVALUE(\"2020-01-02 13:14:15\")",
            0.551_562_499_997_089_6,
        ),
        ("TIME(24,2,3)", 0.001_423_611_111_111_000_6),
        ("TIME(32767,0,0)", 0.291_666_666_666_742_46),
    ] {
        assert_eq!(eval(formula), n(want), "{formula}");
    }
}

#[test]
fn days_without_years_are_whole_months_from_the_start_and_the_days_left() {
    check(&[
        ("DATEDIF(DATE(2008,1,1),DATE(2009,7,1),\"yd\")", n(182.0)),
        ("DATEDIF(1,2,\"abcd\")", e(ErrorValue::Num)),
        (
            "DATEDIF(\"1/1/2020\",\"1/1/2021\",\"Z\")",
            e(ErrorValue::Num),
        ),
    ]);
    for (start, end, want) in [
        ("2024,1,1", "2025,12,31", 365.0),
        ("2023,1,1", "2024,12,31", 364.0),
        ("2024,1,31", "2025,3,1", 29.0),
        ("2024,1,31", "2025,4,30", 90.0),
        ("2024,2,29", "2025,3,1", 0.0),
        ("2022,5,31", "2024,3,1", 275.0),
        ("2023,12,31", "2025,3,1", 60.0),
        ("2020,2,29", "2021,2,28", 365.0),
        ("2024,1,29", "2025,3,1", 31.0),
        ("1988,6,22", "2012,5,11", 323.0),
        ("2007,1,1", "2008,7,1", 181.0),
        // by the same rule: the last days excel knows
        ("9999,1,31", "9999,12,31", 334.0),
    ] {
        let formula = format!("DATEDIF(DATE({start}),DATE({end}),\"yd\")");
        assert_eq!(eval(&formula), n(want), "{formula}");
    }
}
