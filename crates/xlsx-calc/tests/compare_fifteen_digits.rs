//! The comparison operators take two numbers at fifteen significant digits, as
//! excel does. lookups, criteria and sorting compare every bit.

use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRef, CellValue, Sheet, Workbook};

fn eval_with(cells: &[(&str, &str)], formula: &str) -> CellValue {
    let mut sheet = Sheet::new("Sheet1");
    for (at, formula) in cells.iter().chain([&("Z1", formula)]) {
        sheet.set_cell(
            CellRef::parse_a1(at).unwrap(),
            Cell {
                formula: Some((*formula).into()),
                ..Cell::default()
            },
        );
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    let at = CellRef::parse_a1("Z1").unwrap();
    book.sheets[0].cell(at).unwrap().value.clone()
}

fn is(cases: &[(&str, bool)]) {
    for (formula, want) in cases {
        let got = eval_with(&[], formula);
        assert_eq!(got, CellValue::Bool { value: *want }, "{formula}");
    }
}

/// values as Excel stores them, on both sides of the fifteenth digit.
#[test]
fn numbers_equal_at_fifteen_digits_match_the_values_excel_stores() {
    is(&[
        ("0.1*3=0.3", true),
        ("0.1+0.2+0.3=0.6", true),
        ("(0.1*3)/3=0.1", true),
        ("1.11111111111111=1.1111111111111", false),
    ]);
}

/// the other operators, by the same rule.
#[test]
fn every_operator_follows_the_same_rule() {
    is(&[
        ("0.1*3<>0.3", false),
        ("0.1*3>0.3", false),
        ("0.1*3>=0.3", true),
        ("0.1*3<=0.3", true),
        ("0.3<0.1*3", false),
        ("-0.1*3=-0.3", true),
    ]);
}

#[test]
fn a_difference_within_fifteen_digits_counts() {
    is(&[
        ("45000+1/86400=45000", false),
        ("45000+1/86400>45000", true),
        ("1000000000000.01=1000000000000.02", false),
        ("1000000000000.01<1000000000000.02", true),
        ("0.3=0.300000000000001", false),
        ("123456789012345=123456789012346", false),
        ("0=1E-300", false),
        ("1E-300=1.00000000000001E-300", false),
    ]);
}

#[test]
fn text_booleans_and_blanks_compare_by_their_kind() {
    is(&[
        ("\"0.3\"=0.3", false),
        ("\"a\"=\"A\"", true),
        ("TRUE=1", false),
        ("A1=0", true),
        ("A1=\"\"", true),
        ("A1=FALSE", true),
    ]);
}

#[test]
fn lookups_and_criteria_still_compare_every_bit() {
    let cells = [("A1", "0.1*3"), ("A2", "0.7")];
    for (formula, want) in [
        ("IFNA(MATCH(0.3,A1:A2,0),0)", 0.0),
        ("IFNA(VLOOKUP(0.3,A1:A2,1,FALSE),0)", 0.0),
        ("XLOOKUP(0.3,A1:A2,A1:A2,0)", 0.0),
        ("IFNA(XMATCH(0.3,A1:A2),0)", 0.0),
        ("COUNTIF(A:A,0.3)", 0.0),
        ("COUNTIFS(A1:A2,0.3)", 0.0),
        ("SUMIF(A1:A2,0.3)", 0.0),
        ("SUMIFS(A1:A2,A1:A2,0.3)", 0.0),
        ("SUMPRODUCT(--(A1:A2=0.3))", 1.0),
        ("SUMPRODUCT((A1:A2=0.3)*A1:A2)", 0.1 * 3.0),
    ] {
        assert_eq!(
            eval_with(&cells, formula),
            CellValue::Number { value: want },
            "{formula}"
        );
    }
}

/// a difference is no comparison: beside one, in `IF`, in lookups, criteria and
/// sorting every digit counts.
#[test]
fn every_digit_counts_where_nothing_is_compared_by_an_operator() {
    let cells = [("A1", "0.1*3"), ("A2", "0.3"), ("B1", "1"), ("B2", "2")];
    for (formula, want) in [
        ("IF(A1=A2,1,0)", 1.0),
        ("IF(A1-A2,1,0)", 1.0),
        ("IF((A1-A2)=0,1,0)", 0.0),
        ("MATCH(0.3,A1:A2,0)", 2.0),
        ("XMATCH(0.3,A1:A2)", 2.0),
        ("VLOOKUP(0.3,A1:B2,2,FALSE)", 2.0),
        ("COUNTIF(A1:A2,0.3)", 1.0),
        ("COUNTIF(A1:A2,\">0.3\")", 1.0),
        ("SUMIF(A1:A2,0.3,B1:B2)", 2.0),
        ("INDEX(SORTBY(B1:B2,A1:A2),1)", 2.0),
    ] {
        assert_eq!(
            eval_with(&cells, formula),
            CellValue::Number { value: want },
            "{formula}"
        );
    }
}
