//! ROUND takes its operand at 15 significant digits, as excel does, then rounds
//! half away from zero in decimal; INT, ROUNDUP, ROUNDDOWN and TRUNC take their
//! number so, FLOOR and CEILING the quotient. expected values come from excel's cached
//! results where noted, otherwise from a python decimal oracle: the exact
//! binary value rounded half up to 15 significant digits, then half up at
//! `digits` decimals. literals past 15 significant digits are built by
//! arithmetic, since a literal keeps only 15.

use xlsx_calc::rebuild_and_recalc_all;
use xlsx_model::{Cell, CellRef, CellValue, ErrorValue, Sheet, Workbook};

fn eval(formula: &str) -> CellValue {
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            formula: Some(formula.into()),
            ..Cell::default()
        },
    );
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    rebuild_and_recalc_all(&mut book, None);
    book.sheets[0]
        .cell(CellRef::parse_a1("A1").unwrap())
        .unwrap()
        .value
        .clone()
}

fn exact(cases: &[(&str, f64)]) {
    for (formula, want) in cases {
        match eval(formula) {
            CellValue::Number { value } => assert!(
                value.to_bits() == want.to_bits() || (value == 0.0 && *want == 0.0),
                "{formula}: {value:e} vs {want:e}"
            ),
            other => panic!("{formula}: expected {want:e}, got {other:?}"),
        }
    }
}

#[test]
fn round_of_a_sixteen_digit_operand_matches_excels_cache() {
    exact(&[
        ("ROUND(1000000000000000+0.75,0)", 1e15),
        ("FLOOR.MATH(1000000000000000+0.75)", 1e15),
        ("CEILING.MATH(-1000000000000000-0.75)", -1e15),
    ]);
}

#[test]
fn mround_and_int_keep_the_binary_operand_as_excel_does() {
    exact(&[
        ("MROUND(2^53,3)", 9_007_199_254_740_992.0),
        ("INT(2^53+1)", 9_007_199_254_740_992.0),
    ]);
}

#[test]
fn decimal_ties_round_away_from_zero() {
    exact(&[
        ("ROUND(2.675,2)", 2.68),
        ("ROUND(-2.675,2)", -2.68),
        ("ROUND(1.005,2)", 1.01),
        ("ROUND(-1.005,2)", -1.01),
        ("ROUND(0.285,2)", 0.29),
        ("ROUND(-0.285,2)", -0.29),
        ("ROUND(1.45,1)", 1.5),
        ("ROUND(-4.35,1)", -4.4),
        ("ROUND(8.345,2)", 8.35),
        ("ROUND(-8.345,2)", -8.35),
    ]);
}

#[test]
fn negative_operands_mirror_positive_ones() {
    exact(&[
        ("ROUND(-2.5,0)", -3.0),
        ("ROUND(-0.5,0)", -1.0),
        ("ROUND(-0.4,0)", 0.0),
        ("ROUND(-1234.5678,-2)", -1200.0),
        ("ROUND(-0.0000123456789012345,18)", -1.2345678901235e-5),
        ("ROUND(-123456789012344-0.5,0)", -123_456_789_012_345.0),
        ("ROUND(-(2-2^-52)*2^1023,-300)", -1.797_693_13e308),
        ("ROUND(-1E-200,200)", -1e-200),
        ("ROUND(-1E-200,199)", 0.0),
    ]);
}

#[test]
fn operands_within_an_ulp_of_a_tie_round_on_their_fifteen_digit_value() {
    exact(&[
        ("ROUND(0.5-2^-54,0)", 1.0),
        ("ROUND(2.5-2^-51,0)", 3.0),
        ("ROUND(2.5+2^-51,0)", 3.0),
        ("ROUND(320.5-4E-13,0)", 321.0),
        ("ROUND(-2.5+2^-51,0)", -3.0),
        ("ROUND(123456789012344+0.5,0)", 123_456_789_012_345.0),
        ("ROUND(1000000000000000+0.5,0)", 1e15),
    ]);
}

#[test]
fn tiny_operands_round_exactly() {
    exact(&[
        ("ROUND(1E-300,300)", 1e-300),
        ("ROUND(1E-300,301)", 1e-300),
        ("ROUND(1.5E-300,300)", 2e-300),
        ("ROUND(1.23456789012345E-300,310)", 1.234_567_890_1e-300),
        ("ROUND(2.5E-308,308)", 3e-308),
        ("ROUND(1E-300,-5)", 0.0),
    ]);
}

#[test]
fn huge_operands_round_exactly() {
    exact(&[
        ("ROUND(9.99999999999999E+307,-307)", 1e308),
        ("ROUND(5E+307,-308)", 1e308),
        ("ROUND(9E+307,-309)", 0.0),
        ("ROUND((2-2^-52)*2^1023,-300)", 1.797_693_13e308),
        ("ROUND(1E+200,-199)", 1e200),
        ("ROUND(1.5E+22,-22)", 2e22),
        ("ROUND(1E+19+2048,-3)", 1e19),
    ]);
}

/// an operand already exact at `digits` comes back unchanged, so integers of
/// 16 or more digits keep their last digit, as `MROUND(2^53,3)` and
/// `INT(2^53+1)` keep 2^53 in excel.
#[test]
fn operands_exact_at_digits_are_kept() {
    exact(&[
        ("ROUND(2^53,0)", 9_007_199_254_740_992.0),
        ("ROUND(2^53+2,0)", 9_007_199_254_740_994.0),
        ("ROUND(-(2^53),0)", -9_007_199_254_740_992.0),
        ("ROUND(1E+16+2,0)", 10_000_000_000_000_002.0),
        ("ROUND(1000000000000000+0.75,2)", 1e15 + 0.75),
        ("ROUND((2-2^-52)*2^1023,0)", f64::MAX),
        ("ROUND((2-2^-52)*2^1023,1)", f64::MAX),
        ("ROUND(0.5,0)", 1.0),
        ("ROUND(2.5,0)", 3.0),
    ]);
}

#[test]
fn digits_past_fifteen_keep_the_fifteen_digit_value() {
    exact(&[
        ("ROUND(0.1+0.2,15)", 0.3),
        ("ROUND(0.1+0.2,16)", 0.3),
        ("ROUND(0.1+0.2,17)", 0.3),
        ("ROUND(1/3,20)", 0.333_333_333_333_333),
        ("ROUND(1+2^-52,15)", 1.0),
    ]);
}

/// values as Excel stores them.
#[test]
fn directional_rounding_and_multiples_match_the_values_excel_stores() {
    exact(&[
        ("ROUNDUP(0.1+0.2,1)", 0.3),
        ("ROUNDDOWN(1-0.9,1)", 0.1),
        ("ROUNDUP(1/3,15)", 0.333_333_333_333_333),
        ("ROUNDUP(1/3,16)", 0.333_333_333_333_333),
        ("ROUNDDOWN(1/3,20)", 0.333_333_333_333_333),
        ("ROUNDUP(7.123,10000000)", 7.123),
        ("ROUNDDOWN(7.123,-10000000)", 0.0),
        ("TRUNC(123456789,1000)", 123_456_789.0),
        ("TRUNC(5,9.99999E+307)", 5.0),
        ("FLOOR(7.1,0.1)", 7.100_000_000_000_000_5),
        ("FLOOR(-7.1,-0.1)", -7.100_000_000_000_000_5),
        ("FLOOR(-7.1,0.1)", -7.100_000_000_000_000_5),
        ("CEILING(-7.1,0.1)", -7.100_000_000_000_000_5),
        ("FLOOR(-1000,0.21)", -1000.02),
        ("CEILING(-1000,0.21)", -999.81),
        ("CEILING(-7.9,1E-12)", -7.899_999_999_999_999_5),
        ("ROUNDDOWN(2.99999,1)", 2.9),
        ("FLOOR(TIME(14,30,0),1E-12)", 0.604_166_666_665_999_9),
        ("CEILING(TIME(14,30,0),1E-12)", 0.604_166_666_667),
        ("FLOOR(9999999999999,0.21)", 9_999_999_999_998.82),
        ("CEILING(9999999999999,0.21)", 9_999_999_999_999.03),
        ("CEILING(9999999999999,7)", 10_000_000_000_004.0),
        (
            "CEILING.MATH(0.1,0.0999999999999996)",
            0.099_999_999_999_999_6,
        ),
        ("CEILING.MATH(3.1,3.09999999999999)", 3.099_999_999_999_99),
        (
            "FLOOR.MATH(-1.1,0.0999999999999996)",
            -1.099_999_999_999_995_6,
        ),
    ]);
    assert_eq!(
        eval("ROUNDUP(7.123,-10000000)"),
        CellValue::Error {
            value: ErrorValue::Num
        }
    );
}

/// the examples of microsoft's pages on the five functions.
#[test]
#[allow(clippy::approx_constant)]
fn directional_rounding_and_multiples_match_microsofts_examples() {
    exact(&[
        ("ROUNDUP(3.2,0)", 4.0),
        ("ROUNDUP(76.9,0)", 77.0),
        ("ROUNDUP(3.14159,3)", 3.142),
        ("ROUNDUP(-3.14159,1)", -3.2),
        ("ROUNDUP(31415.92654,-2)", 31500.0),
        ("ROUNDDOWN(3.2,0)", 3.0),
        ("ROUNDDOWN(76.9,0)", 76.0),
        ("ROUNDDOWN(3.14159,3)", 3.141),
        ("ROUNDDOWN(-3.14159,1)", -3.1),
        ("ROUNDDOWN(31415.92654,-2)", 31400.0),
        ("TRUNC(8.9)", 8.0),
        ("TRUNC(-8.9)", -8.0),
        ("TRUNC(0.45)", 0.0),
        ("FLOOR(3.7,2)", 2.0),
        ("FLOOR(-2.5,-2)", -2.0),
        ("FLOOR(1.58,0.1)", 1.5),
        ("FLOOR(0.234,0.01)", 0.23),
        ("CEILING(2.5,1)", 3.0),
        ("CEILING(-2.5,-2)", -4.0),
        ("CEILING(-2.5,2)", -2.0),
        ("CEILING(1.5,0.1)", 1.5),
        ("CEILING(0.234,0.01)", 0.24),
    ]);
}

/// microsoft: "an exact multiple of significance" is not rounded.
/// calculated numbers that are whole, or have few decimals, only at fifteen
/// digits. the first four are results excel gave or stored.
#[test]
fn a_calculated_number_is_taken_at_fifteen_digits_before_it_is_cut() {
    exact(&[
        ("INT((0.1+0.7)*10)", 8.0),
        ("TRUNC(8.94-8,2)", 0.94),
        ("ROUNDDOWN(8.94-8,2)", 0.94),
        ("ROUNDDOWN(2-0.000000000000005,14)", 1.99999999999999),
        ("INT((TIME(8,34,0)-TIME(7,45,0))*1440)", 49.0),
        ("INT((TIME(7,1,15)-TIME(6,0,0))*86400)", 3675.0),
        ("INT(-(0.1+0.2)*10)", -3.0),
        ("INT(-8-0.000000000000002)", -8.0),
        ("TRUNC((0.1+0.7)*10)", 8.0),
        ("ROUNDDOWN(-(8.94-8),2)", -0.94),
        ("ROUNDUP(8.81-8,2)", 0.81),
        ("ROUNDUP(-(8.81-8),2)", -0.81),
    ]);
}

/// one step lower at the fifteenth digit is a rest that counts.
#[test]
fn a_rest_at_the_fifteenth_digit_is_still_cut() {
    exact(&[
        ("INT(7.99999999999999)", 7.0),
        ("INT(1234567890-0.00001)", 1_234_567_889.0),
        ("INT(-8.00000000000001)", -9.0),
        ("TRUNC(0.939999999999999,2)", 0.93),
        ("ROUNDUP(0.940000000000001,2)", 0.95),
        ("INT(0.00000000000001)", 0.0),
        ("INT(-0.00000000000001)", -1.0),
    ]);
}

/// from 10^14 on fifteen digits hold no decimals. no value excel stored shows
/// what it does there, so INT cuts the number as it is.
#[test]
fn int_cuts_numbers_with_fifteen_whole_digits_as_they_are() {
    exact(&[
        ("INT(123456789012345+0.75)", 123_456_789_012_345.0),
        ("INT(-123456789012345-0.25)", -123_456_789_012_346.0),
    ]);
}

#[test]
fn numbers_that_need_no_rounding_are_kept() {
    let mut wrong = Vec::new();
    let mut keeps = |formula: String, want: f64| match eval(&formula) {
        CellValue::Number { value } if (value - want).abs() < 1e-9 => {}
        other => wrong.push(format!("{formula}: {other:?}")),
    };
    for cents in 1..=1000 {
        let amount = format!("{}.{:02}", cents / 100, cents % 100);
        let want: f64 = amount.parse().unwrap();
        for sign in ["", "-"] {
            let want = if sign.is_empty() { want } else { -want };
            keeps(format!("ROUNDUP({sign}{amount},2)"), want);
            keeps(format!("ROUNDDOWN({sign}{amount},2)"), want);
            keeps(format!("TRUNC({sign}{amount},2)"), want);
            keeps(format!("FLOOR({sign}{amount},{sign}0.01)"), want);
            keeps(format!("CEILING({sign}{amount},{sign}0.01)"), want);
            if cents % 5 == 0 {
                keeps(format!("FLOOR({sign}{amount},{sign}0.05)"), want);
                keeps(format!("CEILING({sign}{amount},{sign}0.05)"), want);
            }
        }
    }
    keeps("SUMPRODUCT(ROUNDDOWN({19.99;4.35;0.29},2))".into(), 24.63);
    let shown = &wrong[..wrong.len().min(8)];
    assert!(wrong.is_empty(), "{} wrong: {shown:?}", wrong.len());
}

/// fifteen digits hold no rest at 10^15 and beyond, so the quotient is kept.
#[test]
fn a_quotient_past_fifteen_digits_is_kept() {
    exact(&[
        ("FLOOR(125000000000001,0.125)", 125_000_000_000_001.0),
        ("FLOOR(125000000000001+0.0625,0.125)", 125_000_000_000_001.0),
        ("CEILING(125000000000001,0.125)", 125_000_000_000_001.0),
        ("FLOOR.MATH(125000000000001,0.125)", 125_000_000_000_001.0),
        ("FLOOR(99999999999999.9,0.05)", 99_999_999_999_999.9),
        ("FLOOR(2^1023-2^970,0.5)", 2f64.powi(1023) - 2f64.powi(970)),
        ("ROUNDDOWN(125000000000001+0.5,1)", 125_000_000_000_001.5),
        ("ROUNDDOWN(2^60,-2)", 1.152_921_504_606_847e18),
        ("TRUNC(0.12,23)", 0.12),
        ("ROUNDUP(0.12,300)", 0.12),
    ]);
}

/// the same rule carried on: no value stored by excel is known for these
/// lines. the closest stored rest is FLOOR(9999999999999,0.21) above.
#[test]
fn a_rest_within_fifteen_digits_still_rounds() {
    exact(&[
        ("ROUNDUP(2.0000001,0)", 3.0),
        ("ROUNDUP(-2.0000001,0)", -3.0),
        ("ROUNDUP(2.00000000000001,0)", 3.0),
        ("ROUNDUP(1.001,2)", 1.01),
        ("ROUNDUP(12345678901.234,2)", 12_345_678_901.24),
        ("ROUNDUP(701,-2)", 800.0),
        ("ROUNDDOWN(1.9999999,0)", 1.0),
        ("ROUNDDOWN(1.99999999999999,0)", 1.0),
        ("TRUNC(-1.99999999999999)", -1.0),
        ("CEILING(1.00000000000001,1)", 2.0),
        ("CEILING(0.0501,0.05)", 0.1),
        ("FLOOR(0.0999,0.05)", 0.05),
        ("FLOOR(0.99999999999999,1/3)", 2.0 / 3.0),
        ("CEILING(1.00000000000001,1/3)", 4.0 / 3.0),
    ]);
}

#[test]
fn whole_numbers_past_fifteen_digits_are_kept() {
    exact(&[
        ("ROUNDUP(2^53,0)", 9_007_199_254_740_992.0),
        ("ROUNDDOWN(-(2^53),2)", -9_007_199_254_740_992.0),
        ("TRUNC(2^53)", 9_007_199_254_740_992.0),
        ("FLOOR(2^53,1)", 9_007_199_254_740_992.0),
        ("CEILING(2^53,2)", 9_007_199_254_740_992.0),
        ("ROUNDUP(100000000000000,2)", 1e14),
        ("ROUNDUP(700,-2)", 700.0),
    ]);
}
