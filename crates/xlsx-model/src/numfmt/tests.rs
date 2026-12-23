use super::*;
use crate::value::ErrorValue;

fn num(v: f64) -> CellValue {
    CellValue::Number { value: v }
}

fn fv(v: f64, code: &str) -> String {
    format_value(&num(v), code, DateSystem::V1900).text
}

fn fv04(v: f64, code: &str) -> String {
    format_value(&num(v), code, DateSystem::V1904).text
}

fn color(v: f64, code: &str) -> Option<String> {
    format_value(&num(v), code, DateSystem::V1900).color
}

fn time_serial(secs: f64) -> f64 {
    secs / 86_400.0
}

#[test]
fn months_beside_a_day_use_the_genitive_in_long_dates() {
    let conventions: FormatConventions = serde_json::from_value(serde_json::json!({
        "decimal": ",", "group": " ", "dates": {
            "language": "ru", "shortDate": "dd.mm.yyyy", "longDate": "d mmmm yyyy", "time": "h:mm:ss",
            "months": vec!["февраль"; 12], "monthsGenitive": vec!["февраля"; 12]
        }
    }))
    .unwrap();
    for (code, expected) in [
        ("[$-F800]", "1 февраля 2026"),
        ("[$-FC19]d mmmm yyyy", "1 февраля 2026"),
        ("[$-419]mmmm yyyy", "февраль 2026"),
        ("mmmm", "февраль"),
        ("[$-FC22]d mmmm", "1 February"),
    ] {
        let formatted =
            format_value_with_separators(&num(46054.0), code, DateSystem::V1900, &conventions);
        assert_eq!(formatted.text, expected, "{code}");
    }
}

#[test]
fn language_tags_find_the_region_names() {
    for (language, tag, own) in [
        ("mk", "42F", true),
        ("hi", "439", true),
        ("ms", "43E", true),
        ("nb", "414", true),
        ("no", "414", true),
        ("no", "no-NO", true),
        ("nb", "no-NO", true),
        ("nn", "814", true),
        ("nn", "7814", true),
        ("lb", "46E", true),
        ("hr", "101A", true),
        ("sr", "241A", true),
        ("bs", "141A", true),
        ("fil", "464", true),
        ("ceb", "ceb-PH", true),
        ("ceb", "FFFF", false),
        ("sr", "41A", false),
        ("mk", "FFFF", false),
        ("mk", "42E", false),
    ] {
        let conventions: FormatConventions = serde_json::from_value(serde_json::json!({
            "decimal": ",", "group": ".", "dates": {
                "language": language, "shortDate": "d.m.yyyy", "longDate": "d mmmm yyyy",
                "time": "h:mm:ss", "months": vec!["name"; 12]
            }
        }))
        .unwrap();
        let code = format!("[$-{tag}]mmmm");
        let shown =
            format_value_with_separators(&num(46054.0), &code, DateSystem::V1900, &conventions);
        let expected = if own { "name" } else { "February" };
        assert_eq!(shown.text, expected, "{language} {tag}");
    }
}

#[test]
fn regional_date_tokens_preserve_literals_and_layout() {
    let conventions: FormatConventions = serde_json::from_value(serde_json::json!({
        "decimal": ",", "group": ".", "dates": {
            "language": "de", "shortDate": "d. m. yyyy.", "longDate": "dddd d mmmm",
            "time": "hh:mm:ss", "months": vec!["Äpfel"; 12],
            "weekdays": vec!["Sonntag"; 7], "weekdaysShort": vec!["So"; 7]
        }
    }))
    .unwrap();
    let render =
        |code| format_value_with_separators(&num(46054.0), code, DateSystem::V1900, &conventions);
    for (code, expected) in [
        ("[$-de-DE]ddd mmmmm", "So Ä"),
        ("[$-807]dddd mmmm", "Sonntag Äpfel"),
        ("[$-en-GB]dddd mmmm", "Sunday February"),
        ("[$-FFFF]ddd mmmmm", "Sun F"),
        (r#"d/m"/"yyyy"#, "1. 2/2026"),
        ("d-m.yyyy h:mm am/pm", "1-2.2026 12:00 am"),
    ] {
        assert_eq!(render(code).text, expected, "{code}");
    }
    let formatted = render("[Red][>0]_([$-F800]yyyy*x_);0");
    assert_eq!(formatted.text, " Sonntag 1 Äpfel ");
    assert_eq!(formatted.color.as_deref(), Some("#FF0000"));
    assert_eq!(formatted.layout.len(), 3);
    assert_eq!(formatted.layout[1].offset, " Sonntag 1 Äpfel".len());
}

#[test]
fn implied_currency_and_accounting_codes() {
    let codes = [
        (5, r##""$"#,##0_);("$"#,##0)"##),
        (6, r##""$"#,##0_);[Red]("$"#,##0)"##),
        (7, r##""$"#,##0.00_);("$"#,##0.00)"##),
        (8, r##""$"#,##0.00_);[Red]("$"#,##0.00)"##),
        (41, r##"_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)"##),
        (42, r##"_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)"##),
        (43, r##"_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)"##),
        (
            44,
            r##"_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)"##,
        ),
    ];
    for (id, code) in codes {
        assert_eq!(builtin_format_code(id), Some(code), "id {id}");
    }
    for id in 23..=36 {
        assert_eq!(builtin_format_code(id), None, "id {id}");
    }
    assert_eq!(fv(-1234.5, codes[3].1), "($1,234.50)");
    assert_eq!(color(-1234.5, codes[3].1).as_deref(), Some("#FF0000"));
}

#[test]
fn display_padding_retains_character_and_fill_position() {
    let formatted = format_value(&num(12.0), "_(€* #,##0_)", DateSystem::V1900);
    let json = serde_json::to_value(&formatted).unwrap();
    assert_eq!(formatted.text, " €12 ");
    assert_eq!(
        json["layout"],
        serde_json::json!([
            {"offset": 0, "kind": "padding", "character": "("},
            {"offset": 4, "kind": "fill", "character": " "},
            {"offset": 6, "kind": "padding", "character": ")"}
        ])
    );
    let question =
        serde_json::to_value(format_value(&num(1.2), "??0.??", DateSystem::V1900)).unwrap();
    assert_eq!(
        question["layout"],
        serde_json::json!([
            {"offset": 0, "kind": "padding", "character": "0"},
            {"offset": 1, "kind": "padding", "character": "0"},
            {"offset": 5, "kind": "padding", "character": "0"}
        ])
    );
    let between =
        serde_json::to_value(format_value(&num(12.0), "0*x0", DateSystem::V1900)).unwrap();
    assert_eq!(
        between["layout"],
        serde_json::json!([
            {"offset": 1, "kind": "fill", "character": "x"}
        ])
    );
    let repeated = format_value(&num(12.0), "*x0*y", DateSystem::V1900);
    assert_eq!(repeated.layout.len(), 1);
}

#[test]
fn fractions_use_best_approximation() {
    for (value, id, expected) in [
        (2.75, 12, "2 3/4"),
        (0.125, 12, " 1/8"),
        (1.0 / 3.0, 12, " 1/3"),
        (0.3, 12, " 2/7"),
        (0.3, 13, "  3/10"),
        (0.142857, 13, "  1/7 "),
        (-2.75, 12, "-2 3/4"),
        (1.999, 12, "2    "),
    ] {
        assert_eq!(fv(value, builtin_format_code(id).unwrap()), expected);
    }
    assert_eq!(fv(0.3, "?/8"), "2/8");
    assert_eq!(fv(2.3, "# ?/8"), "2 2/8");
    assert_eq!(fv(0.5, "??/??"), " 1/2 ");
    assert!(!format_is_approximate(&num(0.5), "# ?/?"));
}

fn assert_general_fallback(value: f64, code: &str, expected: &str) {
    assert_eq!(fv(value, code), expected);
    assert_eq!(fv(-value, code), format!("-{expected}"));
    assert!(format_is_approximate(&num(value), code));
}

#[test]
fn fixed_denominator_numerators_beyond_u64_fall_back_to_general() {
    assert_general_fallback(1e18, "?/32", "1E+18");
}

#[test]
fn fraction_convergents_beyond_u64_fall_back_to_general() {
    assert_general_fallback(1_000_000_000_000.75, "?/?????????", "1E+12");
}

#[test]
fn general_width_rounding_preserves_half_away_from_zero() {
    assert_eq!(
        fit_general(1.25e12, 76.0, |text| text.len() as f32 * 10.0).as_deref(),
        Some("1.3E+12")
    );
    assert_eq!(
        fit_general(-1.25e12, 86.0, |text| text.len() as f32 * 10.0).as_deref(),
        Some("-1.3E+12")
    );
}

#[test]
fn general_width_rounding_uses_fifteen_significant_digits() {
    for value in [1.005e12, 1.005e12 - 2f64.powi(-13)] {
        assert_eq!(
            fit_general(value, 86.0, |text| text.len() as f32 * 10.0).as_deref(),
            Some("1.01E+12"),
            "{value}"
        );
    }
}

#[test]
fn spacing_directives_keep_positions_in_scientific_and_fraction_sections() {
    assert_eq!(fv(1234.0, "0_)0.0E+00"), "1 2.3E+02");
    let exponent =
        serde_json::to_value(format_value(&num(1234.0), "0.0E+0*x0", DateSystem::V1900)).unwrap();
    assert_eq!(
        exponent["layout"],
        serde_json::json!([
            {"offset": 6, "kind": "fill", "character": "x"}
        ])
    );
    assert_eq!(fv(12.5, "0_)0 ?/?"), "1 2 1/2");
    let fraction =
        serde_json::to_value(format_value(&num(12.5), "0*x0 ?/?", DateSystem::V1900)).unwrap();
    assert_eq!(
        fraction["layout"],
        serde_json::json!([
            {"offset": 1, "kind": "fill", "character": "x"}
        ])
    );
    assert_eq!(fv(1234.5, "#,##0 ?/?"), "1,234 1/2");
}

#[test]
fn builtin_table_ids() {
    assert_eq!(builtin_format_code(0), Some("General"));
    assert_eq!(builtin_format_code(1), Some("0"));
    assert_eq!(builtin_format_code(2), Some("0.00"));
    assert_eq!(builtin_format_code(3), Some("#,##0"));
    assert_eq!(builtin_format_code(4), Some("#,##0.00"));
    assert_eq!(builtin_format_code(9), Some("0%"));
    assert_eq!(builtin_format_code(10), Some("0.00%"));
    assert_eq!(builtin_format_code(11), Some("0.00E+00"));
    assert_eq!(builtin_format_code(12), Some("# ?/?"));
    assert_eq!(builtin_format_code(13), Some("# ??/??"));
    assert_eq!(builtin_format_code(14), Some("m/d/yy"));
    assert_eq!(builtin_format_code(15), Some("d-mmm-yy"));
    assert_eq!(builtin_format_code(16), Some("d-mmm"));
    assert_eq!(builtin_format_code(17), Some("mmm-yy"));
    assert_eq!(builtin_format_code(18), Some("h:mm AM/PM"));
    assert_eq!(builtin_format_code(19), Some("h:mm:ss AM/PM"));
    assert_eq!(builtin_format_code(20), Some("h:mm"));
    assert_eq!(builtin_format_code(21), Some("h:mm:ss"));
    assert_eq!(builtin_format_code(22), Some("m/d/yy h:mm"));
    assert_eq!(builtin_format_code(37), Some("#,##0 ;(#,##0)"));
    assert_eq!(builtin_format_code(38), Some("#,##0 ;[Red](#,##0)"));
    assert_eq!(builtin_format_code(39), Some("#,##0.00;(#,##0.00)"));
    assert_eq!(builtin_format_code(40), Some("#,##0.00;[Red](#,##0.00)"));
    assert_eq!(builtin_format_code(45), Some("mm:ss"));
    assert_eq!(builtin_format_code(46), Some("[h]:mm:ss"));
    let elapsed = builtin_format_code(47).unwrap();
    assert_eq!(elapsed, "mm:ss.0");
    let shown = format_value(&num(1812.5 / 86400.0), elapsed, DateSystem::V1900);
    assert_eq!(shown.text, "30:12.5");
    assert_eq!(builtin_format_code(48), Some("##0.0E+0"));
    assert_eq!(builtin_format_code(49), Some("@"));
    assert_eq!(builtin_format_code(5), Some(r##""$"#,##0_);("$"#,##0)"##));
    assert_eq!(
        builtin_format_code(8),
        Some(r##""$"#,##0.00_);[Red]("$"#,##0.00)"##)
    );
    assert_eq!(builtin_format_code(23), None);
    assert_eq!(
        builtin_format_code(44),
        Some(r##"_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)"##)
    );
    assert_eq!(builtin_format_code(163), None);
    assert_eq!(builtin_format_code(164), None);
}

#[test]
fn builtin_number_renders() {
    assert_eq!(fv(1234.5, "General"), "1234.5");
    assert_eq!(fv(1234.0, "0"), "1234");
    assert_eq!(fv(1234.56, "0"), "1235");
    assert_eq!(fv(1234.5, "0.00"), "1234.50");
    assert_eq!(fv(1234567.0, "#,##0"), "1,234,567");
    assert_eq!(fv(1234.5, "#,##0.00"), "1,234.50");
    assert_eq!(fv(0.5, "0%"), "50%");
    assert_eq!(fv(0.5, "0.00%"), "50.00%");
    assert_eq!(fv(12345.0, "0.00E+00"), "1.23E+04");
    assert_eq!(fv(12345.0, "##0.0E+0"), "12.3E+3");
    assert_eq!(fv(1234.0, "@"), "1234");
}

/// ids 14 and 22 carry a two-digit year: excel 16.112.3 prints `1/1/22` for
/// both, matched against its own pdf exports of the fidelity corpus.
#[test]
fn builtin_short_date_ids_print_two_digit_years() {
    assert_eq!(fv(44562.0, builtin_format_code(14).unwrap()), "1/1/22");
    assert_eq!(
        fv(44562.5, builtin_format_code(22).unwrap()),
        "1/1/22 12:00"
    );
}

#[test]
fn builtin_date_renders() {
    assert_eq!(fv(43831.0, "m/d/yyyy"), "1/1/2020");
    assert_eq!(fv(43831.0, "d-mmm-yy"), "1-Jan-20");
    assert_eq!(fv(43831.0, "d-mmm"), "1-Jan");
    assert_eq!(fv(43831.0, "mmm-yy"), "Jan-20");
    assert_eq!(fv(43831.5, "m/d/yyyy h:mm"), "1/1/2020 12:00");
}

#[test]
fn builtin_time_renders() {
    assert_eq!(fv(0.5, "h:mm AM/PM"), "12:00 PM");
    assert_eq!(fv(0.5, "h:mm:ss AM/PM"), "12:00:00 PM");
    assert_eq!(fv(0.5, "h:mm"), "12:00");
    assert_eq!(fv(0.5, "h:mm:ss"), "12:00:00");
    assert_eq!(fv(time_serial(90.0), "mm:ss"), "01:30");
    assert_eq!(fv(1.5, "[h]:mm:ss"), "36:00:00");
}

#[test]
fn sections_by_sign() {
    assert_eq!(fv(5.0, "0.00"), "5.00");
    assert_eq!(fv(-5.0, "0.00"), "-5.00");
    assert_eq!(fv(0.0, "0.00"), "0.00");
    assert_eq!(fv(5.0, "0.00;(0.00)"), "5.00");
    assert_eq!(fv(-5.0, "0.00;(0.00)"), "(5.00)");
    assert_eq!(fv(0.0, "0.00;(0.00)"), "0.00");
    assert_eq!(fv(5.0, "\"pos\";\"neg\";\"zero\""), "pos");
    assert_eq!(fv(-5.0, "\"pos\";\"neg\";\"zero\""), "neg");
    assert_eq!(fv(0.0, "\"pos\";\"neg\";\"zero\""), "zero");
    assert_eq!(fv(5.0, ";;;"), "");
}

#[test]
fn conditions_override_selection() {
    assert_eq!(fv(150.0, "[>=100]0;0"), "150");
    assert_eq!(fv(50.0, "[>=100]0;0"), "50");
    assert_eq!(fv(-5.0, "[<0]\"neg\";[>=0]\"pos\""), "neg");
    assert_eq!(fv(5.0, "[<0]\"neg\";[>=0]\"pos\""), "pos");
    assert_eq!(fv(150.0, "[Red][>50]0;[Blue]0"), "150");
    assert_eq!(
        color(150.0, "[Red][>50]0;[Blue]0"),
        Some("#FF0000".to_string())
    );
    assert_eq!(fv(30.0, "[Red][>50]0;[Blue]0"), "30");
    assert_eq!(
        color(30.0, "[Red][>50]0;[Blue]0"),
        Some("#0000FF".to_string())
    );
}

#[test]
fn thousands_and_scaling() {
    assert_eq!(fv(1234567.0, "#,##0"), "1,234,567");
    assert_eq!(fv(12.0, "#,##0"), "12");
    assert_eq!(fv(0.0, "#,##0"), "0");
    assert_eq!(fv(1234567.0, "#,##0,"), "1,235");
    assert_eq!(fv(1234567890.0, "0,,"), "1235");
    assert_eq!(fv(1234567.0, "0,.0"), "1234.6");
    assert_eq!(fv(5.0, "000"), "005");
    assert_eq!(fv(5.0, "00,000"), "00,005");
}

#[test]
fn commas_after_fraction_digits_scale() {
    assert_eq!(fv(1234567.0, "0.0,,\"M\""), "1.2M");
    assert_eq!(fv(-1234567.0, "0.0,,\"M\""), "-1.2M");
    assert_eq!(fv(1234.5678, "0.0,,\"M\""), "0.0M");
    assert_eq!(fv(1234567.0, "#,##0.0,\"K\""), "1,234.6K");
    assert_eq!(fv(1234567.0, "$#,##0.00,\"K\""), "$1,234.57K");
    assert_eq!(fv(1234567.0, "0.00,,"), "1.23");
    assert_eq!(fv(1234567.0, "0.0,\"K\";(0.0,,\"M\")"), "1234.6K");
    assert_eq!(fv(-1234567.0, "0.0,\"K\";(0.0,,\"M\")"), "(1.2M)");
    let tiers = "[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0";
    assert_eq!(fv(1234567.0, tiers), "1.2M");
    assert_eq!(fv(12345.0, tiers), "12.3K");
    assert_eq!(fv(12.0, tiers), "12");
    assert_eq!(fv(1234567.0, "0.0\",\""), "1234567.0,");
    assert_eq!(fv(1234567.0, "0.0\\,"), "1234567.0,");
    assert_eq!(displayed_precision(1234567.0, "0.0,,\"M\""), Some(-5));
}

#[test]
fn commas_after_a_literal_do_not_scale() {
    assert_eq!(fv(1234.0, "0.0\" kg\","), "1234.0 kg");
    assert_eq!(fv(1234.0, "0\" kg\","), "1234 kg");
    assert_eq!(fv(1234567.0, "0,\" kg\","), "1235 kg");
    assert_eq!(fv(1234567.0, "0.0,\" kg\","), "1234.6 kg");
    assert_eq!(fv(12.345, "0.0%,"), "1234.5%");
    assert_eq!(fv(1234567.0, "0.0,%"), "123456.7%");
    assert_eq!(fv(1234567.0, "#,##0,,\"M\""), "1M");
}

#[test]
fn percent_and_scientific() {
    assert_eq!(fv(0.5, "0%"), "50%");
    assert_eq!(fv(0.1234, "0.0%"), "12.3%");
    assert_eq!(fv(1.0, "0%"), "100%");
    assert_eq!(fv(12345.0, "0.00E+00"), "1.23E+04");
    assert_eq!(fv(-12345.0, "0.00E+00"), "-1.23E+04");
    assert_eq!(fv(0.0, "0.0E+0"), "0.0E+0");
    assert_eq!(fv(0.00012345, "0.00E+00"), "1.23E-04");
    assert_eq!(fv(12345.0, "##0.0E+0"), "12.3E+3");
}

#[test]
fn digit_placeholder_padding() {
    assert_eq!(fv(5.0, "??0"), "  5");
    assert_eq!(fv(5.0, "???0"), "   5");
    assert_eq!(fv(1.5, "0.??"), "1.5 ");
    assert_eq!(fv(1.5, "0.00"), "1.50");
    assert_eq!(fv(3.4, "0.0#"), "3.4");
    assert_eq!(fv(3.46, "0.0#"), "3.46");
    assert_eq!(fv(3.5, "0.##"), "3.5");
    assert_eq!(fv(0.5, "#.00"), ".50");
    assert_eq!(fv(0.5, "0.00"), "0.50");
    assert_eq!(fv(12.3, ".00"), "12.30");
}

#[test]
fn rounding_is_half_away_from_zero() {
    assert_eq!(fv(2.5, "0"), "3");
    assert_eq!(fv(3.5, "0"), "4");
    assert_eq!(fv(-2.5, "0"), "-3");
    assert_eq!(fv(0.125, "0.00"), "0.13");
    assert_eq!(fv(2.674, "0.00"), "2.67");
    assert_eq!(fv(1.005, "0.00"), "1.01");
    assert_eq!(fv(-1.005, "0.00"), "-1.01");
    assert_eq!(fv(2.675, "0.00"), "2.68");
    assert_eq!(fv(3.5e-4, "0.00%"), "0.04%");
    assert_eq!(fv(3.5e-4, "#,##0.00%"), "0.04%");
    assert_eq!(fv(123456789012.345, "0.00"), "123456789012.35");
    assert_eq!(fv(1e15 + 0.75, "0"), "1000000000000000");
}

#[test]
fn every_section_rounds_at_fifteen_significant_digits() {
    assert_eq!(fv(9007199254740993.0, "0"), "9007199254740990");
    assert_eq!(fv(1.005, "0.00E+00"), "1.01E+00");
    assert_eq!(fv(9.995, "0.00"), "10.00");
    assert_eq!(fv(1e-20, "0.00"), "0.00");
    assert_eq!(fv(1.005, "#.##"), "1.01");
    let half = fv(1000000000000009.5, "0 ?/2");
    assert_eq!(half, fv(1000000000000010.0, "0 ?/2"));
    assert!(!half.contains("1/2"));
}

#[test]
fn date_anchors_and_phantom_day() {
    // the deliberate 1900 leap-year bug: serial 60 is the phantom 1900-02-29.
    assert_eq!(fv(60.0, "m/d/yyyy"), "2/29/1900");
    assert_eq!(fv(59.0, "m/d/yyyy"), "2/28/1900");
    assert_eq!(fv(61.0, "m/d/yyyy"), "3/1/1900");
    assert_eq!(fv(1.0, "m/d/yyyy"), "1/1/1900");
    assert_eq!(fv(43831.0, "yyyy"), "2020");
    assert_eq!(fv(43831.0, "yy"), "20");
    assert_eq!(fv(-5.0, "m/d/yyyy"), "#######");
}

#[test]
fn date_systems_agree_on_calendar() {
    assert_eq!(fv(43831.0, "m/d/yyyy"), "1/1/2020");
    assert_eq!(fv04(42369.0, "m/d/yyyy"), "1/1/2020");
    assert_eq!(fv04(0.0, "m/d/yyyy"), "1/1/1904");
}

#[test]
fn month_and_day_name_widths() {
    assert_eq!(fv(43831.0, "mmmm d, yyyy"), "January 1, 2020");
    assert_eq!(fv(43831.0, "mmm"), "Jan");
    assert_eq!(fv(43831.0, "mmmmm"), "J");
    assert_eq!(fv(43831.0, "dddd"), "Wednesday");
    assert_eq!(fv(43831.0, "ddd"), "Wed");
    assert_eq!(fv(43831.0, "dd/mm/yyyy"), "01/01/2020");
}

#[test]
fn minute_versus_month_disambiguation() {
    assert_eq!(fv(43831.0, "m/d"), "1/1");
    assert_eq!(fv(0.5, "h:mm"), "12:00");
    assert_eq!(fv(time_serial(90.0), "mm:ss"), "01:30");
    assert_eq!(fv(43831.5, "m/d/yyyy h:mm"), "1/1/2020 12:00");
}

#[test]
fn am_pm_switch() {
    assert_eq!(fv(0.25, "h:mm AM/PM"), "6:00 AM");
    assert_eq!(fv(0.75, "h:mm AM/PM"), "6:00 PM");
    assert_eq!(fv(0.0, "h AM/PM"), "12 AM");
    assert_eq!(fv(0.5, "h AM/PM"), "12 PM");
    assert_eq!(fv(0.25, "h:mm A/P"), "6:00 A");
    assert_eq!(fv(0.75, "h:mm A/P"), "6:00 P");
}

#[test]
fn elapsed_time_beyond_a_day() {
    assert_eq!(fv(1.5, "[h]:mm"), "36:00");
    assert_eq!(fv(1.5, "[h]:mm:ss"), "36:00:00");
    assert_eq!(fv(1.0, "[h]"), "24");
    assert_eq!(fv(1.0, "[mm]"), "1440");
    assert_eq!(fv(time_serial(90.0), "[ss]"), "90");
}

#[test]
fn fractional_seconds() {
    assert_eq!(fv(time_serial(1.5), "ss.0"), "01.5");
    assert_eq!(fv(time_serial(1.25), "ss.00"), "01.25");
}

#[test]
fn fractional_seconds_past_milliseconds_render_zeros() {
    assert_eq!(fv(time_serial(1.2346), "ss.000"), "01.235");
    assert_eq!(fv(time_serial(1.2346), "ss.0000"), "01.2350");
    for zeros in [39, 128] {
        let digits = "0".repeat(zeros);
        let tail = "0".repeat(zeros - 1);
        assert_eq!(
            fv(time_serial(1.5), &format!("ss.{digits}")),
            format!("01.5{tail}")
        );
        assert_eq!(
            fv(time_serial(90.5), &format!("[ss].{digits}")),
            format!("90.5{tail}")
        );
    }
    let huge = i64::MAX as f64 - 262_144.0;
    for code in [
        "ss.000",
        "ss.000000000000000000",
        "[h]:mm:ss.0",
        "yyyy-mm-dd",
    ] {
        assert_eq!(fv(huge, code), "#######");
        assert_eq!(fv04(huge, code), "#######");
    }
}

#[test]
fn colors_named_and_indexed() {
    assert_eq!(color(5.0, "[Red]0"), Some("#FF0000".to_string()));
    assert_eq!(color(5.0, "[Blue]0"), Some("#0000FF".to_string()));
    assert_eq!(color(5.0, "[Green]0"), Some("#00FF00".to_string()));
    assert_eq!(color(5.0, "[Magenta]0"), Some("#FF00FF".to_string()));
    assert_eq!(color(5.0, "[Cyan]0"), Some("#00FFFF".to_string()));
    assert_eq!(color(5.0, "[Yellow]0"), Some("#FFFF00".to_string()));
    assert_eq!(color(5.0, "[White]0"), Some("#FFFFFF".to_string()));
    assert_eq!(color(5.0, "[Black]0"), Some("#000000".to_string()));
    assert_eq!(color(5.0, "[Color 3]0"), Some("#FF0000".to_string()));
    assert_eq!(color(5.0, "[Color 99]0"), None);
    assert_eq!(fv(5.0, "[Red]0.00"), "5.00");
    assert_eq!(
        color(-1234.0, "#,##0 ;[Red](#,##0)"),
        Some("#FF0000".to_string())
    );
    assert_eq!(color(1234.0, "#,##0 ;[Red](#,##0)"), None);
    assert_eq!(fv(-1234.0, "#,##0 ;[Red](#,##0)"), "(1,234)");
    assert_eq!(fv(1234.0, "#,##0 ;[Red](#,##0)"), "1,234 ");
}

#[test]
fn text_values_and_placeholder() {
    let hello = CellValue::Text {
        value: "hello".to_string(),
    };
    let out = format_value(&hello, "0.00;-0.00;0.00;\"txt: \"@", DateSystem::V1900);
    assert_eq!(out.text, "txt: hello");
    assert_eq!(format_value(&hello, "@", DateSystem::V1900).text, "hello");
    assert_eq!(
        format_value(&hello, "0.00", DateSystem::V1900).text,
        "hello"
    );
    let colored = format_value(&hello, "[Red]@", DateSystem::V1900);
    assert_eq!(colored.text, "hello");
    assert_eq!(colored.color, Some("#FF0000".to_string()));
}

/// literal spaces at the edges of a section are part of the format, not
/// padding to trim: excel keeps them in TEXT results and in cell display.
#[test]
fn literal_spaces_at_section_edges_survive() {
    // 45962 is 2025-11-01 in the 1900 system.
    assert_eq!(fv(45962.0, "MMMM YYYY "), "November 2025 ");
    assert_eq!(fv(45962.0, " d mmm"), " 1 Nov");
    assert_eq!(fv(1.5, "0.0 "), "1.5 ");
    assert_eq!(fv(5.0, " 0"), " 5");
    let hello = CellValue::Text {
        value: "hello".to_string(),
    };
    assert_eq!(format_value(&hello, "@ ", DateSystem::V1900).text, "hello ");
    assert_eq!(format_value(&hello, " @", DateSystem::V1900).text, " hello");
    assert_eq!(fv(5.0, "0 ;(0) "), "5 ");
    assert_eq!(fv(-5.0, "0 ;(0) "), "(5) ");
    assert_eq!(fv(0.0, "0 ;(0) "), "0 ");
}

#[test]
fn bools_errors_empty() {
    assert_eq!(
        format_value(&CellValue::Bool { value: true }, "0", DateSystem::V1900).text,
        "TRUE"
    );
    assert_eq!(
        format_value(
            &CellValue::Bool { value: false },
            "m/d/yyyy",
            DateSystem::V1900
        )
        .text,
        "FALSE"
    );
    assert_eq!(
        format_value(
            &CellValue::Error {
                value: ErrorValue::Div0
            },
            "0.00",
            DateSystem::V1900
        )
        .text,
        "#DIV/0!"
    );
    assert_eq!(
        format_value(&CellValue::Empty, "0.00", DateSystem::V1900).text,
        ""
    );
}

#[test]
fn general_edge_cases() {
    assert_eq!(fv(0.0, "General"), "0");
    assert_eq!(fv(-0.0, "General"), "0");
    assert_eq!(fv(42.0, "General"), "42");
    assert_eq!(fv(-42.0, "General"), "-42");
    assert_eq!(fv(0.5, "General"), "0.5");
    assert_eq!(fv(12.375, "General"), "12.375");
    assert_eq!(fv(1e11, "General"), "1E+11");
    assert_eq!(fv(123456789012.0, "General"), "1.23457E+11");
    assert_eq!(fv(0.0000001, "General"), "1E-07");
    assert_eq!(fv(-1234.5, "General"), "-1234.5");
    assert_eq!(fv(1000000000.0, "General"), "1000000000");
    assert_eq!(fv(42.0, ""), "42");
}

#[test]
fn unsupported_constructs_degrade() {
    assert_eq!(fv(0.5, "# ?/?"), " 1/2");
    assert_eq!(fv(2.75, "# ??/??"), "2  3/4 ");
    assert_eq!(fv(5.0, "[$$-409]#,##0.00"), "$5.00");
    assert_eq!(fv(5.0, "[$-409]0"), "5");
    assert_eq!(fv(1234.0, "$#,##0"), "$1,234");
    assert_eq!(fv(5.0, "0_)"), "5 ");
    assert_eq!(fv(5.0, "0*x"), "5");
}

#[test]
fn approximate_formats_are_the_ones_that_degrade() {
    let n = CellValue::Number { value: 0.5 };
    assert!(format_is_approximate(&n, "# ?/"));
    assert!(!format_is_approximate(&n, "# ?/?"));
    assert!(!format_is_approximate(&n, "0.00;# ??/??"));
    assert!(!format_is_approximate(
        &CellValue::Number { value: -0.5 },
        "0.00;# ??/??"
    ));
    assert!(!format_is_approximate(&n, "0.00"));
    assert!(!format_is_approximate(&n, "General"));
    assert!(!format_is_approximate(&n, "m/d/yyyy"));
    assert!(!format_is_approximate(
        &CellValue::Text { value: "x".into() },
        "# ?/?"
    ));
}

#[test]
fn escaped_and_quoted_literals() {
    assert_eq!(fv(5.0, "0\" kg\""), "5 kg");
    assert_eq!(fv(5.0, "0\\ \\k\\g"), "5 kg");
    assert_eq!(fv(100.0, "\"$\"#,##0"), "$100");
}

#[test]
fn repeated_codes_render_identically_through_cache() {
    let codes = [
        "#,##0.00",
        "[Red]0.00%;\"neg\";\"zero\";\"txt:\"@",
        "m/d/yyyy h:mm",
        "@",
        "\"p\"0.00",
    ];
    for code in codes {
        let expected = fv(1234.5678, code);
        for i in 0..(FORMAT_CACHE_CAP * 2) {
            let _ = fv(i as f64, &format!("\"churn{i}\"0.000"));
            assert_eq!(fv(1234.5678, code), expected);
        }
    }
    let hello = CellValue::Text {
        value: "hello".to_string(),
    };
    let expected = format_value(&hello, "[Red]\"pre \"@", DateSystem::V1900);
    for _ in 0..(FORMAT_CACHE_CAP * 2) {
        assert_eq!(
            format_value(&hello, "[Red]\"pre \"@", DateSystem::V1900),
            expected
        );
    }
}

#[test]
fn eviction_past_capacity_keeps_outputs_identical() {
    let rounds = FORMAT_CACHE_CAP * 3;
    let codes: Vec<String> = (0..rounds).map(|i| format!("\"p{i}\"0.00")).collect();
    let first: Vec<String> = codes.iter().map(|c| fv(7.625, c)).collect();
    for (i, code) in codes.iter().enumerate() {
        assert_eq!(fv(7.625, code), format!("p{i}7.63"));
    }
    for (code, expected) in codes.iter().zip(&first) {
        assert_eq!(fv(-7.625, code), format!("-{expected}"));
    }
}

fn parse_code(code: &str) -> Arc<[Section]> {
    split_sections(code).iter().map(|s| tokenize(s)).collect()
}

#[test]
fn distinct_insertions_never_exceed_two_generations() {
    let mut cache = FormatCache::default();
    for i in 0..=FORMAT_CACHE_CAP * 4 {
        let key = format!("\"s{i}\"0");
        cache.insert(&key, parse_code(&key));
        assert!(cache.hot.len() <= FORMAT_CACHE_CAP);
        assert!(cache.hot.len() + cache.cold.len() <= FORMAT_CACHE_CAP * 2);
    }
}

#[test]
fn repeat_lookup_returns_the_same_arc() {
    let mut cache = FormatCache::default();
    cache.insert("0.000", parse_code("0.000"));
    let first = cache.get("0.000").unwrap();
    for _ in 0..3 {
        let again = cache.get("0.000").unwrap();
        assert!(Arc::ptr_eq(&first, &again));
    }
    assert!(cache.get("0.00").is_none());
}

#[test]
fn a_full_generation_ages_out_but_still_answers_once() {
    let mut cache = FormatCache::default();
    let keys: Vec<String> = (0..FORMAT_CACHE_CAP)
        .map(|i| format!("\"e{i}\"0"))
        .collect();
    for key in &keys {
        cache.insert(key, parse_code(key));
    }
    assert_eq!(cache.hot.len(), FORMAT_CACHE_CAP);
    assert!(cache.cold.is_empty());

    let newcomer = "\"fresh\"0";
    cache.insert(newcomer, parse_code(newcomer));
    assert_eq!(cache.hot.len(), 1);
    assert_eq!(cache.cold.len(), FORMAT_CACHE_CAP);
    assert!(cache.hot.contains_key(newcomer));

    assert!(cache.get(&keys[0]).is_some());
    assert!(cache.hot.contains_key(&keys[0]));
}

#[test]
fn memoized_path_reuses_one_parse_across_lookups() {
    let mut cache = FormatCache::default();
    let a = parsed_sections_in(&mut cache, "[Red]#,##0.00;(#,##0.00)");
    let b = parsed_sections_in(&mut cache, "[Red]#,##0.00;(#,##0.00)");
    assert!(Arc::ptr_eq(&a, &b));
    assert_eq!(cache.hot.len(), 1);
}

#[test]
fn oversize_codes_render_correctly_but_are_never_cached() {
    let literal = "x".repeat(MAX_CACHED_CODE_LEN + 1);
    let code = format!("\"{literal}\"0.00");
    let mut cache = FormatCache::default();
    let a = parsed_sections_in(&mut cache, &code);
    let b = parsed_sections_in(&mut cache, &code);
    assert!(!Arc::ptr_eq(&a, &b));
    assert!(cache.hot.is_empty() && cache.cold.is_empty());
    assert_eq!(fv(7.625, &code), format!("{literal}7.63"));
}

const CACHE_CORPUS: [&str; 14] = [
    "#,##0.00",
    "[Red]0.00%;\"neg\";\"zero\";\"txt:\"@",
    "m/d/yyyy h:mm",
    "[$-409]dddd, mmmm d, yyyy",
    "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
    "0.00E+00",
    "[>100]\"big\";[<0][Red]0.00;0.0",
    "# ??/??",
    "0\\ \\k\\g",
    "@",
    // pairs that diverge only late, so a partial key would alias them
    "#,##0.00;[Red](#,##0.00)",
    "#,##0.00;[Blue](#,##0.00)",
    "0.000000000;;\"zero\";@",
    "0.000000000;;\"nil\";@",
];

/// every lookup below is a proven hit, and each must equal a fresh parse.
#[test]
fn a_cache_hit_returns_what_a_fresh_parse_would() {
    for code in CACHE_CORPUS {
        let mut cache = FormatCache::default();
        let seeded = parsed_sections_in(&mut cache, code);
        assert_eq!(*seeded, *tokenize_all(code), "{code}");

        for j in 1..FORMAT_CACHE_CAP {
            let _ = parsed_sections_in(&mut cache, &format!("\"j{j}\"0"));
        }
        assert_eq!(cache.hot.len(), FORMAT_CACHE_CAP);
        assert!(cache.hot.contains_key(code));
        let hot_hit = parsed_sections_in(&mut cache, code);
        assert!(Arc::ptr_eq(&seeded, &hot_hit), "{code}: not a hot hit");

        let _ = parsed_sections_in(&mut cache, "\"flip\"0");
        assert!(cache.cold.contains_key(code) && !cache.hot.contains_key(code));
        let cold_hit = parsed_sections_in(&mut cache, code);
        assert!(Arc::ptr_eq(&seeded, &cold_hit), "{code}: not a cold hit");
        assert_eq!(*cold_hit, *tokenize_all(code), "{code}");
    }
}

#[test]
fn a_cold_hit_promotes_even_when_hot_is_already_full() {
    let code = "[Red]#,##0.00;(#,##0.00);\"-\";@";
    let mut cache = FormatCache::default();
    let seeded = parsed_sections_in(&mut cache, code);
    for j in 1..FORMAT_CACHE_CAP {
        let _ = parsed_sections_in(&mut cache, &format!("\"a{j}\"0"));
    }
    let _ = parsed_sections_in(&mut cache, "\"flip\"0");
    assert!(cache.cold.contains_key(code));
    for j in 1..FORMAT_CACHE_CAP {
        let _ = parsed_sections_in(&mut cache, &format!("\"b{j}\"0"));
    }
    assert_eq!(cache.hot.len(), FORMAT_CACHE_CAP);

    let promoted = parsed_sections_in(&mut cache, code);
    assert!(Arc::ptr_eq(&seeded, &promoted));
    assert!(cache.hot.contains_key(code));
    assert_eq!(*promoted, *tokenize_all(code));
}

#[test]
fn reinserting_a_present_key_at_capacity_loses_nothing() {
    let mut cache = FormatCache::default();
    let keys: Vec<String> = (0..FORMAT_CACHE_CAP)
        .map(|i| format!("\"r{i}\"0"))
        .collect();
    for key in &keys {
        cache.insert(key, parse_code(key));
    }
    let repeat = &keys[FORMAT_CACHE_CAP / 2];
    cache.insert(repeat, parse_code(repeat));
    assert!(cache.hot.contains_key(repeat));
    for key in &keys {
        assert!(
            cache.hot.contains_key(key) || cache.cold.contains_key(key),
            "{key} was dropped"
        );
    }
}

/// only the first four sections are ever selected, so the parse stops there.
#[test]
fn sections_past_the_fourth_are_never_selected() {
    assert_eq!(fv(1.0, "\"a\";\"b\";\"c\";\"d\";\"e\";\"f\""), "a");
    assert_eq!(fv(-1.0, "\"a\";\"b\";\"c\";\"d\";\"e\""), "b");
    assert_eq!(fv(0.0, "\"a\";\"b\";\"c\";\"d\";\"e\""), "c");
    let text = CellValue::Text {
        value: "x".to_string(),
    };
    assert_eq!(
        format_value(&text, "\"a\";\"b\";\"c\";\"d\"@;\"e\"@", DateSystem::V1900).text,
        "dx"
    );
    assert_eq!(tokenize_all("0;0;0;0;0;0;0").len(), USED_SECTIONS);
}

/// the parse is shared but the date system is not: it is applied after lookup.
#[test]
fn one_cached_code_still_honours_both_date_systems() {
    let code = "m/d/yyyy h:mm";
    let serial = 45_000.5;
    let v1900 = fv(serial, code);
    let v1904 = fv04(serial, code);
    assert_ne!(v1900, v1904);
    for _ in 0..8 {
        assert_eq!(fv04(serial, code), v1904);
        assert_eq!(fv(serial, code), v1900);
    }
}

#[test]
fn concurrent_callers_agree_with_a_single_threaded_render() {
    let codes: Vec<String> = (0..FORMAT_CACHE_CAP + 64)
        .map(|i| format!("\"c{i}\"#,##0.00;[Red](#,##0.00)"))
        .collect();
    let expected: Vec<String> = codes.iter().map(|c| fv(-1234.5678, c)).collect();
    std::thread::scope(|s| {
        for _ in 0..4 {
            let (codes, expected) = (&codes, &expected);
            s.spawn(move || {
                for _ in 0..4 {
                    for (code, want) in codes.iter().zip(expected) {
                        assert_eq!(&fv(-1234.5678, code), want);
                    }
                }
            });
        }
    });
}

#[test]
fn number_separators_only_change_numeric_tokens() {
    let de = NumberSeparators {
        decimal: ',',
        group: '.',
    };
    for (number, code, us, expected) in [
        (2135.0, "#,##0.00 [$€-407]", "2,135.00 €", "2.135,00 €"),
        (2135.0, "#,##0.00 [$€-de-DE]", "2,135.00 €", "2.135,00 €"),
        (2135.5, "General", "2135.5", "2135,5"),
        (1.25e12, "General", "1.25E+12", "1,25E+12"),
        (-2135.0, "#,##0.00;(#,##0.00)", "(2,135.00)", "(2.135,00)"),
        (-2135.0, "#,##0.00", "-2,135.00", "-2.135,00"),
        (0.125, "0.00%", "12.50%", "12,50%"),
        (1230.0, "0.00E+00", "1.23E+03", "1,23E+03"),
        (1234.5, "#,##0 ?/?", "1,234 1/2", "1.234 1/2"),
        (2135.0, r#"0,.00" kg.,""#, "2.14 kg.,", "2,14 kg.,"),
        (1.0, "dd.mm.yyyy", "01.01.1900", "01.01.1900"),
    ] {
        let render = |sep: NumberSeparators| {
            format_value_with_separators(&num(number), code, DateSystem::V1900, &sep.into())
        };
        assert_eq!(render(de).text, expected, "{code}");
        assert_eq!(render(NumberSeparators::default()).text, us, "{code}");
        assert_eq!(fv(number, code), us);
    }
    let fr = NumberSeparators {
        decimal: ',',
        group: '\u{202f}',
    };
    let result =
        format_value_with_separators(&num(1234.5), "#,##0.00_)", DateSystem::V1900, &fr.into());
    assert_eq!(result.text, "1\u{202f}234,50 ");
    assert_eq!(result.layout[0].offset, "1\u{202f}234,50".len());
}

#[test]
fn renders_output_agrees_with_format_value_for_every_builtin_code() {
    let values = [
        CellValue::Empty,
        num(0.0),
        num(1.0),
        num(-1.0),
        num(0.5),
        num(0.001),
        num(-0.001),
        num(1234.5678),
        num(1e20),
        num(f64::NAN),
        CellValue::Text {
            value: String::new(),
        },
        CellValue::Text {
            value: "abc".into(),
        },
        CellValue::Bool { value: true },
        CellValue::Error {
            value: ErrorValue::Div0,
        },
    ];
    let codes: Vec<String> = (0u16..=49)
        .filter_map(|id| builtin_format_code(id).map(str::to_string))
        .chain(
            [
                "",
                "General",
                ";;;",
                "#",
                "0",
                "#.##",
                "%",
                "[Red]%",
                "%;%;%",
                "0;%",
                "%%",
                "%@",
                "%0",
                "# ?/?",
                "0.00E+00",
                "\"x\"@",
                "@",
                "\"x\";\"y\";\"z\";\"w\"",
                "[Red]@",
                "[Red]",
                "\"-\";\"-\";\"-\"",
                "#,##0;(#,##0);\"-\"",
                "0.00;[Red]-0.00",
                "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
                "m/d/yy",
                "h:mm:ss",
                "#.#?",
            ]
            .into_iter()
            .map(str::to_string),
        )
        .collect();
    for code in &codes {
        for value in &values {
            let formatted = format_value(value, code, DateSystem::V1900);
            let expected = !(formatted.text.is_empty() && formatted.layout.is_empty());
            assert_eq!(
                renders_output(value, code, DateSystem::V1900, None),
                expected,
                "code {code:?} value {value:?} -> {:?}",
                formatted.text
            );
        }
    }
}

#[test]
fn renders_output_agrees_with_format_value_for_every_token_class() {
    let tokens = [
        "0", "#", "?", ".", "#.##", "#,##0", "#,", ",", "%", "\"x\"", "\"\"", "\\x", "_x", "*x",
        "@", "General", "E+", "E-", "?/?", "?/8", "# ?/?", "#/#", "/", "yy", "mm", "dd", "hh",
        "h:mm", "ss", "[h]", "AM/PM", "ss.000", "[Red]", "[>0]", "[$-409]", "[$$-409]", "[$-F800]",
        "[$-F400]", "\"x", "[", "\\", "_", "*",
    ];
    let values = [
        num(0.0),
        num(-0.0),
        num(0.004),
        num(-0.004),
        num(0.5),
        num(1.0),
        num(-1.0),
        num(1234.5),
        num(3e6),
        num(1e20),
        num(f64::NAN),
        CellValue::Text {
            value: String::new(),
        },
        CellValue::Text {
            value: "abc".into(),
        },
        CellValue::Empty,
        CellValue::Bool { value: true },
        CellValue::Error {
            value: ErrorValue::Div0,
        },
    ];
    let region: FormatConventions = serde_json::from_value(serde_json::json!({
        "decimal": ",", "group": ".", "dates": {
            "language": "de", "shortDate": "dd.mm.yyyy", "longDate": "dddd, d. mmmm yyyy",
            "time": "hh:mm:ss"
        }
    }))
    .unwrap();
    let check = |code: &str| {
        for value in &values {
            for ds in [DateSystem::V1900, DateSystem::V1904] {
                for conventions in [&FormatConventions::default(), &region] {
                    let formatted = format_value_with_separators(value, code, ds, conventions);
                    let expected = !(formatted.text.is_empty() && formatted.layout.is_empty());
                    assert_eq!(
                        renders_output(value, code, ds, conventions.dates.as_deref()),
                        expected,
                        "code {code:?} value {value:?} date system {ds:?} -> {:?}",
                        formatted.text
                    );
                }
            }
        }
    };
    for first in tokens {
        check(first);
        for second in tokens {
            for prefix in ["", "0;", "0;0;", "0;0;0;"] {
                check(&format!("{prefix}{first}{second}"));
            }
        }
    }
}
