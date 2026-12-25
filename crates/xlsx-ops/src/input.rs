//! turning raw editor input into a `CellState`, classified the way excel does:
//! leading `=` is a formula, leading `'` forces text, numbers/booleans coerce.

use xlsx_calc::parser::parse_formula_for_cell;
use xlsx_calc::{EvalContext, reads_other_workbook};
use xlsx_model::numfmt::{
    DateConventions, FormatConventions, NumberSeparators, builtin_format_code, format_renders_date,
    format_value_with_separators,
};
use xlsx_model::{CellProvider, CellValue, DateSystem, FormatCode, SheetId};

use crate::op::CellState;

/// the classification of a raw editor string, before it becomes a `CellState`.
#[derive(Debug, Clone, PartialEq)]
pub enum ParsedInput {
    /// empty input — clears the cell back to default.
    Clear,
    /// a formula, carrying the text with the leading `=` stripped.
    Formula(String),
    /// literal text (either forced with a leading `'`, or a plain string).
    Text(String),
    Number(f64),
    Bool(bool),
}

/// classify a raw editor string the way excel does on cell entry.
pub fn parse_input(input: &str) -> ParsedInput {
    parse_input_with_context(input, FormatCode::Builtin(0), DateSystem::V1900, None).0
}

/// Classify input and suggest a built-in format for a General cell.
pub fn parse_input_with_context(
    input: &str,
    format: FormatCode<'_>,
    date_system: DateSystem,
    now_serial: Option<f64>,
) -> (ParsedInput, Option<u16>) {
    parse_input_with_separators(
        input,
        format,
        date_system,
        now_serial,
        &FormatConventions::default(),
    )
}

pub fn parse_input_with_separators(
    input: &str,
    format: FormatCode<'_>,
    date_system: DateSystem,
    now_serial: Option<f64>,
    conventions: &FormatConventions,
) -> (ParsedInput, Option<u16>) {
    if !input.is_empty() && matches!(format, FormatCode::Builtin(49) | FormatCode::Custom("@")) {
        return (
            ParsedInput::Text(input.strip_prefix('\'').unwrap_or(input).into()),
            None,
        );
    }
    let separators = conventions.separators;
    let parsed = parse_literal(input, separators);
    if !matches!(parsed, ParsedInput::Text(_)) || input.starts_with('\'') {
        return (parsed, None);
    }
    let trimmed = input.trim();
    let coerced = parse_accounting_negative(trimmed, separators).or_else(|| {
        parse_typed_number(trimmed, separators)
            .or_else(|| {
                let dates = conventions.dates.as_deref();
                parse_timestamp(trimmed, &format, date_system, now_serial, dates)
            })
            .map(|(value, id)| (value, Some(id)))
    });
    let general = match format {
        FormatCode::Builtin(id) => id == 0,
        FormatCode::Custom(code) => code.eq_ignore_ascii_case("general"),
    };
    match coerced {
        Some((value, id)) => (ParsedInput::Number(value), id.filter(|_| general)),
        None => (parsed, None),
    }
}

fn parse_accounting_negative(
    input: &str,
    separators: NumberSeparators,
) -> Option<(f64, Option<u16>)> {
    let body = input.strip_prefix('(')?.strip_suffix(')')?.trim();
    let amount = body.strip_prefix('$').unwrap_or(body).trim_start();
    if amount.starts_with(['+', '-']) {
        return None;
    }
    if let Some(value) = parse_number(body, separators) {
        return Some((-value, None));
    }
    parse_typed_number(body, separators).map(|(value, id)| (-value, Some(id)))
}

fn parse_literal(input: &str, separators: NumberSeparators) -> ParsedInput {
    if input.is_empty() {
        return ParsedInput::Clear;
    }
    if let Some(rest) = input.strip_prefix('=') {
        return ParsedInput::Formula(rest.to_string());
    }
    if let Some(rest) = input.strip_prefix('\'') {
        return ParsedInput::Text(rest.to_string());
    }
    if input.eq_ignore_ascii_case("true") {
        return ParsedInput::Bool(true);
    }
    if input.eq_ignore_ascii_case("false") {
        return ParsedInput::Bool(false);
    }
    if let Some(n) = parse_number(input, separators) {
        return ParsedInput::Number(n);
    }
    ParsedInput::Text(input.to_string())
}

#[doc(hidden)]
pub fn date_input(
    value: f64,
    format: FormatCode<'_>,
    date_system: DateSystem,
    conventions: &FormatConventions,
) -> Option<String> {
    let code = match format {
        FormatCode::Builtin(id) => builtin_format_code(id)?,
        FormatCode::Custom(code) => code,
    };
    let combined;
    let pattern = if let Some(dates) = conventions.dates.as_deref() {
        if !dates.renders_date(code, value) {
            return None;
        }
        if value < 1.0 {
            dates.time.as_str()
        } else if value.fract() == 0.0 {
            dates.short_date.as_str()
        } else {
            combined = format!("{} {}", dates.short_date, dates.time);
            &combined
        }
    } else if !format_renders_date(code, value) {
        return None;
    } else if value < 1.0 {
        "h:mm:ss AM/PM"
    } else {
        match (day_first(&format, false), value.fract() == 0.0) {
            (true, true) => "d/m/yyyy",
            (false, true) => "m/d/yyyy",
            (true, false) => "d/m/yyyy h:mm:ss AM/PM",
            (false, false) => "m/d/yyyy h:mm:ss AM/PM",
        }
    };
    let text = format_value_with_separators(
        &CellValue::Number { value },
        pattern,
        date_system,
        conventions,
    )
    .text;
    match parse_input_with_separators(&text, format, date_system, None, conventions).0 {
        ParsedInput::Number(parsed) if parsed.to_bits() == value.to_bits() => Some(text),
        _ => None,
    }
}

/// whether typed dates are read day first in a cell with this format. excel's
/// order is only known for `/`; for others `weekday` counts a weekday as the day.
fn day_first(format: &FormatCode<'_>, weekday: bool) -> bool {
    let code = match format {
        FormatCode::Builtin(id) => builtin_format_code(*id).unwrap_or(""),
        FormatCode::Custom(code) => code,
    };
    let mut quoted = false;
    let mut bracketed = false;
    let mut escaped = false;
    let mut first = None;
    let mut has_day = false;
    let mut has_month = false;
    let mut chars = code.chars().peekable();
    while let Some(ch) = chars.next() {
        if escaped {
            escaped = false;
            continue;
        }
        if matches!(ch, '\\' | '_' | '*') && !quoted {
            escaped = true;
            continue;
        }
        match ch {
            '"' => quoted = !quoted,
            '[' if !quoted => bracketed = true,
            ']' if !quoted => bracketed = false,
            ';' if !quoted && !bracketed => break,
            _ if !quoted && !bracketed => match ch.to_ascii_lowercase() {
                'd' => {
                    let mut letters = 1usize;
                    while chars.next_if(|next| matches!(next, 'd' | 'D')).is_some() {
                        letters += 1;
                    }
                    if weekday || letters < 3 {
                        has_day = true;
                        first.get_or_insert('d');
                    }
                }
                'm' => {
                    has_month = true;
                    first.get_or_insert('m');
                }
                _ => {}
            },
            _ => {}
        }
    }
    has_day && has_month && first == Some('d')
}

fn parse_grouped_number(input: &str, separators: NumberSeparators) -> Option<f64> {
    let unsigned = input.strip_prefix(['+', '-']).unwrap_or(input);
    let (whole, fraction) = unsigned
        .split_once(separators.decimal)
        .map_or((unsigned, None), |(a, b)| (a, Some(b)));
    if let Some(fraction) = fraction
        && (fraction.is_empty() || !fraction.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    let space_group = matches!(separators.group, '\u{a0}' | '\u{202f}');
    let is_group = |c: char| {
        c == separators.group
            || (matches!(separators.group, '\'' | '’') && matches!(c, '\'' | '’'))
            || (space_group && matches!(c, '\u{a0}' | '\u{202f}'))
    };
    let mut groups = whole.split(is_group);
    let first = groups.next()?;
    if first.is_empty() || first.len() > 3 || !first.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    if separators != NumberSeparators::default() && first.starts_with('0') {
        return None;
    }
    let mut count = 0;
    for group in groups {
        if group.len() != 3 || !group.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        count += 1;
    }
    if count == 0 {
        return None;
    }
    parse_number(&input.replace(is_group, ""), separators)
}

fn parse_amount(input: &str, separators: NumberSeparators) -> Option<f64> {
    parse_number(input, separators).or_else(|| parse_grouped_number(input, separators))
}

fn parse_typed_number(input: &str, separators: NumberSeparators) -> Option<(f64, u16)> {
    if let Some(body) = input.strip_suffix('%') {
        let body = if separators == NumberSeparators::default() {
            body
        } else {
            body.trim_end()
        };
        let value = parse_amount(body, separators)? / 100.0;
        return Some((
            value,
            if body.contains(separators.decimal) {
                10
            } else {
                9
            },
        ));
    }
    let currency = input
        .strip_prefix('$')
        .map(str::to_owned)
        .or_else(|| input.strip_prefix("-$").map(|body| format!("-{body}")));
    if let Some(body) = currency {
        return parse_amount(&body, separators).map(|value| (value, 7));
    }
    parse_grouped_number(input, separators).map(|value| {
        (
            value,
            if input.contains(separators.decimal) {
                4
            } else {
                3
            },
        )
    })
}

fn parse_timestamp(
    input: &str,
    format: &FormatCode<'_>,
    date_system: DateSystem,
    now_serial: Option<f64>,
    dates: Option<&DateConventions>,
) -> Option<(f64, u16)> {
    let (date, time) = if let Some(colon) = input.find(':') {
        let start = input[..colon]
            .char_indices()
            .rev()
            .find(|(_, ch)| ch.is_whitespace())
            .map_or(0, |(index, ch)| index + ch.len_utf8());
        (input[..start].trim(), Some(&input[start..]))
    } else {
        (input, None)
    };
    let clock = match time {
        Some(time) => Some(parse_time(time)?),
        None => None,
    };
    if date.is_empty() {
        return clock;
    }
    let day_first = dates.is_none() && day_first(format, date.contains(['-', '.', ' ']));
    if dates.is_none() && !valid_date_entry(date, day_first) {
        return None;
    }
    let serial = xlsx_calc::functions::datetime::parse_entry_date(
        date,
        day_first,
        date_system,
        now_serial,
        dates,
    )?;
    Some(match clock {
        Some((fraction, _)) => (serial + fraction, 22),
        None => (serial, 14),
    })
}

fn valid_date_entry(date: &str, day_first: bool) -> bool {
    let fields: Vec<_> = date
        .split(['/', '-', '.', ',', ' '])
        .filter(|s| !s.is_empty())
        .collect();
    (2..=3).contains(&fields.len())
        && date
            .chars()
            .all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, '/' | '-' | '.' | ',' | ' '))
        && (fields.len() == 3 || date.contains('/'))
        && (!date.contains(',') || date.bytes().any(|b| b.is_ascii_alphabetic()))
        && (!date.contains('.') || day_first && fields.last().is_some_and(|year| year.len() == 4))
}

fn parse_time(input: &str) -> Option<(f64, u16)> {
    let upper = input.to_ascii_uppercase();
    let am_pm = upper.ends_with("AM") || upper.ends_with("PM");
    let body = if am_pm {
        input[..input.len() - 2].trim_end()
    } else {
        input
    };
    let parts: Vec<_> = body.split(':').collect();
    if !(2..=3).contains(&parts.len())
        || parts
            .iter()
            .any(|p| p.is_empty() || !p.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    let hour: u32 = parts[0].parse().ok()?;
    let minute: u32 = parts[1].parse().ok()?;
    let second: u32 = parts.get(2).map_or(Some(0), |p| p.parse().ok())?;
    if minute >= 60
        || second >= 60
        || (!am_pm && hour >= 24)
        || (am_pm && !(1..=12).contains(&hour))
    {
        return None;
    }
    let hour = if am_pm {
        hour % 12 + if upper.ends_with("PM") { 12 } else { 0 }
    } else {
        hour
    };
    let value = f64::from(hour * 3600 + minute * 60 + second) / 86400.0;
    let id = match (am_pm, parts.len() == 3) {
        (false, false) => 20,
        (false, true) => 21,
        (true, false) => 18,
        (true, true) => 19,
    };
    Some((value, id))
}

/// parse a bare numeric literal; rejects the `inf`/`nan` tokens that
/// `f64::from_str` would accept, so those fall through to text.
fn parse_number(input: &str, separators: NumberSeparators) -> Option<f64> {
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return None;
    }
    let n: f64 = if separators.decimal == '.' {
        trimmed.parse().ok()?
    } else if trimmed.contains('.') {
        return None;
    } else if trimmed.contains(separators.decimal) {
        trimmed.replace(separators.decimal, ".").parse().ok()?
    } else {
        trimmed.parse().ok()?
    };
    n.is_finite().then_some(n)
}

/// build the `CellState` for a raw editor string, evaluating formulas
/// immediately against `provider`; unparseable formulas degrade to raw text.
pub fn cell_state_for_input(input: &str, provider: &dyn CellProvider, sheet: SheetId) -> CellState {
    match parse_input(input) {
        ParsedInput::Clear => CellState::default(),
        ParsedInput::Number(value) => CellState {
            value: CellValue::Number { value },
            ..Default::default()
        },
        ParsedInput::Bool(value) => CellState {
            value: CellValue::Bool { value },
            ..Default::default()
        },
        ParsedInput::Text(value) => CellState {
            value: CellValue::Text { value },
            ..Default::default()
        },
        ParsedInput::Formula(text) => match parse_formula_for_cell(&text, provider, sheet) {
            Ok(expr) if reads_other_workbook(&expr) => CellState {
                formula: Some(text),
                ..Default::default()
            },
            Ok(expr) => {
                let ctx = EvalContext::new(provider, sheet);
                let value = xlsx_calc::evaluate_entered_formula(&expr, &ctx, &text);
                CellState {
                    value: if ctx.read_other_workbook() {
                        CellValue::Empty
                    } else {
                        value
                    },
                    formula: Some(text),
                    ..Default::default()
                }
            }
            Err(_) if is_formula_source(&text) => CellState {
                formula: Some(text),
                ..Default::default()
            },
            Err(_) => CellState {
                value: CellValue::Text {
                    value: input.to_string(),
                },
                ..Default::default()
            },
        },
    }
}

/// build the `CellState` without evaluating: formula text is stored with an
/// `Empty` value for the dependency graph's recalc to fill in afterwards.
pub fn cell_state_for_input_no_eval(input: &str) -> CellState {
    cell_state_from_parsed(input, parse_input(input))
}

pub fn cell_state_from_parsed(input: &str, parsed: ParsedInput) -> CellState {
    match parsed {
        ParsedInput::Clear => CellState::default(),
        ParsedInput::Number(value) => CellState {
            value: CellValue::Number { value },
            ..Default::default()
        },
        ParsedInput::Bool(value) => CellState {
            value: CellValue::Bool { value },
            ..Default::default()
        },
        ParsedInput::Text(value) => CellState {
            value: CellValue::Text { value },
            ..Default::default()
        },
        ParsedInput::Formula(text) if is_formula_source(&text) => CellState {
            value: CellValue::Empty,
            formula: Some(text),
            ..Default::default()
        },
        ParsedInput::Formula(_) => CellState {
            value: CellValue::Text {
                value: input.to_string(),
            },
            ..Default::default()
        },
    }
}

/// whether `source`, a formula without its leading `=`, is one a cell can store:
/// including formulas with indexed external references.
pub fn is_formula_source(source: &str) -> bool {
    xlsx_calc::parser::is_formula_source(source)
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::{Cell, CellRef, Sheet, Workbook};

    #[test]
    fn classifies_edge_cases() {
        assert_eq!(parse_input(""), ParsedInput::Clear);
        assert_eq!(parse_input("00"), ParsedInput::Number(0.0));
        assert_eq!(parse_input("1e3"), ParsedInput::Number(1000.0));
        assert_eq!(parse_input(" 42 "), ParsedInput::Number(42.0));
        assert_eq!(parse_input("="), ParsedInput::Formula(String::new()));
        assert_eq!(parse_input("'=danger"), ParsedInput::Text("=danger".into()));
        assert_eq!(parse_input("-"), ParsedInput::Text("-".into()));
        assert_eq!(parse_input("3.14.15"), ParsedInput::Text("3.14.15".into()));
    }

    #[test]
    fn external_workbook_references_are_formula_sources() {
        for source in [
            "[1]Sheet1!A1",
            "[12]Sheet1!$A$1:$B$2*2",
            "[1]!Rate",
            "[1]!Table1[Amount]",
            "SUM([1]Prices!B2:B4,[2]Sheet1!A1)",
            "'[1]Other sheet'!C3",
            "IF(A1,\"[x]\",[1]Sheet1!A1)",
        ] {
            assert!(is_formula_source(source), "{source}");
        }
        for source in [
            "Table1[Col'#]+[1]Sheet1!A1",
            "[1]!Table1[Col'#]+[1]Sheet1!A1",
            "Table1[[#This Row],[Col'#]]+[1]Sheet1!A1",
            "[1]!_Rate*2",
        ] {
            assert!(is_formula_source(source), "{source}");
        }
        for source in [
            "[1]!123",
            "[1]!\"hello\"",
            "[1]!(1+2)",
            "[1]!+A1",
            "[1]!Sheet1!A1",
            "[1]!Sheet1:Sheet2!A1",
            "[1]!'My sheet'!A1",
            "[1]!A1",
            "[1]![2]Sheet1!A1",
            "Table1[[1]!a]",
            "Table1[ [1]Sheet1!A1]",
            "[1]Sheet1!",
            "[]Sheet1!A1",
            "[x]Sheet1!A1",
            "[1]Sheet1",
            "A1[1]Sheet1!A1",
            "\"[1]Sheet1!A1",
            "SUM(",
        ] {
            assert!(!is_formula_source(source), "{source}");
        }
    }

    #[test]
    fn formula_source_validation_preserves_the_add_in_call_syntax() {
        assert!(is_formula_source("[1]!AddIn(1)"));
        for source in [
            "[1] !AddIn(1)",
            "[1]! AddIn(1)",
            "[1]!A$1(1)",
            r"[1]!\AddIn(1)",
        ] {
            assert!(!is_formula_source(source), "{source}");
        }
    }

    #[test]
    fn booleans_are_case_insensitive() {
        assert_eq!(parse_input("true"), ParsedInput::Bool(true));
        assert_eq!(parse_input("TRUE"), ParsedInput::Bool(true));
        assert_eq!(parse_input("False"), ParsedInput::Bool(false));
    }

    #[test]
    fn rejects_non_finite_number_tokens() {
        assert_eq!(parse_input("inf"), ParsedInput::Text("inf".into()));
        assert_eq!(parse_input("nan"), ParsedInput::Text("nan".into()));
        assert_eq!(
            parse_input("infinity"),
            ParsedInput::Text("infinity".into())
        );
    }

    #[test]
    fn a_weekday_is_not_the_day_in_dates_typed_with_slashes() {
        let feb = ParsedInput::Number(46054.0);
        let jan = ParsedInput::Number(46024.0);
        let long = "dddd, mmmm d, yyyy";
        for (code, input, expected) in [
            (long, "2/1/2026", feb.clone()),
            (long, "2/1/2026 0:00", feb.clone()),
            ("[$-F800]dddd, mmmm dd, yyyy", "2/1/2026", feb.clone()),
            ("ddd m/d", "2/1/2026", feb.clone()),
            (long, "31/1/2026", ParsedInput::Text("31/1/2026".into())),
            (long, "2-1-2026", jan.clone()),
            (long, "2.1.2026", jan.clone()),
            (long, "2 1 2026", jan.clone()),
            (long, "2 / 1 / 2026", jan.clone()),
            (long, "2/1-2026", jan.clone()),
            ("mmm-yy", "2/1/2026", feb.clone()),
            ("yyyy-mm-dd", "2/1/2026", feb.clone()),
            ("h:mm dd/mm/yyyy", "2/1/2026", feb.clone()),
            ("[<1]h:mm;dd/mm/yyyy", "2/1/2026", feb),
            ("dddd, d mmmm yyyy", "2/1/2026", jan.clone()),
            ("[$-407]d. mmmm yyyy", "2/1/2026", jan.clone()),
            ("ddd dd/mm", "2/1/2026", jan),
        ] {
            let format = FormatCode::Custom(code);
            let parsed = parse_input_with_context(input, format, DateSystem::V1900, None);
            assert_eq!(parsed.0, expected, "{code} {input}");
        }
    }

    #[test]
    fn dates_times_and_numeric_entry_forms() {
        for (input, expected) in [
            ("1/15/2024", 45306.0),
            ("1/15/24", 45306.0),
            ("2024-01-15", 45306.0),
            ("15-Jan-2024", 45306.0),
            ("15-jAn-24", 45306.0),
            ("January 15, 2024", 45306.0),
            (" 1/15/2024 ", 45306.0),
            ("1/1/00", 36526.0),
            ("1/1/29", 47119.0),
            ("1/1/30", 10959.0),
            ("1/1/99", 36161.0),
            ("2/29/1900", 60.0),
            ("3/1/1900", 61.0),
            ("2/29/2024", 45351.0),
            ("12:00", 0.5),
            ("12:00:00", 0.5),
            ("12:00 AM", 0.0),
            ("12:00 PM", 0.5),
            ("1:30 pm", 13.5 / 24.0),
            ("1:30:15 AM", 5415.0 / 86400.0),
            ("1/15/2024 12:00 PM", 45306.5),
            ("Jan 15, 2024 12:00:00", 45306.5),
            ("15%", 0.15),
            ("12.5%", 0.125),
            ("$1,234.50", 1234.5),
            ("-$5", -5.0),
            ("1,234", 1234.0),
            ("1,234.5", 1234.5),
            (" 15% ", 0.15),
            ("(1234.5)", -1234.5),
            ("(1,234.5)", -1234.5),
            ("($5)", -5.0),
            ("(12.5%)", -0.125),
        ] {
            assert_eq!(parse_input(input), ParsedInput::Number(expected), "{input}");
        }
    }

    #[test]
    fn malformed_entries_remain_text() {
        for input in [
            "2/29/2023",
            "4/31/2024",
            "13/1/2024",
            "1/0/2024",
            "1904-02-30",
            "1/1/10000",
            "24:00",
            "12:60",
            "13:00 PM",
            "0:00 AM",
            "1:30:60",
            "1/15/2024 25:00",
            "1,23",
            "1234,567",
            "$nan",
            "inf%",
            "1/15",
            "hello\u{2003}12:00",
            "(-5)",
            "($-5)",
            "($+5)",
            "($ -5)",
            "(-$5)",
            "($-1,234.50)",
            "()",
            "(5",
        ] {
            assert_eq!(
                parse_input(input),
                ParsedInput::Text(input.into()),
                "{input}"
            );
        }
        assert_eq!(parse_input("'15%"), ParsedInput::Text("15%".into()));
        assert_eq!(
            parse_input_with_context("(1234.5)", FormatCode::Builtin(0), DateSystem::V1900, None),
            (ParsedInput::Number(-1234.5), None)
        );
    }

    #[test]
    fn entry_uses_effective_date_format_epoch_and_clock() {
        let parse =
            |input, format, system, now| parse_input_with_context(input, format, system, now);
        assert_eq!(
            parse(
                "15/1/2024",
                FormatCode::Custom("dd/mm/yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45306.0), None)
        );
        assert_eq!(
            parse(
                "15.01.2024",
                FormatCode::Custom("dd.mm.yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45306.0), None)
        );
        assert_eq!(
            parse(
                "1.2.3",
                FormatCode::Custom("dd.mm.yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Text("1.2.3".into()), None)
        );
        assert_eq!(
            parse(
                "2024-01-15",
                FormatCode::Custom("dd/mm/yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45306.0), None)
        );
        assert_eq!(
            parse(
                "1/2/2024",
                FormatCode::Custom("dd/mm/yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45323.0), None)
        );
        assert_eq!(
            parse(
                "1/2/2024",
                FormatCode::Custom("\"day\" m/d/yyyy"),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45293.0), None)
        );
        assert_eq!(
            parse(
                "1/15/2024",
                FormatCode::Builtin(14),
                DateSystem::V1900,
                None
            ),
            (ParsedInput::Number(45306.0), None)
        );
        assert_eq!(
            parse("1/15/2024", FormatCode::Builtin(0), DateSystem::V1904, None),
            (ParsedInput::Number(43844.0), Some(14))
        );
        assert_eq!(
            parse("1/1/1904", FormatCode::Builtin(0), DateSystem::V1904, None),
            (ParsedInput::Number(0.0), Some(14))
        );
        assert_eq!(
            parse("2/29/1900", FormatCode::Builtin(0), DateSystem::V1904, None),
            (ParsedInput::Text("2/29/1900".into()), None)
        );
        assert_eq!(
            parse(
                "1/15",
                FormatCode::Builtin(0),
                DateSystem::V1900,
                Some(45306.0)
            ),
            (ParsedInput::Number(45306.0), Some(14))
        );
        assert_eq!(
            parse(
                "15/1",
                FormatCode::Custom("d/m/yyyy"),
                DateSystem::V1904,
                Some(45306.0)
            ),
            (ParsedInput::Number(43844.0), None)
        );
        assert_eq!(
            parse(
                "2/29",
                FormatCode::Builtin(0),
                DateSystem::V1900,
                Some(44927.0)
            ),
            (ParsedInput::Text("2/29".into()), None)
        );
    }

    #[test]
    fn general_entries_get_matching_builtin_formats() {
        for (input, id) in [
            ("1/15/2024", 14),
            ("1/15/2024 12:00", 22),
            ("12:00", 20),
            ("12:00:00", 21),
            ("12:00 AM", 18),
            ("12:00:00 PM", 19),
            ("15%", 9),
            ("12.5%", 10),
            ("$1,234.50", 7),
            ("-$5", 7),
            ("1,234", 3),
            ("1,234.5", 4),
            ("(1,234.5)", 4),
            ("($5)", 7),
        ] {
            let (_, format) =
                parse_input_with_context(input, FormatCode::Builtin(0), DateSystem::V1900, None);
            assert_eq!(format, Some(id), "{input}");
            assert_eq!(
                parse_input_with_context(input, FormatCode::Builtin(2), DateSystem::V1900, None).1,
                None,
                "{input}"
            );
        }
    }

    #[test]
    fn regional_date_entry() {
        let general = FormatCode::Builtin(0);
        let ds = DateSystem::V1900;
        let now = Some(46054.0);
        for (locale, decimal, group, short) in [
            ("de-DE", ",", ".", "dd.mm.yyyy"),
            ("fr-FR", ",", "\u{202f}", "dd/mm/yyyy"),
            ("en-GB", ".", ",", "dd/mm/yyyy"),
            ("de-CH", ".", "’", "dd.mm.yyyy"),
            ("ja-JP", ".", ",", "yyyy/mm/dd"),
            ("en-US", ".", ",", ""),
        ] {
            let de = locale.starts_with("de");
            let us = locale == "en-US";
            let mut wire = serde_json::json!({ "decimal": decimal, "group": group });
            if !us {
                wire["dates"] = serde_json::json!({
                    "language": &locale[..2], "shortDate": short, "longDate": "dddd d mmmm yyyy",
                    "time": "hh:mm:ss"
                });
            }
            let compact = serde_json::from_value(wire.clone()).unwrap();
            if de {
                let mut months = ["Monat"; 12];
                months[2] = "März";
                months[11] = "Dezember";
                wire["dates"]["months"] = serde_json::json!(months);
                months[11] = "Dezembers";
                wire["dates"]["monthsGenitive"] = serde_json::json!(months);
                months[11] = "Dez.";
                wire["dates"]["monthsShort"] = serde_json::json!(months);
            }
            let conventions = serde_json::from_value(wire).unwrap();
            let dec = Some((46387.0, Some(14)));
            let number = Some((1.5, None));
            let dot = if de { dec } else { None };
            for (input, expected) in [
                ("31.12.2026", dot),
                ("31.12.", dot),
                (
                    "31.12",
                    if decimal == "." {
                        Some((31.12, None))
                    } else {
                        dot
                    },
                ),
                (
                    "31/12/2026",
                    if short.starts_with('d') { dec } else { None },
                ),
                ("12/31/2026", if us { dec } else { None }),
                ("1.2.2026", de.then_some((46054.0, Some(14)))),
                ("31. Dez 2026", dot),
                ("31. DEZ. 2026", dot),
                ("31. Dezember 2026", dot),
                ("31. dezembers 2026", dot),
                ("1. MÄRZ 2026", de.then_some((46082.0, Some(14)))),
                ("31. Deze 2026", None),
                ("31 Dec 2026", dec),
                ("2026-12-31", dec),
                ("2026-12-31 14:30", Some((46387.0 + 14.5 / 24.0, Some(22)))),
                ("14:30", Some((14.5 / 24.0, Some(20)))),
                (
                    "1.5",
                    match locale {
                        "de-DE" => Some((46143.0, Some(14))),
                        "fr-FR" => None,
                        _ => number,
                    },
                ),
                ("1,5", if decimal == "," { number } else { None }),
                ("31/02/2026", None),
                ("1..5", None),
                ("5.-3", None),
                ("5.-", None),
                ("5. - 3", None),
                ("1. - 3.", None),
                ("1-2.", None),
                ("5. -3.2026", None),
                ("10-12.5", None),
                ("1.5 - 3", None),
                ("31-12", None),
                ("31. 12. 2026", dot),
                ("31-Dec", if us { None } else { dec }),
                ("Dec-31", None),
                ("Dez.-31", None),
                ("31--Dec", None),
                ("31..Dezember", None),
                ("31. .Dezember 2026", None),
                ("31,,Dezember 2026", None),
                ("31 - Dec", if us { None } else { dec }),
                ("31/Dec.", if us { None } else { dec }),
            ] {
                let parsed =
                    parse_input_with_separators(input, general.clone(), ds, now, &conventions);
                let expected = expected
                    .map_or((ParsedInput::Text(input.into()), None), |(n, id)| {
                        (ParsedInput::Number(n), id)
                    });
                assert_eq!(parsed, expected, "{locale} {input}");
                if de && !input.chars().any(char::is_alphabetic) {
                    assert_eq!(
                        parsed,
                        parse_input_with_separators(input, general.clone(), ds, now, &compact)
                    );
                }
                if us {
                    assert_eq!(
                        parsed,
                        parse_input_with_context(input, general.clone(), ds, now)
                    );
                }
            }
            if de {
                let format = FormatCode::Custom("m/d/yy");
                let value = 46054.604166666664;
                let text = date_input(value, format.clone(), ds, &conventions).unwrap();
                assert_eq!(text, "01.02.2026 14:30:00");
                assert!(date_input(value + 0.000001, format.clone(), ds, &conventions).is_none());
                assert_eq!(
                    parse_input_with_separators(&text, format, ds, now, &conventions),
                    (ParsedInput::Number(value), None)
                );
            }
        }
    }

    #[test]
    fn number_separators_on_entry() {
        let de = NumberSeparators {
            decimal: ',',
            group: '.',
        };
        let parse = |s: &str, format| {
            parse_input_with_separators(s, format, DateSystem::V1900, None, &de.into())
        };
        let general = |s| parse(s, FormatCode::Builtin(0));
        for (s, n, id) in [
            ("80,5", 80.5, None),
            ("1.234", 1234.0, Some(3)),
            ("1,234", 1.234, None),
            ("1.234,56", 1234.56, Some(4)),
            ("(1.234,56)", -1234.56, Some(4)),
            ("12,5 %", 0.125, Some(10)),
            ("1,2E-3", 0.0012, None),
            ("-$1.234,50", -1234.5, Some(7)),
        ] {
            assert_eq!(general(s), (ParsedInput::Number(n), id), "{s}");
        }
        for s in [
            "1.2",
            "1.23,45",
            "1,234.56",
            "1.23.456",
            "1,,2",
            "21.12.2026",
            "12,50 €",
            "0.125",
            "1,5E999",
        ] {
            assert_eq!(general(s), (ParsedInput::Text(s.into()), None), "{s}");
        }
        let euro = FormatCode::Custom("#,##0.00 [$€-407]");
        let mixed = FormatCode::Custom("#,##0.00 [$€-407];#,##0.00 [$CHF-807]");
        for (input, format) in [
            ("12,50 €", euro.clone()),
            ("12,50 CHF", FormatCode::Custom("#,##0.00 [$CHF-807]")),
            ("12,50 CHF", FormatCode::Custom(r#"#,##0.00 "CHF""#)),
            ("5,25 % p.a.", FormatCode::Custom(r#"0.00"% p.a.""#)),
            ("12,50 €", FormatCode::Custom("0.00E+00 [$€-407]")),
            ("12,5 Zoll", FormatCode::Custom(r#"# ?/? "Zoll""#)),
            ("500 g", FormatCode::Custom("0.0\\ \\k\\g")),
        ] {
            assert_eq!(
                parse(input, format),
                (ParsedInput::Text(input.into()), None),
                "{input}"
            );
        }
        assert_eq!(
            parse("-12)", FormatCode::Custom("0;(0)")),
            (ParsedInput::Text("-12)".into()), None)
        );
        assert_eq!(
            parse("-1.234,50CHF", mixed.clone()),
            (ParsedInput::Text("-1.234,50CHF".into()), None)
        );
        for format in [
            euro,
            mixed,
            FormatCode::Builtin(0),
            FormatCode::Custom("[$CHF-807] #,##0.00"),
            FormatCode::Custom("0 [$CHF-807] 00"),
        ] {
            assert_eq!(
                parse("12,50 CHF", format),
                (ParsedInput::Text("12,50 CHF".into()), None)
            );
        }
        assert_eq!(
            parse("21.12.2026", FormatCode::Custom("dd.mm.yyyy")).0,
            parse_input("2026-12-21")
        );
        assert_eq!(
            parse("80,5", FormatCode::Builtin(49)).0,
            ParsedInput::Text("80,5".into())
        );
        assert_eq!(general("'80,5").0, ParsedInput::Text("80,5".into()));
        assert_eq!(
            general("=SUM(1,2)").0,
            ParsedInput::Formula("SUM(1,2)".into())
        );
        assert_eq!(parse_input("1.234"), ParsedInput::Number(1.234));
        assert_eq!(parse_input("1,234"), ParsedInput::Number(1234.0));
        for s in ["1'234.50", "1’234.50"] {
            let ch = NumberSeparators {
                decimal: '.',
                group: '’',
            };
            assert_eq!(
                parse_input_with_separators(
                    s,
                    FormatCode::Builtin(0),
                    DateSystem::V1900,
                    None,
                    &ch.into(),
                )
                .0,
                ParsedInput::Number(1234.5)
            );
        }
    }

    #[test]
    fn accounting_amounts_with_a_unit_stay_text() {
        let de = NumberSeparators {
            decimal: ',',
            group: '.',
        };
        for code in [
            "#,##0.00 [$€-407];(#,##0.00 [$€-407])",
            "#,##0.00 [$CHF-807];(#,##0.00 [$€-407])",
        ] {
            let parse = |s| {
                parse_input_with_separators(
                    s,
                    FormatCode::Custom(code),
                    DateSystem::V1900,
                    None,
                    &de.into(),
                )
            };
            assert_eq!(
                parse("(12,50 €)"),
                (ParsedInput::Text("(12,50 €)".into()), None)
            );
            assert_eq!(
                parse("(12,50 CHF)"),
                (ParsedInput::Text("(12,50 CHF)".into()), None)
            );
        }
    }

    #[test]
    fn amounts_with_a_unit_stay_text() {
        let de = NumberSeparators {
            decimal: ',',
            group: '.',
        };
        for (input, code) in [
            ("12 T€", "#,##0,\"T€\""),
            ("12,5 T€", "#,##0,.0 \"T€\""),
            ("2,5 Mio. €", "#,##0.0,,\"Mio. €\""),
            ("12,50 €", "#,##0.00,[$€-407]"),
        ] {
            assert_eq!(
                parse_input_with_separators(
                    input,
                    FormatCode::Custom(code),
                    DateSystem::V1900,
                    None,
                    &de.into()
                ),
                (ParsedInput::Text(input.into()), None),
                "{input}"
            );
        }
        assert_eq!(
            parse_input_with_separators(
                "12,50 €",
                FormatCode::Custom("#,##0.00 [$€-407]"),
                DateSystem::V1900,
                None,
                &de.into()
            ),
            (ParsedInput::Text("12,50 €".into()), None)
        );
    }

    #[test]
    fn percent_format_suffixes_read_as_percent() {
        let de = NumberSeparators {
            decimal: ',',
            group: '.',
        };
        for separators in [de, NumberSeparators::default()] {
            for code in ["0.0\"%\"", "0\\%"] {
                let parse = |input: &str| {
                    parse_input_with_separators(
                        input,
                        FormatCode::Custom(code),
                        DateSystem::V1900,
                        None,
                        &separators.into(),
                    )
                };
                assert_eq!(parse("12%").0, ParsedInput::Number(0.12), "{code}");
                assert_eq!(parse("(12%)").0, ParsedInput::Number(-0.12), "{code}");
            }
        }
        assert_eq!(parse_input("12%"), ParsedInput::Number(0.12));
        assert_eq!(parse_input("(12%)"), ParsedInput::Number(-0.12));
    }

    #[test]
    fn space_grouped_numbers_use_non_breaking_spaces() {
        let fr = NumberSeparators {
            decimal: ',',
            group: '\u{202f}',
        };
        let sv = NumberSeparators {
            decimal: ',',
            group: '\u{a0}',
        };
        for separators in [fr, sv] {
            for space in ['\u{a0}', '\u{202f}'] {
                let input = format!("1{space}234,56");
                assert_eq!(
                    parse_input_with_separators(
                        &input,
                        FormatCode::Builtin(0),
                        DateSystem::V1900,
                        None,
                        &separators.into()
                    )
                    .0,
                    ParsedInput::Number(1234.56),
                    "{input}"
                );
            }
            for space in [' ', '\u{2009}'] {
                let input = format!("1{space}234,56");
                assert_eq!(
                    parse_input_with_separators(
                        &input,
                        FormatCode::Builtin(0),
                        DateSystem::V1900,
                        None,
                        &separators.into()
                    )
                    .0,
                    ParsedInput::Text(input.clone()),
                    "{input}"
                );
            }
        }
        let parse = |input: &str| {
            parse_input_with_separators(
                input,
                FormatCode::Builtin(0),
                DateSystem::V1900,
                None,
                &fr.into(),
            )
        };
        for input in [
            "12 34,5",
            "1 2345",
            "0 1/2",
            "1 234/5",
            "0 800 123 456",
            "005 880 596",
            "1 234,56",
            "-1 234",
            "1 234,5 %",
            "+420 123 456 789",
        ] {
            assert_eq!(parse(input).0, ParsedInput::Text(input.into()), "{input}");
        }
        for (input, expected) in [
            ("0,5", 0.5),
            ("0 %", 0.0),
            ("1\u{a0}234,56", 1234.56),
            ("1\u{202f}234,5 %", 12.345),
        ] {
            assert_eq!(parse(input).0, ParsedInput::Number(expected), "{input}");
        }
        assert_eq!(parse_input("0,125"), ParsedInput::Number(125.0));
        let de = NumberSeparators {
            decimal: ',',
            group: '.',
        };
        assert_eq!(
            parse_input_with_separators(
                "1.234,5 %",
                FormatCode::Builtin(0),
                DateSystem::V1900,
                None,
                &de.into()
            )
            .0,
            ParsedInput::Number(12.345)
        );
        assert_eq!(
            parse_input("1,234.5 %"),
            ParsedInput::Text("1,234.5 %".into())
        );
        assert_eq!(parse_input("0,800,123"), ParsedInput::Number(800_123.0));
        assert_eq!(parse("12:00").0, ParsedInput::Number(0.5));
        assert_eq!(parse("1/15/2024").0, ParsedInput::Number(45306.0));
        assert_eq!(parse_input("1 234"), ParsedInput::Text("1 234".into()));
        assert_eq!(parse_input("0 1/2"), ParsedInput::Text("0 1/2".into()));
    }

    #[test]
    fn typed_numbers_in_general_cells() {
        fn general(input: &str) -> (ParsedInput, Option<u16>) {
            parse_input_with_context(input, FormatCode::Builtin(0), DateSystem::V1900, None)
        }
        let number = |value: f64, id: Option<u16>| (ParsedInput::Number(value), id);
        let text = |input: &str| (ParsedInput::Text(input.into()), None);
        for (input, expected) in [
            ("1,234.5", number(1234.5, Some(4))),
            ("  1,234.5  ", number(1234.5, Some(4))),
            ("-1,234", number(-1234.0, Some(3))),
            ("+1,234,567", number(1_234_567.0, Some(3))),
            ("12.5%", number(0.125, Some(10))),
            (" 12.5% ", number(0.125, Some(10))),
            ("1,234%", number(12.34, Some(9))),
            ("-12.5%", number(-0.125, Some(10))),
            ("(1234.5)", number(-1234.5, None)),
            ("( 1234.5 )", number(-1234.5, None)),
            ("(1,234)", number(-1234.0, Some(3))),
            ("  42  ", number(42.0, None)),
            ("00123", number(123.0, None)),
            ("1,2,3", text("1,2,3")),
            ("1,2,2024", text("1,2,2024")),
            ("12,31,2024", text("12,31,2024")),
            ("1,23", text("1,23")),
            ("12,3456", text("12,3456")),
            ("1,234,56", text("1,234,56")),
            ("1234,567.5", text("1234,567.5")),
            (",123", text(",123")),
            ("1,234.", text("1,234.")),
            ("1,,234", text("1,,234")),
            ("1,234 5", text("1,234 5")),
            ("%12", text("%12")),
            ("12%%", text("12%%")),
            ("(1,234", text("(1,234")),
            ("'1,234.5", text("1,234.5")),
            ("'12.5%", text("12.5%")),
            ("'(1234.5)", text("(1234.5)")),
            ("Jan 2, 2003", number(37623.0, Some(14))),
            ("January 15, 2024", number(45306.0, Some(14))),
            ("15 Jan, 2024", number(45306.0, Some(14))),
            ("1-2-3", number(37623.0, Some(14))),
            ("1-2-2024", number(45293.0, Some(14))),
            ("1/2/2024", number(45293.0, Some(14))),
        ] {
            assert_eq!(general(input), expected, "{input}");
        }
    }

    #[test]
    fn text_formats_keep_literal_input() {
        for format in [FormatCode::Builtin(49), FormatCode::Custom("@")] {
            for input in [
                "1/15/2024",
                "15%",
                "$1,234.50",
                "12:00",
                "=1+1",
                "TRUE",
                "'15%",
            ] {
                assert_eq!(
                    parse_input_with_context(input, format.clone(), DateSystem::V1900, None),
                    (
                        ParsedInput::Text(input.strip_prefix('\'').unwrap_or(input).into()),
                        None
                    ),
                );
            }
        }
    }

    fn wb_with(cells: &[(&str, f64)]) -> Workbook {
        let mut sheet = Sheet::new("Sheet1");
        for (a1, v) in cells {
            sheet.set_cell(
                CellRef::parse_a1(a1).unwrap(),
                Cell {
                    value: CellValue::Number { value: *v },
                    ..Cell::default()
                },
            );
        }
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        wb
    }

    #[test]
    fn formula_evaluates_against_provider_on_entry() {
        let wb = wb_with(&[("A1", 2.0), ("A2", 3.0)]);
        let state = cell_state_for_input("=SUM(A1:A2)", &wb, SheetId(0));
        assert_eq!(state.value, CellValue::Number { value: 5.0 });
        assert_eq!(state.formula.as_deref(), Some("SUM(A1:A2)"));
    }

    #[test]
    fn formula_entry_evaluates_in_the_workbook_date_system() {
        let mut wb = wb_with(&[]);
        wb.date_system = DateSystem::V1904;
        let state = cell_state_for_input("=DATE(2026,11,1)", &wb, SheetId(0));
        assert_eq!(state.value, CellValue::Number { value: 44865.0 });
    }

    #[test]
    fn formula_entry_matches_recalc() {
        let mut wb = wb_with(&[]);
        wb.styles.num_fmts.push((164, "£0.00".into()));
        let at = CellRef::new(0, 0);
        let number = |value| CellValue::Number { value };
        let difference = 0.3_f64 - (0.1 + 0.2);
        for (input, expected) in [
            ("=\"£12\"+1", number(13.0)),
            ("=0.3-(0.1+0.2)", number(0.0)),
            ("=(0.3-(0.1+0.2))", number(difference)),
            ("=0.3-(0.1+0.2)=0", CellValue::Bool { value: false }),
            ("=(0.3-(0.1+0.2))*2", number(difference * 2.0)),
            ("=1E-20-0", number(1E-20)),
            ("=(43.1-43.2)+1", number((43.1_f64 - 43.2) + 1.0)),
        ] {
            let state = cell_state_for_input(input, &wb, SheetId(0));
            assert_eq!(state.value, expected, "{input}");
            wb.sheets[0].set_cell(
                at,
                Cell {
                    formula: state.formula,
                    ..Default::default()
                },
            );
            xlsx_calc::rebuild_and_recalc_all(&mut wb, None);
            assert_eq!(state.value, wb.sheets[0].cell(at).unwrap().value, "{input}");
        }
    }

    #[test]
    fn formulas_reading_another_workbook_enter_without_a_value() {
        let mut wb = wb_with(&[]);
        for (name, formula) in [("Rate", "'[1]Other sheet'!$C$3"), ("Chain", "Rate*2")] {
            wb.defined_names.push(xlsx_model::DefinedName {
                name: name.into(),
                formula: formula.into(),
                local_sheet: None,
                hidden: false,
            });
        }
        for input in [
            "='[1]Other sheet'!C3*2",
            "=[1]Sheet1!A1",
            "=IFERROR('[1]Data'!A1,0)",
            "=IFERROR(Chain,0)",
        ] {
            let state = cell_state_for_input(input, &wb, SheetId(0));
            assert_eq!(state.value, CellValue::Empty, "{input}");
            assert_eq!(state.formula.as_deref(), input.strip_prefix('='));
        }
    }

    #[test]
    fn unparseable_formula_degrades_to_raw_text() {
        let wb = wb_with(&[]);
        let state = cell_state_for_input("=SUM(", &wb, SheetId(0));
        assert_eq!(
            state.value,
            CellValue::Text {
                value: "=SUM(".into()
            }
        );
        assert!(state.formula.is_none());
    }

    /// Excel 365 for Mac result: a literal of 1E+308 or more cannot be
    /// entered, so such input never becomes a formula.
    #[test]
    fn literals_past_excels_range_never_become_formulas() {
        let wb = wb_with(&[]);
        for input in ["=AVERAGE(1E308,1E308)", "=1E+308*0"] {
            for state in [
                cell_state_for_input(input, &wb, SheetId(0)),
                cell_state_for_input_no_eval(input),
            ] {
                assert_eq!(
                    state.value,
                    CellValue::Text {
                        value: input.into()
                    }
                );
                assert!(state.formula.is_none(), "{input}");
            }
        }
        let state = cell_state_for_input("=9.99999999999999E+307", &wb, SheetId(0));
        assert_eq!(
            state.value,
            CellValue::Number {
                value: 9.999_999_999_999_99e307
            }
        );
    }

    #[test]
    fn empty_input_clears() {
        let wb = wb_with(&[]);
        assert_eq!(
            cell_state_for_input("", &wb, SheetId(0)),
            CellState::default()
        );
    }

    #[test]
    fn no_eval_stores_formula_without_value() {
        let state = cell_state_for_input_no_eval("=SUM(A1:A2)");
        assert_eq!(state.value, CellValue::Empty);
        assert_eq!(state.formula.as_deref(), Some("SUM(A1:A2)"));
    }

    #[test]
    fn no_eval_coerces_literals_and_degrades_bad_formula() {
        assert_eq!(
            cell_state_for_input_no_eval("42").value,
            CellValue::Number { value: 42.0 }
        );
        let bad = cell_state_for_input_no_eval("=SUM(");
        assert_eq!(
            bad.value,
            CellValue::Text {
                value: "=SUM(".into()
            }
        );
        assert!(bad.formula.is_none());
    }
}
