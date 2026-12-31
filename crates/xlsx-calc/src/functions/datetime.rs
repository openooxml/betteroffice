//! date and time functions on excel 1900-system serials, including the
//! deliberate 1900 leap-year bug (serial 60 = phantom 1900-02-29). a 1904
//! workbook's serials are moved onto 1900 serials on the way in and back on
//! the way out; the injected clock is always a 1900 serial.

use xlsx_model::numfmt::DateConventions;
use xlsx_model::{CellValue, DateSystem, ErrorValue};

use crate::eval::{EvalContext, err, evaluate, num, to_text};
use crate::parser::Expr;

use super::{nth_int, nth_number, omitted};

/// the phantom 1900-02-29; serials above it are shifted by one real day.
const PHANTOM: i64 = 60;
/// serial = unix day count + 25568 below the phantom day (serial 1 = 1900-01-01).
const SERIAL_OFFSET: i64 = 25_568;
/// 9999-12-31, the last date excel can hold.
const MAX_SERIAL: i64 = 2_958_465;

/// the 1900 serial of 1904-01-01, serial 0 of the 1904 system.
const EPOCH_1904: i64 = 1_462;

pub(super) fn in_date_range(serial: i64) -> bool {
    (0..=MAX_SERIAL).contains(&serial)
}

/// a workbook serial as the 1900 serial of the same day. a negative 1904
/// serial has no date and stays out of range.
pub(super) fn to_1900(serial: i64, system: DateSystem) -> i64 {
    match system {
        DateSystem::V1904 if serial >= 0 => serial.saturating_add(EPOCH_1904),
        _ => serial,
    }
}

/// a 1900 serial as a workbook serial; a day before 1904-01-01 has none in
/// the 1904 system.
pub(super) fn from_1900(serial: i64, system: DateSystem) -> Option<i64> {
    match system {
        DateSystem::V1900 => Some(serial),
        DateSystem::V1904 => serial.checked_sub(EPOCH_1904).filter(|s| *s >= 0),
    }
}

/// the last serial the workbook's date system holds (9999-12-31).
fn max_serial(system: DateSystem) -> i64 {
    match system {
        DateSystem::V1900 => MAX_SERIAL,
        DateSystem::V1904 => MAX_SERIAL - EPOCH_1904,
    }
}

/// a date argument as the 1900 serial of its day.
fn day_arg(args: &[Expr], ctx: &EvalContext<'_>, index: usize) -> Result<i64, ErrorValue> {
    nth_number(args, ctx, index).map(|n| to_1900(n.floor() as i64, ctx.date_system))
}

/// a computed 1900 serial as the cell's number, `#NUM!` when the workbook's
/// date system cannot hold it.
fn serial_value(serial: i64, ctx: &EvalContext<'_>) -> CellValue {
    match from_1900(serial, ctx.date_system) {
        Some(serial) => num(serial as f64),
        None => err(ErrorValue::Num),
    }
}

// howard hinnant's civil-date algorithms
/// days since 1970-01-01 for a proleptic gregorian date, `None` past i64.
fn days_from_civil(y: i64, m: i64, d: i64) -> Option<i64> {
    let y = if m <= 2 { y.checked_sub(1)? } else { y };
    let era = if y >= 0 { y } else { y.checked_sub(399)? } / 400;
    let yoe = y - era * 400;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era.checked_mul(146_097)?.checked_add(doe - 719_468)
}

/// (year, month, day) for a day count since 1970-01-01.
fn civil_from_days(z: i64) -> (i64, i64, i64) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    (if m <= 2 { y + 1 } else { y }, m, d)
}

/// convert a unix day count to a 1900-system serial, inserting the phantom day.
fn unix_to_serial(unix: i64) -> Option<i64> {
    let base = unix.checked_add(SERIAL_OFFSET)?;
    if base < PHANTOM {
        Some(base)
    } else {
        base.checked_add(1)
    }
}

/// (year, month, day) for a serial. serial 60 is the phantom 1900-02-29;
/// a serial outside excel's date range has no calendar date (returns None).
pub(super) fn serial_to_ymd(serial: i64) -> Option<(i64, i64, i64)> {
    if !in_date_range(serial) {
        return None;
    }
    // excel calls serial 0 "january 0, 1900", which is what a blank date cell
    // reads as, so YEAR, MONTH and DATEDIF all answer for it
    if serial == 0 {
        return Some((1900, 1, 0));
    }
    if serial == PHANTOM {
        return Some((1900, 2, 29));
    }
    let adjusted = if serial > PHANTOM { serial - 1 } else { serial };
    Some(civil_from_days(adjusted - SERIAL_OFFSET))
}

/// (year, month, day) for any 1900 serial, outside excel's date range too,
/// so date arithmetic can step past either end on its way to a date inside;
/// `None` past i64.
pub(super) fn serial_to_civil(serial: i64) -> Option<(i64, i64, i64)> {
    if serial == PHANTOM {
        return Some((1900, 2, 29));
    }
    let adjusted = if serial > PHANTOM { serial - 1 } else { serial };
    adjusted
        .checked_sub(SERIAL_OFFSET)
        .filter(|days| days.unsigned_abs() < 1 << 40)
        .map(civil_from_days)
}

/// the 1900 serial of any proleptic gregorian date, outside excel's range
/// too; `None` past i64.
pub(super) fn civil_to_serial(year: i64, month: i64, day: i64) -> Option<i64> {
    if (year, month, day) == (1900, 2, 29) {
        return Some(PHANTOM);
    }
    unix_to_serial(days_from_civil(year, month, day)?)
}

/// serial for a (year, month, day) under excel's DATE rules: months and day
/// overflow roll over, phantom 1900-02-29 maps to serial 60. `None` for a
/// date outside excel's range.
fn date_to_serial(year: i64, month: i64, day: i64) -> Option<i64> {
    if year == 1900 && month == 2 && day == 29 {
        return Some(PHANTOM);
    }
    let month = month.checked_sub(1)?;
    let y = year.checked_add(month.div_euclid(12))?;
    let m = month.rem_euclid(12) + 1;
    let unix = days_from_civil(y, m, 1)?.checked_add(day.checked_sub(1)?)?;
    unix_to_serial(unix).filter(|serial| in_date_range(*serial))
}

pub(super) fn days_in_month(year: i64, month: i64) -> i64 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if is_leap(year) => 29,
        2 => 28,
        _ => 30,
    }
}

fn is_leap(y: i64) -> bool {
    (y % 4 == 0 && y % 100 != 0) || y % 400 == 0
}

/// DATE(year, month, day). years 0..=1899 are treated as 1900+year (excel).
pub(crate) fn date(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let (y, m, d) = match (
        nth_int(args, ctx, 0),
        nth_int(args, ctx, 1),
        nth_int(args, ctx, 2),
    ) {
        (Ok(y), Ok(m), Ok(d)) => (y, m, d),
        (Err(e), _, _) | (_, Err(e), _) | (_, _, Err(e)) => return err(e),
    };
    let y = if (0..1900).contains(&y) { y + 1900 } else { y };
    if !(0..=9999).contains(&y) {
        return err(ErrorValue::Num);
    }
    match date_to_serial(y, m, d) {
        Some(serial) => serial_value(serial, ctx),
        None => err(ErrorValue::Num),
    }
}

pub(crate) fn year(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    ymd_part(args, ctx, |(y, _, _)| y)
}

pub(crate) fn month(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    ymd_part(args, ctx, |(_, m, _)| m)
}

pub(crate) fn day(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    ymd_part(args, ctx, |(_, _, d)| d)
}

/// WEEKDAY(serial, [type]): type 1 (default) = 1..7 Sun..Sat; 2/11..17 shift
/// the first day of the week; 3 = 0..6 Mon..Sun.
/// WEEKNUM(serial, [type]): the week containing Jan 1 is week 1, and a week
/// starts on the day `type` names. type 21 is the ISO rule and defers to
/// [`isoweeknum`].
pub(crate) fn weeknum(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return err(ErrorValue::Value);
    }
    let serial = match day_arg(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let kind = if args.len() == 2 {
        match nth_int(args, ctx, 1) {
            Ok(k) => k,
            Err(e) => return err(e),
        }
    } else {
        1
    };
    if kind == 21 {
        return iso_week(serial);
    }
    // the weekday index the week starts on, as an offset from sunday
    let start = match kind {
        1 | 17 => 0,
        2 | 11 => 1,
        12 => 2,
        13 => 3,
        14 => 4,
        15 => 5,
        16 => 6,
        _ => return err(ErrorValue::Num),
    };
    // excel's serial 0 is the phantom day before 1900-01-01, and is week 0
    let year = match serial_to_ymd(serial) {
        Some((year, _, _)) => year,
        None if serial == 0 => 1900,
        None => return err(ErrorValue::Num),
    };
    let Some(jan1) = date_to_serial(year, 1, 1) else {
        return err(ErrorValue::Num);
    };
    // serial 1 is a sunday, so `(serial - 1) % 7` is the offset from sunday
    let offset = ((jan1 - 1).rem_euclid(7) - start).rem_euclid(7);
    num(((serial - jan1 + offset).div_euclid(7) + 1) as f64)
}

/// ISOWEEKNUM(serial): ISO 8601 — weeks start monday, week 1 holds the first
/// thursday of the year.
pub(crate) fn isoweeknum(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    match day_arg(args, ctx, 0) {
        Ok(n) => iso_week(n),
        Err(e) => err(e),
    }
}

fn iso_week(serial: i64) -> CellValue {
    if serial_to_ymd(serial).is_none() {
        return err(ErrorValue::Num);
    }
    // monday=0 .. sunday=6; serial 1 is a sunday, so shift by 1
    let weekday = (serial - 1).rem_euclid(7);
    let monday = (weekday + 6) % 7;
    let thursday = serial - monday + 3;
    let Some((iso_year, _, _)) = serial_to_ymd(thursday) else {
        return err(ErrorValue::Num);
    };
    let Some(jan1) = date_to_serial(iso_year, 1, 1) else {
        return err(ErrorValue::Num);
    };
    num(((thursday - jan1) / 7 + 1) as f64)
}

pub(crate) fn weekday(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return err(ErrorValue::Value);
    }
    let serial = match day_arg(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let kind = if args.len() == 2 {
        match nth_int(args, ctx, 1) {
            Ok(k) => k,
            Err(e) => return err(e),
        }
    } else {
        1
    };
    if !in_date_range(serial) {
        return err(ErrorValue::Num);
    }
    // d0: 0=Sat,1=Sun,...,6=Fri (serial 1 = sunday)
    let d0 = serial.rem_euclid(7);
    let result = match kind {
        1 => {
            if d0 == 0 {
                7
            } else {
                d0
            }
        }
        2 | 11 => (d0 + 5).rem_euclid(7) + 1,
        3 => (d0 + 5).rem_euclid(7),
        12..=17 => {
            let first = (2 + (kind - 11)).rem_euclid(7);
            (d0 - first).rem_euclid(7) + 1
        }
        _ => return err(ErrorValue::Num),
    };
    num(result as f64)
}

/// EDATE(start, months): the same day-of-month `months` away, clamped to the
/// target month's length.
pub(crate) fn edate(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    shifted_month(args, ctx, false)
}

/// EOMONTH(start, months): the last day of the month `months` away.
pub(crate) fn eomonth(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    shifted_month(args, ctx, true)
}

/// TODAY(): the injected date, time truncated; no injected clock -> #VALUE!.
pub(crate) fn today(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if !args.is_empty() {
        return err(ErrorValue::Value);
    }
    match ctx.now_serial {
        Some(s) => clock_value(s.floor(), ctx),
        None => {
            ctx.record_unsupported_function();
            err(ErrorValue::Value)
        }
    }
}

/// NOW(): the injected date and time. absent clock -> #VALUE!.
pub(crate) fn now(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if !args.is_empty() {
        return err(ErrorValue::Value);
    }
    match ctx.now_serial {
        Some(s) => clock_value(s, ctx),
        None => {
            ctx.record_unsupported_function();
            err(ErrorValue::Value)
        }
    }
}

/// the injected 1900-serial clock in the workbook's date system.
fn clock_value(serial: f64, ctx: &EvalContext<'_>) -> CellValue {
    match ctx.date_system {
        DateSystem::V1900 => num(serial),
        DateSystem::V1904 if serial >= EPOCH_1904 as f64 => num(serial - EPOCH_1904 as f64),
        DateSystem::V1904 => err(ErrorValue::Num),
    }
}

pub(crate) fn hour(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    time_part(args, ctx, |secs| secs / 3600)
}

pub(crate) fn minute(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    time_part(args, ctx, |secs| (secs / 60) % 60)
}

pub(crate) fn second(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    time_part(args, ctx, |secs| secs % 60)
}

/// TIME(hour, minute, second): a fraction of a day in [0, 1), whole days left
/// out. each part goes down to a whole number of at most 32767.
pub(crate) fn time(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let (h, m, s) = match (
        nth_number(args, ctx, 0),
        nth_number(args, ctx, 1),
        nth_number(args, ctx, 2),
    ) {
        (Ok(h), Ok(m), Ok(s)) => (h, m, s),
        (Err(e), _, _) | (_, Err(e), _) | (_, _, Err(e)) => return err(e),
    };
    let [h, m, s] = [h, m, s].map(f64::floor);
    let seconds = h * 3600.0 + m * 60.0 + s;
    if seconds < 0.0 || [h, m, s].into_iter().any(|part| part > 32_767.0) {
        return err(ErrorValue::Num);
    }
    num((seconds / 86_400.0).fract())
}

/// DATEDIF(start, end, unit): complete intervals between two dates; units are
/// `Y`, `M`, `D`, `YM`, `YD`, `MD`.
pub(crate) fn datedif(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let s1 = match nth_number(args, ctx, 0) {
        Ok(n) => to_1900(n.floor() as i64, ctx.date_system),
        Err(e) => return err(e),
    };
    let s2 = match nth_number(args, ctx, 1) {
        Ok(n) => to_1900(n.floor() as i64, ctx.date_system),
        Err(e) => return err(e),
    };
    let unit = match to_text(&evaluate(&args[2], ctx)) {
        Ok(s) => s.to_uppercase(),
        Err(e) => return err(e),
    };
    if s2 < s1 {
        return err(ErrorValue::Num);
    }
    let (a, b) = match (serial_to_ymd(s1), serial_to_ymd(s2)) {
        (Some(a), Some(b)) => (a, b),
        _ => return err(ErrorValue::Num),
    };
    let (y1, m1, d1) = a;
    let (y2, m2, d2) = b;
    let months = complete_months(y1, m1, d1, y2, m2, d2);
    let days = || {
        if d2 >= d1 {
            return d2 - d1;
        }
        let (py, pm) = if m2 == 1 { (y2 - 1, 12) } else { (y2, m2 - 1) };
        days_in_month(py, pm) - d1 + d2
    };
    let value = match unit.as_str() {
        "D" => (s2 - s1) as f64,
        "Y" => {
            let mut years = y2 - y1;
            if (m2, d2) < (m1, d1) {
                years -= 1;
            }
            years as f64
        }
        "M" => months as f64,
        "YM" => (months % 12) as f64,
        "MD" => days() as f64,
        // the whole months count from the start, then the days "MD" gives
        "YD" => {
            let Some(after) = date_to_serial(y1, m1 + months % 12, d1) else {
                return err(ErrorValue::Num);
            };
            (after - s1 + days()) as f64
        }
        _ => return err(ErrorValue::Num),
    };
    num(value)
}

fn complete_months(y1: i64, m1: i64, d1: i64, y2: i64, m2: i64, d2: i64) -> i64 {
    let mut months = (y2 - y1) * 12 + (m2 - m1);
    if d2 < d1 {
        months -= 1;
    }
    months
}

fn ymd_part(args: &[Expr], ctx: &EvalContext<'_>, pick: fn((i64, i64, i64)) -> i64) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let serial = match day_arg(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    match serial_to_ymd(serial) {
        Some(ymd) => num(pick(ymd) as f64),
        None => err(ErrorValue::Num),
    }
}

fn shifted_month(args: &[Expr], ctx: &EvalContext<'_>, end_of_month: bool) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let serial = match day_arg(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let months = match nth_int(args, ctx, 1) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let (y, m, d) = match serial_to_ymd(serial) {
        Some(v) => v,
        None => return err(ErrorValue::Num),
    };
    let Some(total) = (y * 12 + (m - 1)).checked_add(months) else {
        return err(ErrorValue::Num);
    };
    let ty = total.div_euclid(12);
    let tm = total.rem_euclid(12) + 1;
    let target_day = if end_of_month {
        days_in_month(ty, tm)
    } else {
        d.min(days_in_month(ty, tm))
    };
    match date_to_serial(ty, tm, target_day) {
        Some(serial) => serial_value(serial, ctx),
        None => err(ErrorValue::Num),
    }
}

fn time_part(args: &[Expr], ctx: &EvalContext<'_>, pick: fn(i64) -> i64) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let value = evaluate(&args[0], ctx);
    let serial = match (ctx.number(&value), &value) {
        // a time that cannot be read is no midnight
        (Err(_), CellValue::Text { value }) => moment_text(value, ctx).ok_or(ErrorValue::Value),
        (serial, _) => serial,
    };
    let serial = match serial {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    if !(0.0..max_serial(ctx.date_system) as f64 + 1.0).contains(&serial) {
        return err(ErrorValue::Num);
    }
    let frac = serial - serial.floor();
    // round to the nearest second to absorb float noise in the day fraction
    let secs = (frac * 86_400.0).round() as i64 % 86_400;
    num(pick(secs) as f64)
}

/// DATEVALUE(text): the serial of a date written as text, 0 for a time alone. a
/// time from 24:00 on counts its whole days; a two-digit year below 30 is 2000s,
/// otherwise 1900s.
pub(crate) fn datevalue(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let raw = match evaluate(&args[0], ctx) {
        CellValue::Error { value } => return err(value),
        CellValue::Text { value } => value,
        _ => return err(ErrorValue::Value),
    };
    let days = moment(&raw, |date| parse_date_text(date, ctx))
        .map(|(date, clock)| date.saturating_add(clock.floor() as i64))
        .filter(|serial| *serial <= max_serial(ctx.date_system))
        // what follows the date is no time
        .or_else(|| parse_date_text(&raw, ctx));
    days.map_or(err(ErrorValue::Value), |serial| num(serial as f64))
}

/// DAYS(end, start): whole days from one date to the other, negative when
/// they run backwards. either end may be written as text.
pub(crate) fn days(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    match (serial_argument(args, ctx, 0), serial_argument(args, ctx, 1)) {
        (Ok(end), Ok(start)) => num((end - start) as f64),
        (Err(e), _) | (_, Err(e)) => err(e),
    }
}

/// Truncate numeric serials, including grouped decimals, or parse a date.
fn serial_argument(args: &[Expr], ctx: &EvalContext<'_>, index: usize) -> Result<i64, ErrorValue> {
    let serial = match evaluate(&args[index], ctx) {
        CellValue::Text { value } => {
            let Some(n) = crate::coercion::CurrencyCoercion::grouped_number(value.trim()) else {
                return parse_date_text(&value, ctx).ok_or(ErrorValue::Value);
            };
            n
        }
        other => crate::eval::to_number(&other)?,
    }
    .trunc();
    if !(0.0..=max_serial(ctx.date_system) as f64).contains(&serial) {
        return Err(ErrorValue::Num);
    }
    Ok(serial as i64)
}

/// parse the date part of a textual timestamp to a workbook serial, `None`
/// when it is not a date this locale (US order) recognises or the workbook's
/// date system cannot hold it.
pub(crate) fn parse_date_text(raw: &str, ctx: &EvalContext<'_>) -> Option<i64> {
    // a month name, whole or its first three letters, straight before 0, as in
    // `MONTH(name&0)`: excel reads the first day of that month in the year 00
    let month = raw.strip_suffix('0').and_then(|name| {
        let is = |month: &str| name.eq_ignore_ascii_case(month);
        MONTHS.iter().position(|full| is(full) || is(&full[..3]))
    });
    let (y, m, d) = match month {
        Some(index) => (year_field("0"), index as i64 + 1, 1),
        None => date_parts(raw)?,
    };
    let y = match y {
        Some(y) => y,
        None => current_year(ctx)?,
    };
    date_serial(y, m, d, ctx)
}

/// [`parse_date_text`] for a date that names its year and no time. one with
/// dots, as `1.3.2026`, stays a text to excel in US order.
pub(crate) fn parse_full_date_text(raw: &str, ctx: &EvalContext<'_>) -> Option<i64> {
    let (y, m, d) = date_parts(raw).filter(|_| parts_stand_apart(raw))?;
    date_serial(y?, m, d, ctx)
}

/// [`parse_full_date_text`] in numbers with the day first, as every language
/// with a table of its own writes them.
pub(crate) fn parse_day_first_date_text(raw: &str, ctx: &EvalContext<'_>) -> Option<i64> {
    let fields = raw.split(['/', '-']).collect::<Vec<_>>();
    let [day, month, year] = fields[..] else {
        return None;
    };
    if fields
        .iter()
        .any(|field| field.is_empty() || !field.bytes().all(|byte| byte.is_ascii_digit()))
    {
        return None;
    }
    date_serial(
        year_field(year)?,
        month.parse().ok()?,
        day.parse().ok()?,
        ctx,
    )
}

/// whether `raw` is words and numbers with one of `/`, `-`, `,` and a space
/// between each two, or a comma and a space.
fn parts_stand_apart(raw: &str) -> bool {
    raw.replace(", ", ",")
        .split(['/', '-', ',', ' '])
        .all(|part| {
            !part.is_empty()
                && (part.bytes().all(|byte| byte.is_ascii_digit())
                    || part.bytes().all(|byte| byte.is_ascii_alphabetic()))
        })
}

fn date_parts(raw: &str) -> Option<(Option<i64>, i64, i64)> {
    match date_fields(raw)?.as_slice() {
        [a, b, c] => three_fields(a, b, c),
        [a, b] => two_fields(a, b),
        _ => None,
    }
}

fn date_serial(y: i64, m: i64, d: i64, ctx: &EvalContext<'_>) -> Option<i64> {
    if !(1900..=9999).contains(&y) || !(1..=12).contains(&m) {
        return None;
    }
    // excel's phantom 1900-02-29 parses even though 1900 was not a leap year
    if (y, m, d) == (1900, 2, 29) {
        return from_1900(PHANTOM, ctx.date_system);
    }
    if d < 1 || d > days_in_month(y, m) {
        return None;
    }
    from_1900(date_to_serial(y, m, d)?, ctx.date_system)
}

/// Parse a cell-entry date using the workbook epoch and injected clock.
pub fn parse_entry_date(
    raw: &str,
    day_first: bool,
    date_system: xlsx_model::DateSystem,
    now_serial: Option<f64>,
    dates: Option<&DateConventions>,
) -> Option<f64> {
    let (year, month, day) = if let Some(dates) = dates {
        regional_date(raw, dates)?
    } else {
        let mut fields = date_fields(raw)?;
        if day_first
            && fields
                .iter()
                .all(|field| field.bytes().all(|b| b.is_ascii_digit()))
            && fields[0].len() != 4
        {
            fields.swap(0, 1);
        }
        match fields.as_slice() {
            [a, b, c] => three_fields(a, b, c)?,
            [a, b] => (None, a.parse().ok()?, b.parse().ok()?),
            _ => return None,
        }
    };
    let year = match year {
        Some(year) => year,
        None => {
            let now = now_serial
                .filter(|value| value.is_finite() && (0.0..=MAX_SERIAL as f64).contains(value))?;
            serial_to_ymd(now.floor() as i64)?.0
        }
    };
    if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || day < 1 {
        return None;
    }
    let phantom = (year, month, day) == (1900, 2, 29);
    if !phantom && day > days_in_month(year, month) {
        return None;
    }
    let serial = date_to_serial(year, month, day)?;
    from_1900(serial, date_system).map(|serial| serial as f64)
}

fn regional_date(raw: &str, dates: &DateConventions) -> Option<(Option<i64>, i64, i64)> {
    if !raw.bytes().any(|b| b.is_ascii_digit()) {
        return None;
    }
    let dot = raw.contains('.') && dates.separator().trim() == ".";
    let named = raw.chars().any(char::is_alphabetic);
    let fields = raw
        .strip_suffix('.')
        .filter(|_| dot || named)
        .unwrap_or(raw);
    let doubled = |gap: &str| {
        let marks: String = gap.chars().filter(|c| "/-,.".contains(*c)).collect();
        marks == ".." || marks.strip_prefix('.').unwrap_or(&marks).len() > 1
    };
    if !(fields.starts_with(char::is_alphanumeric) && fields.ends_with(char::is_alphanumeric))
        || fields.split(char::is_alphanumeric).any(doubled)
    {
        return None;
    }
    if !named {
        // `5. - 3` and `10-12.5` are ranges: a date has one kind of separator
        let mut marks = raw
            .split(|c: char| c.is_ascii_digit())
            .filter(|mark| !mark.is_empty())
            .map(str::trim);
        let first = marks.next()?;
        if !(matches!(first, "/" | "-") || dot && first == ".") || marks.any(|mark| mark != first) {
            return None;
        }
    }
    let separator = |c: char| matches!(c, '/' | '-' | ',' | ' ') || dot && c == '.';
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    let (head, last) = fields.rsplit_once(separator)?;
    let head = head.trim_end_matches(separator);
    let order = dates.order();
    let (year, month, day) = if let Some((a, rest)) = head.split_once(separator) {
        let b = rest.trim_start_matches(separator);
        if a.len() == 4 && digits(a) {
            (Some(a), b, last)
        } else if named && !digits(a) {
            let (name, day) = head.rsplit_once(separator)?;
            (Some(last), name.trim_end_matches(separator), day)
        } else if named {
            (Some(last), b, a)
        } else {
            match order {
                ['d', 'm', 'y'] => (Some(last), b, a),
                ['m', 'd', 'y'] => (Some(last), a, b),
                ['y', 'm', 'd'] => (Some(a), b, last),
                ['y', 'd', 'm'] => (Some(a), last, b),
                ['m', 'y', 'd'] => (Some(b), a, last),
                ['d', 'y', 'm'] => (Some(b), last, a),
                _ => return None,
            }
        }
    } else if raw.contains('/')
        || dot && !named
        || named && digits(head) && (dot || raw.contains('-'))
    {
        let day_first = if named {
            digits(head)
        } else {
            order.into_iter().find(|&c| c != 'y') == Some('d')
        };
        if day_first {
            (None, last, head)
        } else {
            (None, head, last)
        }
    } else {
        return None;
    };
    if !digits(day) || year.is_some_and(|s| !digits(s)) || !named && !digits(month) {
        return None;
    }
    let year = match year {
        Some(s) => Some(year_field(s)?),
        None => None,
    };
    let month = if named {
        let name = month.strip_suffix('.').unwrap_or(month);
        let lower = name.to_lowercase();
        [&dates.months, &dates.months_genitive, &dates.months_short]
            .into_iter()
            .flatten()
            .find_map(|names| {
                names
                    .iter()
                    .position(|s| s.trim_end_matches('.').to_lowercase() == lower)
            })
            .map(|index| index as i64 + 1)
            .or_else(|| month_name(name))?
    } else {
        month.parse().ok()?
    };
    Some((year, month, day.parse().ok()?))
}

/// a date written year first (`2017-04-27`, `2017/4/27`), optionally followed
/// by a time of day, as the serial arithmetic coerces it to. every locale reads
/// that order alike, so unlike `m/d/y` it needs no guess at the author's.
pub(crate) fn year_first_date_text(raw: &str, date_system: xlsx_model::DateSystem) -> Option<f64> {
    // excel trims only ascii spaces; nbsp, tabs and full-width digits stay text
    if !raw.bytes().all(|b| b == b' ' || b.is_ascii_graphic()) {
        return None;
    }
    let raw = raw.trim_matches(' ');
    let (date, clock) = match raw.split_once(' ') {
        Some((date, clock)) => (date, Some(clock.trim_start_matches(' '))),
        None => (raw, None),
    };
    let separator = if date.contains('-') { '-' } else { '/' };
    let fields: Vec<&str> = date.split(separator).collect();
    let [year, month, day] = fields[..] else {
        return None;
    };
    let digits = |field: &str, lengths: std::ops::RangeInclusive<usize>| {
        lengths.contains(&field.len()) && field.bytes().all(|b| b.is_ascii_digit())
    };
    if !(digits(year, 4..=4) && digits(month, 1..=2) && digits(day, 1..=2)) {
        return None;
    }
    let serial = parse_entry_date(date, false, date_system, None, None)?;
    let clock_byte = |b: u8| b.is_ascii_digit() || b" :.AMP".contains(&b.to_ascii_uppercase());
    if clock.is_some_and(|clock| !clock.bytes().all(clock_byte)) {
        return None;
    }
    let time = match clock {
        Some(clock) => crate::eval::parse_clock(clock).filter(|time| *time < 1.0)?,
        None => 0.0,
    };
    Some(serial + time)
}

/// whether `raw` reads as a date in month-first or day-first order.
pub(crate) fn is_date_text(raw: &str) -> bool {
    let Some(mut fields) = date_fields(raw) else {
        return false;
    };
    let date = |fields: &[String]| match fields {
        [a, b, c] => three_fields(a, b, c),
        [a, b] => two_fields(a, b),
        _ => None,
    };
    let valid = |(year, month, day): (Option<i64>, i64, i64)| {
        let year = year.unwrap_or(2000);
        (1900..=9999).contains(&year)
            && (1..=12).contains(&month)
            && (1..=days_in_month(year, month)).contains(&day)
    };
    if date(&fields).is_some_and(valid) {
        return true;
    }
    fields.swap(0, 1);
    date(&fields).is_some_and(valid)
}

/// the date words and numbers of a timestamp: time-of-day chunks, meridiem
/// markers and the separators between fields are stripped.
fn date_fields(raw: &str) -> Option<Vec<String>> {
    let mut fields: Vec<String> = Vec::new();
    let mut current = String::new();
    for chunk in raw.split_whitespace() {
        if chunk.contains(':') {
            break;
        }
        if chunk.eq_ignore_ascii_case("am")
            || chunk.eq_ignore_ascii_case("pm")
            || chunk.eq_ignore_ascii_case("a.m.")
            || chunk.eq_ignore_ascii_case("p.m.")
        {
            continue;
        }
        for ch in chunk.chars() {
            if ch.is_alphanumeric() {
                // a letter meeting a digit starts a new field, so the
                // `MONTH(monthname&1)` trick reads "Nov1" as two
                if current
                    .chars()
                    .last()
                    .is_some_and(|last| last.is_ascii_digit() != ch.is_ascii_digit())
                {
                    fields.push(std::mem::take(&mut current));
                }
                current.push(ch);
            } else if matches!(ch, '/' | '-' | ',' | '.') {
                if !current.is_empty() {
                    fields.push(std::mem::take(&mut current));
                }
            } else {
                return None;
            }
        }
        if !current.is_empty() {
            fields.push(std::mem::take(&mut current));
        }
    }
    (fields.len() == 2 || fields.len() == 3).then_some(fields)
}

/// a three-field date: `yyyy-m-d` when the first field is a four-digit year,
/// otherwise US `m/d/y` with either field allowed to be a month name.
fn three_fields(a: &str, b: &str, c: &str) -> Option<(Option<i64>, i64, i64)> {
    if let Some(month) = month_name(a) {
        return Some((Some(year_field(c)?), month, b.parse().ok()?));
    }
    if let Some(month) = month_name(b) {
        return Some((Some(year_field(c)?), month, a.parse().ok()?));
    }
    if a.len() == 4 && a.chars().all(|ch| ch.is_ascii_digit()) {
        return Some((Some(a.parse().ok()?), b.parse().ok()?, c.parse().ok()?));
    }
    Some((Some(year_field(c)?), a.parse().ok()?, b.parse().ok()?))
}

/// a two-field date: a month and a day in the current year, unless the other
/// field is a year (four digits, or any number a day cannot be).
fn two_fields(a: &str, b: &str) -> Option<(Option<i64>, i64, i64)> {
    if let Some(month) = month_name(a) {
        return Some(match year_only(b) {
            Some(year) => (Some(year), month, 1),
            None => (None, month, b.parse().ok()?),
        });
    }
    if let Some(month) = month_name(b) {
        return Some(match year_only(a) {
            Some(year) => (Some(year), month, 1),
            None => (None, month, a.parse().ok()?),
        });
    }
    let month: i64 = a.parse().ok()?;
    match year_only(b) {
        Some(year) => Some((Some(year), month, 1)),
        None => Some((None, month, b.parse().ok()?)),
    }
}

/// a field that can only be a year: four digits, or a number above 31.
fn year_only(field: &str) -> Option<i64> {
    let value: i64 = field.parse().ok()?;
    (field.len() == 4 || value > 31).then_some(value)
}

/// a year field, windowing two-digit years as excel does: 0..=29 is 2000s.
fn year_field(field: &str) -> Option<i64> {
    let value: i64 = field.parse().ok()?;
    if value < 0 {
        return None;
    }
    Some(match field.len() {
        1 | 2 if value < 30 => 2000 + value,
        1 | 2 => 1900 + value,
        _ => value,
    })
}

const MONTHS: [&str; 12] = [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
];

fn month_name(field: &str) -> Option<i64> {
    let lower = field.to_ascii_lowercase();
    if lower.len() < 3 {
        return None;
    }
    MONTHS
        .iter()
        .position(|full| *full == lower || full.starts_with(&lower))
        .map(|index| index as i64 + 1)
}

fn current_year(ctx: &EvalContext<'_>) -> Option<i64> {
    let Some(now) = ctx.now_serial else {
        ctx.record_unsupported_function();
        return None;
    };
    let serial = now.floor() as i64;
    serial_to_ymd(serial).map(|(y, _, _)| y)
}

/// TIMEVALUE(text): the fraction of a day a written time stands for. a date in
/// front of it only costs last digits: excel takes the part after the point of
/// the whole date and time.
pub(crate) fn timevalue(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let raw = match evaluate(&args[0], ctx) {
        CellValue::Error { value } => return err(value),
        CellValue::Text { value } => value,
        _ => return err(ErrorValue::Value),
    };
    // a date without a year need not ask for today's
    let date_of = |date: &str| match (date_parts(date)?, ctx.now_serial) {
        ((None, m, d), None) => date_serial(2000, m, d, ctx).map(|_| 0),
        _ => parse_date_text(date, ctx),
    };
    // `1.25` is no date without a time
    let text = raw.trim();
    let written = clock_start(text).is_some() || parts_stand_apart(text);
    match moment(text, date_of).filter(|_| written) {
        Some((date, clock)) => num((date as f64 + clock).fract()),
        None => err(ErrorValue::Value),
    }
}

/// text that names a date, a time of day or both, as a serial. excel takes only
/// spaces between them.
pub(crate) fn moment_text(raw: &str, ctx: &EvalContext<'_>) -> Option<f64> {
    if raw.contains(|ch: char| ch.is_whitespace() && ch != ' ') {
        return None;
    }
    let (date, clock) = moment(raw, |date| parse_date_text(date, ctx))?;
    Some(date as f64 + clock).filter(|serial| *serial < max_serial(ctx.date_system) as f64 + 1.0)
}

/// the serial of the date `raw` names, 0 without one, and the days of its time.
fn moment(raw: &str, date_of: impl FnOnce(&str) -> Option<i64>) -> Option<(i64, f64)> {
    let text = raw.trim();
    if text.len() > 255 {
        return None;
    }
    let start = clock_start(text);
    let (date, clock) = text.split_at(start.unwrap_or(text.len()));
    let date = match date.trim_end() {
        "" if start.is_some() => 0,
        date => date_of(date)?,
    };
    if start.is_none() {
        return Some((date, 0.0));
    }
    if clock.contains(':') {
        return Some((date, written_clock(clock)?));
    }
    // an hour alone, as `4 PM`
    let (hour, half) = clock.rsplit_once(char::is_whitespace)?;
    Some((date, written_clock(&format!("{hour}:00 {half}"))?))
}

/// a time as excel takes it from a text: digits around the colons and a blank
/// before a meridiem.
fn written_clock(clock: &str) -> Option<f64> {
    let digits = match clock.rsplit_once(char::is_whitespace) {
        Some((digits, half)) if meridiem(half) => digits,
        _ => clock,
    };
    let plain = digits.split(':').enumerate().all(|(place, part)| {
        let part = part.trim();
        let (whole, rest) = match part.split_once('.') {
            Some(parts) if place == 2 => parts,
            _ => (part, ""),
        };
        let mut bytes = whole.bytes().chain(rest.bytes());
        !whole.is_empty() && bytes.all(|byte| byte.is_ascii_digit())
    });
    plain.then(|| crate::eval::parse_clock(clock))?
}

fn meridiem(word: &str) -> bool {
    word.eq_ignore_ascii_case("AM") || word.eq_ignore_ascii_case("PM")
}

/// where the time of a timestamp begins: at the number before the first colon,
/// or at the hour before a meridiem that stands alone.
fn clock_start(text: &str) -> Option<usize> {
    let before_hour = match text.find(':') {
        Some(colon) => &text[..colon],
        None => {
            let (rest, last) = text.rsplit_once(char::is_whitespace)?;
            meridiem(last).then_some(rest)?
        }
    }
    .trim_end();
    let word = before_hour.rfind(char::is_whitespace);
    Some(word.map_or(0, |at| {
        at + before_hour[at..].chars().next().map_or(0, char::len_utf8)
    }))
}

/// YEARFRAC(start, end, [basis]): the fraction of a year between two dates
/// under day-count bases 0..=4. the order of the dates does not matter.
pub(crate) fn yearfrac(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    let (start, end) = match (nth_number(args, ctx, 0), nth_number(args, ctx, 1)) {
        (Ok(a), Ok(b)) => (
            to_1900(a.floor() as i64, ctx.date_system),
            to_1900(b.floor() as i64, ctx.date_system),
        ),
        (Err(e), _) | (_, Err(e)) => return err(e),
    };
    let basis = if args.len() == 3 && !omitted(&args[2]) {
        match nth_int(args, ctx, 2) {
            Ok(b) => b,
            Err(e) => return err(e),
        }
    } else {
        0
    };
    if !in_date_range(start) || !in_date_range(end) {
        return err(ErrorValue::Num);
    }
    let (lo, hi) = if start <= end {
        (start, end)
    } else {
        (end, start)
    };
    match year_fraction(lo, hi, basis) {
        Some(value) => num(value),
        None => err(ErrorValue::Num),
    }
}

pub(super) fn year_fraction(lo: i64, hi: i64, basis: i64) -> Option<f64> {
    let actual = (hi - lo) as f64;
    match basis {
        0 => Some(days_30_360(lo, hi, false)? / 360.0),
        1 => Some(actual / actual_denominator(lo, hi)?),
        2 => Some(actual / 360.0),
        3 => Some(actual / 365.0),
        4 => Some(days_30_360(lo, hi, true)? / 360.0),
        _ => None,
    }
}

/// day count on a 30/360 calendar; `european` clamps both days to 30, the US
/// rule instead folds the 31st and the end of february onto the 30th.
fn days_30_360(lo: i64, hi: i64, european: bool) -> Option<f64> {
    let (y1, m1, mut d1) = serial_to_ymd(lo.max(1))?;
    let (y2, m2, mut d2) = serial_to_ymd(hi.max(1))?;
    if european {
        d1 = d1.min(30);
        d2 = d2.min(30);
    } else {
        if m1 == 2 && d1 == days_in_month(y1, 2) {
            if m2 == 2 && d2 == days_in_month(y2, 2) {
                d2 = 30;
            }
            d1 = 30;
        }
        if d1 == 31 {
            d1 = 30;
        }
        if d2 == 31 && d1 == 30 {
            d2 = 30;
        }
    }
    Some(((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)) as f64)
}

/// the denominator basis 1 divides by: the length of the single year a short
/// span sits in, or the average year length across the years a long span
/// touches.
fn actual_denominator(lo: i64, hi: i64) -> Option<f64> {
    let (y1, m1, d1) = serial_to_ymd(lo.max(1))?;
    let (y2, m2, d2) = serial_to_ymd(hi.max(1))?;
    let within_a_year = y1 == y2 || (y1 + 1 == y2 && (m1, d1) >= (m2, d2));
    if !within_a_year {
        let years = (y2 - y1 + 1) as f64;
        let days: i64 = (y1..=y2).map(|y| if is_leap(y) { 366 } else { 365 }).sum();
        return Some(days as f64 / years);
    }
    if y1 == y2 && is_leap(y1) {
        return Some(366.0);
    }
    let covered = [y1, y2]
        .into_iter()
        .filter(|y| is_leap(*y))
        .filter_map(|y| date_to_serial(y, 2, 29))
        .any(|serial| (lo..=hi).contains(&serial));
    Some(if covered { 366.0 } else { 365.0 })
}

/// the weekend pattern of the `.INTL` workday functions: seven flags starting
/// at monday.
#[derive(Clone, Copy)]
struct Weekend([bool; 7]);

impl Weekend {
    /// `true` when the serial falls on a weekend day. serial 1 is a sunday, so
    /// `serial % 7 == 2` is a monday.
    fn covers(&self, serial: i64) -> bool {
        self.0[(serial - 2).rem_euclid(7) as usize]
    }

    fn days(&self) -> usize {
        self.0.iter().filter(|day| **day).count()
    }
}

/// read the weekend argument: a seven-character mask starting at monday, or
/// one of excel's numbered patterns (1..=7 pairs, 11..=17 single days).
fn weekend_of(value: &CellValue) -> Result<Weekend, ErrorValue> {
    if let CellValue::Text { value } = value {
        let flags: Vec<bool> = value.chars().map(|ch| ch == '1').collect();
        if flags.len() != 7 || value.chars().any(|ch| ch != '0' && ch != '1') {
            return Err(ErrorValue::Value);
        }
        let mut mask = [false; 7];
        mask.copy_from_slice(&flags);
        return Ok(Weekend(mask));
    }
    let code = crate::eval::to_number(value)?.trunc() as i64;
    let mut mask = [false; 7];
    match code {
        1..=7 => {
            mask[(code + 4) as usize % 7] = true;
            mask[(code + 5) as usize % 7] = true;
        }
        11..=17 => mask[(code - 12).rem_euclid(7) as usize] = true,
        _ => return Err(ErrorValue::Num),
    }
    Ok(Weekend(mask))
}

fn weekend_arg(args: &[Expr], ctx: &EvalContext<'_>, index: usize) -> Result<Weekend, ErrorValue> {
    match args.get(index) {
        None => weekend_of(&CellValue::Number { value: 1.0 }),
        Some(arg) if omitted(arg) => weekend_of(&CellValue::Number { value: 1.0 }),
        Some(arg) => match evaluate(arg, ctx) {
            CellValue::Empty => weekend_of(&CellValue::Number { value: 1.0 }),
            value => weekend_of(&value),
        },
    }
}

/// the holiday serials of the optional trailing argument.
fn holidays_arg(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    index: usize,
) -> Result<Vec<i64>, ErrorValue> {
    let Some(arg) = args.get(index).filter(|arg| !omitted(arg)) else {
        return Ok(Vec::new());
    };
    let mut out = Vec::new();
    for value in crate::array::evaluate_array(arg, ctx).into_array().cells() {
        match value {
            CellValue::Number { value } => out.push(to_1900(value.floor() as i64, ctx.date_system)),
            CellValue::Error { value } => return Err(*value),
            text @ CellValue::Text { .. } => {
                let serial = super::coerce_number(text, ctx)?.floor() as i64;
                out.push(to_1900(serial, ctx.date_system));
            }
            CellValue::Bool { .. } => return Err(ErrorValue::Value),
            CellValue::Empty => {}
        }
    }
    Ok(out)
}

/// NETWORKDAYS.INTL(start, end, [weekend], [holidays]): working days between
/// two dates, both ends included; a range that runs backwards counts negative.
pub(crate) fn networkdays_intl(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 4 {
        return err(ErrorValue::Value);
    }
    let weekend = match weekend_arg(args, ctx, 2) {
        Ok(w) => w,
        Err(e) => return err(e),
    };
    networkdays_core(args, ctx, weekend, 3)
}

/// NETWORKDAYS(start, end, [holidays]): the saturday/sunday weekend spelled
/// out, so the plain form is the `.INTL` one with its weekend fixed.
pub(crate) fn networkdays(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    match default_weekend() {
        Ok(weekend) => networkdays_core(args, ctx, weekend, 2),
        Err(e) => err(e),
    }
}

fn networkdays_core(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    weekend: Weekend,
    holidays_index: usize,
) -> CellValue {
    let (start, end) = match (nth_number(args, ctx, 0), nth_number(args, ctx, 1)) {
        (Ok(a), Ok(b)) => (
            to_1900(a.floor() as i64, ctx.date_system),
            to_1900(b.floor() as i64, ctx.date_system),
        ),
        (Err(e), _) | (_, Err(e)) => return err(e),
    };
    let holidays = match holidays_arg(args, ctx, holidays_index) {
        Ok(h) => h,
        Err(e) => return err(e),
    };
    if !in_date_range(start) || !in_date_range(end) {
        return err(ErrorValue::Num);
    }
    let (lo, hi) = if start <= end {
        (start, end)
    } else {
        (end, start)
    };
    let mut count = workdays_between(lo, hi, weekend);
    let mut seen: Vec<i64> = Vec::new();
    for holiday in holidays {
        if (lo..=hi).contains(&holiday) && !weekend.covers(holiday) && !seen.contains(&holiday) {
            seen.push(holiday);
            count -= 1;
        }
    }
    num(if start <= end {
        count as f64
    } else {
        -count as f64
    })
}

/// non-weekend days in an inclusive serial range, counted by whole weeks plus
/// the remainder so a wide range costs no more than a narrow one.
fn workdays_between(lo: i64, hi: i64, weekend: Weekend) -> i64 {
    let span = hi - lo + 1;
    let weeks = span / 7;
    let mut count = weeks * (7 - weekend.days() as i64);
    for offset in 0..span % 7 {
        if !weekend.covers(lo + weeks * 7 + offset) {
            count += 1;
        }
    }
    count
}

/// WORKDAY.INTL(start, days, [weekend], [holidays]): the date `days` working
/// days from `start`, skipping weekend days and holidays.
pub(crate) fn workday_intl(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 4 {
        return err(ErrorValue::Value);
    }
    let weekend = match weekend_arg(args, ctx, 2) {
        Ok(w) => w,
        Err(e) => return err(e),
    };
    workday_core(args, ctx, weekend, 3)
}

/// WORKDAY(start, days, [holidays]): the `.INTL` form with the weekend fixed
/// to saturday and sunday.
pub(crate) fn workday(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    match default_weekend() {
        Ok(weekend) => workday_core(args, ctx, weekend, 2),
        Err(e) => err(e),
    }
}

fn default_weekend() -> Result<Weekend, ErrorValue> {
    weekend_of(&CellValue::Number { value: 1.0 })
}

fn workday_core(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    weekend: Weekend,
    holidays_index: usize,
) -> CellValue {
    let (start, days) = match (nth_number(args, ctx, 0), nth_number(args, ctx, 1)) {
        // excel goes down here as well, so -1.9 days are two
        (Ok(a), Ok(b)) => (to_1900(a.floor() as i64, ctx.date_system), b.floor() as i64),
        (Err(e), _) | (_, Err(e)) => return err(e),
    };
    let holidays = match holidays_arg(args, ctx, holidays_index) {
        Ok(h) => h,
        Err(e) => return err(e),
    };
    // a workday count past the whole date range lands outside it
    if !in_date_range(start) || days.unsigned_abs() > MAX_SERIAL as u64 {
        return err(ErrorValue::Num);
    }
    if weekend.days() == 7 {
        return err(ErrorValue::Value);
    }
    let step = if days < 0 { -1 } else { 1 };
    let mut remaining = days.abs();
    let mut current = start;
    // whole weeks land on the same weekday, which may be a weekend day the last
    // step has to leave, so at least one day is walked
    let per_week = 7 - weekend.days() as i64;
    let weeks = (remaining - 1).max(0) / per_week;
    if weeks > 0 && holidays.is_empty() {
        current += step * weeks * 7;
        remaining -= weeks * per_week;
        if !(0..=MAX_SERIAL).contains(&current) {
            return err(ErrorValue::Num);
        }
    }
    while remaining > 0 {
        // holidays rule out the whole-week shortcut, so the walk is what a
        // workbook can make long; it is charged like any other traversal
        if !ctx.consume_cells(1) {
            return err(ErrorValue::Num);
        }
        current += step;
        if !(0..=MAX_SERIAL).contains(&current) {
            return err(ErrorValue::Num);
        }
        if !weekend.covers(current) && !holidays.contains(&current) {
            remaining -= 1;
        }
    }
    serial_value(current, ctx)
}
