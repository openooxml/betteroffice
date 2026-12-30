//! ISO 8601 values of `t="d"` cells as serial numbers.

use xlsx_model::DateSystem;

/// The serial number of a date, a date with a time, or a time alone, each with
/// an optional `Z`. Anything else is `None`, also a time zone offset, which
/// Excel does not read as a date either.
pub(crate) fn serial(text: &str, system: DateSystem) -> Option<f64> {
    let text = text.strip_suffix('Z').unwrap_or(text);
    let (date, time) = match text.split_once('T') {
        Some((date, time)) => (Some(date), Some(time)),
        None if text.contains(':') => (None, Some(text)),
        None => (Some(text), None),
    };
    let days = date.map_or(Some(0), |date| day_serial(date, system))?;
    let seconds = time.map_or(Some(0.0), seconds)?;
    // a fraction finer than a serial number holds must not round up to the next day
    let next_day = (days + 1) as f64;
    Some((days as f64 + seconds / 86_400.0).min(next_day.next_down()))
}

fn number(text: &str, digits: usize) -> Option<i64> {
    (text.len() == digits && text.bytes().all(|byte| byte.is_ascii_digit()))
        .then_some(text)?
        .parse()
        .ok()
}

fn day_serial(text: &str, system: DateSystem) -> Option<i64> {
    let mut parts = text.split('-');
    let year = number(parts.next()?, 4)?;
    let month = number(parts.next()?, 2)?;
    let day = number(parts.next()?, 2)?;
    if parts.next().is_some() {
        return None;
    }
    // Excel counts this day although 1900 was not a leap year
    if system == DateSystem::V1900 && (year, month, day) == (1900, 2, 29) {
        return Some(60);
    }
    let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    let length = match month {
        2 => 28 + i64::from(leap),
        4 | 6 | 9 | 11 => 30,
        1..=12 => 31,
        _ => return None,
    };
    if !(1..=length).contains(&day) {
        return None;
    }
    // a year that starts in March has its leap day at the end
    let (year, month) = if month > 2 {
        (year, month - 3)
    } else {
        (year - 1, month + 9)
    };
    let leap_days = year.div_euclid(4) - year.div_euclid(100) + year.div_euclid(400);
    let unix_days = 365 * year + leap_days + (153 * month + 2) / 5 + day - 1 - 719_468;
    let serial = match system {
        DateSystem::V1900 => {
            let days = unix_days + 25_568;
            days + i64::from(days >= 60)
        }
        DateSystem::V1904 => unix_days + 24_107,
    };
    (serial >= 0).then_some(serial)
}

fn seconds(text: &str) -> Option<f64> {
    let mut parts = text.split(':');
    let hour = number(parts.next()?, 2)?;
    let minute = number(parts.next()?, 2)?;
    let second = match parts.next() {
        Some(second) => {
            let (whole, fraction) = second.split_once('.').unwrap_or((second, "0"));
            if !fraction.bytes().all(|byte| byte.is_ascii_digit()) {
                return None;
            }
            let whole = number(whole, 2).filter(|whole| *whole < 60)?;
            whole as f64 + format!(".{fraction}").parse::<f64>().ok()?
        }
        None => 0.0,
    };
    (parts.next().is_none() && hour < 24 && minute < 60)
        .then_some((hour * 3_600 + minute * 60) as f64 + second)
}
