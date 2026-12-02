use serde::{Deserialize, Serialize};

/// Characters of each side a change note quotes before it is cut.
pub const MAX_NOTE_SIDE_CHARS: usize = 120;

/// Records an accepted proposal as comments by its agent at `date`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Attribution {
    /// A real calendar date as `YYYY-MM-DDTHH:MM:SS`, optional fraction, then `Z` or `±HH:MM`.
    /// The clock is never read.
    pub date: String,
}

impl Attribution {
    pub fn new(date: impl Into<String>) -> Self {
        Self { date: date.into() }
    }

    /// Checks the date's shape; the error explains why it is unusable.
    pub fn validate(&self) -> Result<(), String> {
        validate_date(&self.date)
    }
}

/// How a proposal is accepted. The default is a plain, non-forced accept.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AcceptOptions {
    /// Accept even when the proposal's targets changed since it was made.
    #[serde(default)]
    pub force: bool,
    /// Off by default.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub attribution: Option<Attribution>,
}

impl AcceptOptions {
    pub fn attributed(date: impl Into<String>) -> Self {
        Self {
            force: false,
            attribution: Some(Attribution::new(date)),
        }
    }
}

fn quote(text: &str) -> String {
    let mut chars = text.chars();
    let mut quoted: String = chars.by_ref().take(MAX_NOTE_SIDE_CHARS).collect();
    if chars.next().is_some() {
        quoted.push('…');
    }
    quoted
}

/// `Changed from {old} to {new}`, each side cut at [`MAX_NOTE_SIDE_CHARS`].
pub fn change_note(old: &str, new: &str) -> String {
    match (old.is_empty(), new.is_empty()) {
        (true, _) => format!("Set to {}", quote(new)),
        (false, true) => format!("Cleared {}", quote(old)),
        (false, false) => format!("Changed from {} to {}", quote(old), quote(new)),
    }
}

fn validate_date(value: &str) -> Result<(), String> {
    let invalid = || {
        format!(
            "date {value:?} is not an RFC 3339 timestamp with an explicit offset, such as 2024-01-31T09:30:00Z"
        )
    };
    let bytes = value.as_bytes();
    let number = |start: usize, len: usize| -> Option<u32> {
        let slice = bytes.get(start..start + len)?;
        slice
            .iter()
            .all(u8::is_ascii_digit)
            .then(|| std::str::from_utf8(slice).ok()?.parse().ok())?
    };
    let at = |index: usize, expected: u8| bytes.get(index) == Some(&expected);
    let days = |year: u32, month: u32| match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if year.is_multiple_of(4) && (!year.is_multiple_of(100) || year.is_multiple_of(400)) => {
            29
        }
        2 => 28,
        _ => 0,
    };
    let date = match (number(0, 4), number(5, 2), number(8, 2)) {
        (Some(year), Some(month), Some(day)) => (1..=days(year, month)).contains(&day),
        _ => false,
    };
    let shape = date
        && at(4, b'-')
        && at(7, b'-')
        && (at(10, b'T') || at(10, b't'))
        && number(11, 2).is_some_and(|hour| hour < 24)
        && at(13, b':')
        && number(14, 2).is_some_and(|minute| minute < 60)
        && at(16, b':')
        && number(17, 2).is_some_and(|second| second < 61);
    if !shape {
        return Err(invalid());
    }
    let mut rest = &value[19..];
    if let Some(fraction) = rest.strip_prefix('.') {
        let digits = fraction.bytes().take_while(u8::is_ascii_digit).count();
        if digits == 0 {
            return Err(invalid());
        }
        rest = &fraction[digits..];
    }
    let offset = rest.as_bytes();
    let valid_offset = matches!(rest, "Z" | "z")
        || (offset.len() == 6
            && matches!(offset[0], b'+' | b'-')
            && offset[3] == b':'
            && rest[1..3].parse::<u32>().is_ok_and(|hour| hour < 24)
            && rest[4..6].parse::<u32>().is_ok_and(|minute| minute < 60)
            && offset[1..3].iter().all(u8::is_ascii_digit)
            && offset[4..6].iter().all(u8::is_ascii_digit));
    if valid_offset { Ok(()) } else { Err(invalid()) }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_need_an_offset() {
        for date in [
            "2024-01-31T09:30:00Z",
            "2024-01-31T09:30:00.123+02:00",
            "2024-12-31t23:59:59z",
            "2024-02-29T09:30:00Z",
            "2000-02-29T09:30:00Z",
        ] {
            assert_eq!(Attribution::new(date).validate(), Ok(()), "{date}");
        }
        for date in [
            "",
            "2024-01-31",
            "2024-01-31T09:30:00",
            "2024-13-01T00:00:00Z",
            "2024-02-31T09:30:00Z",
            "2023-02-29T09:30:00Z",
            "1900-02-29T09:30:00Z",
            "2024-04-31T09:30:00Z",
            "2024-01-00T09:30:00Z",
            "2024-01-31T24:00:00Z",
            "2024-01-31T09:60:00Z",
            "2024-01-31T09:30:61Z",
            "2024-01-31T09:30:00.Z",
            "2024-01-31T09:30:00+2:00",
            "2024-01-31T09:30:00Z trailing",
        ] {
            assert!(Attribution::new(date).validate().is_err(), "{date}");
        }
    }

    #[test]
    fn notes_quote_both_sides_and_cut_long_text() {
        assert_eq!(change_note("1,200", "1,450"), "Changed from 1,200 to 1,450");
        assert_eq!(change_note("", "x"), "Set to x");
        assert_eq!(change_note("x", ""), "Cleared x");
        let long = "a".repeat(MAX_NOTE_SIDE_CHARS + 5);
        let note = change_note(&long, "b");
        assert_eq!(
            note,
            format!("Changed from {}… to b", "a".repeat(MAX_NOTE_SIDE_CHARS))
        );
    }

    #[test]
    fn options_default_to_a_plain_accept() {
        assert_eq!(
            serde_json::to_string(&AcceptOptions::default()).unwrap(),
            r#"{"force":false}"#
        );
        let options: AcceptOptions =
            serde_json::from_str(r#"{"attribution":{"date":"2024-01-31T09:30:00Z"}}"#).unwrap();
        assert_eq!(options, AcceptOptions::attributed("2024-01-31T09:30:00Z"));
    }
}
