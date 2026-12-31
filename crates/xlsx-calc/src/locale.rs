//! The languages formulas can be shown and typed in. Formulas are stored in
//! English; each language is one data file.

mod nl;

use std::cmp::Ordering;
use std::sync::OnceLock;

static LOCALES: &[&FormulaLocale] = &[&nl::LOCALE];

/// The characters one language writes between the parts of a formula.
#[doc(hidden)]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaSeparators {
    pub decimal: char,
    pub argument: char,
    pub array_column: char,
    pub array_row: char,
}

/// How one language writes formulas.
#[doc(hidden)]
#[derive(Debug)]
pub struct FormulaLocale {
    language: &'static str,
    separators: FormulaSeparators,
    /// The character between groups of thousands.
    group: char,
    /// What Excel in this language calls the list of sheets in a file's
    /// properties.
    sheets_heading: &'static str,
    /// The name Excel in this language gives the style Normal.
    normal_style: &'static str,
    /// English error values and their translations. One with two is shown as
    /// the first and read as either.
    errors: &'static [(&'static str, &'static str)],
    /// English function names, sorted, and their translations.
    functions: &'static [(&'static str, &'static str)],
}

impl PartialEq for FormulaLocale {
    fn eq(&self, other: &Self) -> bool {
        self.language == other.language
    }
}

impl Eq for FormulaLocale {}

impl FormulaLocale {
    pub fn all() -> &'static [&'static Self] {
        LOCALES
    }

    /// The locale for a BCP-47 tag, or `None` when formulas stay English.
    pub fn find(tag: &str) -> Option<&'static Self> {
        let language = tag.split(['-', '_']).next()?;
        LOCALES
            .iter()
            .find(|locale| locale.language.eq_ignore_ascii_case(language))
            .copied()
    }

    pub fn language(&self) -> &'static str {
        self.language
    }

    pub fn sheets_heading(&self) -> &'static str {
        self.sheets_heading
    }

    pub fn normal_style(&self) -> &'static str {
        self.normal_style
    }

    pub fn separators(&self) -> FormulaSeparators {
        self.separators
    }

    /// Every supported English function name with its translation.
    pub fn functions(&self) -> &'static [(&'static str, &'static str)] {
        self.functions
    }

    /// Every English error value with its translation.
    pub fn errors(&self) -> &'static [(&'static str, &'static str)] {
        self.errors
    }

    /// The translation of an upper case English function name.
    pub fn localized(&self, english: &str) -> Option<&'static str> {
        find(self.functions, english)
    }

    /// The English name of a translated function name, in any case.
    pub fn english(&self, localized: &str) -> Option<&'static str> {
        let index = LOCALES
            .iter()
            .position(|locale| std::ptr::eq(*locale, self))?;
        find(&by_translation()[index], localized)
    }

    /// A text with a number in this language as English writes it: `1.234,5 %`
    /// as `1234.5 %`. `None` when the separators stand where no number has them.
    pub(crate) fn english_number(&self, text: &str) -> Option<String> {
        let decimal = self.separators.decimal;
        let start = text.find(|ch: char| ch.is_ascii_digit() || ch == decimal)?;
        let end = text.rfind(|ch: char| ch.is_ascii_digit() || ch == decimal)? + 1;
        let (integer, fraction) = match text[start..end].split_once(decimal) {
            Some((integer, fraction)) => (integer, Some(fraction)),
            None => (&text[start..end], None),
        };
        if fraction.is_some_and(|fraction| fraction.contains([decimal, self.group])) {
            return None;
        }
        let mut groups = integer.split(self.group);
        let digits = |group: &str| group.bytes().all(|byte| byte.is_ascii_digit());
        let first = groups.next()?;
        if integer.contains(self.group)
            && !(digits(first)
                && (1..=3).contains(&first.len())
                && !first.starts_with('0')
                && groups.all(|group| group.len() == 3 && digits(group)))
        {
            return None;
        }
        let mut english = String::with_capacity(text.len());
        english.push_str(&text[..start]);
        english.extend(integer.chars().filter(|ch| *ch != self.group));
        if let Some(fraction) = fraction {
            english.push('.');
            english.push_str(fraction);
        }
        english.push_str(&text[end..]);
        Some(english)
    }

    /// Whether `text` has a separator of this language. A number without one
    /// is the same in English.
    pub(crate) fn separates(&self, text: &str) -> bool {
        text.chars()
            .any(|ch| ch == self.separators.decimal || ch == self.group)
    }

    pub(crate) fn boolean(&self, word: &str) -> Option<bool> {
        match self.english(word)? {
            "TRUE" => Some(true),
            "FALSE" => Some(false),
            _ => None,
        }
    }
}

fn by_translation() -> &'static [Vec<(&'static str, &'static str)>] {
    static NAMES: OnceLock<Vec<Vec<(&'static str, &'static str)>>> = OnceLock::new();
    NAMES.get_or_init(|| {
        LOCALES
            .iter()
            .map(|locale| {
                let mut names = locale
                    .functions
                    .iter()
                    .map(|&(english, localized)| (localized, english))
                    .collect::<Vec<_>>();
                names.sort_unstable();
                names
            })
            .collect()
    })
}

fn find(names: &[(&'static str, &'static str)], name: &str) -> Option<&'static str> {
    names
        .binary_search_by(|(probe, _)| compare_upper(probe, name))
        .ok()
        .map(|index| names[index].1)
}

fn compare_upper(probe: &str, name: &str) -> Ordering {
    probe.chars().cmp(name.chars().flat_map(char::to_uppercase))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tables_are_sorted_unique_and_upper_case() {
        for locale in LOCALES {
            assert!(locale.functions.is_sorted_by(|a, b| a.0 < b.0));
            for &(english, localized) in locale.functions {
                assert_eq!(localized, localized.to_uppercase());
                assert_eq!(locale.localized(english), Some(localized));
                assert_eq!(locale.english(localized), Some(english));
                assert_eq!(locale.english(&localized.to_lowercase()), Some(english));
            }
            let separators = locale.separators;
            assert_ne!(separators.argument, separators.decimal);
            assert_ne!(separators.array_column, separators.array_row);
            assert_ne!(separators.array_column, separators.decimal);
            assert_ne!(locale.group, separators.decimal);
        }
    }

    #[test]
    fn reads_numbers_as_the_language_writes_them() {
        let nl = FormulaLocale::find("nl").unwrap();
        for (text, english) in [
            ("0,5", "0.5"),
            (",5", ".5"),
            ("-0,5", "-0.5"),
            ("1.500", "1500"),
            ("1.234.567,25", "1234567.25"),
            ("12,5 %", "12.5 %"),
            ("1,5E-3", "1.5E-3"),
            ("42", "42"),
            ("0:15", "0:15"),
        ] {
            assert_eq!(nl.english_number(text).as_deref(), Some(english), "{text}");
        }
        for text in [
            "0.5",
            "0.375",
            "1.5",
            "1.2.3",
            "1.5000",
            "1,2,3",
            "1,500.25",
            "31.12.2023",
            "a",
            "",
        ] {
            assert_eq!(nl.english_number(text), None, "{text}");
        }
    }

    #[test]
    fn finds_a_language_by_tag() {
        for tag in ["nl", "nl-NL", "nl-BE", "NL_nl"] {
            assert_eq!(FormulaLocale::find(tag).unwrap().language, "nl");
        }
        for tag in ["", "en", "en-US", "nld", "xx"] {
            assert!(FormulaLocale::find(tag).is_none(), "{tag}");
        }
    }
}
