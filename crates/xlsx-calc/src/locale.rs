//! The languages formulas can be shown and typed in. Formulas are stored in
//! English; each language is one data file.

mod nl;

use std::cmp::Ordering;
use std::sync::OnceLock;

static LOCALES: &[&FormulaLocale] = &[&nl::LOCALE];

/// The characters one language writes between the parts of a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaSeparators {
    pub decimal: char,
    pub argument: char,
    pub array_column: char,
    pub array_row: char,
}

/// How one language writes formulas.
#[derive(Debug)]
pub struct FormulaLocale {
    language: &'static str,
    separators: FormulaSeparators,
    /// English error values and their translations.
    errors: &'static [(&'static str, &'static str)],
    /// English function names, sorted, and their translations.
    functions: &'static [(&'static str, &'static str)],
}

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

    pub(crate) fn boolean(&self, word: &str) -> Option<bool> {
        match self.english(word)? {
            "TRUE" => Some(true),
            "FALSE" => Some(false),
            _ => None,
        }
    }
}

/// Whether `name` is a function name in any shipped language.
pub fn is_localized_function(name: &str) -> bool {
    by_translation()
        .iter()
        .any(|names| find(names, name).is_some())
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
