use xlsx_calc::FormulaLocale;
use xlsx_parse::{FormulaNames, display_formula, formula_from_locale, formula_to_locale};

/// An English formula as the language of a BCP-47 tag writes it, with or
/// without a leading `=`. A language without a table, or text that is no
/// formula, leaves it as it is.
///
/// ```
/// use betteroffice_xlsx::localize_formula;
/// assert_eq!(localize_formula("=IF(A1>0.5,\"a,b\",#N/A)", "nl"), "=ALS(A1>0,5;\"a,b\";#N/B)");
/// ```
pub fn localize_formula(formula: &str, locale: &str) -> String {
    translate(formula, locale, |formula, locale| {
        let names = FormulaNames::default();
        formula_to_locale(&display_formula(formula, names), locale, names).into_owned()
    })
}

/// The English form of a formula written in the language of a BCP-47 tag, the
/// reverse of [`localize_formula`]. A formula with a function name only English
/// has is read as English.
pub fn delocalize_formula(formula: &str, locale: &str) -> String {
    translate(formula, locale, |formula, locale| {
        formula_from_locale(formula, locale, FormulaNames::default()).into_owned()
    })
}

fn translate(
    formula: &str,
    locale: &str,
    translate: impl FnOnce(&str, &FormulaLocale) -> String,
) -> String {
    let Some(locale) = FormulaLocale::find(locale) else {
        return formula.to_owned();
    };
    match formula.strip_prefix('=') {
        Some(body) if body.starts_with('=') => formula.to_owned(),
        Some(body) => format!("={}", translate(body, locale)),
        None => translate(formula, locale),
    }
}
