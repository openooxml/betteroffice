//! Formula text in another language, for typing and showing only. Formulas are
//! kept in English, so both directions work on text without storage prefixes.

use std::borrow::Cow;
use std::ops::Range;

use xlsx_calc::parser::is_formula_source;
use xlsx_calc::{FormulaLocale, TokKind, Token, lex, lex_localized};

use crate::formula::MAX_FORMULA_BYTES;
use crate::future_functions::{FormulaNames, function_names};

/// English `formula`, as [`display_formula`](crate::display_formula) shows it,
/// written in `locale`. A formula that would not read back as the same one,
/// or is past the length limit, stays English.
#[doc(hidden)]
pub fn formula_to_locale<'a>(
    formula: &'a str,
    locale: &FormulaLocale,
    names: FormulaNames<'_>,
) -> Cow<'a, str> {
    if formula.len() > MAX_FORMULA_BYTES {
        return Cow::Borrowed(formula);
    }
    localize(formula, locale, names)
        .filter(|shown| formula_from_locale(shown, locale, names).eq_ignore_ascii_case(formula))
        .map_or(Cow::Borrowed(formula), Cow::Owned)
}

/// A formula typed in `locale` in English. Its function names say which
/// language it is in: with a name only English has it is read as English first
/// and then in `locale`, otherwise the other way round. Text that is no formula
/// either way comes back as typed.
#[doc(hidden)]
pub fn formula_from_locale<'a>(
    text: &'a str,
    locale: &FormulaLocale,
    names: FormulaNames<'_>,
) -> Cow<'a, str> {
    if text.len() > MAX_FORMULA_BYTES {
        return Cow::Borrowed(text);
    }
    let rename = |text: &str, functions: &[(Range<usize>, &'static str)]| {
        let edits = functions
            .iter()
            .filter(|(span, name)| !text[span.clone()].eq_ignore_ascii_case(name))
            .map(|(span, name)| (span.clone(), Cow::Borrowed(*name)));
        Some(splice(text, edits)).filter(|english| is_formula_source(english))
    };
    let functions = function_names(text, names, Some(locale), true);
    let english = || rename(text, &functions);
    let local = |bare_decimal| {
        let text = english_punctuation(text, locale, bare_decimal)?;
        rename(&text, &function_names(&text, names, Some(locale), false))
    };
    let (mut only_english, mut only_local) = (false, false);
    for (span, name) in &functions {
        let typed = &text[span.clone()];
        if !typed.eq_ignore_ascii_case(name) {
            only_local = true;
        } else if locale.english(typed).is_none() {
            only_english = true;
        }
    }
    let read = if only_english {
        english().or_else(|| local(true))
    } else if only_local {
        local(true).or_else(english)
    } else {
        local(false).or_else(english).or_else(|| local(true))
    };
    read.map_or(Cow::Borrowed(text), Cow::Owned)
}

fn localize(formula: &str, locale: &FormulaLocale, names: FormulaNames<'_>) -> Option<String> {
    let functions = function_names(formula, names, None, false)
        .into_iter()
        .filter_map(|(span, name)| Some((span, Cow::Borrowed(locale.localized(name)?))));
    let named = splice(formula, functions);
    let tokens = lex(&named).ok()?;
    let separators = locale.separators();
    let mut braces = 0usize;
    let edits = tokens.iter().filter_map(|token| {
        let text = &named[token.start..token.end];
        let replacement = match &token.kind {
            TokKind::LBrace => {
                braces += 1;
                return None;
            }
            TokKind::RBrace => {
                braces = braces.saturating_sub(1);
                return None;
            }
            TokKind::Comma if braces > 0 => separators.array_column.to_string().into(),
            TokKind::Comma => separators.argument.to_string().into(),
            TokKind::Semicolon => separators.array_row.to_string().into(),
            TokKind::Num(_) => text
                .replace('.', separators.decimal.encode_utf8(&mut [0; 4]))
                .into(),
            TokKind::Bool(value) => locale
                .localized(if *value { "TRUE" } else { "FALSE" })?
                .into(),
            kind => {
                return error_edit(kind, token, text, |error| {
                    let (_, localized) = locale.errors().iter().find(|(key, _)| *key == error)?;
                    Some(*localized)
                });
            }
        };
        Some((token.start..token.end, replacement))
    });
    Some(splice(&named, edits))
}

/// `text` with the separators, numbers and errors of `locale` in English, or
/// `None` when they do not read as such. In Dutch `A1,1` holds the number
/// `,1`, which in English would join the reference as the name `A1.1`.
fn english_punctuation(text: &str, locale: &FormulaLocale, bare_decimal: bool) -> Option<String> {
    let tokens = lex_localized(text, locale, bare_decimal).ok()?;
    let decimal = locale.separators().decimal;
    let edits = tokens.iter().filter_map(|token| {
        let slice = &text[token.start..token.end];
        let replacement = match &token.kind {
            TokKind::Comma => ",".into(),
            TokKind::Semicolon => ";".into(),
            TokKind::Num(_) => slice.replace(decimal, ".").into(),
            kind => {
                return error_edit(kind, token, slice, |error| {
                    let (english, _) = locale.errors().iter().find(|(_, text)| *text == error)?;
                    Some(*english)
                });
            }
        };
        Some((token.start..token.end, replacement))
    });
    let english = splice(text, edits);
    let same = lex(&english).ok()?.len() == tokens.len();
    same.then_some(english)
}

type Edit<'a> = (Range<usize>, Cow<'a, str>);

/// the edit that respells the error value `token` is or ends with, as in
/// `Sheet1!#REF!`.
fn error_edit(
    kind: &TokKind,
    token: &Token,
    text: &str,
    respell: impl Fn(&str) -> Option<&'static str>,
) -> Option<Edit<'static>> {
    match kind {
        TokKind::ErrLit(_) => {
            let start = text.rfind('#')?;
            Some((
                token.start + start..token.end,
                respell(&text[start..])?.into(),
            ))
        }
        TokKind::ExternalRef(inner) | TokKind::ThreeDRef { target: inner, .. } => {
            error_edit(inner, token, text, respell)
        }
        _ => None,
    }
}

fn splice<'e>(text: &str, edits: impl IntoIterator<Item = Edit<'e>>) -> String {
    let mut out = String::with_capacity(text.len() + 16);
    let mut cursor = 0;
    for (span, replacement) in edits {
        out.push_str(&text[cursor..span.start]);
        out.push_str(&replacement);
        cursor = span.end;
    }
    out.push_str(&text[cursor..]);
    out
}
