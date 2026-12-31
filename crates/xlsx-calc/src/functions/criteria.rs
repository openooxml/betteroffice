//! excel criteria strings shared by the *IF / *IFS family: optional comparison
//! operator prefix, numeric or case-insensitive text compare, `*`/`?`/`~` wildcards.

use hashbrown::HashMap;

use xlsx_model::{CellValue, ErrorValue};

use crate::eval::{Area, EvalContext, as_area, cmp_text, evaluate, used_height, used_width};
use crate::functions::datetime::{parse_day_first_date_text, parse_full_date_text};
use crate::parser::Expr;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Op {
    Eq,
    Ne,
    Gt,
    Ge,
    Lt,
    Le,
}

/// a parsed criterion ready to test cell values against.
#[derive(Debug, Clone)]
pub(crate) struct Criterion {
    op: Op,
    /// numeric target if the value parsed as a number or a date.
    number: Option<f64>,
    /// whether the number was written as a date.
    dated: bool,
    /// the truth value it names, which is neither 1 nor the text `TRUE`.
    truth: Option<bool>,
    /// the comparison text: lowercased, or a pattern as written.
    text: String,
    /// whether it is written without an operator: `""` finds a blank cell and
    /// an empty text, `"="` only the blank cell.
    bare: bool,
    /// whether the text carries `*`/`?` wildcards (only meaningful for =/<>).
    wildcard: bool,
    /// the error the criterion names, as `"<>#N/A"` does.
    error: Option<ErrorValue>,
    /// whether `=` holds for a text cell with the same letters, where criteria
    /// are read in another language too: as English alone has it, for what is
    /// written the same is the same in any language.
    same_letters: Option<bool>,
}

impl Criterion {
    /// build a criterion from an already-evaluated cell value.
    pub(crate) fn from_value(v: &CellValue, ctx: &EvalContext<'_>) -> Criterion {
        Criterion::read_value(v, false, ctx)
    }

    /// `written` when `v` stands in the formula itself, as a person wrote it.
    fn read_value(v: &CellValue, written: bool, ctx: &EvalContext<'_>) -> Criterion {
        let equal_to = |number, truth| Criterion {
            op: Op::Eq,
            number,
            dated: false,
            truth,
            text: String::new(),
            bare: true,
            wildcard: false,
            error: None,
            same_letters: ctx.text_language().map(|_| true),
        };
        match v {
            CellValue::Number { value } => equal_to(Some(*value), None),
            CellValue::Bool { value } => equal_to(None, Some(*value)),
            CellValue::Text { value } => Criterion::read(value, written, ctx),
            // a criterion cell that is blank reads as the number 0, unlike a
            // `""` written into the formula, which asks for the blanks
            CellValue::Empty => equal_to(Some(0.0), None),
            CellValue::Error { value } => Criterion::parse(value.as_str(), ctx),
        }
    }

    /// parse a criteria string such as `">=5"`, `"<>x"`, `"5"`, `"a*"`.
    pub(crate) fn parse(raw: &str, ctx: &EvalContext<'_>) -> Criterion {
        Criterion::read(raw, false, ctx)
    }

    fn read(raw: &str, written: bool, ctx: &EvalContext<'_>) -> Criterion {
        let (op, rest) = split_op(raw);
        let number = number_named(rest, written, ctx);
        let wildcard = has_wildcard(rest);
        Criterion {
            op,
            number: number.map(|(number, _)| number),
            dated: number.is_some_and(|(_, dated)| dated),
            truth: truth_named(rest, ctx),
            bare: rest.len() == raw.len(),
            text: if wildcard {
                rest.to_owned()
            } else {
                rest.to_lowercase()
            },
            wildcard,
            error: error_named(rest, ctx),
            same_letters: (ctx.text_language().is_some()
                && !wildcard
                && english_truth(rest).is_none()
                && english_error(rest).is_none())
            .then(|| op != Op::Ne || ctx.parse_number(rest).is_none()),
        }
    }

    /// does a cell value satisfy this criterion?
    pub(crate) fn matches(&self, v: &CellValue, ctx: &EvalContext<'_>) -> bool {
        match self.op {
            Op::Eq => self.equals(v, ctx),
            Op::Ne => !self.equals(v, ctx),
            Op::Gt | Op::Ge | Op::Lt | Op::Le => self.ord_matches(v),
        }
    }

    fn equals(&self, v: &CellValue, ctx: &EvalContext<'_>) -> bool {
        match self.same_letters {
            Some(same) => self.equals_in_two_languages(v, same, ctx),
            None => self.eq_matches(v, ctx),
        }
    }

    #[inline(never)]
    fn equals_in_two_languages(&self, v: &CellValue, same: bool, ctx: &EvalContext<'_>) -> bool {
        let CellValue::Text { value } = v else {
            return self.eq_matches(v, ctx);
        };
        if !value.is_empty() {
            let found = if value.is_ascii() {
                value.eq_ignore_ascii_case(&self.text)
            } else {
                value.to_lowercase() == self.text
            };
            if found {
                return same;
            }
            if self.number.is_none() && self.truth.is_none() && self.error.is_none() {
                return false;
            }
        }
        match self.number {
            Some(target) if !self.dated && self.op == Op::Eq => {
                text_number(value, ctx) == Some(target)
            }
            _ => self.eq_matches(v, ctx),
        }
    }

    fn eq_matches(&self, v: &CellValue, ctx: &EvalContext<'_>) -> bool {
        if self.error.is_some() {
            return matches!(v, CellValue::Error { value } if self.error == Some(*value));
        }
        if let Some(target) = self.truth {
            return matches!(v, CellValue::Bool { value } if *value == target);
        }
        if let Some(target) = self.number {
            return match v {
                // a date finds the cell that holds the same text
                CellValue::Text { value } if self.dated => value.eq_ignore_ascii_case(&self.text),
                // `=23` finds the text 23, and `<>23` finds it as well
                CellValue::Text { .. } if self.op == Op::Ne => false,
                _ => cell_number(v, ctx) == Some(target),
            };
        }
        if self.text.is_empty() {
            return match v {
                CellValue::Empty => true,
                CellValue::Text { value } => self.bare && value.is_empty(),
                _ => false,
            };
        }
        if self.wildcard {
            // a wildcard describes text, so `*` counts text cells rather than
            // every cell in the range
            matches!(v, CellValue::Text { value } if wildcard_match(&self.text, value))
        } else {
            cell_text_lower(v) == self.text
        }
    }

    fn ord_matches(&self, v: &CellValue) -> bool {
        use std::cmp::Ordering;
        // `">="` without a value finds nothing
        if self.text.is_empty() {
            return false;
        }
        let ord = if let Some(target) = self.truth {
            match v {
                CellValue::Bool { value } => Some(value.cmp(&target)),
                _ => return false,
            }
        } else if let Some(target) = self.number {
            // a number written as text equals its number, but is not above or
            // below another one
            match v {
                CellValue::Number { value } => value.partial_cmp(&target),
                _ => return false,
            }
        } else {
            // numeric cells never satisfy a text inequality in excel; a cell
            // holding the empty string is the smallest text there is, while a
            // blank one is not text at all
            match v {
                // the same collation the comparison operators and SORT use,
                // so `COUNTIF(r,"<x")` agrees with `=cell<"x"`
                CellValue::Text { value } => Some(cmp_text(value, &self.text)),
                _ => return false,
            }
        };
        match ord {
            Some(o) => match self.op {
                Op::Gt => o == Ordering::Greater,
                Op::Ge => o != Ordering::Less,
                Op::Lt => o == Ordering::Less,
                Op::Le => o != Ordering::Greater,
                _ => unreachable!(),
            },
            None => false,
        }
    }
}

/// the number a criterion names, and whether it is written as a date. a text
/// with a meaning in two languages is one a person `written` in a file of
/// another language, or else English, which is how a function joins a number.
fn number_named(text: &str, written: bool, ctx: &EvalContext<'_>) -> Option<(f64, bool)> {
    let date = |serial| (serial as f64, true);
    let english = || match ctx.parse_number(text) {
        Some(number) => Some((number, false)),
        None => parse_full_date_text(text, ctx).map(date),
    };
    let Some((_, of_file)) = ctx.text_language() else {
        return english();
    };
    let local = || match local_number(text, written, ctx) {
        Some(number) => Some((number, false)),
        None => parse_day_first_date_text(text, ctx).map(date),
    };
    if written && of_file {
        local().or_else(english)
    } else {
        english().or_else(local)
    }
}

fn local_number(text: &str, written: bool, ctx: &EvalContext<'_>) -> Option<f64> {
    let (locale, _) = ctx.text_language()?;
    if !written && grouped(text) {
        return None;
    }
    ctx.parse_number(&locale.english_number(text)?)
}

/// whether a function may have joined `text` from a number with groups of
/// thousands, as `FIXED(1500,0)` writes `1,500`.
fn grouped(text: &str) -> bool {
    let mut groups = text
        .trim_matches(|ch: char| !ch.is_ascii_digit())
        .split(',');
    let first = groups.next().unwrap_or_default();
    let digits = |group: &str| group.bytes().all(|byte| byte.is_ascii_digit());
    let mut thousands = groups.peekable();
    (1..=3).contains(&first.len())
        && !first.starts_with('0')
        && digits(first)
        && thousands.peek().is_some()
        && thousands.all(|group| group.len() == 3 && digits(group))
}

/// the number a text holds in the languages criteria are read in. none begins
/// with a letter.
pub(crate) fn text_number(text: &str, ctx: &EvalContext<'_>) -> Option<f64> {
    if text.starts_with(|ch: char| ch.is_ascii_alphabetic()) {
        return None;
    }
    ctx.parse_number(text).or_else(|| {
        let (locale, _) = ctx.text_language()?;
        locale
            .separates(text)
            .then(|| local_number(text, false, ctx))?
    })
}

pub(crate) fn truth_named(text: &str, ctx: &EvalContext<'_>) -> Option<bool> {
    english_truth(text).or_else(|| ctx.text_language()?.0.boolean(text))
}

fn english_truth(text: &str) -> Option<bool> {
    [("TRUE", true), ("FALSE", false)]
        .into_iter()
        .find_map(|(name, truth)| text.eq_ignore_ascii_case(name).then_some(truth))
}

fn error_named(text: &str, ctx: &EvalContext<'_>) -> Option<ErrorValue> {
    if !text.starts_with('#') {
        return None;
    }
    english_error(text).or_else(|| {
        let mut errors = ctx.text_language()?.0.errors().iter();
        let (english, _) = errors.find(|(_, local)| local.eq_ignore_ascii_case(text))?;
        english_error(english)
    })
}

fn english_error(text: &str) -> Option<ErrorValue> {
    use ErrorValue::*;
    [Div0, NA, Name, Null, Num, Ref, Value, Spill, Calc]
        .into_iter()
        .find(|error| error.as_str().eq_ignore_ascii_case(text))
}

fn split_op(s: &str) -> (Op, &str) {
    if let Some(rest) = s.strip_prefix(">=") {
        (Op::Ge, rest)
    } else if let Some(rest) = s.strip_prefix("<=") {
        (Op::Le, rest)
    } else if let Some(rest) = s.strip_prefix("<>") {
        (Op::Ne, rest)
    } else if let Some(rest) = s.strip_prefix('>') {
        (Op::Gt, rest)
    } else if let Some(rest) = s.strip_prefix('<') {
        (Op::Lt, rest)
    } else if let Some(rest) = s.strip_prefix('=') {
        (Op::Eq, rest)
    } else {
        (Op::Eq, s)
    }
}

fn cell_number(v: &CellValue, ctx: &EvalContext<'_>) -> Option<f64> {
    match v {
        CellValue::Number { value } => Some(*value),
        CellValue::Text { value } => ctx.parse_number(value),
        _ => None,
    }
}

fn cell_text_lower(v: &CellValue) -> String {
    match v {
        CellValue::Text { value } => value.to_lowercase(),
        CellValue::Number { value } => crate::eval::format_number(*value),
        _ => String::new(),
    }
}

pub(crate) fn has_wildcard(s: &str) -> bool {
    s.contains(['*', '?']) || s.contains("~~")
}

/// match text without regard to case, with `*`, `?`, and tilde escapes.
pub(crate) fn wildcard_match(pattern: &str, text: &str) -> bool {
    let (p, t) = (folded(pattern), folded(text));
    let (mut pi, mut ti) = (0usize, 0usize);
    let (mut star_p, mut star_t): (Option<usize>, usize) = (None, 0);
    while ti < t.len() {
        let (ch, width) = match &p[pi..] {
            ['~', ch @ ('*' | '?' | '~'), ..] => (Some(*ch), 2),
            [ch, ..] => (Some(*ch), 1),
            [] => (None, 0),
        };
        if ch == Some('*') && width == 1 {
            star_p = Some(pi);
            star_t = ti;
            pi += 1;
        } else if ch == Some(t[ti]) || (ch == Some('?') && width == 1) {
            pi += width;
            ti += 1;
        } else if let Some(sp) = star_p {
            pi = sp + 1;
            star_t += 1;
            ti = star_t;
        } else {
            return false;
        }
    }
    p[pi..].iter().all(|&ch| ch == '*')
}

/// one caseless character for every character, so that `?` counts them as
/// written: `İ` lowercases to two and stays itself, and `Σ` lowercases to
/// another letter at a word's end.
fn folded(text: &str) -> Vec<char> {
    text.chars()
        .map(|ch| {
            if ch.is_ascii() {
                return ch.to_ascii_lowercase();
            }
            let mut lower = ch.to_lowercase();
            match (lower.next(), lower.next()) {
                (Some('ς'), _) => 'σ',
                (Some(lower), None) => lower,
                _ => ch,
            }
        })
        .collect()
}

/// the char position where `pattern` first matches inside `text`, under the
/// escapes of [`wildcard_match`]; an empty text holds no match.
pub(crate) fn wildcard_find(pattern: &str, text: &str) -> Option<usize> {
    if text.is_empty() {
        return None;
    }
    let text = folded(text);
    let mut runs = Vec::new();
    let mut run = Vec::new();
    let mut chars = folded(pattern).into_iter().peekable();
    while let Some(ch) = chars.next() {
        match ch {
            '*' => runs.push(std::mem::take(&mut run)),
            '?' => run.push(None),
            '~' => run.push(
                chars
                    .next_if(|next| matches!(next, '*' | '?' | '~'))
                    .or(Some('~')),
            ),
            ch => run.push(Some(ch)),
        }
    }
    runs.push(run);
    let (mut first, mut from) = (None, 0);
    for run in &runs {
        let last = text.len().checked_sub(run.len())?;
        let at = (from..=last).find(|&at| {
            run.iter()
                .zip(&text[at..])
                .all(|(want, ch)| want.is_none_or(|want| want == *ch))
        })?;
        first.get_or_insert(at);
        from = at + run.len();
    }
    first
}

/// build a criterion from a criteria argument's evaluated value.
pub(crate) fn criterion_from_arg(arg: &Expr, ctx: &EvalContext<'_>) -> Criterion {
    let written = matches!(arg, Expr::Text(_) | Expr::ArrayLiteral { .. });
    Criterion::read_value(&evaluate(arg, ctx), written, ctx)
}

/// the criteria of a `...IFS` call, cut to the extent the data reaches.
pub(crate) struct Criteria {
    pub pairs: Vec<(Area, Criterion)>,
    /// the range the call aggregates, cut and aligned with the criteria.
    pub values: Option<Area>,
    /// cells each criteria range holds past the cut, all of them blank.
    pub unread: u64,
}

impl Criteria {
    /// how many of the unread blanks satisfy every criterion: all or none.
    pub(crate) fn unread_matches(&self, ctx: &EvalContext<'_>) -> u64 {
        if self
            .pairs
            .iter()
            .all(|(_, criterion)| criterion.matches(&CellValue::Empty, ctx))
        {
            self.unread
        } else {
            0
        }
    }
}

/// parse a `range, criteria, ...` tail into aligned (area, criterion) pairs,
/// with `values` aligned to them when given; `None` on an odd count, a
/// non-reference range, or a shape mismatch.
pub(crate) fn collect_pairs(
    specs: &[Expr],
    values: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Option<Criteria> {
    if specs.is_empty() || !specs.len().is_multiple_of(2) {
        return None;
    }
    let mut areas = Vec::new();
    for chunk in specs.chunks(2) {
        areas.push(as_area(&chunk[0], ctx)?);
    }
    let first = areas[0];
    if areas
        .iter()
        .any(|area| (area.rows, area.cols) != (first.rows, first.cols))
    {
        return None;
    }
    let count = areas.len();
    if let Some(values) = values {
        areas.push(aligned(as_area(values, ctx)?, first.rows, first.cols)?);
    }
    bound_together(&mut areas, ctx);
    let values = values.map(|_| areas[count]);
    areas.truncate(count);
    let unread = first.unread(areas[0].cell_count().unwrap_or(0));
    let pairs = areas
        .into_iter()
        .zip(specs.chunks(2))
        .map(|(area, chunk)| (area, criterion_from_arg(&chunk[1], ctx)))
        .collect();
    Some(Criteria {
        pairs,
        values,
        unread,
    })
}

/// the range and value range of a `SUMIF`/`AVERAGEIF`, cut together. the value
/// range keeps its top-left and takes the range's shape, as excel resizes it.
pub(crate) fn single_pair(range: Area, values: Area, ctx: &EvalContext<'_>) -> (Area, Area) {
    let values = Area {
        rows: range.rows,
        cols: range.cols,
        ..values
    };
    let mut areas = [range, values];
    bound_together(&mut areas, ctx);
    (areas[0], areas[1])
}

/// cut whole-column and whole-row criteria to the data they cover, giving
/// every one of them the same extent so aligned ranges stay aligned.
pub(crate) fn bound_together(areas: &mut [Area], ctx: &EvalContext<'_>) {
    let full_height = |area: &Area| area.rows >= xlsx_model::MAX_ROWS as usize;
    let full_width = |area: &Area| area.cols >= xlsx_model::MAX_COLS as usize;
    let rows = areas
        .iter()
        .filter(|area| full_height(area))
        .map(|area| used_height(area, ctx))
        .max();
    let cols = areas
        .iter()
        .filter(|area| full_width(area))
        .map(|area| used_width(area, ctx))
        .max();
    for area in areas {
        if let Some(rows) = rows
            && full_height(area)
        {
            area.rows = rows;
        }
        if let Some(cols) = cols
            && full_width(area)
        {
            area.cols = cols;
        }
    }
}

/// `bound_together` over the arguments that are references.
pub(crate) fn cut_references(areas: &mut [Option<Area>], ctx: &EvalContext<'_>) {
    let mut cut: Vec<Area> = areas.iter().flatten().copied().collect();
    bound_together(&mut cut, ctx);
    for (area, cut) in areas.iter_mut().flatten().zip(cut) {
        *area = cut;
    }
}

/// the values a `...IF`/`...IFS` aggregates, cut to the criteria rectangle: a
/// whole-column range simply takes the criteria shape.
pub(crate) fn aligned(mut area: Area, rows: usize, cols: usize) -> Option<Area> {
    if area.rows >= xlsx_model::MAX_ROWS as usize {
        area.rows = rows;
    }
    if area.cols >= xlsx_model::MAX_COLS as usize {
        area.cols = cols;
    }
    (area.rows == rows && area.cols == cols).then_some(area)
}

/// How often each value occurs in one range, so `COUNTIF(range, x)` for many
/// `x` reads the range once.
#[derive(Debug, Default)]
pub struct CountTable {
    numbers: HashMap<u64, u64>,
    /// the numbers written as text, which a date does not find.
    written: HashMap<u64, u64>,
    texts: HashMap<String, u64>,
    errors: HashMap<&'static str, u64>,
    truths: [u64; 2],
}

impl CountTable {
    /// The table of `range`, or `None` when it is not a reference or reading
    /// it ran out of budget.
    pub fn build(range: &Expr, ctx: &EvalContext<'_>) -> Option<CountTable> {
        let area = as_area(range, ctx)?;
        let values = area.values_ref(ctx).ok()?;
        if ctx.exhausted() {
            return None;
        }
        let mut table = CountTable::default();
        for value in &values {
            let value = value.as_ref();
            let numbers = match value {
                CellValue::Error { value } => {
                    *table.errors.entry(value.as_str()).or_default() += 1;
                    continue;
                }
                CellValue::Bool { value } => {
                    table.truths[usize::from(*value)] += 1;
                    continue;
                }
                CellValue::Text { .. } => &mut table.written,
                _ => &mut table.numbers,
            };
            let number = match value {
                CellValue::Text { value } => text_number(value, ctx),
                value => cell_number(value, ctx),
            };
            if let Some(number) = number {
                *numbers.entry((number + 0.0).to_bits()).or_default() += 1;
            }
            if !matches!(value, CellValue::Number { .. }) {
                let text = cell_text_lower(value);
                if !text.is_empty() {
                    *table.texts.entry(text).or_default() += 1;
                }
            }
        }
        Some(table)
    }

    /// `COUNTIF(range, criterion)` when the criterion asks for one value;
    /// `None` for an operator, a wildcard, a blank, or text a number could
    /// print as.
    pub fn count(&self, criterion: &CellValue, ctx: &EvalContext<'_>) -> Option<u64> {
        let criterion = Criterion::from_value(criterion, ctx);
        if criterion.op != Op::Eq || criterion.wildcard {
            return None;
        }
        let same_text = || self.texts.get(&criterion.text).copied().unwrap_or(0);
        // the text cells that `eq_matches` finds by their letters alone
        let same_letters = || criterion.same_letters.map_or(0, |_| same_text());
        if let Some(error) = criterion.error {
            let errors = self.errors.get(error.as_str()).copied().unwrap_or(0);
            return Some(errors + same_letters());
        }
        if let Some(truth) = criterion.truth {
            return Some(self.truths[usize::from(truth)] + same_letters());
        }
        let numeric_text = criterion
            .text
            .chars()
            .all(|c| c.is_ascii_digit() || matches!(c, '.' | '-' | '+' | 'e'));
        let of = |counts: &HashMap<u64, u64>, number: f64| {
            counts.get(&(number + 0.0).to_bits()).copied().unwrap_or(0)
        };
        match criterion.number {
            Some(date) if criterion.dated => Some(of(&self.numbers, date) + same_text()),
            Some(number) if number.is_finite() => {
                Some(of(&self.numbers, number) + of(&self.written, number))
            }
            None if !numeric_text => Some(same_text()),
            _ => None,
        }
    }
}

/// flat row-major indices where every criterion matches its aligned cell.
pub(crate) fn matching_indices(
    pairs: &[(Area, Criterion)],
    ctx: &EvalContext<'_>,
) -> Result<Vec<usize>, ErrorValue> {
    let cols = match pairs.first() {
        Some((a, _)) => a.cols,
        None => return Ok(Vec::new()),
    };
    let count = pairs[0].0.cell_count().ok_or(ErrorValue::Num)?;
    let cols = u64::try_from(cols).map_err(|_| ErrorValue::Num)?;
    let mut matching = Vec::new();
    for index in 0..count {
        let row = usize::try_from(index / cols).map_err(|_| ErrorValue::Num)?;
        let col = usize::try_from(index % cols).map_err(|_| ErrorValue::Num)?;
        let mut matches = true;
        for (area, criterion) in pairs {
            if !criterion.matches(area.get_ref(ctx, row, col)?.as_ref(), ctx) {
                matches = false;
                break;
            }
        }
        if matches {
            matching.push(usize::try_from(index).map_err(|_| ErrorValue::Num)?);
        }
    }
    Ok(matching)
}

#[cfg(test)]
mod tests {
    use std::cmp::Ordering;

    use super::*;

    fn num(v: f64) -> CellValue {
        CellValue::Number { value: v }
    }
    fn txt(v: &str) -> CellValue {
        CellValue::Text { value: v.into() }
    }

    #[test]
    fn numeric_operators() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let c = Criterion::parse(">=5", &ctx);
        assert!(c.matches(&num(5.0), &ctx));
        assert!(c.matches(&num(9.0), &ctx));
        assert!(!c.matches(&num(4.0), &ctx));
        assert!(!c.matches(&txt("x"), &ctx));

        let c = Criterion::parse("<>0", &ctx);
        assert!(c.matches(&num(3.0), &ctx));
        assert!(!c.matches(&num(0.0), &ctx));

        assert!(Criterion::parse("5", &ctx).matches(&num(5.0), &ctx));
        assert!(Criterion::parse("5", &ctx).matches(&txt("5"), &ctx));
    }

    #[test]
    fn text_and_wildcards() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        assert!(Criterion::parse("apple", &ctx).matches(&txt("Apple"), &ctx));
        assert!(!Criterion::parse("apple", &ctx).matches(&txt("apples"), &ctx));
        assert!(Criterion::parse("a*", &ctx).matches(&txt("Apple"), &ctx));
        assert!(Criterion::parse("a?ple", &ctx).matches(&txt("apple"), &ctx));
        assert!(!Criterion::parse("a?ple", &ctx).matches(&txt("aple"), &ctx));
        assert!(Criterion::parse("<>apple", &ctx).matches(&txt("pear"), &ctx));
        assert!(Criterion::parse("a~*", &ctx).matches(&txt("a*"), &ctx));
        assert!(!Criterion::parse("a~*", &ctx).matches(&txt("ab"), &ctx));
    }

    #[test]
    fn tilde_escapes_only_wildcard_metacharacters() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        assert!(Criterion::parse("~a", &ctx).matches(&txt("~a"), &ctx));
        assert!(!Criterion::parse("~a", &ctx).matches(&txt("a"), &ctx));
        assert!(Criterion::parse("~", &ctx).matches(&txt("~"), &ctx));
        assert!(!Criterion::parse("~", &ctx).matches(&txt(""), &ctx));
        assert!(Criterion::parse("~~", &ctx).matches(&txt("~"), &ctx));
        assert!(Criterion::parse("~*", &ctx).matches(&txt("*"), &ctx));
        assert!(Criterion::parse("~?", &ctx).matches(&txt("?"), &ctx));
    }

    #[test]
    fn tilde_patterns_preserve_literals_and_escape_pairs() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        for (pattern, text, expected) in [
            ("*~a", "prefix~a", true),
            ("*~a", "prefixa", false),
            ("*~", "prefix~", true),
            ("*~", "prefix", false),
            ("?~", "é~", true),
            ("?~", "é", false),
            ("~é*", "~éclair", true),
            ("~é*", "éclair", false),
            ("~~", "~~", false),
            ("~~~", "~~", true),
            ("~~~", "~", false),
            ("~~~~", "~~", true),
            ("~~*", "~suffix", true),
            ("~~*", "suffix", false),
            ("~~~*", "~*", true),
            ("~~~*", "~suffix", false),
            ("~~~?", "~?", true),
            ("~~~?", "~x", false),
            ("~*", "~anything", false),
            ("~?", "~x", false),
            ("*~*?~", "a*b*c~", true),
            ("*~*?~", "a*b*c", false),
        ] {
            assert_eq!(
                wildcard_match(pattern, text),
                expected,
                "{pattern:?} against {text:?}"
            );
            for (prefix, expected) in [("", expected), ("=", expected), ("<>", !expected)] {
                assert_eq!(
                    Criterion::parse(&format!("{prefix}{pattern}"), &ctx).matches(&txt(text), &ctx),
                    expected,
                    "{prefix}{pattern:?} against {text:?}"
                );
            }
        }
    }

    #[test]
    fn blank_criteria() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        assert!(Criterion::parse("", &ctx).matches(&CellValue::Empty, &ctx));
        assert!(!Criterion::parse("", &ctx).matches(&txt("x"), &ctx));
    }

    /// a wildcard describes text: `*` counts the text cells in a range, not
    /// its numbers or its blanks.
    #[test]
    fn a_wildcard_criterion_matches_only_text() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let any = Criterion::parse("*", &ctx);
        assert!(any.matches(&txt("TSLA"), &ctx));
        assert!(any.matches(&txt(""), &ctx));
        assert!(!any.matches(&num(5.0), &ctx));
        assert!(!any.matches(&CellValue::Empty, &ctx));
        let prefix = Criterion::parse("TS*", &ctx);
        assert!(prefix.matches(&txt("TSLA"), &ctx));
        assert!(!prefix.matches(&txt("AAPL"), &ctx));
        assert!(!prefix.matches(&num(5.0), &ctx));
    }

    /// a criterion taken from a blank cell asks for zero, where a `""`
    /// written into the formula asks for the blanks.
    #[test]
    fn a_blank_criterion_cell_asks_for_zero() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let blank = Criterion::from_value(&CellValue::Empty, &ctx);
        assert!(blank.matches(&num(0.0), &ctx));
        assert!(!blank.matches(&CellValue::Empty, &ctx));
        assert!(!blank.matches(&txt("A"), &ctx));
        let written = Criterion::parse("", &ctx);
        assert!(written.matches(&CellValue::Empty, &ctx));
        assert!(!written.matches(&num(0.0), &ctx));
    }

    /// A cell holding "" — what `=""` caches — sorts below every other text
    /// and takes part in a text inequality; a blank cell takes part in none.
    #[test]
    fn the_empty_string_is_the_smallest_text() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let less = Criterion::parse("<m", &ctx);
        assert!(less.matches(&txt("abc"), &ctx));
        assert!(less.matches(&txt(""), &ctx));
        assert!(!less.matches(&CellValue::Empty, &ctx));
        assert!(!less.matches(&num(1.0), &ctx));

        let c = Criterion::parse("<14/0430", &ctx);
        assert!(c.matches(&txt(""), &ctx));
        assert!(c.matches(&txt("13/0450"), &ctx));
        assert!(!c.matches(&txt("14/0431"), &ctx));
        assert!(!c.matches(&CellValue::Empty, &ctx));

        assert!(!Criterion::parse(">14/0430", &ctx).matches(&txt(""), &ctx));
        assert!(!Criterion::parse(">=", &ctx).matches(&txt(""), &ctx));
        assert!(!Criterion::parse(">=", &ctx).matches(&CellValue::Empty, &ctx));
    }

    /// the criteria comparison is the collation the operators and SORT use,
    /// so `COUNTIF(r,"<x")` cannot disagree with `=r<"x"` about the same pair.
    #[test]
    fn ordering_criteria_use_the_same_collation_as_comparison() {
        let wb = xlsx_model::Workbook::default();
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        use crate::eval::cmp_values;
        for (criterion, cell) in [
            ("<[person_10]", "[Person_1]"),
            ("<a1", "a_"),
            (">a_", "a1"),
            ("<m", "abc"),
        ] {
            let rest = criterion.trim_start_matches(['<', '>', '=']);
            let ordered = cmp_values(&txt(cell), &txt(rest));
            let wanted = match &criterion[..1] {
                "<" => ordered == Ordering::Less,
                _ => ordered == Ordering::Greater,
            };
            assert!(wanted, "the operator itself disagrees for {criterion}");
            assert!(
                Criterion::parse(criterion, &ctx).matches(&txt(cell), &ctx),
                "{criterion} against {cell:?}"
            );
        }
    }

    #[test]
    fn wildcard_matcher_direct() {
        assert!(wildcard_match("*", "anything"));
        assert!(wildcard_match("h*o", "hello"));
        assert!(wildcard_match("h*llo", "hello"));
        assert!(!wildcard_match("h*x", "hello"));
        assert!(wildcard_match("a*b*c", "aXXbYYc"));
        assert!(wildcard_match("", ""));
        assert!(!wildcard_match("", "x"));
    }

    #[test]
    fn a_pattern_is_found_where_its_first_match_starts() {
        for (pattern, text, expected) in [
            ("x*2*b", "aaaxyz123abczzz", Some(3)),
            ("x*2*b", "nxyz12563jklb", Some(1)),
            ("*z", "xyz", Some(0)),
            ("z*", "xyz", Some(2)),
            ("x?z", "axbxyz", Some(3)),
            ("~*", "apple*", Some(5)),
            ("~?", "apple?", Some(5)),
            ("~~", "apple~", Some(5)),
            ("i?b", "İb", None),
            ("??b", "aİb", Some(0)),
            ("ΣΤΑΣ?", "στασησ", Some(0)),
            ("b*a", "abb", None),
            ("ab?", "xab", None),
            ("?", "", None),
        ] {
            assert_eq!(
                wildcard_find(pattern, text),
                expected,
                "{pattern:?} in {text:?}"
            );
            assert_eq!(
                wildcard_match(&format!("*{pattern}*"), text),
                expected.is_some(),
                "{pattern:?} in {text:?}"
            );
        }
    }

    /// a date finds its number and the same text, not the number as a text.
    #[test]
    fn a_count_table_answers_a_date() {
        let mut sheet = xlsx_model::Sheet::new("Data");
        let cells = [
            num(45_138.0),
            num(45_138.0),
            txt("45138"),
            txt("7/31/2023"),
            txt("31-Jul-2023"),
            txt("31-JUL-2023"),
            txt("2023--07--31"),
            CellValue::Empty,
        ];
        for (row, value) in cells.into_iter().enumerate() {
            sheet.set_cell(
                xlsx_model::CellRef::new(row as u32, 0),
                xlsx_model::Cell {
                    value,
                    ..xlsx_model::Cell::default()
                },
            );
        }
        let mut wb = xlsx_model::Workbook::default();
        wb.sheets.push(sheet);
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let range = Expr::Range {
            sheet: None,
            range: xlsx_model::CellRange::parse_a1("A1:A20").unwrap(),
        };
        let table = CountTable::build(&range, &ctx).unwrap();
        for (criterion, expected) in [
            (txt("7/31/2023"), 3),
            (txt("31-Jul-2023"), 4),
            (txt("=2023-07-31"), 2),
            (num(45_138.0), 3),
            (txt("45138"), 3),
        ] {
            assert_eq!(
                table.count(&criterion, &ctx),
                Some(expected),
                "{criterion:?}"
            );
            let single = crate::functions::stats::countif(
                &[range.clone(), Expr::Literal(criterion.clone())],
                &ctx,
            );
            assert_eq!(single, num(expected as f64), "{criterion:?}");
        }
    }

    #[test]
    fn a_count_table_answers_as_countif_does() {
        let values = vec![
            num(5.0),
            num(-0.0),
            num(0.0),
            txt("5"),
            txt("Apple"),
            txt("APPLE"),
            txt("apple "),
            txt(""),
            CellValue::Bool { value: true },
            CellValue::Bool { value: false },
            CellValue::Error {
                value: ErrorValue::NA,
            },
            CellValue::Empty,
            num(100.0),
        ];
        let mut sheet = xlsx_model::Sheet::new("Data");
        for (row, value) in values.iter().enumerate() {
            sheet.set_cell(
                xlsx_model::CellRef::new(row as u32, 0),
                xlsx_model::Cell {
                    value: value.clone(),
                    ..xlsx_model::Cell::default()
                },
            );
        }
        let mut wb = xlsx_model::Workbook::default();
        wb.sheets.push(sheet);
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let range = Expr::Range {
            sheet: None,
            range: xlsx_model::CellRange::parse_a1("A1:A20").unwrap(),
        };
        let table = CountTable::build(&range, &ctx).unwrap();
        let mut answered = 0;
        for criterion in [
            num(5.0),
            num(0.0),
            num(-0.0),
            num(1.0),
            num(7.0),
            txt("apple"),
            txt("5"),
            txt("1e2"),
            txt("=apple"),
            txt(">3"),
            txt("a*"),
            txt("pear"),
            txt(""),
            txt("TRUE"),
            txt("7/31/2023"),
            txt("7-31-2023"),
            CellValue::Bool { value: true },
            CellValue::Empty,
        ] {
            let expected = crate::functions::stats::countif(
                &[range.clone(), Expr::Literal(criterion.clone())],
                &ctx,
            );
            if let Some(count) = table.count(&criterion, &ctx) {
                answered += 1;
                assert_eq!(num(count as f64), expected, "{criterion:?}");
            }
        }
        assert!(answered >= 8, "{answered}");
    }

    #[test]
    fn the_number_of_a_text_is_the_one_both_languages_give() {
        let mut wb = xlsx_model::Workbook::default();
        let formats = [(164, "[$R$-416] 0.00"), (165, "[$EUR] 0.00")];
        wb.styles.num_fmts = formats.map(|(id, code)| (id, code.into())).into();
        wb.styles.set_file_language("nl");
        let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
        let numbers = [
            "1,5", " 1,5", "-1,5", "+1,5", ",5", "1.500,5", "12,5%", "1 1/4", "9:30 PM", "1E3",
            "$5", "$ 1,5", "-$1,5", "5 $",
        ];
        let texts = [
            "north",
            "AB-1023",
            "e5",
            "E1,5",
            "inf",
            "NaN",
            "infinity",
            "PM 9:30",
            "a.s.",
            "Jan 2026",
            "mrt 2026",
            "January 5, 2026",
            "TRUE",
            "WAAR",
            "EUR 5",
            "R$ 5",
            "5 R$",
            "5-jan",
            "1023-AB",
            "31-7-2023",
            "1,5,5",
            "-",
            "",
            " ",
            "caf\u{e9} 1,5",
            "\u{e9}1",
        ];
        for text in numbers.into_iter().chain(texts) {
            let long = ctx
                .parse_number(text)
                .or_else(|| local_number(text, false, &ctx));
            assert_eq!(text_number(text, &ctx), long, "{text:?}");
            assert_eq!(long.is_some(), numbers.contains(&text), "{text:?}");
        }
    }

    #[test]
    fn a_count_table_answers_as_countif_does_in_another_language() {
        let values = [
            num(0.5),
            txt("0,5"),
            txt("0.5"),
            num(1500.0),
            num(45138.0),
            txt("31-7-2023"),
            txt("WAAR"),
            CellValue::Bool { value: true },
            CellValue::Error {
                value: ErrorValue::NA,
            },
            txt("0,0"),
        ];
        let written = [
            ("0,5", 3),
            ("0.5", 3),
            ("1.500", 0),
            ("1,500", 0),
            ("WAAR", 2),
            ("TRUE", 1),
            ("31-7-2023", 2),
            ("#N/B", 1),
            ("#N/A", 1),
            ("#WAARDE!", 0),
        ];
        let calculated = [
            (num(0.5), 3),
            (num(45138.0), 1),
            (CellValue::Bool { value: true }, 1),
            (CellValue::Empty, 1),
        ];
        let written = written.map(|(text, count)| (txt(text), count));
        let criteria = [written.as_slice(), calculated.as_slice()].concat();
        for of_file in [true, false] {
            let mut sheet = xlsx_model::Sheet::new("Data");
            for (row, value) in values.iter().enumerate() {
                sheet.set_cell(
                    xlsx_model::CellRef::new(row as u32, 0),
                    xlsx_model::Cell {
                        value: value.clone(),
                        ..xlsx_model::Cell::default()
                    },
                );
            }
            for (row, (criterion, _)) in criteria.iter().enumerate() {
                sheet.set_cell(
                    xlsx_model::CellRef::new(row as u32, 1),
                    xlsx_model::Cell {
                        value: criterion.clone(),
                        ..xlsx_model::Cell::default()
                    },
                );
            }
            let mut wb = xlsx_model::Workbook::default();
            wb.sheets.push(sheet);
            if of_file {
                wb.styles.set_file_language("nl");
            } else {
                wb.styles.set_application_language(Some("nl"));
            }
            let ctx = EvalContext::new(&wb, xlsx_model::SheetId(0));
            let range = Expr::Range {
                sheet: None,
                range: xlsx_model::CellRange::parse_a1("A1:A10").unwrap(),
            };
            let table = CountTable::build(&range, &ctx).unwrap();
            for (row, (criterion, expected)) in criteria.iter().enumerate() {
                let cell = Expr::Ref {
                    sheet: None,
                    cell: xlsx_model::CellRef::new(row as u32, 1),
                };
                let single = crate::functions::stats::countif(&[range.clone(), cell], &ctx);
                assert_eq!(single, num(*expected as f64), "{criterion:?}");
                assert_eq!(
                    table.count(criterion, &ctx),
                    Some(*expected),
                    "{criterion:?}"
                );
            }
        }
    }
}
