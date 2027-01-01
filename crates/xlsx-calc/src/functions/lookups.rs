//! lookup and reference functions: VLOOKUP/HLOOKUP/MATCH exact and approximate
//! modes, INDEX area form, XLOOKUP over references, OFFSET.

use std::borrow::Cow;
use std::cmp::Ordering;

use xlsx_model::{Cell, CellRange, CellRef, CellValue, ErrorValue, Sheet, SheetId, Workbook};

use crate::array::{lifts, lookup_modes, lookup_position};
use crate::eval::{Area, EvalContext, as_area, cmp_values, err, evaluate, num};
use crate::graph::formula_source;
use crate::parser::{Expr, parse_released_definition};
use crate::reference::{offset_rect, r1c1_rect};

use super::criteria::{has_wildcard, wildcard_match};
use super::{nth_int, nth_int_lifted, nth_number, strip_ascii_prefix};

/// VLOOKUP(value, table, col_index, [range_lookup]). range_lookup defaults to
/// TRUE (approximate match on a first column sorted ascending).
pub(crate) fn vlookup(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    table_lookup(args, ctx, true)
}

/// HLOOKUP(value, table, row_index, [range_lookup]).
pub(crate) fn hlookup(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    table_lookup(args, ctx, false)
}

/// what `lookup` answers when its table is written as a list in braces: the
/// list stands in the cells of a sheet of its own. only in an ordinary cell and
/// with one value for every other argument, checked before `takes` sees the
/// columns and values of the list; `None` leaves any other shape alone, and
/// charges nothing.
fn over_written_list(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    takes: impl FnOnce(usize, &[Expr]) -> bool,
    lookup: impl FnOnce(&[Expr], &EvalContext<'_>) -> CellValue,
) -> Option<CellValue> {
    let Expr::ArrayLiteral { cols, values } = args.get(1)? else {
        return None;
    };
    let cols = *cols;
    if ctx.in_array() || cols == 0 || values.is_empty() || !values.len().is_multiple_of(cols) {
        return None;
    }
    let mut others = args.iter().enumerate().filter(|(place, _)| *place != 1);
    if !others.all(|(_, arg)| one_value(arg)) {
        return None;
    }
    ctx.try_indexed(|| takes(cols, values).then_some(()))?;
    if !ctx.consume_cells(values.len() as u64) {
        return Some(err(ErrorValue::Num));
    }
    let mut sheet = Sheet::new("List");
    for (place, value) in values.iter().enumerate() {
        let at = CellRef::new((place / cols) as u32, (place % cols) as u32);
        let cell = Cell {
            value: evaluate(value, ctx),
            ..Cell::default()
        };
        sheet.set_cell(at, cell);
    }
    let last = CellRef::new((values.len() / cols) as u32 - 1, cols as u32 - 1);
    let args: Vec<Expr> = args
        .iter()
        .enumerate()
        .map(|(place, arg)| match place {
            1 => Expr::Range {
                sheet: None,
                range: CellRange::new(CellRef::new(0, 0), last),
            },
            _ => Expr::Literal(evaluate(arg, ctx)),
        })
        .collect();
    let book = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    Some(lookup(&args, &EvalContext::new(&book, SheetId(0))))
}

/// whether `arg` is one value: a constant, one cell, or what operators and
/// functions make of these value by value.
pub(crate) fn one_value(arg: &Expr) -> bool {
    match arg {
        Expr::Number(_)
        | Expr::Literal(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::Ref { .. } => true,
        Expr::Unary { expr, .. } | Expr::Percent(expr) => one_value(expr),
        Expr::Binary { lhs, rhs, .. } => one_value(lhs) && one_value(rhs),
        Expr::FuncCall { name, args, .. } => {
            let name = super::bare_name(name).to_ascii_uppercase();
            (lifts(&name) || matches!(name.as_str(), "TODAY" | "NOW")) && args.iter().all(one_value)
        }
        _ => false,
    }
}

/// whether VLOOKUP and HLOOKUP look for the value itself, or by order in a
/// written list whose keys rise.
fn searched_in_order(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    vertical: bool,
    cols: usize,
    values: &[Expr],
) -> bool {
    let exact = args.len() == 4 && matches!(nth_number(args, ctx, 3), Ok(near) if near == 0.0);
    let step = if vertical { cols } else { 1 };
    let last = if vertical { values.len() } else { cols };
    exact || never(Ordering::Greater, values[..last].iter().step_by(step), ctx)
}

/// whether no two neighbours of a written list stand in the order `wrong`. what
/// excel's halving search finds in any other list is not known here.
fn never<'e>(wrong: Ordering, keys: impl Iterator<Item = &'e Expr>, ctx: &EvalContext<'_>) -> bool {
    let keys: Vec<_> = keys.map(|key| evaluate(key, ctx)).collect();
    keys.windows(2)
        .all(|pair| cmp_values(&pair[0], &pair[1]) != wrong)
}

fn table_lookup(args: &[Expr], ctx: &EvalContext<'_>, vertical: bool) -> CellValue {
    if args.len() < 3 || args.len() > 4 {
        return err(ErrorValue::Value);
    }
    let takes = |cols: usize, list: &[Expr]| searched_in_order(args, ctx, vertical, cols, list);
    let lookup = |args: &[Expr], ctx: &EvalContext<'_>| table_lookup(args, ctx, vertical);
    if let Some(answer) = over_written_list(args, ctx, takes, lookup) {
        return answer;
    }
    let target = lookup_key(evaluate(&args[0], ctx));
    if let CellValue::Error { value } = target {
        return err(value);
    }
    let area = match crate::eval::required_area(&args[1], ctx) {
        Ok(a) => a,
        Err(error) => return err(error),
    };
    let index = match nth_int(args, ctx, 2) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    if index < 1 {
        return err(ErrorValue::Value);
    }
    let approximate = if args.len() == 4 {
        match nth_number(args, ctx, 3) {
            Ok(v) => v != 0.0,
            Err(e) => return err(e),
        }
    } else {
        true
    };
    // the search stops where the sheet's data does, but the index may still
    // reach past it into blanks
    let searched = crate::eval::bound_area(area, ctx);
    let (lines, depth) = if vertical {
        (searched.rows, area.cols)
    } else {
        (searched.cols, area.rows)
    };
    if index as usize > depth {
        return err(ErrorValue::Ref);
    }
    // excel's VLOOKUP refuses a longer text
    if vertical
        && matches!(&target, CellValue::Text { value }
            if value.len() > 255 && value.encode_utf16().count() > 255)
    {
        return err(ErrorValue::Value);
    }
    let key = |i: usize| {
        if vertical {
            area.get_ref(ctx, i, 0)
        } else {
            area.get_ref(ctx, 0, i)
        }
    };
    let mut found = None;
    if approximate {
        let (mut lo, mut hi) = (0usize, lines);
        while lo < hi {
            let mid = lo + (hi - lo) / 2;
            let mut pivot = None;
            for i in mid..hi {
                let key = match key(i) {
                    Ok(key) => key,
                    Err(error) => return err(error),
                };
                if comparable(key.as_ref(), &target) {
                    pivot = Some((i, cmp_values(key.as_ref(), &target)));
                    break;
                }
            }
            match pivot {
                Some((i, ordering)) if ordering != Ordering::Greater => {
                    found = Some(i);
                    lo = i + 1;
                }
                _ => hi = mid,
            }
        }
    } else if let Some(pattern) = lookup_pattern(&target) {
        found = match pattern_line(&area, lines, vertical, pattern, ctx) {
            Ok(line) => line,
            Err(error) => return err(error),
        };
    } else {
        for i in 0..lines {
            let key = match key(i) {
                Ok(key) => key,
                Err(error) => return err(error),
            };
            if exact_hit(key.as_ref(), &target, true) {
                found = Some(i);
                break;
            }
        }
    }
    match found {
        Some(i) => {
            let off = index as usize - 1;
            let value = if vertical {
                area.get(ctx, i, off)
            } else {
                area.get(ctx, off, i)
            };
            match value {
                Ok(value) => value,
                Err(error) => err(error),
            }
        }
        None => err(ErrorValue::NA),
    }
}

/// MATCH(value, lookup_area, [match_type]). match_type 1 (default) finds the
/// largest value <= target in an ascending list; 0 is exact; -1 finds the
/// smallest value >= target in a descending list.
pub(crate) fn match_(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    let target = lookup_key(evaluate(&args[0], ctx));
    if let CellValue::Error { value } = target {
        return err(value);
    }
    let match_type = if args.len() == 3 {
        match nth_int(args, ctx, 2) {
            Ok(n) => n,
            Err(e) => return err(e),
        }
    } else {
        1
    };
    let (values, reference, line) = match block_values(&args[1], ctx) {
        Ok(values) => values,
        Err(error) => return err(error),
    };
    let pos = match match_type {
        0 => match lookup_pattern(&target).filter(|_| line) {
            Some(pattern) => values.iter().position(|v| pattern_hit(v.as_ref(), pattern)),
            None => values
                .iter()
                .position(|v| exact_hit(v.as_ref(), &target, reference)),
        },
        1 => approximate_row(values.len(), &target, |i| values[i].clone()),
        _ => {
            let mut found = None;
            for (i, v) in values.iter().enumerate() {
                if !comparable(v.as_ref(), &target) {
                    continue;
                }
                if cmp_values(v.as_ref(), &target) != Ordering::Less {
                    found = Some(i);
                } else {
                    break;
                }
            }
            found
        }
    };
    match pos {
        Some(i) => num(i as f64 + 1.0),
        None => err(ErrorValue::NA),
    }
}

/// the cells a lookup argument offers, whether they come from a reference, and
/// whether they are one row or one column. a reference reads through to the
/// sheet, anything else is evaluated as a block, so `MATCH(k, a:a&b:b, 0)` works.
fn block_values<'p>(
    arg: &Expr,
    ctx: &EvalContext<'p>,
) -> Result<(Vec<Cow<'p, CellValue>>, bool, bool), ErrorValue> {
    if let Some(area) = as_area(arg, ctx) {
        let line = area.rows == 1 || area.cols == 1;
        return Ok((area.values_ref(ctx)?, true, line));
    }
    match crate::array::evaluate_array(arg, ctx) {
        crate::array::Value::Array(array) => {
            let line = array.is_line();
            let values = array.into_values().into_iter().map(Cow::Owned).collect();
            Ok((values, false, line))
        }
        crate::array::Value::Scalar(CellValue::Error { value }) => Err(value),
        crate::array::Value::Scalar(value) => Ok((vec![Cow::Owned(value)], false, true)),
        crate::array::Value::Lambda(_) => Err(ErrorValue::Value),
    }
}

/// XMATCH(value, array, [match_mode], [search_mode]). match modes: 0 exact,
/// -1 exact or next smaller, 1 exact or next larger, 2 wildcard. a negative
/// search mode scans from the end.
pub(crate) fn xmatch(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 4 {
        return err(ErrorValue::Value);
    }
    let takes = |cols: usize, list: &[Expr]| line_in_order(args, ctx, cols, list);
    if let Some(answer) = over_written_list(args, ctx, takes, xmatch) {
        return answer;
    }
    let target = evaluate(&args[0], ctx);
    if let CellValue::Error { value } = target {
        return err(value);
    }
    let area = match crate::eval::required_area(&args[1], ctx) {
        Ok(area) => area,
        Err(error) => return err(error),
    };
    let mode = match args.get(2) {
        Some(_) => match nth_int(args, ctx, 2) {
            Ok(m) => m,
            Err(e) => return err(e),
        },
        None => 0,
    };
    let search = match args.get(3) {
        Some(_) => match nth_int(args, ctx, 3) {
            Ok(m) => m,
            Err(e) => return err(e),
        },
        None => 1,
    };
    // an empty pattern, one in a sorted search and one over several rows and
    // columns are refused: what excel answers there is not documented
    let refused = || {
        !matches!(search, 1 | -1)
            || (area.rows != 1 && area.cols != 1)
            || crate::eval::to_text(&target).is_ok_and(|text| text.is_empty())
    };
    if !(-1..=2).contains(&mode) || !matches!(search, -2 | -1 | 1 | 2) || (mode == 2 && refused()) {
        return err(ErrorValue::Value);
    }
    let values = match area.values_ref(ctx) {
        Ok(values) => values,
        Err(error) => return err(error),
    };
    if mode == 2 {
        let value = |i: usize| Ok(Cow::Borrowed(values[i].as_ref()));
        return match lookup_position(values.len(), value, &target, 2.0, search as f64, true) {
            Ok((Some(i), _)) => num(i as f64 + 1.0),
            Ok((None, _)) => err(ErrorValue::NA),
            Err(error) => err(error),
        };
    }
    let order: Vec<usize> = if search < 0 {
        (0..values.len()).rev().collect()
    } else {
        (0..values.len()).collect()
    };
    let mut best: Option<usize> = None;
    for &i in &order {
        // a blank cell is never a hit, and never comparable for the nearest modes
        if blank(values[i].as_ref()) || (mode != 0 && !comparable(values[i].as_ref(), &target)) {
            continue;
        }
        let ordering = cmp_values(values[i].as_ref(), &target);
        if ordering == Ordering::Equal {
            return num(i as f64 + 1.0);
        }
        let candidate = match mode {
            -1 => ordering == Ordering::Less,
            1 => ordering == Ordering::Greater,
            _ => false,
        };
        if !candidate {
            continue;
        }
        best = match best {
            None => Some(i),
            Some(current) => {
                let better = match mode {
                    -1 => {
                        cmp_values(values[i].as_ref(), values[current].as_ref())
                            == Ordering::Greater
                    }
                    _ => cmp_values(values[i].as_ref(), values[current].as_ref()) == Ordering::Less,
                };
                Some(if better { i } else { current })
            }
        };
    }
    match best {
        Some(i) => num(i as f64 + 1.0),
        None => err(ErrorValue::NA),
    }
}

/// whether XMATCH takes a written list: one row or one column, which it reads
/// from one end, or halves when it rises, or falls for a search mode of -2.
fn line_in_order(args: &[Expr], ctx: &EvalContext<'_>, cols: usize, values: &[Expr]) -> bool {
    if cols != 1 && cols != values.len() {
        return false;
    }
    let wrong = match args.get(3).map(|_| nth_int(args, ctx, 3)) {
        Some(Ok(2)) => Ordering::Greater,
        Some(Ok(-2)) => Ordering::Less,
        _ => return true,
    };
    never(wrong, values.iter(), ctx)
}

/// INDEX(area, row_num, [col_num]). for a single-row or single-column area the
/// lone index selects along that axis, and the other one may be 0 or left out.
/// 1-based; out of range -> #REF!, negative -> #VALUE!.
pub(crate) fn index(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    let area = match crate::eval::required_area(&args[0], ctx) {
        Ok(a) => a,
        Err(error) => return picked_from_a_list(args, ctx).unwrap_or(err(error)),
    };
    let first = match nth_int_lifted(args, ctx, 1) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let second = if args.len() == 3 {
        match nth_int_lifted(args, ctx, 2) {
            Ok(n) => Some(n),
            Err(e) => return err(e),
        }
    } else {
        None
    };
    let (row, col) = match second {
        Some(c) => (first, c),
        None if area.rows == 1 => (1, first),
        None if area.cols == 1 => (first, 1),
        None => return err(ErrorValue::Ref),
    };
    let lone = |index: i64, lines: usize| if index == 0 && lines == 1 { 1 } else { index };
    let (row, col) = (lone(row, area.rows), lone(col, area.cols));
    if row < 0 || col < 0 {
        return err(ErrorValue::Value);
    }
    if row < 1 || col < 1 || row as usize > area.rows || col as usize > area.cols {
        return err(ErrorValue::Ref);
    }
    match area.get(ctx, row as usize - 1, col as usize - 1) {
        Ok(value) => value,
        Err(error) => err(error),
    }
}

/// the value `INDEX` picks from a list in braces, whose size the formula tells. only
/// with indexes that are a number, one cell or an operation on these, and give 1 or
/// more; `None` for any other.
fn picked_from_a_list(args: &[Expr], ctx: &EvalContext<'_>) -> Option<CellValue> {
    let Expr::ArrayLiteral { cols, values } = &args[0] else {
        return None;
    };
    if !args[1..].iter().all(crate::eval::single) {
        return None;
    }
    let index = |arg: &Expr| {
        let unsupported = ctx.unsupported_checkpoint();
        match evaluate(arg, ctx) {
            CellValue::Number { value } if value >= 1.0 => Some(value.trunc()),
            _ => {
                ctx.handle_unsupported_since(unsupported);
                None
            }
        }
    };
    let (rows, cols) = (values.len().checked_div(*cols)?, *cols);
    let first = index(&args[1])?;
    let (row, col) = match args.get(2) {
        Some(second) => (first, index(second)?),
        None if rows == 1 => (1.0, first),
        None if cols == 1 => (first, 1.0),
        None => return None,
    };
    if row > rows as f64 || col > cols as f64 {
        return Some(err(ErrorValue::Ref));
    }
    let picked = values.get((row as usize - 1) * cols + col as usize - 1)?;
    Some(evaluate(picked, ctx))
}

/// `INDEX` used where a reference is expected: a zero or omitted index keeps
/// the whole row or column as a reference instead of collapsing it to a value.
pub(crate) fn index_area(args: &[Expr], ctx: &EvalContext<'_>) -> Result<Area, ErrorValue> {
    if args.len() < 2 || args.len() > 3 {
        return Err(ErrorValue::Value);
    }
    let area = crate::eval::required_area(&args[0], ctx)?;
    index_within(area, args, ctx)
}

/// the part of `area`, `INDEX`'s resolved first argument, its indexes pick.
pub(crate) fn index_within(
    area: Area,
    args: &[Expr],
    ctx: &EvalContext<'_>,
) -> Result<Area, ErrorValue> {
    let first = axis_index(args, ctx, 1)?;
    let second = match args.len() {
        3 => Some(axis_index(args, ctx, 2)?),
        _ => None,
    };
    let (row, col) = match second {
        Some(col) => (first, col),
        None if area.rows == 1 && area.cols > 1 => (0, first),
        None => (first, 0),
    };
    if row > area.rows || col > area.cols {
        return Err(ErrorValue::Ref);
    }
    let (start_row, rows) = match row {
        0 => (area.start.row, area.rows),
        row => (
            area.start
                .row
                .checked_add(row as u32 - 1)
                .ok_or(ErrorValue::Ref)?,
            1,
        ),
    };
    let (start_col, cols) = match col {
        0 => (area.start.col, area.cols),
        col => (
            area.start
                .col
                .checked_add(col as u32 - 1)
                .ok_or(ErrorValue::Ref)?,
            1,
        ),
    };
    Ok(Area {
        sheet: area.sheet,
        start: CellRef::new(start_row, start_col),
        rows,
        cols,
    })
}

/// one `INDEX` index as a 0-based-or-whole-axis count: a gap reads as 0, and a
/// negative index is #VALUE!.
fn axis_index(args: &[Expr], ctx: &EvalContext<'_>, at: usize) -> Result<usize, ErrorValue> {
    if args.get(at).is_some_and(crate::functions::omitted) {
        return Ok(0);
    }
    let value = crate::functions::nth_int_lifted(args, ctx, at)?;
    usize::try_from(value).map_err(|_| ErrorValue::Value)
}

/// OFFSET(reference, rows, cols, [height], [width]): a negative size extends
/// back from the shifted corner; a zero size or a rectangle off the sheet is
/// #REF!, and a multi-cell result in scalar context is #VALUE!.
pub(crate) fn offset(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match offset_area(args, ctx) {
        Ok(area) if area.rows == 1 && area.cols == 1 => match area.get(ctx, 0, 0) {
            Ok(value) => value,
            Err(error) => err(error),
        },
        Ok(_) => err(ErrorValue::Value),
        Err(error) => err(error),
    }
}

/// OFFSET's reference result, for callers that take an area rather than a
/// value; `as_area` routes nested OFFSET calls back through here.
/// INDIRECT(text, [a1]): the reference `text` spells. only a reference-shaped
/// expression is accepted, so the text cannot smuggle in another call.
pub(crate) fn indirect_area(args: &[Expr], ctx: &EvalContext<'_>) -> Result<Area, ErrorValue> {
    if args.is_empty() || args.len() > 2 {
        return Err(ErrorValue::Value);
    }
    let a1 = match args.get(1) {
        Some(style) => crate::eval::to_bool(&evaluate(style, ctx))?,
        None => true,
    };
    let text = match evaluate(&args[0], ctx) {
        CellValue::Text { value } => value,
        CellValue::Error { value } => return Err(value),
        _ => return Err(ErrorValue::Ref),
    };
    if !a1 {
        let (sheet, reference) = match text.rsplit_once('!') {
            Some((prefix, reference)) => {
                let qualifier = parse_released_definition(&format!("{prefix}!A1"))
                    .map_err(|_| ErrorValue::Ref)?;
                let Expr::Ref {
                    sheet: Some(sheet), ..
                } = qualifier
                else {
                    return Err(ErrorValue::Ref);
                };
                (Some(sheet), reference)
            }
            None => (None, text.as_str()),
        };
        let range = r1c1_rect(reference, ctx.cell).ok_or(ErrorValue::Ref)?;
        return as_area(&Expr::Range { sheet, range }, ctx).ok_or(ErrorValue::Ref);
    }
    let expr = parse_released_definition(&text).map_err(|_| {
        if text.contains('[') {
            ctx.record_unsupported_function();
        }
        ErrorValue::Ref
    })?;
    if !matches!(
        expr,
        Expr::Ref { .. } | Expr::Range { .. } | Expr::ColumnRange { .. } | Expr::RowRange { .. }
    ) {
        if let Expr::Name {
            scope: Some(scope), ..
        } = &expr
            && scope.contains('[')
        {
            ctx.record_unsupported_function();
        }
        return Err(ErrorValue::Ref);
    }
    as_area(&expr, ctx).ok_or(ErrorValue::Ref)
}

/// INDIRECT used as a value: the top-left cell of the reference it spells.
pub(crate) fn indirect(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match indirect_area(args, ctx) {
        Ok(area) => match area.get(ctx, 0, 0) {
            Ok(value) => value,
            Err(e) => err(e),
        },
        Err(e) => err(e),
    }
}

pub(crate) fn offset_area(args: &[Expr], ctx: &EvalContext<'_>) -> Result<Area, ErrorValue> {
    if args.len() < 3 || args.len() > 5 {
        return Err(ErrorValue::Value);
    }
    let anchor = crate::eval::required_area(&args[0], ctx)?;
    let rows = nth_int_lifted(args, ctx, 1)?;
    let cols = nth_int_lifted(args, ctx, 2)?;
    let height = match args.get(3) {
        Some(arg) if !crate::functions::omitted(arg) => Some(nth_int_lifted(args, ctx, 3)?),
        _ => None,
    };
    let width = match args.get(4) {
        Some(arg) if !crate::functions::omitted(arg) => Some(nth_int_lifted(args, ctx, 4)?),
        _ => None,
    };
    let bounds = CellRange::new(
        anchor.start,
        CellRef::new(
            anchor.start.row + anchor.rows as u32 - 1,
            anchor.start.col + anchor.cols as u32 - 1,
        ),
    );
    let rect = offset_rect(bounds, rows, cols, height, width).ok_or(ErrorValue::Ref)?;
    Ok(Area {
        sheet: anchor.sheet,
        start: rect.start,
        rows: (rect.end.row - rect.start.row + 1) as usize,
        cols: (rect.end.col - rect.start.col + 1) as usize,
    })
}

/// LOOKUP(value, vector, [result]) and LOOKUP(value, array): approximate match
/// over data assumed sorted ascending, returning the last entry not past the
/// target. the array form searches the longer edge and returns the far one.
pub(crate) fn lookup_fn(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    let target = evaluate(&args[0], ctx);
    if let CellValue::Error { value } = target {
        return err(value);
    }
    let source = crate::array::evaluate_array(&args[1], ctx).into_array();
    let (keys, results) = match args.get(2) {
        Some(_) => (
            flatten_vector(&source),
            flatten_vector(&crate::array::evaluate_array(&args[2], ctx).into_array()),
        ),
        None if source.cols() > source.rows() => (
            (0..source.cols()).map(|col| source.at(0, col)).collect(),
            (0..source.cols())
                .map(|col| source.at(source.rows() - 1, col))
                .collect(),
        ),
        None => (
            (0..source.rows()).map(|row| source.at(row, 0)).collect(),
            (0..source.rows())
                .map(|row| source.at(row, source.cols() - 1))
                .collect(),
        ),
    };
    let keys: Vec<CellValue> = keys;
    let results: Vec<CellValue> = results;
    let mut best = None;
    for (index, key) in keys.iter().enumerate() {
        if comparable(key, &target) && cmp_values(key, &target) != std::cmp::Ordering::Greater {
            best = Some(index);
        }
    }
    match best.and_then(|index| results.get(index)) {
        Some(value) => value.clone(),
        None => err(ErrorValue::NA),
    }
}

fn flatten_vector(block: &crate::array::Array) -> Vec<CellValue> {
    (0..block.rows())
        .flat_map(|row| (0..block.cols()).map(move |col| (row, col)))
        .map(|(row, col)| block.at(row, col))
        .collect()
}

pub(crate) fn comparable(value: &CellValue, target: &CellValue) -> bool {
    matches!(
        (value, target),
        (
            CellValue::Number { .. },
            CellValue::Number { .. } | CellValue::Empty
        ) | (CellValue::Text { .. }, CellValue::Text { .. })
            | (CellValue::Bool { .. }, CellValue::Bool { .. })
    )
}

fn blank(value: &CellValue) -> bool {
    matches!(value, CellValue::Empty)
}

/// an exact lookup's hit. excel's exact lookups never land on a blank cell of
/// a reference, so a key of 0, "" or FALSE passes it by, while a "" text still
/// matches "". a computed array holds no blanks in excel (they read as 0), so
/// an `Empty` there keeps comparing as before.
pub(crate) fn exact_hit(value: &CellValue, target: &CellValue, reference: bool) -> bool {
    !(reference && blank(value)) && cmp_values(value, target) == Ordering::Equal
}

/// the key MATCH, VLOOKUP and HLOOKUP look for: a blank one is the number 0,
/// neither FALSE nor an empty text.
pub(crate) fn lookup_key(key: CellValue) -> CellValue {
    if blank(&key) { num(0.0) } else { key }
}

/// the pattern MATCH, VLOOKUP and HLOOKUP read in a text they look up exactly;
/// `None` is a plain value.
pub(crate) fn lookup_pattern(target: &CellValue) -> Option<&str> {
    match target {
        CellValue::Text { value } if has_wildcard(value) => Some(value),
        _ => None,
    }
}

/// whether a cell holds a text that fits `pattern`.
pub(crate) fn pattern_hit(value: &CellValue, pattern: &str) -> bool {
    matches!(value, CellValue::Text { value } if wildcard_match(pattern, value))
}

/// the first of `lines` rows or columns whose key fits `pattern`.
fn pattern_line(
    area: &Area,
    lines: usize,
    vertical: bool,
    pattern: &str,
    ctx: &EvalContext<'_>,
) -> Result<Option<usize>, ErrorValue> {
    for i in 0..lines {
        let (row, col) = if vertical { (i, 0) } else { (0, i) };
        if pattern_hit(area.get_ref(ctx, row, col)?.as_ref(), pattern) {
            return Ok(Some(i));
        }
    }
    Ok(None)
}

/// XLOOKUP(value, lookup_array, return_array, [if_not_found], [match_mode],
/// [search_mode]): a missing value returns `if_not_found` or #N/A. a lookup or return
/// array the formula computes is an array rather than a reference, so the
/// array form answers for it, reusing whichever argument did resolve. a
/// reference argument that fails to resolve is the answer, in argument order.
pub(crate) fn xlookup(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 6 {
        return err(ErrorValue::Value);
    }
    let target = evaluate(&args[0], ctx);
    if let CellValue::Error { value } = target {
        return err(value);
    }
    let resolve = |arg: &Expr| crate::eval::resolve_area(arg, ctx).transpose();
    let lookup = match resolve(&args[1]) {
        Ok(lookup) => lookup,
        Err(error) => return err(error),
    };
    let result = match lookup.map(|_| resolve(&args[2])) {
        Some(Ok(result)) => result,
        Some(Err(error)) => return err(error),
        None => None,
    };
    let (Some(lookup), Some(result)) = (lookup, result) else {
        // a result computed beside a lookup reference answers with its error
        // before the lookup is read
        let data = lookup.map(|_| crate::array::evaluate_array(&args[2], ctx));
        if let Some(error) = data.as_ref().and_then(crate::Value::as_error) {
            return err(error);
        }
        return crate::array::xlookup_beside(args, ctx, target, lookup, data).into_scalar();
    };
    // one row or one column, beside a result of the same shape
    if (lookup.rows, lookup.cols) != (result.rows, result.cols) || lookup.rows.min(lookup.cols) != 1
    {
        return err(ErrorValue::Value);
    }
    let mode_or = |index: usize, default: f64| {
        let given = args.get(index).map(|arg| evaluate(arg, ctx));
        match given.unwrap_or(CellValue::Empty) {
            CellValue::Empty => Ok(default),
            value => ctx.number(&value).map(f64::trunc),
        }
    };
    let modes = mode_or(4, 0.0).and_then(|mode| {
        let search = mode_or(5, 1.0)?;
        lookup_modes(mode, search).map(|()| (mode, search))
    });
    let (mut mode, mut search) = match modes {
        Ok(modes) => modes,
        Err(error) => return err(error),
    };
    // a blank key describes no text, and an exact lookup never hits a blank cell
    if mode == 2.0 && crate::eval::to_text(&target).is_ok_and(|text| text.is_empty()) {
        mode = 0.0;
    }
    // the binary searches expect sorted data and name no end to start from
    if search != -1.0 {
        search = 1.0;
    }
    // past the used area every cell is blank, and no lookup hits one
    let whole = lookup.rows >= xlsx_model::MAX_ROWS as usize;
    let mut lookup = crate::eval::bound_area(lookup, ctx);
    if search < 0.0 {
        // the blanks below the data are left out. where they end takes a walk
        // over the sheet's links and merges, so only a hundred of them ask
        let floor = lookup.rows.saturating_sub(100).max(1);
        while lookup.rows > floor && blank(&lookup.get_unmetered_ref(ctx, lookup.rows - 1, 0)) {
            lookup.rows -= 1;
        }
        if lookup.rows == floor && floor > 1 && !whole {
            let used = ctx.provider.used_rows(lookup.sheet) as usize;
            if used > 0 {
                let height = used.saturating_sub(lookup.start.row as usize).max(1);
                lookup.rows = floor.min(height);
            }
        }
    }
    let Ok(count) = usize::try_from(lookup.cell_count().unwrap_or(0)) else {
        return err(ErrorValue::Num);
    };
    let key = |index: usize| lookup.get_ref(ctx, index / lookup.cols, index % lookup.cols);
    match lookup_position(count, key, &target, mode, search, true) {
        Ok((Some(index), _)) => match result.get(ctx, index / lookup.cols, index % lookup.cols) {
            Ok(value) => value,
            Err(error) => err(error),
        },
        Ok((None, _)) => match args.get(3).filter(|arg| !super::omitted(arg)) {
            Some(arg) => evaluate(arg, ctx),
            None => err(ErrorValue::NA),
        },
        Err(error) => err(error),
    }
}

/// CHOOSE(index, value1, value2, ...): the index-th value (1-based); only the
/// chosen argument is evaluated.
pub(crate) fn choose(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 {
        return err(ErrorValue::Value);
    }
    let idx = match nth_int(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let choices = &args[1..];
    if idx < 1 || idx as usize > choices.len() {
        return err(ErrorValue::Value);
    }
    evaluate(&choices[idx as usize - 1], ctx)
}

/// ROW([reference]): the 1-based row of the reference's top-left cell, or of
/// the calling cell when no reference is given.
pub(crate) fn row(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    reference_scalar(
        args,
        ctx,
        |area| area.start.row as f64 + 1.0,
        |cell| cell.row as f64 + 1.0,
    )
}

/// COLUMN([reference]): the 1-based column of the reference's top-left cell, or
/// of the calling cell when no reference is given.
pub(crate) fn column(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    reference_scalar(
        args,
        ctx,
        |area| area.start.col as f64 + 1.0,
        |cell| cell.col as f64 + 1.0,
    )
}

/// ROWS(area): the number of rows in a reference.
pub(crate) fn rows(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    reference_dim(args, ctx, |area| area.rows)
}

/// COLUMNS(area): the number of columns in a reference.
pub(crate) fn columns(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    reference_dim(args, ctx, |area| area.cols)
}

/// AREAS(reference): how many areas a reference designates, one per member of
/// a union.
pub(crate) fn areas(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let count = match crate::eval::union_areas(&args[0], ctx) {
        Some(areas) => areas.map(|areas| areas.len()),
        None => crate::eval::required_area(&args[0], ctx).map(|_| 1),
    };
    match count {
        Ok(count) => num(count as f64),
        Err(error) => err(error),
    }
}

/// last index whose value is <= target scanning in order (excel's ascending
/// approximate match); target below the first value -> None.
fn approximate_row<'v>(
    len: usize,
    target: &CellValue,
    key: impl Fn(usize) -> Cow<'v, CellValue>,
) -> Option<usize> {
    let mut found = None;
    for i in 0..len {
        let value = key(i);
        if !comparable(value.as_ref(), target) {
            continue;
        }
        if cmp_values(value.as_ref(), target) != Ordering::Greater {
            found = Some(i);
        } else {
            break;
        }
    }
    found
}

fn reference_scalar(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    pick: fn(&Area) -> f64,
    here: fn(CellRef) -> f64,
) -> CellValue {
    match args {
        [] => match ctx.cell {
            Some(cell) => num(here(cell)),
            None => err(ErrorValue::Value),
        },
        [arg] => match as_area(arg, ctx) {
            Some(area) => num(pick(&area)),
            None => err(ErrorValue::Value),
        },
        _ => err(ErrorValue::Value),
    }
}

fn reference_dim(args: &[Expr], ctx: &EvalContext<'_>, pick: fn(&Area) -> usize) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    match as_area(&args[0], ctx) {
        Some(area) => num(pick(&area) as f64),
        None => match evaluate(&args[0], ctx) {
            value @ CellValue::Error { .. } => value,
            _ => err(ErrorValue::Value),
        },
    }
}

/// TRANSPOSE(array): a 1x1 input transposes to itself and a blank to 0; a
/// wider one is the array form, which the engine does not implement.
pub(crate) fn transpose(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let value = match as_area(&args[0], ctx) {
        Some(area) if area.rows == 1 && area.cols == 1 => match area.get(ctx, 0, 0) {
            Ok(value) => value,
            Err(error) => return err(error),
        },
        Some(_) => {
            ctx.record_unsupported_function();
            return err(ErrorValue::Value);
        }
        None => evaluate(&args[0], ctx),
    };
    match value {
        CellValue::Empty => num(0.0),
        value => value,
    }
}

/// ADDRESS(row, column, [abs], [a1], [sheet]): a reference written as text.
/// `abs` 1..=4 runs `$A$1`, `A$1`, `$A1`, `A1`; `a1` false switches to R1C1.
pub(crate) fn address(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 5 {
        return err(ErrorValue::Value);
    }
    let (row, col) = match (nth_int(args, ctx, 0), nth_int(args, ctx, 1)) {
        (Ok(r), Ok(c)) => (r, c),
        (Err(e), _) | (_, Err(e)) => return err(e),
    };
    let kind = match args.get(2) {
        Some(arg) if !super::omitted(arg) => match nth_int(args, ctx, 2) {
            Ok(k) => k,
            Err(e) => return err(e),
        },
        _ => 1,
    };
    if !(1..=4).contains(&kind) {
        return err(ErrorValue::Value);
    }
    let a1_style = match args.get(3) {
        Some(arg) if !super::omitted(arg) => match crate::eval::to_bool(&evaluate(&args[3], ctx)) {
            Ok(b) => b,
            Err(e) => return err(e),
        },
        _ => true,
    };
    let sheet = match args.get(4) {
        Some(arg) if !super::omitted(arg) => match crate::eval::to_text(&evaluate(&args[4], ctx)) {
            Ok(s) => Some(s),
            Err(e) => return err(e),
        },
        _ => None,
    };
    let absolute_row = kind == 1 || kind == 2;
    let absolute_col = kind == 1 || kind == 3;
    let body = if a1_style {
        if row < 1
            || col < 1
            || row > i64::from(xlsx_model::MAX_ROWS)
            || col > i64::from(xlsx_model::MAX_COLS)
        {
            return err(ErrorValue::Value);
        }
        format!(
            "{}{}{}{}",
            if absolute_col { "$" } else { "" },
            xlsx_model::addr::col_to_letters(col as u32 - 1),
            if absolute_row { "$" } else { "" },
            row
        )
    } else {
        format!(
            "{}{}",
            r1c1_part('R', row, absolute_row),
            r1c1_part('C', col, absolute_col)
        )
    };
    match sheet {
        Some(name) => crate::eval::text(ctx, format!("{}!{}", quoted_sheet(&name), body)),
        None => crate::eval::text(ctx, body),
    }
}

fn r1c1_part(letter: char, index: i64, absolute: bool) -> String {
    if absolute {
        format!("{letter}{index}")
    } else if index == 0 {
        letter.to_string()
    } else {
        format!("{letter}[{index}]")
    }
}

/// a sheet name as it appears in a reference: quoted when anything but
/// letters, digits and underscores appears, or when it starts with a digit.
pub(crate) fn quoted_sheet(name: &str) -> String {
    let plain = !name.is_empty()
        && !name.starts_with(|ch: char| ch.is_ascii_digit())
        && name
            .chars()
            .all(|ch| ch.is_alphanumeric() || ch == '_' || ch == '.');
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

/// HYPERLINK(location, [friendly]): the cell shows the friendly name when one
/// is given, otherwise the location itself. a location that is an error still
/// wins, so a broken jump target shows the error rather than the caption.
pub(crate) fn hyperlink(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return err(ErrorValue::Value);
    }
    let location = evaluate(&args[0], ctx);
    if let CellValue::Error { value } = location {
        return err(value);
    }
    let shown = match args.get(1).filter(|arg| !super::omitted(arg)) {
        Some(arg) => evaluate(arg, ctx),
        None => location,
    };
    match shown {
        CellValue::Error { value } => err(value),
        CellValue::Empty => crate::eval::text(ctx, ""),
        value => value,
    }
}

/// `formula` without the prefixes a file writes before the names of newer
/// functions and before what `LET` and `LAMBDA` bind. texts, quoted sheet names
/// and what stands in brackets keep theirs.
fn without_storage_prefixes(formula: &str) -> String {
    let mut shown = String::with_capacity(formula.len());
    let (mut quote, mut brackets, mut inside_name) = (None, 0usize, false);
    let mut rest = formula;
    while let Some(ch) = rest.chars().next() {
        if quote.is_none() && brackets == 0 && !inside_name {
            let bare = strip_ascii_prefix(rest, "_xlpm.")
                .unwrap_or_else(|| crate::array::strip_eta_prefixes(rest));
            let named = bare.starts_with(|ch: char| ch.is_alphabetic() || matches!(ch, '_' | '\\'));
            if bare.len() < rest.len() && named {
                rest = bare;
                inside_name = true;
                continue;
            }
        }
        shown.push(ch);
        rest = &rest[ch.len_utf8()..];
        inside_name = ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\');
        match (quote, ch) {
            (Some(open), _) if open == ch => quote = None,
            (Some(_), _) => {}
            // a `'` in brackets takes the next character as it is
            (None, '\'') if brackets > 0 => {
                let escaped = rest.chars().next();
                shown.extend(escaped);
                rest = &rest[escaped.map_or(0, char::len_utf8)..];
            }
            (None, '"') if brackets > 0 => {}
            (None, '"' | '\'') => quote = Some(ch),
            (None, '[') => brackets += 1,
            (None, ']') => brackets = brackets.saturating_sub(1),
            _ => {}
        }
    }
    shown
}

/// FORMULATEXT(reference): the formula the top-left cell of `reference` holds,
/// as excel shows it — braced when the cell is an array formula. A cell with
/// no formula is `#N/A`.
pub(crate) fn formulatext(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let Some(area) = as_area(&args[0], ctx) else {
        return err(ErrorValue::NA);
    };
    let at = area.start;
    let Some(formula) = ctx.provider.formula(area.sheet, at).map(formula_source) else {
        return err(ErrorValue::NA);
    };
    let formula = without_storage_prefixes(formula);
    let text = match ctx.provider.spill_range(area.sheet, at) {
        Some(_) => format!("{{={formula}}}"),
        None => format!("={formula}"),
    };
    CellValue::Text { value: text }
}
