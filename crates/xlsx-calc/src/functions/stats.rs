//! statistical functions. numeric aggregations ignore text/bool/blank inside
//! references, coerce literal arguments, propagate errors.

use hashbrown::HashMap;
use std::ops::RangeInclusive;
use std::rc::Rc;

use xlsx_model::{AutoFilter, CellRef, CellValue, ErrorValue, SheetId};

use crate::eval::{Area, EvalContext, as_area, bound_area, err, evaluate, num, union_areas};
use crate::fmath;
use crate::parser::Expr;

use super::criteria::{self, Criterion};
use super::statistics_extra;
use super::{
    collect_numbers, collect_numbers_anytype, collect_numbers_deep, finite, nth_int, nth_number,
};

pub(crate) fn average(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers(args, ctx) {
        Ok(nums) => mean_of(&nums),
        Err(e) => err(e),
    }
}

pub(crate) fn min(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers(args, ctx) {
        Ok(nums) => min_of(&nums),
        Err(e) => err(e),
    }
}

pub(crate) fn max(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers(args, ctx) {
        Ok(nums) => max_of(&nums),
        Err(e) => err(e),
    }
}

/// paired numeric samples from two areas, dropping positions where either side
/// is not a number. excel requires matching counts (`#N/A`); two equal ranges
/// with no numeric pair leave nothing to divide by (`#DIV/0!`).
pub(crate) fn pairs(
    args: &[Expr],
    ctx: &EvalContext<'_>,
) -> Result<(Vec<f64>, Vec<f64>), ErrorValue> {
    if args.len() != 2 {
        return Err(ErrorValue::Value);
    }
    let mut areas = [as_area(&args[0], ctx), as_area(&args[1], ctx)];
    if let [Some(y), Some(x)] = &areas
        && y.cell_count() != x.cell_count()
    {
        return Err(ErrorValue::NA);
    }
    // two references are cut to one extent, so a whole column on each of two
    // sheets still pairs row for row
    criteria::cut_references(&mut areas, ctx);
    let ys = positioned(&args[0], areas[0], ctx)?;
    let xs = positioned(&args[1], areas[1], ctx)?;
    if xs.len() != ys.len() {
        return Err(ErrorValue::NA);
    }
    // a coordinate counts only where both sides are numeric, so dropping one
    // side's blank cannot slide every later pair onto the wrong partner
    let (ys, xs): (Vec<f64>, Vec<f64>) = ys
        .into_iter()
        .zip(xs)
        .filter_map(|(y, x)| Some((y?, x?)))
        .unzip();
    if xs.is_empty() {
        return Err(ErrorValue::Div0);
    }
    Ok((ys, xs))
}

/// every cell of an argument in order, `None` where it is not a number, so two
/// ranges stay aligned by position.
fn positioned(
    arg: &Expr,
    area: Option<Area>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Option<f64>>, ErrorValue> {
    match area {
        Some(area) => area
            .cells_ref(ctx)?
            .into_iter()
            .map(|value| match value.as_ref() {
                CellValue::Number { value } => Ok(Some(*value)),
                CellValue::Error { value } => Err(*value),
                _ => Ok(None),
            })
            .collect(),
        None => match crate::array::evaluate_array(arg, ctx) {
            crate::array::Value::Array(array) => (0..array.rows())
                .flat_map(|row| (0..array.cols()).map(move |col| (row, col)))
                .map(|(row, col)| match array.at(row, col) {
                    CellValue::Number { value } => Ok(Some(value)),
                    CellValue::Error { value } => Err(value),
                    _ => Ok(None),
                })
                .collect(),
            value => match value.into_scalar() {
                CellValue::Error { value } => Err(value),
                CellValue::Number { value } => Ok(vec![Some(value)]),
                _ => Ok(vec![None]),
            },
        },
    }
}

/// sums a linear fit needs: n, mean x, mean y, Sxx, Syy, Sxy.
pub(crate) fn moments(ys: &[f64], xs: &[f64]) -> (f64, f64, f64, f64, f64, f64) {
    let n = xs.len() as f64;
    let mx = xs.iter().sum::<f64>() / n;
    let my = ys.iter().sum::<f64>() / n;
    let (mut sxx, mut syy, mut sxy) = (0.0, 0.0, 0.0);
    for (x, y) in xs.iter().zip(ys) {
        sxx += (x - mx) * (x - mx);
        syy += (y - my) * (y - my);
        sxy += (x - mx) * (y - my);
    }
    (n, mx, my, sxx, syy, sxy)
}

/// CORREL(y, x): Pearson's r. zero variance on either side is `#DIV/0!`.
pub(crate) fn correl(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let (ys, xs) = match pairs(args, ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (_, _, _, sxx, syy, sxy) = moments(&ys, &xs);
    if sxx == 0.0 || syy == 0.0 {
        return err(ErrorValue::Div0);
    }
    finite(sxy / (sxx * syy).sqrt())
}

/// RSQ(y, x): the square of Pearson's r, on CORREL's pairing and errors.
pub(crate) fn rsq(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let (ys, xs) = match pairs(args, ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (_, _, _, sxx, syy, sxy) = moments(&ys, &xs);
    if sxx == 0.0 || syy == 0.0 {
        return err(ErrorValue::Div0);
    }
    let r = sxy / (sxx * syy).sqrt();
    finite(r * r)
}

/// SLOPE(y, x) of the least-squares line.
pub(crate) fn slope(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let (ys, xs) = match pairs(args, ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (_, _, _, sxx, _, sxy) = moments(&ys, &xs);
    if sxx == 0.0 {
        return err(ErrorValue::Div0);
    }
    finite(sxy / sxx)
}

/// INTERCEPT(y, x) of the least-squares line.
pub(crate) fn intercept(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let (ys, xs) = match pairs(args, ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (_, mx, my, sxx, _, sxy) = moments(&ys, &xs);
    if sxx == 0.0 {
        return err(ErrorValue::Div0);
    }
    finite(my - (sxy / sxx) * mx)
}

/// FORECAST / FORECAST.LINEAR(x, known_y, known_x): the least-squares line
/// through the pairs, read at `x`.
pub(crate) fn forecast(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let x = match nth_number(args, ctx, 0) {
        Ok(x) => x,
        Err(e) => return err(e),
    };
    let (ys, xs) = match pairs(&args[1..], ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (_, mx, my, sxx, _, sxy) = moments(&ys, &xs);
    if sxx == 0.0 {
        return err(ErrorValue::Div0);
    }
    finite(my + (sxy / sxx) * (x - mx))
}

/// COVARIANCE.P / COVARIANCE.S over paired samples.
pub(crate) fn covariance_p(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    covariance(args, ctx, 0.0)
}

pub(crate) fn covariance_s(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    covariance(args, ctx, 1.0)
}

fn covariance(args: &[Expr], ctx: &EvalContext<'_>, lost: f64) -> CellValue {
    let (ys, xs) = match pairs(args, ctx) {
        Ok(v) => v,
        Err(e) => return err(e),
    };
    let (n, _, _, _, _, sxy) = moments(&ys, &xs);
    if n - lost <= 0.0 {
        return err(ErrorValue::Div0);
    }
    finite(sxy / (n - lost))
}

/// PERCENTILE.INC(array, k): linear interpolation between order statistics,
/// which is what QUARTILE.INC divides into quarters.
fn percentile_inc(sorted: &[f64], k: f64) -> Result<f64, ErrorValue> {
    if sorted.is_empty() || !(0.0..=1.0).contains(&k) {
        return Err(ErrorValue::Num);
    }
    let position = k * (sorted.len() - 1) as f64;
    let lower = position.floor() as usize;
    let upper = position.ceil() as usize;
    Ok(sorted[lower] + (position - lower as f64) * (sorted[upper] - sorted[lower]))
}

pub(crate) fn percentile(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let mut nums = match collect_numbers(&args[..1], ctx) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    nums.sort_by(f64::total_cmp);
    match nth_number(args, ctx, 1).and_then(|k| percentile_inc(&nums, k)) {
        Ok(v) => finite(v),
        Err(e) => err(e),
    }
}

pub(crate) fn quartile(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let mut nums = match collect_numbers(&args[..1], ctx) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    nums.sort_by(f64::total_cmp);
    let quart = match nth_number(args, ctx, 1) {
        Ok(q) => q.trunc(),
        Err(e) => return err(e),
    };
    if !(0.0..=4.0).contains(&quart) {
        return err(ErrorValue::Num);
    }
    match percentile_inc(&nums, quart / 4.0) {
        Ok(v) => finite(v),
        Err(e) => err(e),
    }
}

/// whether a parsed formula contains a `SUBTOTAL` or `AGGREGATE` call
/// anywhere in its tree: at the top level, under an operator, or in a branch
/// excel may not even take (`=SUBTOTAL(9,A1:A2)*2`, `=IF(x,SUBTOTAL(..),0)`).
/// excel ignores such a cell inside an outer SUBTOTAL/AGGREGATE reference on
/// that basis alone, so the whole tree is walked, not just its root.
fn contains_nested_aggregate(expr: &Expr) -> bool {
    match expr {
        Expr::FuncCall { func, name, args } => {
            matches!(func, Some(super::Func::Subtotal | super::Func::Aggregate))
                || super::bare_name(name).eq_ignore_ascii_case("SUBTOTAL")
                || super::bare_name(name).eq_ignore_ascii_case("AGGREGATE")
                || args.iter().any(contains_nested_aggregate)
        }
        Expr::Unary { expr, .. } | Expr::Percent(expr) => contains_nested_aggregate(expr),
        Expr::Binary { lhs, rhs, .. } => {
            contains_nested_aggregate(lhs) || contains_nested_aggregate(rhs)
        }
        Expr::RangeJoin { start, end } => {
            contains_nested_aggregate(start) || contains_nested_aggregate(end)
        }
        Expr::ArrayLiteral { values, .. } => values.iter().any(contains_nested_aggregate),
        _ => false,
    }
}

/// per-aggregate scan for nested SUBTOTAL/AGGREGATE cells. the provider only
/// lends the stored formula text; a cell with no formula is never parsed.
/// parsed results are memoised by formula text in this scan (and, on a
/// recalc, in the context's shared `parse_cache` keyed by the same text), so
/// one unique formula is parsed and walked at most once per aggregate no
/// matter how many cells hold it or how often the range is re-read. the scan
/// is therefore O(cells) provider lookups plus O(unique formula texts) of
/// parsing, and charges no budget of its own: the value reads below go
/// through the same bounded `cells_ref` the unfiltered aggregates used.
struct LeftOut {
    nested: bool,
    hidden: HiddenRows,
    cache: HashMap<SheetId, HashMap<String, bool>>,
}

/// the rows a total leaves out because nobody sees them.
#[derive(Clone, Copy)]
enum HiddenRows {
    /// hidden rows count.
    Counted,
    /// left out where the sheet's own filter, with a value chosen, hides them.
    /// the model does not hold a table's filter, so rows it hides count.
    Filtered,
    /// left out however they were hidden.
    LeftOut,
}

impl HiddenRows {
    /// the rows of `area` to leave out, or `None` when there is none.
    fn of(self, area: &Area, ctx: &EvalContext<'_>) -> Option<HiddenSpans> {
        let mut rows = area.start.row..=u32::MAX;
        match self {
            Self::Counted => return None,
            Self::Filtered => {
                let sheet = ctx.provider.workbook()?.sheet(area.sheet)?;
                let filter = sheet.auto_filter.as_ref().filter(|it| chooses(it))?;
                let body = filter.range.start.row + 1..=filter.range.end.row;
                rows = area.start.row.max(*body.start())..=*body.end();
            }
            Self::LeftOut => {}
        }
        let end = area.start.row + (area.rows as u32).checked_sub(1)?;
        let spans = ctx.hidden_rows(area.sheet, area.start.row..=end);
        let next = spans.partition_point(|&(_, last)| last < *rows.start());
        let met = spans.get(next).is_some_and(|&(first, _)| first <= end);
        met.then_some(HiddenSpans { spans, next, rows })
    }
}

/// hidden rows met in order: a total reads an area row by row.
struct HiddenSpans {
    spans: Rc<Vec<(u32, u32)>>,
    next: usize,
    rows: RangeInclusive<u32>,
}

impl HiddenSpans {
    fn holds(&mut self, area: &Area, index: usize) -> bool {
        let row = cell_at(area, index).row;
        while matches!(self.spans.get(self.next), Some(&(_, last)) if last < row) {
            self.next += 1;
        }
        let span = self.spans.get(self.next);
        self.rows.contains(&row) && span.is_some_and(|&(first, _)| first <= row)
    }
}

/// whether a value is chosen; a column can also be listed to hide its button.
fn chooses(filter: &AutoFilter) -> bool {
    const CRITERIA: [&str; 6] = [
        "filters",
        "customFilters",
        "dynamicFilter",
        "top10",
        "colorFilter",
        "iconFilter",
    ];
    let xml = filter.raw_xml.as_deref().unwrap_or_default();
    xml.split('<').any(|tag| {
        let end = tag.find(|c: char| !c.is_ascii_alphanumeric() && c != ':');
        let name = &tag[..end.unwrap_or(tag.len())];
        CRITERIA.contains(&name.rsplit(':').next().unwrap_or(name))
    })
}

impl LeftOut {
    fn new(nested: bool, hidden: HiddenRows) -> Self {
        Self {
            nested,
            hidden,
            cache: HashMap::new(),
        }
    }

    fn is_nested(&mut self, sheet: SheetId, at: CellRef, ctx: &EvalContext<'_>) -> bool {
        let Some(src) = ctx.provider.formula(sheet, at) else {
            return false;
        };
        let cache = self.cache.entry(sheet).or_default();
        if let Some(hit) = cache.get(src) {
            return *hit;
        }
        let body = src.strip_prefix('=').unwrap_or(src);
        let hit = ctx
            .parse_formula(sheet, body)
            .is_some_and(|expr| contains_nested_aggregate(&expr));
        cache.insert(src.to_owned(), hit);
        hit
    }
}

/// the areas an argument designates (a union flattens to several), or `None`
/// when it is a literal or computed value with no cells to skip. every
/// reference shape `as_area`/`union_areas` resolve (single cells, ranges,
/// unions, cross-sheet refs, OFFSET/INDIRECT/INDEX results, table refs, and
/// defined names that resolve to a reference) arrives here as an `Area`
/// carrying its sheet, so all of them are filtered alike. (a multi-sheet 3D
/// ref has no single `Area` in this engine today and is untouched.)
fn reference_areas(arg: &Expr, ctx: &EvalContext<'_>) -> Option<Result<Vec<Area>, ErrorValue>> {
    match union_areas(arg, ctx) {
        Some(areas) => Some(areas),
        None => as_area(arg, ctx).map(|area| Ok(vec![area])),
    }
}

/// an area cut to its used extent plus its values in row-major order: the
/// same bounded read (and the same one budget charge) `values_ref` made.
fn bounded_values<'p>(
    area: &Area,
    ctx: &EvalContext<'p>,
) -> Result<(Area, Vec<std::borrow::Cow<'p, CellValue>>), ErrorValue> {
    let bounded = bound_area(*area, ctx);
    let values = bounded.cells_ref(ctx)?;
    Ok((bounded, values))
}

fn cell_at(area: &Area, index: usize) -> CellRef {
    let cols = area.cols.max(1);
    CellRef::new(
        area.start.row + (index / cols) as u32,
        area.start.col + (index % cols) as u32,
    )
}

/// `collect_numbers` with nested cells dropped from reference arguments, as
/// if empty: only numbers survive a reference, errors propagate (unless the
/// cell is a skipped nested aggregate, whose value is never read as a
/// number), and literal/computed arguments coerce exactly as before. a
/// computed array has no cells, so nothing in it is skipped.
fn collect_numbers_skipping(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    left_out: &mut LeftOut,
) -> Result<Vec<f64>, ErrorValue> {
    let mut nums = Vec::new();
    for arg in args {
        match reference_areas(arg, ctx) {
            Some(Ok(areas)) => {
                for area in &areas {
                    let (bounded, values) = bounded_values(area, ctx)?;
                    let mut hidden = left_out.hidden.of(&bounded, ctx);
                    for (index, value) in values.iter().enumerate() {
                        let unseen = hidden
                            .as_mut()
                            .is_some_and(|rows| rows.holds(&bounded, index));
                        if unseen
                            || left_out.nested
                                && left_out.is_nested(bounded.sheet, cell_at(&bounded, index), ctx)
                        {
                            continue;
                        }
                        super::push_reference_number(&mut nums, value)?;
                    }
                }
            }
            Some(Err(error)) => return Err(error),
            None => match crate::array::evaluate_array(arg, ctx) {
                crate::array::Value::Array(array) => {
                    for row in 0..array.rows() {
                        for col in 0..array.cols() {
                            super::push_reference_number(&mut nums, &array.at(row, col))?;
                        }
                    }
                }
                value => match value.into_scalar() {
                    CellValue::Number { value } => nums.push(value),
                    CellValue::Bool { value } => nums.push(if value { 1.0 } else { 0.0 }),
                    CellValue::Empty => {}
                    CellValue::Text { value } => match ctx.parse_number(&value) {
                        Some(n) => nums.push(n),
                        None => return Err(ErrorValue::Value),
                    },
                    CellValue::Error { value } => return Err(value),
                },
            },
        }
    }
    Ok(nums)
}

/// COUNT (`counta == false`) and COUNTA (`counta == true`) with nested cells
/// dropped from reference arguments: a skipped nested cell counts for
/// neither, exactly as if it were empty. non-reference arguments keep the
/// scalar rules of `count`/`counta`.
fn count_skipping(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    counta: bool,
    left_out: &mut LeftOut,
) -> Result<i64, ErrorValue> {
    let mut count = 0i64;
    for arg in args {
        match reference_areas(arg, ctx) {
            Some(Ok(areas)) => {
                for area in &areas {
                    let (bounded, values) = bounded_values(area, ctx)?;
                    let mut hidden = left_out.hidden.of(&bounded, ctx);
                    for (index, value) in values.iter().enumerate() {
                        let unseen = hidden
                            .as_mut()
                            .is_some_and(|rows| rows.holds(&bounded, index));
                        if unseen
                            || left_out.nested
                                && left_out.is_nested(bounded.sheet, cell_at(&bounded, index), ctx)
                        {
                            continue;
                        }
                        let counted = if counta {
                            !matches!(value.as_ref(), CellValue::Empty)
                        } else {
                            matches!(value.as_ref(), CellValue::Number { .. })
                        };
                        count += i64::from(counted);
                    }
                }
            }
            Some(Err(error)) => return Err(error),
            None if counta => {
                if !matches!(evaluate(arg, ctx), CellValue::Empty) {
                    count += 1;
                }
            }
            None => match crate::array::evaluate_array(arg, ctx) {
                crate::array::Value::Array(array) => {
                    count += array
                        .cells()
                        .iter()
                        .filter(|v| matches!(v, CellValue::Number { .. }))
                        .count() as i64;
                }
                value => match value.into_scalar() {
                    CellValue::Number { .. } | CellValue::Bool { .. } => count += 1,
                    CellValue::Text { value } if ctx.parse_number(&value).is_some() => {
                        count += 1;
                    }
                    _ => {}
                },
            },
        }
    }
    Ok(count)
}

/// average over a collected list; no values -> `#DIV/0!`.
fn mean_of(nums: &[f64]) -> CellValue {
    if nums.is_empty() {
        err(ErrorValue::Div0)
    } else {
        num(nums.iter().sum::<f64>() / nums.len() as f64)
    }
}

/// max over a collected list; no values -> 0.
fn max_of(nums: &[f64]) -> CellValue {
    if nums.is_empty() {
        num(0.0)
    } else {
        num(nums.iter().copied().fold(f64::NEG_INFINITY, f64::max))
    }
}

/// min over a collected list; no values -> 0.
fn min_of(nums: &[f64]) -> CellValue {
    if nums.is_empty() {
        num(0.0)
    } else {
        num(nums.iter().copied().fold(f64::INFINITY, f64::min))
    }
}

/// sum over a collected list; shared with `math::sum`.
pub(crate) fn sum_of(nums: &[f64]) -> CellValue {
    num(nums.iter().sum())
}

/// product over a collected list; no values -> 0. shared with `math::product`.
pub(crate) fn product_of(nums: &[f64]) -> CellValue {
    if nums.is_empty() {
        num(0.0)
    } else {
        num(nums.iter().product())
    }
}

/// median over a collected list; no values -> `#NUM!`.
fn median_of(nums: &[f64]) -> CellValue {
    if nums.is_empty() {
        return err(ErrorValue::Num);
    }
    let mut sorted = nums.to_vec();
    sorted.sort_by(f64::total_cmp);
    let n = sorted.len();
    if n % 2 == 1 {
        num(sorted[n / 2])
    } else {
        num((sorted[n / 2 - 1] + sorted[n / 2]) / 2.0)
    }
}

/// the variance core: sample (n-1) or population (n), too few -> `#DIV/0!`.
fn variance_of(nums: &[f64], sample: bool) -> Result<f64, ErrorValue> {
    let n = nums.len();
    let denom_ok = if sample { n >= 2 } else { n >= 1 };
    if !denom_ok {
        return Err(ErrorValue::Div0);
    }
    let mean = nums.iter().sum::<f64>() / n as f64;
    let ss: f64 = nums.iter().map(|x| (x - mean).powi(2)).sum();
    let denom = if sample { n as f64 - 1.0 } else { n as f64 };
    Ok(ss / denom)
}

/// the numeric aggregates (codes 1, 4-13) over an already-collected list,
/// with the same empty-input answers the delegated functions gave.
pub(crate) fn numbers_value(code: i64, nums: &[f64]) -> CellValue {
    match code {
        1 => mean_of(nums),
        4 => max_of(nums),
        5 => min_of(nums),
        6 => product_of(nums),
        7 => variance_of(nums, true).map(f64::sqrt).into_cell(),
        8 => variance_of(nums, false).map(f64::sqrt).into_cell(),
        9 => sum_of(nums),
        10 => variance_of(nums, true).into_cell(),
        11 => variance_of(nums, false).into_cell(),
        12 => median_of(nums),
        13 => mode_of_numbers(nums),
        _ => err(ErrorValue::Value),
    }
}

/// MODE.SNGL over a collected list: the most frequent value, earliest first
/// appearance winning ties, `#N/A` when nothing repeats.
fn mode_of_numbers(nums: &[f64]) -> CellValue {
    let mut counts: HashMap<u64, (f64, usize, usize)> = HashMap::new();
    for (i, &x) in nums.iter().enumerate() {
        if !x.is_finite() {
            return err(ErrorValue::Num);
        }
        let key = if x == 0.0 { 0 } else { x.to_bits() };
        counts
            .entry(key)
            .and_modify(|(_, count, _)| *count += 1)
            .or_insert((x, 1, i));
    }
    let mut best: Option<(f64, usize, usize)> = None;
    for (_, (value, count, first)) in counts {
        if count < 2 {
            continue;
        }
        match best {
            Some((_, best_count, best_first))
                if best_count > count || (best_count == count && best_first <= first) => {}
            _ => best = Some((value, count, first)),
        }
    }
    match best {
        Some((v, _, _)) => num(v),
        None => err(ErrorValue::NA),
    }
}

/// codes 16-19 over a sorted list: `PERCENTILE.INC`, `QUARTILE.INC` and their
/// `.EXC` forms.
fn quantile_value(code: i64, sorted: &[f64], k: f64) -> CellValue {
    let value = match code {
        16 => percentile_inc(sorted, k),
        17 => percentile_inc(sorted, k.trunc() / 4.0),
        18 => statistics_extra::percentile_exc(sorted, k),
        _ => statistics_extra::quartile_exc_of(sorted, k),
    };
    match value {
        Ok(v) => finite(v),
        Err(e) => err(e),
    }
}

/// codes 14-19 over a collected list; `k` is the rank or the quantile.
fn ranked_value(code: i64, mut nums: Vec<f64>, k: f64) -> CellValue {
    nums.sort_by(f64::total_cmp);
    match code {
        14 => nth_from_end(&nums, k, true),
        15 => nth_from_end(&nums, k, false),
        _ => quantile_value(code, &nums, k),
    }
}

/// SUBTOTAL(code, ...): one of eleven aggregates, chosen by code. 1-11 and
/// 101-111 select the same function; the 100 series also leaves out rows
/// hidden by hand, both leave out rows the sheet's filter hides. cells in
/// the references whose own formula contains a SUBTOTAL or AGGREGATE call
/// (see [`contains_nested_aggregate`]) are skipped as if empty, for every
/// code including COUNT and COUNTA, so a grand total over group subtotals
/// does not double count. rows a table's filter hides are not told apart from
/// rows hidden by hand, so 1-11 count them.
pub(crate) fn subtotal(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 {
        return err(ErrorValue::Value);
    }
    let code = match nth_int(args, ctx, 0) {
        Ok(code) => code,
        Err(e) => return err(e),
    };
    let (code, hidden) = if (101..=111).contains(&code) {
        (code - 100, HiddenRows::LeftOut)
    } else {
        (code, HiddenRows::Filtered)
    };
    if !(1..=11).contains(&code) {
        return err(ErrorValue::Value);
    }
    let rest = &args[1..];
    let mut left_out = LeftOut::new(true, hidden);
    match code {
        2 | 3 => match count_skipping(rest, ctx, code == 3, &mut left_out) {
            Ok(count) => num(count as f64),
            Err(e) => err(e),
        },
        _ => match collect_numbers_skipping(rest, ctx, &mut left_out) {
            Ok(nums) => numbers_value(code, &nums),
            Err(e) => err(e),
        },
    }
}

/// AGGREGATE(code, options, ...): the SUBTOTAL aggregates plus LARGE, SMALL
/// and both kinds of PERCENTILE and QUARTILE, with an options flag that says
/// what to ignore.
/// Options 2,3,6,7 ignore errors, which is the whole point of the function in
/// most sheets. options 0-3 (and an omitted options argument, which reads as
/// 0) also ignore cells in a reference whose own formula contains a SUBTOTAL
/// or AGGREGATE call, as SUBTOTAL itself does; options 4-7 include those
/// cells. only the reference form has cells to skip: a computed array
/// argument (the array form used with codes 14-19) is taken as computed.
/// options 1,3,5,7 leave out hidden rows, the others count filtered rows too.
pub(crate) fn aggregate(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 {
        return err(ErrorValue::Value);
    }
    let code = match nth_int(args, ctx, 0) {
        Ok(code) => code,
        Err(e) => return err(e),
    };
    let options = match nth_int(args, ctx, 1) {
        Ok(options) => options,
        Err(e) => return err(e),
    };
    if !(1..=19).contains(&code) || !(0..=7).contains(&options) {
        return err(ErrorValue::Value);
    }
    let rest = &args[2..];
    let skip_errors = matches!(options, 2 | 3 | 6 | 7);
    let hidden = if options % 2 == 1 {
        HiddenRows::LeftOut
    } else {
        HiddenRows::Counted
    };
    let mut left_out = LeftOut::new(matches!(options, 0..=3), hidden);
    let value = match code {
        14..=19 => return ranked_aggregate(code, rest, skip_errors, ctx, &mut left_out),
        2 | 3 => match count_skipping(rest, ctx, code == 3, &mut left_out) {
            Ok(count) => num(count as f64),
            Err(e) => err(e),
        },
        _ => match collect_numbers_skipping(rest, ctx, &mut left_out) {
            Ok(nums) => numbers_value(code, &nums),
            Err(e) => err(e),
        },
    };
    match value {
        CellValue::Error { .. } if skip_errors => {
            aggregate_ignoring_errors(code, rest, ctx, &mut left_out)
        }
        value => value,
    }
}

/// codes 14-19 of `AGGREGATE`: one array, read once, and a number behind it,
/// which is not read when an error among the values is the answer or no value
/// is left.
fn ranked_aggregate(
    code: i64,
    args: &[Expr],
    skip_errors: bool,
    ctx: &EvalContext<'_>,
    left_out: &mut LeftOut,
) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let nums = if skip_errors {
        match numeric_literals(&args[..1], ctx, left_out, true) {
            (nums, true) if nums.is_empty() => return err(ErrorValue::Num),
            (nums, false) if nums.is_empty() => return err(ErrorValue::Div0),
            (nums, _) => nums,
        }
    } else {
        match collect_numbers_skipping(&args[..1], ctx, left_out) {
            Ok(nums) => nums,
            Err(error) => return err(error),
        }
    };
    match nth_number(args, ctx, 1) {
        Ok(k) => ranked_value(code, nums, k),
        // excel answers #VALUE! whatever error the quantile of 16-19 is
        Err(_) if code > 15 => err(ErrorValue::Value),
        Err(error) => err(error),
    }
}

/// the numeric cells of an argument list, skipping errors (and, when
/// `skip` is set, nested SUBTOTAL/AGGREGATE cells), as a literal list the
/// scalar aggregates can be re-run over, and whether every argument was read.
/// `coerce` counts a lone computed logical or text of a number as that number.
fn numeric_literals(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    left_out: &mut LeftOut,
    coerce: bool,
) -> (Vec<f64>, bool) {
    let mut nums = Vec::new();
    let mut read = true;
    for arg in args {
        match reference_areas(arg, ctx) {
            Some(Ok(areas)) => {
                for area in &areas {
                    if let Ok((bounded, values)) = bounded_values(area, ctx) {
                        let mut hidden = left_out.hidden.of(&bounded, ctx);
                        for (index, value) in values.iter().enumerate() {
                            let unseen = hidden
                                .as_mut()
                                .is_some_and(|rows| rows.holds(&bounded, index));
                            if unseen
                                || left_out.nested
                                    && left_out.is_nested(
                                        bounded.sheet,
                                        cell_at(&bounded, index),
                                        ctx,
                                    )
                            {
                                continue;
                            }
                            if let CellValue::Number { value } = value.as_ref() {
                                nums.push(*value);
                            }
                        }
                    } else {
                        read = false;
                    }
                }
            }
            Some(Err(_)) => read = false,
            // `ROW(range)/(range=key)` is the nth-match idiom: a computed
            // block whose misses are #DIV/0!, which the skip-errors options
            // exist to drop
            None => match crate::array::evaluate_array(arg, ctx) {
                crate::array::Value::Array(array) => {
                    for row in 0..array.rows() {
                        for col in 0..array.cols() {
                            if let CellValue::Number { value } = array.at(row, col) {
                                nums.push(value);
                            }
                        }
                    }
                }
                value => match value.into_scalar() {
                    CellValue::Number { value } => nums.push(value),
                    CellValue::Bool { value } if coerce => nums.push(f64::from(value)),
                    CellValue::Text { value } if coerce => nums.extend(ctx.parse_number(&value)),
                    CellValue::Error {
                        value: ErrorValue::Ref | ErrorValue::Name,
                    } => read = false,
                    _ => {}
                },
            },
        }
    }
    (nums, read)
}

/// re-run one of the codes 1-13 over only the cells that are not errors, so an
/// error in the input cannot turn a supported code into `#VALUE!`.
fn aggregate_ignoring_errors(
    code: i64,
    args: &[Expr],
    ctx: &EvalContext<'_>,
    left_out: &mut LeftOut,
) -> CellValue {
    let (mut nums, read) = numeric_literals(args, ctx, left_out, false);
    if nums.is_empty() {
        let cells = || args.iter().all(|arg| reference_areas(arg, ctx).is_some());
        return match code {
            4..=6 | 9 | 12 | 13 if read && cells() => numbers_value(code, &nums),
            _ => err(ErrorValue::Div0),
        };
    }
    let n = nums.len() as f64;
    let mean = nums.iter().sum::<f64>() / n;
    let squares = nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>();
    let variance = |lost: f64| -> CellValue {
        if n - lost <= 0.0 {
            return err(ErrorValue::Div0);
        }
        finite(squares / (n - lost))
    };
    let deviation = |lost: f64| -> CellValue {
        if n - lost <= 0.0 {
            return err(ErrorValue::Div0);
        }
        finite((squares / (n - lost)).sqrt())
    };
    nums.sort_by(f64::total_cmp);
    match code {
        1 => num(mean),
        2 | 3 => num(n),
        4 => num(nums[nums.len() - 1]),
        5 => num(nums[0]),
        6 => num(nums.iter().product()),
        7 => deviation(1.0),
        8 => deviation(0.0),
        9 => num(nums.iter().sum()),
        10 => variance(1.0),
        11 => variance(0.0),
        12 => num(if nums.len() % 2 == 1 {
            nums[nums.len() / 2]
        } else {
            (nums[nums.len() / 2 - 1] + nums[nums.len() / 2]) / 2.0
        }),
        13 => mode_of(&nums),
        _ => err(ErrorValue::Value),
    }
}

/// LARGE/SMALL over an already-sorted list.
fn nth_from_end(sorted: &[f64], k: f64, largest: bool) -> CellValue {
    let k = k.trunc();
    if k < 1.0 || k > sorted.len() as f64 {
        return err(ErrorValue::Num);
    }
    let index = k as usize - 1;
    num(if largest {
        sorted[sorted.len() - 1 - index]
    } else {
        sorted[index]
    })
}

/// the most frequent value, or `#N/A` when every value occurs once.
fn mode_of(nums: &[f64]) -> CellValue {
    let mut best: Option<(f64, usize)> = None;
    for value in nums {
        let count = nums.iter().filter(|other| *other == value).count();
        if count > 1 && best.is_none_or(|(_, seen)| count > seen) {
            best = Some((*value, count));
        }
    }
    match best {
        Some((value, _)) => num(value),
        None => err(ErrorValue::NA),
    }
}

pub(crate) fn median(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers(args, ctx) {
        Ok(nums) => median_of(&nums),
        Err(e) => err(e),
    }
}

/// MODE.SNGL: the most frequent value; the earliest-appearing one wins ties.
/// no repeats -> #N/A.
pub(crate) fn mode(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers(args, ctx) {
        Ok(nums) => mode_of_numbers(&nums),
        Err(e) => err(e),
    }
}

pub(crate) fn stdev_s(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    variance(args, ctx, true).map(f64::sqrt).into_cell()
}

pub(crate) fn stdev_p(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    variance(args, ctx, false).map(f64::sqrt).into_cell()
}

pub(crate) fn var_s(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    variance(args, ctx, true).into_cell()
}

pub(crate) fn var_p(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    variance(args, ctx, false).into_cell()
}

/// LARGE(array, k): the kth largest value (k = 1 is the maximum).
pub(crate) fn large(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    nth_order(args, ctx, true)
}

/// SMALL(array, k): the kth smallest value.
pub(crate) fn small(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    nth_order(args, ctx, false)
}

/// RANK(number, ref, [order]): position of `number` among the numbers in `ref`;
/// order omitted/0 ranks descending, nonzero ascending, ties share the best rank.
pub(crate) fn rank(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    rank_by(args, ctx, false)
}

/// RANK.AVG: like RANK, but ties share the average of the positions they span.
pub(crate) fn rank_avg(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    rank_by(args, ctx, true)
}

fn rank_by(args: &[Expr], ctx: &EvalContext<'_>, average: bool) -> CellValue {
    if args.len() != 2 && args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let target = match nth_number(args, ctx, 0) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let areas = match union_areas(&args[1], ctx) {
        Some(Ok(areas)) => areas,
        Some(Err(e)) => return err(e),
        None => match as_area(&args[1], ctx) {
            Some(a) => vec![a],
            None => return err(ErrorValue::Value),
        },
    };
    let ascending = if args.len() == 3 {
        match nth_number(args, ctx, 2) {
            Ok(o) => o != 0.0,
            Err(e) => return err(e),
        }
    } else {
        false
    };
    let mut nums = Vec::new();
    for area in areas {
        let values = match area.values_ref(ctx) {
            Ok(values) => values,
            Err(error) => return err(error),
        };
        nums.extend(values.iter().filter_map(|v| match v.as_ref() {
            CellValue::Number { value } => Some(*value),
            _ => None,
        }));
    }
    let ties = nums.iter().filter(|&&x| x == target).count();
    if ties == 0 {
        return err(ErrorValue::NA);
    }
    let better = nums
        .iter()
        .filter(|&&x| if ascending { x < target } else { x > target })
        .count();
    if average {
        num(better as f64 + (ties as f64 + 1.0) / 2.0)
    } else {
        num(better as f64 + 1.0)
    }
}

/// COUNT: numeric values only; errors and non-numerics are ignored (excel).
pub(crate) fn count(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let mut count = 0i64;
    for arg in args {
        if super::omitted(arg) {
            count += 1;
            continue;
        }
        match count_referenced(arg, ctx, |v| matches!(v, CellValue::Number { .. })) {
            Some(Ok(n)) => count += n,
            Some(Err(error)) => return err(error),
            // `COUNT(1/(range=key))` counts the matches: the misses are
            // #DIV/0!, and an error is simply not a number
            None => match crate::array::evaluate_array(arg, ctx) {
                crate::array::Value::Array(array) => {
                    count += array
                        .cells()
                        .iter()
                        .filter(|v| matches!(v, CellValue::Number { .. }))
                        .count() as i64;
                }
                value => match value.into_scalar() {
                    CellValue::Number { .. } | CellValue::Bool { .. } => count += 1,
                    CellValue::Text { value } if ctx.parse_number(&value).is_some() => {
                        count += 1;
                    }
                    _ => {}
                },
            },
        }
    }
    num(count as f64)
}

/// COUNTA: every non-empty value (text and errors included).
pub(crate) fn counta(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let mut count = 0i64;
    for arg in args {
        if super::omitted(arg) {
            count += 1;
            continue;
        }
        match count_referenced(arg, ctx, |v| !matches!(v, CellValue::Empty)) {
            Some(Ok(n)) => count += n,
            Some(Err(error)) => return err(error),
            None => {
                if !matches!(evaluate(arg, ctx), CellValue::Empty) {
                    count += 1;
                }
            }
        }
    }
    num(count as f64)
}

/// the referenced cells `counts` accepts, across every area of a union;
/// `None` when `arg` is not a reference.
fn count_referenced(
    arg: &Expr,
    ctx: &EvalContext<'_>,
    counts: impl Fn(&CellValue) -> bool,
) -> Option<Result<i64, ErrorValue>> {
    let count_areas = |areas: &[Area]| -> Result<i64, ErrorValue> {
        let mut count = 0i64;
        for area in areas {
            count += area
                .values_ref(ctx)?
                .iter()
                .filter(|v| counts(v.as_ref()))
                .count() as i64;
        }
        Ok(count)
    };
    match union_areas(arg, ctx) {
        Some(areas) => Some(areas.and_then(|areas| count_areas(&areas))),
        None => as_area(arg, ctx).map(|area| count_areas(&[area])),
    }
}

/// COUNTBLANK(range): empty cells and empty strings.
pub(crate) fn countblank(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    let area = match as_area(&args[0], ctx) {
        Some(a) => a,
        None => return err(ErrorValue::Value),
    };
    let values = match area.values_ref(ctx) {
        Ok(values) => values,
        Err(error) => return err(error),
    };
    let n = values
        .iter()
        .filter(|v| {
            matches!(v.as_ref(), CellValue::Empty)
                || matches!(v.as_ref(), CellValue::Text { value } if value.is_empty())
        })
        .count() as u64;
    num((n + area.unread(values.len() as u64)) as f64)
}

pub(crate) fn countif(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    countifs(args, ctx)
}

pub(crate) fn countifs(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let Some(criteria) = criteria::collect_pairs(args, None, ctx) else {
        return err(ErrorValue::Value);
    };
    match criteria::matching_indices(&criteria.pairs, ctx) {
        Ok(indices) => num((indices.len() as u64 + criteria.unread_matches(ctx)) as f64),
        Err(error) => err(error),
    }
}

/// AVERAGEIF(range, criteria, [average_range]).
pub(crate) fn averageif(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 && args.len() != 3 {
        return err(ErrorValue::Value);
    }
    let crit_area = match as_area(&args[0], ctx) {
        Some(a) => a,
        None => return err(ErrorValue::Value),
    };
    let value_spec = if args.len() == 3 { &args[2] } else { &args[0] };
    let Some(value_area) = as_area(value_spec, ctx) else {
        return err(ErrorValue::Value);
    };
    let (crit_area, value_area) = criteria::single_pair(crit_area, value_area, ctx);
    let criterion = criteria::criterion_from_arg(&args[1], ctx);
    average_of(&[(crit_area, criterion)], &value_area, ctx)
}

/// AVERAGEIFS(average_range, crit_range1, crit1, ...).
pub(crate) fn averageifs(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 {
        return err(ErrorValue::Value);
    }
    match criteria::collect_pairs(&args[1..], Some(&args[0]), ctx) {
        Some(criteria::Criteria {
            pairs,
            values: Some(value_area),
            ..
        }) => average_of(&pairs, &value_area, ctx),
        _ => err(ErrorValue::Value),
    }
}

/// MAXIFS/MINIFS(values, range1, criteria1, ...): the extreme of the values
/// whose row satisfies every criterion; no match yields 0, as excel does.
pub(crate) fn maxifs(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    extreme_ifs(args, ctx, true)
}

pub(crate) fn minifs(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    extreme_ifs(args, ctx, false)
}

fn extreme_ifs(args: &[Expr], ctx: &EvalContext<'_>, largest: bool) -> CellValue {
    if args.len() < 3 {
        return err(ErrorValue::Value);
    }
    let Some(criteria::Criteria {
        pairs,
        values: Some(value_area),
        ..
    }) = criteria::collect_pairs(&args[1..], Some(&args[0]), ctx)
    else {
        return err(ErrorValue::Value);
    };
    let nums = match matching_numbers(&pairs, &value_area, ctx) {
        Ok(nums) => nums,
        Err(error) => return err(error),
    };
    let picked = nums.into_iter().fold(None, |best: Option<f64>, value| {
        Some(match best {
            Some(best) if largest => best.max(value),
            Some(best) => best.min(value),
            None => value,
        })
    });
    num(picked.unwrap_or(0.0))
}

fn average_of(pairs: &[(Area, Criterion)], value_area: &Area, ctx: &EvalContext<'_>) -> CellValue {
    let nums = match matching_numbers(pairs, value_area, ctx) {
        Ok(nums) => nums,
        Err(error) => return err(error),
    };
    if nums.is_empty() {
        err(ErrorValue::Div0)
    } else {
        num(nums.iter().sum::<f64>() / nums.len() as f64)
    }
}

fn matching_numbers(
    pairs: &[(Area, Criterion)],
    value_area: &Area,
    ctx: &EvalContext<'_>,
) -> Result<Vec<f64>, ErrorValue> {
    let cols = pairs[0].0.cols;
    let mut nums = Vec::new();
    for i in criteria::matching_indices(pairs, ctx)? {
        let (r, c) = (i / cols, i % cols);
        match *value_area.get_ref(ctx, r, c)? {
            CellValue::Number { value } => nums.push(value),
            CellValue::Error { value } => return Err(value),
            _ => {}
        }
    }
    Ok(nums)
}

/// sample (n-1) or population (n) variance; too few values -> #DIV/0!.
fn variance(args: &[Expr], ctx: &EvalContext<'_>, sample: bool) -> Result<f64, ErrorValue> {
    let nums = collect_numbers(args, ctx)?;
    variance_of(&nums, sample)
}

fn nth_order(args: &[Expr], ctx: &EvalContext<'_>, largest: bool) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    if let Some(value) = super::criteria_index::nth_match(args, ctx, largest, false) {
        return value;
    }
    let mut nums = match collect_numbers(&args[..1], ctx) {
        Ok(n) => n,
        Err(e) => return err(e),
    };
    let k = match nth_int(args, ctx, 1) {
        Ok(k) => k,
        Err(e) => return err(e),
    };
    if k < 1 || k as usize > nums.len() {
        return err(ErrorValue::Num);
    }
    nums.sort_by(f64::total_cmp);
    let idx = if largest {
        nums.len() - k as usize
    } else {
        k as usize - 1
    };
    num(nums[idx])
}

/// tiny helper so the variance/stdev entry points read as one expression.
trait IntoCell {
    fn into_cell(self) -> CellValue;
}

impl IntoCell for Result<f64, ErrorValue> {
    fn into_cell(self) -> CellValue {
        match self {
            Ok(v) => num(v),
            Err(e) => err(e),
        }
    }
}

/// NORM.DIST(x, mean, sd, cumulative): the normal distribution's density, or
/// its cumulative probability when `cumulative` is true.
pub(crate) fn norm_dist(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 4 {
        return err(ErrorValue::Value);
    }
    let (x, mean, sd) = match (
        nth_number(args, ctx, 0),
        nth_number(args, ctx, 1),
        nth_number(args, ctx, 2),
    ) {
        (Ok(x), Ok(m), Ok(s)) => (x, m, s),
        (Err(e), _, _) | (_, Err(e), _) | (_, _, Err(e)) => return err(e),
    };
    let cumulative = match crate::eval::to_bool(&evaluate(&args[3], ctx)) {
        Ok(b) => b,
        Err(e) => return err(e),
    };
    if sd <= 0.0 {
        return err(ErrorValue::Num);
    }
    let z = (x - mean) / sd;
    if cumulative {
        finite(0.5 * erfc(-z * std::f64::consts::FRAC_1_SQRT_2))
    } else {
        finite(fmath::exp(-0.5 * z * z) / (sd * (2.0 * std::f64::consts::PI).sqrt()))
    }
}

/// the complementary error function, by w. j. cody's rational approximations
/// (algorithm 715); accurate to near machine precision across the real line.
fn erfc(x: f64) -> f64 {
    const A: [f64; 5] = [
        3.161_123_743_870_565_6e0,
        1.138_641_541_510_501_6e2,
        3.774_852_376_853_02e2,
        3.209_377_589_138_469_5e3,
        1.857_777_061_846_031_5e-1,
    ];
    const B: [f64; 4] = [
        2.360_129_095_234_412e1,
        2.440_246_379_344_441_7e2,
        1.282_616_526_077_372_3e3,
        2.844_236_833_439_171e3,
    ];
    const C: [f64; 9] = [
        5.641_884_969_886_701e-1,
        8.883_149_794_388_376e0,
        6.611_919_063_714_163e1,
        2.986_351_381_974_001e2,
        8.819_522_212_417_69e2,
        1.712_047_612_634_070_6e3,
        2.051_078_377_826_071_5e3,
        1.230_339_354_797_997_3e3,
        2.153_115_354_744_038_5e-8,
    ];
    const D: [f64; 8] = [
        1.574_492_611_070_983_5e1,
        1.176_939_508_913_125e2,
        5.371_811_018_620_099e2,
        1.621_389_574_566_690_2e3,
        3.290_799_235_733_459_6e3,
        4.362_619_090_143_247e3,
        3.439_367_674_143_721_5e3,
        1.230_339_354_803_749_4e3,
    ];
    const P: [f64; 6] = [
        3.053_266_349_612_323_4e-1,
        3.603_448_999_498_044_4e-1,
        1.257_817_261_112_292_5e-1,
        1.608_378_514_874_228e-2,
        6.587_491_615_298_378e-4,
        1.631_538_713_730_209_8e-2,
    ];
    const Q: [f64; 5] = [
        2.568_520_192_289_822,
        1.872_952_849_923_460_5e0,
        5.279_051_029_514_284e-1,
        6.051_834_131_244_132e-2,
        2.335_204_976_268_691_8e-3,
    ];
    /// 1/sqrt(pi)
    const SQRT_1_PI: f64 = 5.641_895_835_477_563e-1;

    let y = x.abs();
    let value = if y <= 0.468_75 {
        let z = y * y;
        let mut numerator = A[4] * z;
        let mut denominator = z;
        for index in 0..3 {
            numerator = (numerator + A[index]) * z;
            denominator = (denominator + B[index]) * z;
        }
        return 1.0 - x * (numerator + A[3]) / (denominator + B[3]);
    } else if y <= 4.0 {
        let mut numerator = C[8] * y;
        let mut denominator = y;
        for index in 0..7 {
            numerator = (numerator + C[index]) * y;
            denominator = (denominator + D[index]) * y;
        }
        scaled_exp(y) * (numerator + C[7]) / (denominator + D[7])
    } else if y >= 26.543 {
        0.0
    } else {
        let z = 1.0 / (y * y);
        let mut numerator = P[5] * z;
        let mut denominator = z;
        for index in 0..4 {
            numerator = (numerator + P[index]) * z;
            denominator = (denominator + Q[index]) * z;
        }
        let tail = z * (numerator + P[4]) / (denominator + Q[4]);
        scaled_exp(y) * (SQRT_1_PI - tail) / y
    };
    if x < 0.0 { 2.0 - value } else { value }
}

/// `exp(-y*y)` split around a 1/16-grid point so the squaring loses no bits.
fn scaled_exp(y: f64) -> f64 {
    let grid = (y * 16.0).trunc() / 16.0;
    let delta = (y - grid) * (y + grid);
    fmath::exp(-grid * grid) * fmath::exp(-delta)
}

/// AVERAGEA(value, ...): the mean with text as zero and logicals as one/zero.
pub(crate) fn averagea(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers_anytype(args, ctx) {
        Ok(nums) if nums.is_empty() => err(ErrorValue::Div0),
        Ok(nums) => num(nums.iter().sum::<f64>() / nums.len() as f64),
        Err(e) => err(e),
    }
}

/// MAXA(value, ...): like MAX, but text and logicals count.
pub(crate) fn maxa(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers_anytype(args, ctx) {
        Ok(nums) if nums.is_empty() => num(0.0),
        Ok(nums) => num(nums.iter().copied().fold(f64::NEG_INFINITY, f64::max)),
        Err(e) => err(e),
    }
}

/// MINA(value, ...): like MIN, but text and logicals count.
pub(crate) fn mina(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers_anytype(args, ctx) {
        Ok(nums) if nums.is_empty() => num(0.0),
        Ok(nums) => num(nums.iter().copied().fold(f64::INFINITY, f64::min)),
        Err(e) => err(e),
    }
}

/// STDEVA(value, ...): the sample standard deviation with text as zero.
pub(crate) fn stdeva(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    match collect_numbers_anytype(args, ctx) {
        Ok(nums) if nums.len() < 2 => err(ErrorValue::Div0),
        Ok(nums) => finite(centered(&nums).1.sqrt()),
        Err(e) => err(e),
    }
}

/// GEOMEAN(number, ...): the nth root of the product; every value must be
/// strictly positive.
pub(crate) fn geomean(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    if nums.is_empty() || nums.iter().any(|x| *x <= 0.0) {
        return err(ErrorValue::Num);
    }
    // the logs keep a long product from overflowing before the root shrinks it
    let mean_log = nums.iter().map(|x| fmath::ln(*x)).sum::<f64>() / nums.len() as f64;
    finite(fmath::exp(mean_log))
}

/// HARMEAN(number, ...): the reciprocal of the mean reciprocal; every value
/// must be strictly positive.
pub(crate) fn harmean(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    if nums.is_empty() || nums.iter().any(|x| *x <= 0.0) {
        return err(ErrorValue::Num);
    }
    finite(nums.len() as f64 / nums.iter().map(|x| 1.0 / x).sum::<f64>())
}

/// AVEDEV(number, ...): the mean absolute deviation from the mean.
pub(crate) fn avedev(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    if nums.is_empty() {
        return err(ErrorValue::Num);
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let total: f64 = nums.iter().map(|x| (x - mean).abs()).sum();
    finite(total / nums.len() as f64)
}

/// DEVSQ(number, ...): the sum of squared deviations from the mean.
pub(crate) fn devsq(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    if nums.is_empty() {
        return err(ErrorValue::Num);
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    finite(nums.iter().map(|x| (x - mean) * (x - mean)).sum())
}

/// SKEW(number, ...): the sample skewness; needs at least three values with
/// some spread between them.
pub(crate) fn skew(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    let n = nums.len() as f64;
    let (mean, variance) = centered(&nums);
    if nums.len() < 3 || variance <= 0.0 {
        return err(ErrorValue::Div0);
    }
    let sd = variance.sqrt();
    let total: f64 = nums.iter().map(|x| ((x - mean) / sd).powi(3)).sum();
    finite(n / ((n - 1.0) * (n - 2.0)) * total)
}

/// KURT(number, ...): the sample excess kurtosis; needs at least four values
/// with some spread between them.
pub(crate) fn kurt(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers_deep(args, ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    let n = nums.len() as f64;
    let (mean, variance) = centered(&nums);
    if nums.len() < 4 || variance <= 0.0 {
        return err(ErrorValue::Div0);
    }
    let sd = variance.sqrt();
    let total: f64 = nums.iter().map(|x| ((x - mean) / sd).powi(4)).sum();
    let scale = n * (n + 1.0) / ((n - 1.0) * (n - 2.0) * (n - 3.0));
    let correction = 3.0 * (n - 1.0) * (n - 1.0) / ((n - 2.0) * (n - 3.0));
    finite(scale * total - correction)
}

/// TRIMMEAN(array, percent): the mean after dropping `percent` of the values,
/// split evenly between the two tails and rounded down to a whole pair.
pub(crate) fn trimmean(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let percent = match nth_number(args, ctx, 1) {
        Ok(p) => p,
        Err(e) => return err(e),
    };
    if !(0.0..1.0).contains(&percent) {
        return err(ErrorValue::Num);
    }
    let mut nums = match collect_numbers_deep(&args[..1], ctx) {
        Ok(nums) => nums,
        Err(e) => return err(e),
    };
    if nums.is_empty() {
        return err(ErrorValue::Num);
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
    // excel trims whole pairs, so an odd count rounds down
    let trim = ((nums.len() as f64 * percent) / 2.0).floor() as usize;
    let kept = &nums[trim..nums.len() - trim];
    finite(kept.iter().sum::<f64>() / kept.len() as f64)
}

/// the mean and sample variance of a set, in one pass over the deviations.
fn centered(nums: &[f64]) -> (f64, f64) {
    let n = nums.len() as f64;
    let mean = nums.iter().sum::<f64>() / n;
    if nums.len() < 2 {
        return (mean, 0.0);
    }
    let total: f64 = nums.iter().map(|x| (x - mean) * (x - mean)).sum();
    (mean, total / (n - 1.0))
}
