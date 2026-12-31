use hashbrown::{HashMap, HashSet};
use std::collections::BTreeMap;
use std::rc::Rc;

use xlsx_model::{CellRange, CellRef, CellValue, ErrorValue, SheetId};

use crate::array::{Value, evaluate_array, step_units};
use crate::eval::{Area, EvalContext, as_area, err, num};
use crate::parser::{BinaryOp, Expr, UnaryOp};

#[derive(Clone, Debug, Eq, Hash, PartialEq)]
enum Key {
    Number(u64),
    Text(String),
    Bool(bool),
}

impl Key {
    fn of(value: &CellValue) -> Option<Self> {
        match value {
            CellValue::Number { value } if value.is_finite() => {
                Some(Self::Number(if *value == 0.0 {
                    0
                } else {
                    super::math::fifteen(*value).to_bits()
                }))
            }
            CellValue::Text { value } => Some(Self::Text(value.to_lowercase())),
            CellValue::Bool { value } => Some(Self::Bool(*value)),
            _ => None,
        }
    }

    fn matches_blank(&self) -> bool {
        match self {
            Self::Number(bits) => *bits == 0,
            Self::Text(value) => value.is_empty(),
            Self::Bool(value) => !value,
        }
    }
}

type RangeKey = (SheetId, u32, u32, usize, usize);

#[derive(Default)]
pub(crate) struct CriteriaCache {
    ranges: HashMap<RangeKey, Rc<IndexedRange>>,
    insertions: Vec<RangeKey>,
    unusable: HashSet<RangeKey>,
    non_numeric: HashSet<RangeKey>,
    coverage: Coverage,
}

impl CriteriaCache {
    #[cfg(test)]
    pub(super) fn holds_ranges(&self) -> bool {
        !self.ranges.is_empty()
    }

    #[cfg(test)]
    pub(crate) fn covers(&self, sheet: SheetId, at: CellRef) -> bool {
        self.ranges.keys().any(|key| covers(*key, sheet, at))
    }

    pub(crate) fn invalidate(&mut self, sheet: SheetId, at: CellRef) {
        if self.coverage.contains(sheet, at) {
            self.clear();
        }
    }

    /// forget every index and refusal: a spill round may have written new
    /// values into ranges an earlier round indexed.
    pub(crate) fn clear(&mut self) {
        self.ranges.clear();
        self.insertions.clear();
        self.unusable.clear();
        self.non_numeric.clear();
        self.coverage = Coverage::default();
    }

    pub(crate) fn checkpoint(&self) -> usize {
        self.insertions.len()
    }

    pub(crate) fn restore(&mut self, checkpoint: usize) {
        // rolled-back coverage is a superset and can only cause an extra clear.
        while self.insertions.len() > checkpoint {
            if let Some(key) = self.insertions.pop() {
                self.ranges.remove(&key);
            }
        }
    }

    fn insert_range(&mut self, key: RangeKey, range: Rc<IndexedRange>) {
        self.coverage.insert(key);
        self.ranges.insert(key, range);
        self.insertions.push(key);
    }

    fn insert_unusable(&mut self, key: RangeKey) {
        self.coverage.insert(key);
        self.unusable.insert(key);
    }

    fn insert_non_numeric(&mut self, key: RangeKey) {
        self.coverage.insert(key);
        self.non_numeric.insert(key);
    }
}

#[cfg(test)]
fn covers((owner, row, col, rows, cols): RangeKey, sheet: SheetId, at: CellRef) -> bool {
    owner == sheet
        && at.row >= row
        && ((at.row - row) as usize) < rows
        && at.col >= col
        && ((at.col - col) as usize) < cols
}

#[derive(Default)]
struct Coverage {
    columns: HashMap<(SheetId, u32), BTreeMap<u32, u32>>,
    rows: HashMap<(SheetId, u32), BTreeMap<u32, u32>>,
}

impl Coverage {
    fn insert(&mut self, (sheet, row, col, rows, cols): RangeKey) {
        if cols == 1 {
            merge_interval(
                self.columns.entry((sheet, col)).or_default(),
                row,
                row + rows as u32 - 1,
            );
        } else {
            debug_assert_eq!(rows, 1);
            merge_interval(
                self.rows.entry((sheet, row)).or_default(),
                col,
                col + cols as u32 - 1,
            );
        }
    }

    fn contains(&self, sheet: SheetId, at: CellRef) -> bool {
        let contains = |intervals: Option<&BTreeMap<u32, u32>>, coordinate| {
            intervals
                .and_then(|intervals| intervals.range(..=coordinate).next_back())
                .is_some_and(|(_, &end)| coordinate <= end)
        };
        contains(self.columns.get(&(sheet, at.col)), at.row)
            || contains(self.rows.get(&(sheet, at.row)), at.col)
    }
}

fn merge_interval(intervals: &mut BTreeMap<u32, u32>, mut start: u32, mut end: u32) {
    if let Some((&previous, &last)) = intervals.range(..=start).next_back()
        && last >= start
    {
        start = previous;
        end = end.max(last);
        intervals.remove(&previous);
    }
    while let Some((&next, &last)) = intervals.range(start..=end).next() {
        end = end.max(last);
        intervals.remove(&next);
    }
    intervals.insert(start, end);
}

struct IndexedRange {
    postings: HashMap<Key, Posting>,
    row_keys: Vec<u32>,
    read_cells: usize,
    blank_tail: usize,
    blanks: Vec<usize>,
    blank_keys: Vec<usize>,
    numbers: Option<Vec<f64>>,
    text_bytes: u64,
}

struct Posting {
    id: u32,
    rows: Vec<usize>,
}

struct Plan<'a> {
    criteria: Vec<(Area, &'a Expr)>,
    values: Option<Area>,
}

fn plain_area(expr: &Expr, ctx: &EvalContext<'_>) -> Option<Area> {
    if !matches!(
        expr,
        Expr::Ref { .. } | Expr::Range { .. } | Expr::ColumnRange { .. } | Expr::RowRange { .. }
    ) {
        return None;
    }
    let mut area = as_area(expr, ctx)?;
    if area.rows >= xlsx_model::MAX_ROWS as usize {
        area.rows = (ctx.provider.used_rows(area.sheet) as usize)
            .saturating_sub(area.start.row as usize)
            .max(1);
    }
    if area.cols >= xlsx_model::MAX_COLS as usize {
        area.cols = (ctx.provider.used_cols(area.sheet) as usize)
            .saturating_sub(area.start.col as usize)
            .max(1);
    }
    (area.rows == 1 || area.cols == 1).then_some(area)
}

fn factors<'a>(expr: &'a Expr, ctx: &EvalContext<'_>, plan: &mut Plan<'a>) -> Option<()> {
    if let Expr::Binary {
        op: BinaryOp::Mul,
        lhs,
        rhs,
    } = expr
    {
        factors(lhs, ctx, plan)?;
        return factors(rhs, ctx, plan);
    }
    let mut comparison = expr;
    if let Expr::Unary {
        op: UnaryOp::Neg,
        expr: inner,
    } = comparison
        && let Expr::Unary {
            op: UnaryOp::Neg,
            expr: inner,
        } = inner.as_ref()
    {
        comparison = inner;
    }
    if let Expr::Binary {
        op: BinaryOp::Eq,
        lhs,
        rhs,
    } = comparison
    {
        let left = plain_area(lhs, ctx);
        let right = plain_area(rhs, ctx);
        let (area, key) = match (left, right) {
            (Some(left), Some(right)) if left.rows * left.cols == 1 => (right, lhs.as_ref()),
            (Some(left), _) => (left, rhs.as_ref()),
            (_, Some(right)) => (right, lhs.as_ref()),
            _ => return None,
        };
        if !constant_key(key, ctx) {
            return None;
        }
        plan.criteria.push((area, key));
        return Some(());
    }
    let area = plain_area(expr, ctx)?;
    if plan.values.replace(area).is_some() {
        return None;
    }
    Some(())
}

/// a key the index can read before it touches a range: a literal or one
/// cell. anything computed takes the existing path, which meters it.
fn constant_key(expr: &Expr, ctx: &EvalContext<'_>) -> bool {
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) => true,
        Expr::Unary {
            op: UnaryOp::Neg,
            expr,
        } => matches!(expr.as_ref(), Expr::Number(_)),
        _ => plain_area(expr, ctx).is_some_and(|area| (area.rows, area.cols) == (1, 1)),
    }
}

fn range_key(area: Area) -> RangeKey {
    (
        area.sheet,
        area.start.row,
        area.start.col,
        area.rows,
        area.cols,
    )
}

/// rows of `area` inside its sheet's used rows; the rest are a blank tail
fn read_rows(area: Area, ctx: &EvalContext<'_>) -> usize {
    let used = ctx.provider.used_rows(area.sheet) as usize;
    if used == 0 {
        area.rows
    } else {
        used.saturating_sub(area.start.row as usize).min(area.rows)
    }
}

fn indexed_range(area: Area, ctx: &EvalContext<'_>) -> Option<Rc<IndexedRange>> {
    let key = range_key(area);
    if ctx.criteria_cache.borrow().unusable.contains(&key) {
        return None;
    }
    if let Some(range) = ctx.criteria_cache.borrow().ranges.get(&key) {
        return Some(Rc::clone(range));
    }
    let bounds = CellRange::new(
        area.start,
        CellRef::new(
            area.start.row + area.rows as u32 - 1,
            area.start.col + area.cols as u32 - 1,
        ),
    );
    if ctx
        .spill_index
        .is_some_and(|graph| graph.has_spilled_cells(area.sheet, bounds))
    {
        ctx.criteria_cache.borrow_mut().insert_unusable(key);
        return None;
    }
    let read_rows = read_rows(area, ctx);
    let cost = (read_rows as u64).checked_mul(area.cols as u64)?;
    if !ctx.can_consume(cost) {
        return None;
    }
    if !ctx.consume_cells(cost) {
        return None;
    }
    #[cfg(test)]
    ctx.note_criteria_index_reads(cost);
    let len = read_rows.checked_mul(area.cols)?;
    let mut range = IndexedRange {
        postings: HashMap::new(),
        row_keys: Vec::with_capacity(len),
        read_cells: cost as usize,
        blank_tail: (area.rows - read_rows).checked_mul(area.cols)?,
        blanks: Vec::new(),
        blank_keys: Vec::new(),
        numbers: Some(Vec::with_capacity(len)),
        text_bytes: 0,
    };
    for offset in 0..len {
        let (row, col) = (offset / area.cols, offset % area.cols);
        let at = CellRef::new(area.start.row + row as u32, area.start.col + col as u32);
        if ctx.provider.formula(area.sheet, at).is_some()
            && !ctx.formula_index_ready(area.sheet, at)
        {
            return None;
        }
        let value = area.get_unmetered_ref(ctx, row, col);
        if matches!(value.as_ref(), CellValue::Empty) {
            range.blanks.push(offset);
            range.row_keys.push(0);
        } else {
            let Some(value_key) = Key::of(&value) else {
                ctx.criteria_cache.borrow_mut().insert_unusable(key);
                return None;
            };
            if value_key.matches_blank() {
                range.blank_keys.push(offset);
            }
            let next_id = u32::try_from(range.postings.len() + 1).ok()?;
            let posting = range.postings.entry(value_key).or_insert_with(|| Posting {
                id: next_id,
                rows: Vec::new(),
            });
            posting.rows.push(offset);
            range.row_keys.push(posting.id);
        }
        if let CellValue::Text { value } = value.as_ref() {
            range.text_bytes = range.text_bytes.checked_add(value.len() as u64)?;
        }
        match value.as_ref() {
            CellValue::Number { value } => {
                if let Some(numbers) = &mut range.numbers {
                    numbers.push(*value);
                }
            }
            CellValue::Empty => {
                if let Some(numbers) = &mut range.numbers {
                    numbers.push(0.0);
                }
            }
            _ => {
                if range.numbers.take().is_some() {
                    ctx.criteria_cache.borrow_mut().insert_non_numeric(key);
                }
            }
        }
    }
    let range = Rc::new(range);
    let mut cache = ctx.criteria_cache.borrow_mut();
    cache.insert_range(key, Rc::clone(&range));
    Some(range)
}

enum PositionValue {
    Constant(f64),
    Position,
    Neg(Box<Self>),
    Add(Box<Self>, Box<Self>),
    Sub(Box<Self>, Box<Self>),
}

impl PositionValue {
    fn at(&self, position: f64) -> Option<f64> {
        let value = match self {
            Self::Constant(value) => *value,
            Self::Position => position,
            Self::Neg(inner) => -inner.at(position)?,
            Self::Add(lhs, rhs) => lhs.at(position)? + rhs.at(position)?,
            Self::Sub(lhs, rhs) => lhs.at(position)? - rhs.at(position)?,
        };
        value.is_finite().then_some(value)
    }
}

struct PositionPlan {
    value: PositionValue,
    slope: i8,
    cost: u64,
}

/// preserve arithmetic order while recognizing one position plus constants.
fn position_plan(expr: &Expr, area: Area, ctx: &EvalContext<'_>) -> Option<PositionPlan> {
    let len = area.rows.checked_mul(area.cols)? as u64;
    let plan = match expr {
        Expr::Number(value) if value.is_finite() => PositionPlan {
            value: PositionValue::Constant(*value),
            slope: 0,
            cost: 0,
        },
        Expr::FuncCall { name, args, .. }
            if (name.eq_ignore_ascii_case("ROW") || name.eq_ignore_ascii_case("COLUMN"))
                && args.len() == 1 =>
        {
            let reference = &args[0];
            if !matches!(
                reference,
                Expr::Ref { .. }
                    | Expr::Range { .. }
                    | Expr::RowRange { .. }
                    | Expr::ColumnRange { .. }
            ) {
                return None;
            }
            let source = crate::eval::bound_area(as_area(reference, ctx)?, ctx);
            let by_row = name.eq_ignore_ascii_case("ROW");
            let (first, count) = if by_row {
                (source.start.row, source.rows)
            } else {
                (source.start.col, source.cols)
            };
            if (source.rows, source.cols) == (1, 1) {
                PositionPlan {
                    value: PositionValue::Constant(f64::from(first) + 1.0),
                    slope: 0,
                    cost: crate::array::nodes(reference),
                }
            } else if (by_row && area.cols == 1 && first == area.start.row && count == area.rows)
                || (!by_row && area.rows == 1 && first == area.start.col && count == area.cols)
            {
                PositionPlan {
                    value: PositionValue::Position,
                    slope: 1,
                    cost: len,
                }
            } else {
                return None;
            }
        }
        Expr::Unary {
            op: UnaryOp::Neg,
            expr,
        } => {
            let inner = position_plan(expr, area, ctx)?;
            PositionPlan {
                value: PositionValue::Neg(Box::new(inner.value)),
                slope: -inner.slope,
                cost: inner
                    .cost
                    .checked_add(if inner.slope == 0 { 0 } else { len })?,
            }
        }
        Expr::Binary {
            op: op @ (BinaryOp::Add | BinaryOp::Sub),
            lhs,
            rhs,
        } => {
            let left = position_plan(lhs, area, ctx)?;
            let right = position_plan(rhs, area, ctx)?;
            if left.slope != 0 && right.slope != 0 {
                return None;
            }
            let slope = if *op == BinaryOp::Add {
                left.slope + right.slope
            } else {
                left.slope - right.slope
            };
            let cost = left
                .cost
                .checked_add(right.cost)?
                .checked_add(if slope == 0 { 0 } else { len })?;
            let value = if *op == BinaryOp::Add {
                PositionValue::Add(Box::new(left.value), Box::new(right.value))
            } else {
                PositionValue::Sub(Box::new(left.value), Box::new(right.value))
            };
            PositionPlan { value, slope, cost }
        }
        _ => return None,
    };
    let first = f64::from(if area.cols == 1 {
        area.start.row
    } else {
        area.start.col
    });
    plan.value.at(first + 1.0)?;
    plan.value.at(first + len as f64)?;
    Some(plan)
}

/// scalar k expressions whose scalar and array evaluation costs are known.
fn rank_cost(expr: &Expr, ctx: &EvalContext<'_>, array: bool) -> Option<u64> {
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Literal(_) => Some(0),
        Expr::Ref { .. } | Expr::Range { .. } => {
            let area = plain_area(expr, ctx)?;
            ((area.rows, area.cols) == (1, 1)).then_some(1)
        }
        Expr::Unary { expr, .. } => rank_cost(expr, ctx, array),
        Expr::Binary {
            op: BinaryOp::Add | BinaryOp::Sub,
            lhs,
            rhs,
        } => rank_cost(lhs, ctx, array)?.checked_add(rank_cost(rhs, ctx, array)?),
        Expr::FuncCall { name, args, .. }
            if (name.eq_ignore_ascii_case("ROW") || name.eq_ignore_ascii_case("COLUMN"))
                && args.len() == 1 =>
        {
            if !matches!(
                &args[0],
                Expr::Ref { .. }
                    | Expr::Range { .. }
                    | Expr::RowRange { .. }
                    | Expr::ColumnRange { .. }
            ) {
                return None;
            }
            let area = as_area(&args[0], ctx)?;
            let count = if name.eq_ignore_ascii_case("ROW") {
                area.rows
            } else {
                area.cols
            };
            if count != 1 {
                return None;
            }
            Some(if array {
                crate::array::nodes(&args[0])
            } else {
                0
            })
        }
        _ => None,
    }
}

/// SMALL/LARGE of matching positions, with the materialized call's headroom.
pub(crate) fn nth_match(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    largest: bool,
    array: bool,
) -> Option<CellValue> {
    if ctx.is_settling() || ctx.watches_reads() || ctx.exhausted() || args.len() != 2 {
        return None;
    }
    #[cfg(test)]
    if !ctx.criteria_index_enabled() {
        return None;
    }
    let Expr::FuncCall {
        name,
        args: branches,
        ..
    } = &args[0]
    else {
        return None;
    };
    if !name.eq_ignore_ascii_case("IF") || !(2..=3).contains(&branches.len()) {
        return None;
    }
    let otherwise = match branches.get(2) {
        None | Some(Expr::Bool(false)) => 0,
        Some(Expr::Text(value)) => value.len() as u64,
        _ => return None,
    };
    let mut plan = Plan {
        criteria: Vec::new(),
        values: None,
    };
    if !matches!(
        &branches[0],
        Expr::Binary {
            op: BinaryOp::Eq,
            ..
        }
    ) {
        return None;
    }
    factors(&branches[0], ctx, &mut plan)?;
    let [(area, key_expr)] = plan.criteria.as_slice() else {
        return None;
    };
    let area = *area;
    let len = area.rows.checked_mul(area.cols)?;
    if len <= 1
        || len > crate::array::MAX_ARRAY_CELLS
        || ctx
            .criteria_cache
            .borrow()
            .unusable
            .contains(&range_key(area))
    {
        return None;
    }
    let positions = position_plan(&branches[1], area, ctx)?;
    if positions.slope != 1 {
        return None;
    }
    let key_cost = u64::from(plain_area(key_expr, ctx).is_some());
    let comparison_cost = (len as u64).checked_mul(2)?.checked_add(key_cost)?;
    let if_cost = len as u64;
    let mut cost = comparison_cost
        .checked_add(if_cost)?
        .checked_add(positions.cost)?
        .checked_add(rank_cost(&args[1], ctx, false)?)?;
    if array {
        cost = cost
            .checked_add(rank_cost(&args[1], ctx, true)?)?
            .checked_add(args.iter().map(crate::array::nodes).sum::<u64>())?;
    }
    ctx.try_indexed(|| {
        let remaining = ctx.remaining_cells();
        let key = {
            let _scope = ctx.array_scope();
            match evaluate_array(key_expr, ctx) {
                Value::Scalar(CellValue::Empty) => None,
                Value::Scalar(value) => Some(Key::of(&value)?),
                _ => return None,
            }
        };
        let spent = remaining.checked_sub(ctx.remaining_cells())?;
        if !ctx.can_consume(cost.checked_sub(spent)?) {
            return None;
        }
        if array {
            match evaluate_array(&args[1], ctx) {
                Value::Scalar(_) => {}
                Value::Array(value) if (value.rows(), value.cols()) == (1, 1) => {}
                _ => return None,
            }
        }
        let k = super::nth_int(args, ctx, 1).ok()?;
        let cached = ctx
            .criteria_cache
            .borrow()
            .ranges
            .contains_key(&range_key(area));
        let build_cost = if cached {
            0
        } else {
            (read_rows(area, ctx) as u64).checked_mul(area.cols as u64)?
        };
        let lookup_cost = 1 + step_units(u64::from(len.ilog2()) + 2);
        let spent = remaining.checked_sub(ctx.remaining_cells())?;
        if spent.checked_add(build_cost)?.checked_add(lookup_cost)? > cost
            || !ctx.can_consume(build_cost.checked_add(lookup_cost)?)
        {
            return None;
        }
        let range = indexed_range(area, ctx)?;
        let matches = Matches::new(&range, key.as_ref());
        let text = range
            .text_bytes
            .checked_add(otherwise.checked_mul((len - matches.len()) as u64 + 1)?)?;
        if !ctx.can_consume_text(text) || !ctx.consume_cells(lookup_cost) {
            return None;
        }
        if k < 1 || k as u64 > matches.len() as u64 {
            return Some(err(ErrorValue::Num));
        }
        let rank = if largest {
            matches.len() - k as usize
        } else {
            k as usize - 1
        };
        let offset = matches.nth(rank)?;
        let first = if area.cols == 1 {
            area.start.row
        } else {
            area.start.col
        };
        Some(num(positions
            .value
            .at(f64::from(first) + offset as f64 + 1.0)?))
    })
}

pub(super) fn sumproduct(expr: &Expr, ctx: &EvalContext<'_>, array: bool) -> Option<CellValue> {
    if ctx.is_settling() || ctx.watches_reads() {
        return None;
    }
    #[cfg(test)]
    if !ctx.criteria_index_enabled() {
        return None;
    }
    let mut plan = Plan {
        criteria: Vec::new(),
        values: None,
    };
    factors(expr, ctx, &mut plan)?;
    let values = plan.values?;
    let len = values.rows.checked_mul(values.cols)?;
    if plan.criteria.is_empty()
        || len <= 1
        || len > crate::array::MAX_ARRAY_CELLS
        || plan
            .criteria
            .iter()
            .any(|(area, _)| (area.rows, area.cols) != (values.rows, values.cols))
    {
        return None;
    }
    {
        let cache = ctx.criteria_cache.borrow();
        let key = range_key(values);
        if cache.unusable.contains(&key)
            || cache.non_numeric.contains(&key)
            || plan
                .criteria
                .iter()
                .any(|(area, _)| cache.unusable.contains(&range_key(*area)))
        {
            return None;
        }
    }
    // the index replaces only a SUMPRODUCT the streamed path would run now:
    // it needs the same headroom and never charges more
    let (streamed_cost, text) = super::math::criteria_streamed_cost(expr, ctx, array)?;
    if !ctx.can_consume(streamed_cost) || !ctx.can_consume_text(text) {
        return None;
    }
    ctx.try_indexed(|| probe(&plan.criteria, values, streamed_cost, ctx))
}

fn probe(
    criteria: &[(Area, &Expr)],
    values: Area,
    cost_limit: u64,
    ctx: &EvalContext<'_>,
) -> Option<CellValue> {
    let remaining = ctx.remaining_cells();
    // keys are literals or single cells, read before any range so a key the
    // index cannot use never leaves a range read and rolled back
    let mut keys = Vec::with_capacity(criteria.len());
    for (_, expr) in criteria {
        let value = {
            let _scope = ctx.array_scope();
            if let Some(area) = plain_area(expr, ctx) {
                if (area.rows, area.cols) != (1, 1) {
                    return None;
                }
                area.get_ref(ctx, 0, 0).ok()?.into_owned()
            } else {
                match evaluate_array(expr, ctx) {
                    Value::Scalar(value) => value,
                    _ => return None,
                }
            }
        };
        keys.push(Key::of(&value)?);
    }
    let values_cached = ctx
        .criteria_cache
        .borrow()
        .ranges
        .contains_key(&range_key(values));
    // refuse before reading anything when the ranges together are
    // unaffordable, so a fallback never reads ranges it does not charge
    let mut unbuilt: Vec<RangeKey> = Vec::with_capacity(criteria.len() + 1);
    let mut build_cost = 0u64;
    for area in criteria.iter().map(|(area, _)| *area).chain([values]) {
        let key = range_key(area);
        if unbuilt.contains(&key) || ctx.criteria_cache.borrow().ranges.contains_key(&key) {
            continue;
        }
        let read_rows = read_rows(area, ctx) as u64;
        build_cost = build_cost.checked_add(read_rows.checked_mul(area.cols as u64)?)?;
        unbuilt.push(key);
    }
    if !ctx.can_consume(build_cost) {
        return None;
    }
    let mut ranges = Vec::with_capacity(criteria.len());
    for (area, _) in criteria {
        ranges.push(indexed_range(*area, ctx)?);
    }
    let values = indexed_range(values, ctx)?;
    let numbers = values.numbers.as_ref()?;
    // A newly built value range has already paid for every cell it read.
    let prepaid_values = !values_cached && values.read_cells == numbers.len();
    let mut matches = Vec::with_capacity(criteria.len());
    for (key, range) in keys.into_iter().zip(&ranges) {
        matches.push(Matches::new(range, Some(&key)));
    }
    matches.sort_by_key(Matches::len);
    let first = matches.first()?;
    let steps = (first.len() as u64).checked_mul(matches.len() as u64)?;
    let value_cost = if prepaid_values {
        0
    } else {
        first.len() as u64
    };
    let cost = step_units(steps).checked_add(value_cost)?;
    let spent = remaining.checked_sub(ctx.remaining_cells())?;
    if spent.checked_add(cost)? > cost_limit {
        return None;
    }
    if !ctx.consume_cells(step_units(steps)) {
        return None;
    }
    let mut posting = first.posting.iter().peekable();
    let mut blanks = first.blanks.iter().peekable();
    let read = std::iter::from_fn(|| match (posting.peek(), blanks.peek()) {
        (Some(a), Some(b)) if a < b => posting.next(),
        (Some(_), Some(_)) | (None, Some(_)) => blanks.next(),
        (Some(_), None) => posting.next(),
        (None, None) => None,
    });
    // rows past the first range's used rows are blank there and come last
    let tail_start = first.row_keys.len();
    let tail = tail_start..tail_start + first.blank_tail;
    let mut total = 0.0;
    for row in read.copied().chain(tail) {
        if matches[1..].iter().all(|other| other.contains(row)) {
            if !prepaid_values && !ctx.consume_cells(1) {
                return None;
            }
            total += numbers.get(row).copied().unwrap_or(0.0);
        }
    }
    Some(num(total))
}

struct Matches<'a> {
    posting: &'a [usize],
    blanks: &'a [usize],
    row_keys: &'a [u32],
    ids: [Option<u32>; 3],
    matches_blank: bool,
    blank_tail: usize,
}

impl<'a> Matches<'a> {
    fn new(range: &'a IndexedRange, key: Option<&Key>) -> Self {
        let posting = key.and_then(|key| range.postings.get(key));
        let matches_blank = key.is_none_or(Key::matches_blank);
        let ids = match key {
            Some(_) => [posting.map(|posting| posting.id), None, None],
            None => [Key::Number(0), Key::Text(String::new()), Key::Bool(false)]
                .map(|key| range.postings.get(&key).map(|posting| posting.id)),
        };
        Self {
            posting: if key.is_none() {
                &range.blank_keys
            } else {
                posting.map_or(&[], |posting| posting.rows.as_slice())
            },
            blanks: if matches_blank { &range.blanks } else { &[] },
            row_keys: &range.row_keys,
            ids,
            matches_blank,
            blank_tail: if matches_blank { range.blank_tail } else { 0 },
        }
    }

    /// select from two sorted postings and their implicit blank tail.
    fn nth(&self, rank: usize) -> Option<usize> {
        let explicit = self.posting.len().checked_add(self.blanks.len())?;
        if rank >= explicit {
            return (rank < self.len()).then(|| self.row_keys.len() + rank - explicit);
        }
        let (a, b) = if self.posting.len() <= self.blanks.len() {
            (self.posting, self.blanks)
        } else {
            (self.blanks, self.posting)
        };
        let count = rank + 1;
        let mut low = count.saturating_sub(b.len());
        let mut high = count.min(a.len());
        while low <= high {
            let i = low + (high - low) / 2;
            let j = count - i;
            if i > 0 && j < b.len() && a[i - 1] > b[j] {
                high = i - 1;
            } else if j > 0 && i < a.len() && b[j - 1] > a[i] {
                low = i + 1;
            } else {
                return match (i.checked_sub(1), j.checked_sub(1)) {
                    (Some(i), Some(j)) => Some(a[i].max(b[j])),
                    (Some(i), None) => Some(a[i]),
                    (None, Some(j)) => Some(b[j]),
                    _ => None,
                };
            }
        }
        None
    }

    fn len(&self) -> usize {
        self.posting.len() + self.blanks.len() + self.blank_tail
    }

    fn contains(&self, row: usize) -> bool {
        // rows past this range's used rows are blank
        let id = self.row_keys.get(row).copied().unwrap_or(0);
        self.ids.contains(&Some(id)) || (self.matches_blank && id == 0)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::eval::{EvaluationBudget, compare, evaluate};
    use xlsx_model::{Cell, Sheet, Workbook};

    #[test]
    fn canonical_keys_match_scalar_equality() {
        let mut values = vec![
            CellValue::Empty,
            CellValue::Bool { value: false },
            CellValue::Bool { value: true },
        ];
        for value in [
            -5.0,
            -0.0,
            0.0,
            5.0,
            0.3,
            0.1 + 0.2,
            0.7,
            0.7 + 1e-15,
            45_000.000_011_574,
            f64::MIN_POSITIVE,
            f64::MAX,
        ] {
            values.push(CellValue::Number { value });
        }
        for value in [
            "", "5", "Apple", "APPLE", "İ", "i\u{307}", "Σ", "σ", "ς", "[a]", "[A]",
        ] {
            values.push(CellValue::Text {
                value: value.into(),
            });
        }
        for a in &values {
            for b in &values {
                let indexed = match (Key::of(a), Key::of(b)) {
                    (Some(a), Some(b)) => a == b,
                    (Some(key), None) | (None, Some(key)) => key.matches_blank(),
                    (None, None) => true,
                };
                let equal = compare(BinaryOp::Eq, a, b) == CellValue::Bool { value: true };
                assert_eq!(indexed, equal, "{a:?} {b:?}");
            }
        }
    }

    fn small_workbook() -> Workbook {
        let mut sheet = Sheet::new("Data");
        for row in 0..3 {
            for col in 0..2 {
                sheet.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        value: CellValue::Number { value: 5.0 },
                        ..Cell::default()
                    },
                );
            }
        }
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        wb
    }

    #[test]
    fn ranges_with_different_used_rows_match_the_existing_path() {
        // Keys uses 1,000 rows and Vals 1,600, so Keys!A1:A1600 ends in a blank tail
        let mut keys = Sheet::new("Keys");
        for row in 0..1_000 {
            if row % 100 != 50 {
                keys.set_cell(
                    CellRef::new(row, 0),
                    Cell {
                        value: num(row as f64),
                        ..Cell::default()
                    },
                );
            }
        }
        let mut vals = Sheet::new("Vals");
        for row in 0..1_600 {
            let key = if row % 200 == 0 {
                "x".to_string()
            } else {
                format!("k{row}")
            };
            for (col, value) in [
                (0, num((row % 7) as f64)),
                (1, CellValue::Text { value: key }),
            ] {
                vals.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        value,
                        ..Cell::default()
                    },
                );
            }
        }
        let mut wb = Workbook::default();
        wb.sheets.extend([keys, vals]);
        for argument in [
            "(Vals!B1:B1600=\"x\")*Keys!A1:A1600",
            "(Keys!A1:A1600=\"\")*(Vals!B1:B1600=\"x\")*Vals!A1:A1600",
            "(Keys!A1:A1600=\"\")*Vals!A1:A1600",
        ] {
            let ctx = EvalContext::new(&wb, SheetId(0));
            let indexed = sumproduct(&crate::parse_formula(argument).unwrap(), &ctx, false);
            let fallback = crate::parse_formula(&format!("SUMPRODUCT(({argument})+0)")).unwrap();
            let expected = crate::eval::evaluate(&fallback, &EvalContext::new(&wb, SheetId(0)));
            if argument.starts_with("(Vals") {
                assert_eq!(indexed, Some(num(2_000.0)));
            }
            if let Some(indexed) = indexed {
                assert_eq!(indexed, expected, "{argument}");
            }
        }
    }

    #[test]
    fn criteria_index_unread_million_row_tail_uses_only_read_entries() {
        let mut wb = small_workbook();
        wb.sheets[0].set_cell(
            CellRef::new(9, 0),
            Cell {
                value: num(5.0),
                ..Cell::default()
            },
        );
        let ctx = EvalContext::new(&wb, SheetId(0));
        let area = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 0),
            rows: 1_000_000,
            cols: 1,
        };
        // the unread rows are one count, not an entry per row
        let range = indexed_range(area, &ctx).unwrap();
        assert_eq!(range.blank_tail, 999_990);
        assert_eq!(range.row_keys.len(), 10);
        assert_eq!(range.numbers.as_ref().unwrap().len(), 10);
        assert_eq!(range.read_cells, 10);
    }

    #[test]
    fn criteria_ranges_are_charged_once_per_pass() {
        let wb = small_workbook();
        let budget = Rc::new(EvaluationBudget::new(100));
        let area = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 0),
            rows: 3,
            cols: 1,
        };
        let first = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        assert!(indexed_range(area, &first).is_some());
        assert_eq!(budget.remaining(), 97);
        let second = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        assert!(indexed_range(area, &second).is_some());
        assert_eq!(budget.remaining(), 97);
    }

    #[test]
    fn refused_plans_restore_budget_and_cache_before_fallback() {
        let wb = small_workbook();
        for limit in [2, 100] {
            for source in [
                "(A1:A3=C1)*B1:B3",
                "(A1:A3=1/0)*B1:B3",
                "(A1:A3={5;5;5})*B1:B3",
            ] {
                let budget = Rc::new(EvaluationBudget::new(limit));
                let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
                let expr = crate::parse_formula(source).unwrap();
                assert!(sumproduct(&expr, &ctx, false).is_none(), "{source}");
                assert_eq!(budget.remaining(), limit);
                assert!(!budget.refused());
                assert!(!ctx.exhausted());
                assert!(ctx.criteria_cache.borrow().ranges.is_empty());
            }
        }
    }

    #[test]
    fn single_cell_shapes_keep_the_existing_path() {
        let wb = small_workbook();
        let budget = Rc::new(EvaluationBudget::new(100));
        let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        for source in ["(A1:A1=5)*B1:B1", "(A1=5)*(A2=5)*B3"] {
            let expr = crate::parse_formula(source).unwrap();
            assert!(sumproduct(&expr, &ctx, false).is_none(), "{source}");
        }
        assert_eq!(budget.remaining(), 100);
        assert!(ctx.criteria_cache.borrow().ranges.is_empty());
    }

    #[test]
    fn expensive_probe_falls_back_without_caching_a_refusal() {
        let wb = small_workbook();
        let budget = Rc::new(EvaluationBudget::new(1_000));
        let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        let expensive = crate::parse_formula("(A1:A1000=0)*B1:B1000").unwrap();
        assert!(sumproduct(&expensive, &ctx, false).is_none());
        assert_eq!(budget.remaining(), 1_000);
        assert!(!budget.refused());
        assert!(ctx.criteria_cache.borrow().ranges.is_empty());
        assert!(ctx.criteria_cache.borrow().unusable.is_empty());
        assert!(ctx.criteria_cache.borrow().non_numeric.is_empty());
        let selective = crate::parse_formula("(A1:A1000=6)*B1:B1000").unwrap();
        assert_eq!(sumproduct(&selective, &ctx, false), Some(num(0.0)));
    }

    struct CountingProvider {
        workbook: Workbook,
        reads: std::cell::Cell<usize>,
    }

    impl xlsx_model::CellProvider for CountingProvider {
        fn value(&self, sheet: SheetId, at: CellRef) -> CellValue {
            self.reads.set(self.reads.get() + 1);
            self.workbook.value(sheet, at)
        }

        fn formula(&self, sheet: SheetId, at: CellRef) -> Option<&str> {
            self.reads.set(self.reads.get() + 1);
            self.workbook.formula(sheet, at)
        }

        fn sheet_id(&self, name: &str) -> Option<SheetId> {
            self.workbook.sheet_id(name)
        }
    }

    #[test]
    fn unindexable_ranges_survive_rollback_without_repeated_reads() {
        use xlsx_model::ErrorValue;

        for cell in [
            Cell {
                value: CellValue::Error {
                    value: ErrorValue::Div0,
                },
                ..Cell::default()
            },
            Cell {
                value: CellValue::Number {
                    value: f64::INFINITY,
                },
                ..Cell::default()
            },
            Cell {
                value: CellValue::Text {
                    value: "bad".into(),
                },
                ..Cell::default()
            },
            Cell {
                value: CellValue::Bool { value: false },
                ..Cell::default()
            },
        ] {
            let mut wb = small_workbook();
            wb.sheets[0].set_cell(CellRef::new(2, 1), cell);
            let provider = CountingProvider {
                workbook: wb,
                reads: std::cell::Cell::new(0),
            };
            let budget = Rc::new(EvaluationBudget::new(100));
            let expr = crate::parse_formula("(A1:A3=5)*B1:B3").unwrap();
            let first = EvalContext::with_budget(&provider, SheetId(0), Rc::clone(&budget));
            assert!(sumproduct(&expr, &first, false).is_none());
            assert_eq!(budget.remaining(), 100);
            assert!(first.criteria_cache.borrow().ranges.is_empty());
            let reads = provider.reads.get();
            assert!(reads > 0);
            let second = EvalContext::with_budget(&provider, SheetId(0), Rc::clone(&budget));
            assert!(sumproduct(&expr, &second, false).is_none());
            assert_eq!(provider.reads.get(), reads);
            assert_eq!(budget.remaining(), 100);
            assert!(!budget.refused());
        }
    }

    #[test]
    fn non_numeric_value_refusal_still_allows_criteria_use() {
        let mut wb = small_workbook();
        wb.sheets[0].set_cell(
            CellRef::new(2, 1),
            Cell {
                value: CellValue::Text { value: "x".into() },
                ..Cell::default()
            },
        );
        let budget = Rc::new(EvaluationBudget::new(100));
        let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        let refused = crate::parse_formula("(A1:A3=5)*B1:B3").unwrap();
        assert!(sumproduct(&refused, &ctx, false).is_none());
        assert_eq!(budget.remaining(), 100);
        let accepted = crate::parse_formula("(B1:B3=\"x\")*A1:A3").unwrap();
        assert_eq!(sumproduct(&accepted, &ctx, false), Some(num(5.0)));
    }

    #[test]
    fn spill_refusal_is_remembered_across_rollback() {
        let mut wb = small_workbook();
        let start = CellRef::new(0, 1);
        wb.sheets[0].set_cell(
            start,
            Cell {
                formula: Some("SEQUENCE(3)".into()),
                ..Cell::default()
            },
        );
        wb.sheets[0].set_array_formula(start, CellRange::new(start, CellRef::new(2, 1)));
        let graph = crate::graph::DepGraph::build(&wb);
        let budget = Rc::new(EvaluationBudget::new(100));
        let mut ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        ctx.spill_index = Some(&graph);
        let expr = crate::parse_formula("(A1:A3=5)*B1:B3").unwrap();
        assert!(sumproduct(&expr, &ctx, false).is_none());
        assert_eq!(ctx.criteria_cache.borrow().unusable.len(), 1);
        assert!(ctx.criteria_cache.borrow().ranges.is_empty());
        assert_eq!(budget.remaining(), 100);
        assert!(sumproduct(&expr, &ctx, false).is_none());
        assert_eq!(budget.remaining(), 100);
    }

    #[test]
    fn pending_formula_refusal_does_not_poison_final_range() {
        let mut wb = small_workbook();
        let at = CellRef::new(2, 1);
        wb.sheets[0].set_cell(
            at,
            Cell {
                formula: Some("2+3".into()),
                value: num(5.0),
                ..Cell::default()
            },
        );
        let graph = crate::graph::DepGraph::build(&wb);
        let budget = Rc::new(EvaluationBudget::new(100));
        budget
            .pending_formulas
            .borrow_mut()
            .insert((SheetId(0), at));
        let mut ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        ctx.spill_index = Some(&graph);
        let area = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 1),
            rows: 3,
            cols: 1,
        };
        assert!(ctx.try_indexed(|| indexed_range(area, &ctx)).is_none());
        assert_eq!(budget.remaining(), 100);
        assert!(ctx.criteria_cache.borrow().unusable.is_empty());
        budget
            .pending_formulas
            .borrow_mut()
            .remove(&(SheetId(0), at));
        assert!(indexed_range(area, &ctx).is_some());
        assert_eq!(budget.remaining(), 97);
    }

    #[test]
    fn scheduled_spill_round_drops_and_refuses_formula_indexes_only_for_this_round() {
        let mut wb = small_workbook();
        let at = CellRef::new(2, 1);
        wb.sheets[0].set_cell(
            at,
            Cell {
                formula: Some("2+3".into()),
                value: num(5.0),
                ..Cell::default()
            },
        );
        let graph = crate::graph::DepGraph::build(&wb);
        let budget = Rc::new(EvaluationBudget::new(100));
        let mut ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        ctx.spill_index = Some(&graph);
        let values = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 1),
            rows: 3,
            cols: 1,
        };
        let constants = Area {
            start: CellRef::new(0, 0),
            ..values
        };
        assert!(indexed_range(values, &ctx).is_some());
        budget.schedule_spill_round();
        assert!(!ctx.criteria_cache.borrow().covers(SheetId(0), at));
        assert!(ctx.try_indexed(|| indexed_range(values, &ctx)).is_none());
        assert!(ctx.criteria_cache.borrow().unusable.is_empty());
        assert!(indexed_range(constants, &ctx).is_some());
        let remaining = budget.remaining();
        budget.schedule_spill_round();
        assert!(indexed_range(constants, &ctx).is_some());
        assert_eq!(budget.remaining(), remaining);
        budget.begin_spill_round();
        assert!(indexed_range(values, &ctx).is_some());
    }

    #[test]
    fn coverage_tracks_disjoint_keys_edges_and_merged_overlaps() {
        let mut cache = CriteriaCache::default();
        for i in 0..2_000 {
            let start = i * 5 + 1;
            cache.insert_unusable((SheetId(0), start, 3, 3, 1));
            cache.insert_non_numeric((SheetId(1), 7, start, 1, 3));
        }
        for i in 0..2_000 {
            let start = i * 5 + 1;
            for offset in 0..5 {
                assert_eq!(
                    cache
                        .coverage
                        .contains(SheetId(0), CellRef::new(start + offset, 3)),
                    offset < 3,
                );
                assert_eq!(
                    cache
                        .coverage
                        .contains(SheetId(1), CellRef::new(7, start + offset)),
                    offset < 3,
                );
            }
        }
        assert!(!cache.coverage.contains(SheetId(0), CellRef::new(0, 3)));
        assert!(!cache.coverage.contains(SheetId(1), CellRef::new(7, 0)));
        assert!(!cache.coverage.contains(SheetId(2), CellRef::new(1, 3)));
        assert!(!cache.coverage.contains(SheetId(0), CellRef::new(1, 4)));
        assert!(!cache.coverage.contains(SheetId(1), CellRef::new(8, 1)));
        cache.insert_unusable((SheetId(0), 2, 3, 9_997, 1));
        cache.insert_non_numeric((SheetId(1), 7, 2, 1, 9_997));
        assert_eq!(cache.coverage.columns[&(SheetId(0), 3)].len(), 1);
        assert_eq!(cache.coverage.rows[&(SheetId(1), 7)].len(), 1);
        cache.invalidate(SheetId(2), CellRef::new(2, 3));
        assert!(!cache.unusable.is_empty());
        cache.invalidate(SheetId(0), CellRef::new(2, 3));
        assert!(cache.unusable.is_empty());
        assert!(cache.non_numeric.is_empty());
        assert!(cache.coverage.columns.is_empty());
        assert!(cache.coverage.rows.is_empty());
    }

    #[test]
    fn rollback_preserves_coverage_of_kept_keys() {
        let wb = small_workbook();
        let ctx = EvalContext::new(&wb, SheetId(0));
        let kept = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 0),
            rows: 3,
            cols: 1,
        };
        assert!(indexed_range(kept, &ctx).is_some());
        let checkpoint = ctx.criteria_cache.borrow().checkpoint();
        let rolled_back = Area {
            start: CellRef::new(1, 0),
            rows: 3,
            ..kept
        };
        assert!(indexed_range(rolled_back, &ctx).is_some());
        let mut cache = ctx.criteria_cache.borrow_mut();
        cache.restore(checkpoint);
        assert!(cache.ranges.contains_key(&range_key(kept)));
        assert!(!cache.ranges.contains_key(&range_key(rolled_back)));
        for row in 0..3 {
            assert!(cache.coverage.contains(SheetId(0), CellRef::new(row, 0)));
        }
        assert!(cache.coverage.contains(SheetId(0), CellRef::new(3, 0)));
        assert!(!cache.covers(SheetId(0), CellRef::new(3, 0)));
        cache.invalidate(SheetId(0), CellRef::new(0, 0));
        assert!(cache.ranges.is_empty());
    }

    #[test]
    fn budget_refusal_does_not_poison_range_after_refund() {
        let wb = small_workbook();
        let budget = Rc::new(EvaluationBudget::new(100));
        let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
        let area = Area {
            sheet: SheetId(0),
            start: CellRef::new(0, 0),
            rows: 3,
            cols: 1,
        };
        assert!(
            ctx.try_indexed(|| {
                assert!(ctx.consume_cells(98));
                indexed_range(area, &ctx)
            })
            .is_none()
        );
        assert_eq!(budget.remaining(), 100);
        assert!(ctx.criteria_cache.borrow().unusable.is_empty());
        assert!(indexed_range(area, &ctx).is_some());
        assert_eq!(budget.remaining(), 97);
    }

    #[test]
    fn literal_and_single_cell_keys_use_the_index_and_computed_keys_do_not() {
        let wb = small_workbook();
        for source in ["(B1=A1:A3)*B1:B3", "(A1:A3=5)*B1:B3", "--(A1:A3=B1)*B1:B3"] {
            let ctx = EvalContext::new(&wb, SheetId(0));
            let expr = crate::parse_formula(source).unwrap();
            assert_eq!(sumproduct(&expr, &ctx, false), Some(num(15.0)), "{source}");
        }
        for source in [
            "(A1:A3=2+3)*B1:B3",
            "--(A1:A3=ABS(-5))*B1:B3",
            "(A1:A3=+B1)*B1:B3",
            "(A1:A3=B1:B3)*B1:B3",
        ] {
            let ctx = EvalContext::new(&wb, SheetId(0));
            let expr = crate::parse_formula(source).unwrap();
            assert_eq!(sumproduct(&expr, &ctx, false), None, "{source}");
            assert!(ctx.criteria_cache.borrow().ranges.is_empty());
        }
    }

    /// one row per shape where the index and the plain path could disagree.
    /// every row weighs its own power of two, so a sum names the rows it took.
    #[test]
    fn the_index_takes_the_rows_the_operator_takes() {
        let number = |value: f64| CellValue::Number { value };
        let text = |value: &str| CellValue::Text {
            value: value.into(),
        };
        let shapes = [
            number(0.1 * 3.0),
            number(0.3),
            number(0.300_000_000_000_001),
            number(-0.1 * 3.0),
            number(-0.3),
            number(1.0 / 3.0),
            number(0.333_333_333_333_333),
            number(45_000.0),
            number(45_000.0 + 1.0 / 86_400.0),
            number(45_000.0 + 2.0 / 86_400.0),
            number(1_000_000_000_000.01),
            number(1_000_000_000_000.02),
            number(9_007_199_254_740_992.0),
            number(0.0),
            number(-0.0),
            number(1.0),
            text("0.3"),
            text("Apple"),
            text("APPLE"),
            text(""),
            CellValue::Bool { value: true },
            CellValue::Bool { value: false },
            CellValue::Empty,
        ];
        let weight = |row: usize| (1u32 << row) as f64;
        let mut sheet = Sheet::new("Data");
        for (row, value) in shapes.iter().enumerate() {
            for (col, value) in [(0, value.clone()), (1, number(weight(row)))] {
                let cell = Cell {
                    value,
                    ..Cell::default()
                };
                sheet.set_cell(CellRef::new(row as u32, col), cell);
            }
        }
        let source = format!("(A1:A{0}=D1)*B1:B{0}", shapes.len());
        let whole = crate::parse_formula(&format!("SUMPRODUCT({source})")).unwrap();
        let source = crate::parse_formula(&source).unwrap();
        let small = format!("SMALL(IF(A1:A{0}=D1,ROW(A1:A{0})),1)", shapes.len());
        let small = crate::parse_formula(&small).unwrap();
        for key in &shapes {
            let mut wb = Workbook::default();
            wb.sheets.push(sheet.clone());
            let cell = Cell {
                value: key.clone(),
                ..Cell::default()
            };
            wb.sheets[0].set_cell(CellRef::new(0, 3), cell);
            let taken = (0..shapes.len()).filter(|&row| {
                compare(BinaryOp::Eq, &shapes[row], key) == CellValue::Bool { value: true }
            });
            let expected = num(taken.map(weight).sum());

            let budget = EvaluationBudget::new(10_000_000);
            budget.criteria_index_enabled.set(false);
            let plain = EvalContext::with_budget(&wb, SheetId(0), Rc::new(budget));
            assert_eq!(evaluate(&whole, &plain), expected, "plain {key:?}");

            let ctx = EvalContext::new(&wb, SheetId(0));
            let indexed = (*key != CellValue::Empty).then_some(expected);
            assert_eq!(sumproduct(&source, &ctx, false), indexed, "index {key:?}");

            // SMALL(IF(range=x,ROW(range)),1), the other reader of the index
            let first = (0..shapes.len()).find(|&row| {
                compare(BinaryOp::Eq, &shapes[row], key) == CellValue::Bool { value: true }
            });
            let first = first.map(|row| num((row + 1) as f64));
            let Expr::FuncCall { args, .. } = &small else {
                panic!("{small:?}")
            };
            let ctx = EvalContext::new(&wb, SheetId(0));
            assert_eq!(nth_match(args, &ctx, false, true), first, "small {key:?}");
        }
    }

    #[test]
    fn indexed_probes_charge_builds_once_and_stay_far_below_recalc_limit() {
        let mut sheet = Sheet::new("Data");
        for row in 0..20_000 {
            for col in 0..4 {
                let value = match col {
                    0 => CellValue::Text {
                        value: format!("a{}", row % 100),
                    },
                    1 => CellValue::Text {
                        value: format!("b{}", row % 37),
                    },
                    2 => CellValue::Number {
                        value: (row % 13) as f64,
                    },
                    _ => CellValue::Number {
                        value: (row % 17) as f64 / 8.0,
                    },
                };
                sheet.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        value,
                        ..Cell::default()
                    },
                );
            }
        }
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let budget = Rc::new(EvaluationBudget::new(10_000_000));
        for key in 0..1_500 {
            let expr = crate::parse_formula(&format!(
                "(A1:A20000=\"a{}\")*(B1:B20000=\"b{}\")*(C1:C20000={})*D1:D20000",
                key % 100,
                key % 37,
                key % 13
            ))
            .unwrap();
            let ctx = EvalContext::with_budget(&wb, SheetId(0), Rc::clone(&budget));
            assert!(sumproduct(&expr, &ctx, false).is_some());
            assert_eq!(ctx.criteria_cache.borrow().ranges.len(), 4);
        }
        assert!(!budget.refused());
        assert!(budget.remaining() > 5_000_000, "{}", budget.remaining());
    }
}
