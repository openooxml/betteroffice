use xlsx_calc::lexer::MAX_FORMULA_BYTES;
use xlsx_calc::parser::{Expr, parse_formula_for_rewrite};
use xlsx_calc::{ColumnRange, RowRange};
use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::sheet_qualifier::sheet_names_equal;
use xlsx_model::{
    CellRange, CellRef, DataValidationEdit, DataValidationOperator, DataValidationRule,
    DataValidationType, Sheet, SheetId, Workbook,
};

use crate::apply::move_axis;
use crate::remap::ProposalSheets;
use crate::{Op, OpError};

/// The most validation edits one sheet takes in a session.
pub const MAX_DATA_VALIDATION_EDITS: usize = 10_000;
/// The longest formula or typed list a new rule takes, in UTF-16 units.
const MAX_RULE_TEXT: usize = 255;
const MAX_TITLE: usize = 32;
const MAX_MESSAGE: usize = 255;

fn invalid(message: impl Into<String>) -> OpError {
    OpError::InvalidDataValidation(format!("invalid data validation: {}", message.into()))
}

fn units(text: &str) -> usize {
    text.encode_utf16().count()
}

fn xml_text(text: &str) -> bool {
    text.chars().all(|ch| {
        matches!(ch, '\t' | '\n' | '\r') || (ch >= ' ' && ch != '\u{fffe}' && ch != '\u{ffff}')
    })
}

/// Whether the parts of `rule` belong together and are writable, without
/// reading its formulas.
#[doc(hidden)]
pub fn check_data_validation(rule: &DataValidationRule) -> Result<(), OpError> {
    let kind = rule.kind;
    let list = kind == DataValidationType::List;
    if rule.operator.is_some() != kind.compares() {
        return Err(invalid(if kind.compares() {
            format!("a {} rule needs an operator", kind.as_str())
        } else {
            format!("a {} rule takes no operator", kind.as_str())
        }));
    }
    if !list && !rule.values.is_empty() {
        return Err(invalid("only a list rule takes values"));
    }
    if list && rule.values.is_empty() == rule.formula1.is_none() {
        return Err(invalid(
            "a list rule needs either values or a range in formula1",
        ));
    }
    if !list && rule.formula1.is_some() != (kind != DataValidationType::Any) {
        return Err(invalid(if rule.formula1.is_none() {
            format!("a {} rule needs formula1", kind.as_str())
        } else {
            "an any rule takes no formula".into()
        }));
    }
    let two = rule
        .operator
        .is_some_and(DataValidationOperator::has_two_bounds);
    if rule.formula2.is_some() != two {
        return Err(invalid(if two {
            "between and notBetween need formula2"
        } else {
            "only between and notBetween take formula2"
        }));
    }
    for value in &rule.values {
        if value.trim().is_empty() || value.contains([',', '\n', '\r']) {
            return Err(invalid(
                "a list value cannot be empty or hold a comma or line break; put such values in cells and give their range as formula1",
            ));
        }
    }
    if rule
        .values
        .iter()
        .map(|value| units(value) + 1)
        .sum::<usize>()
        > MAX_RULE_TEXT + 1
    {
        return Err(invalid(
            "the values of a list take at most 255 characters together; put longer lists in cells and give their range as formula1",
        ));
    }
    for (name, text, limit) in [
        ("errorTitle", &rule.error_title, MAX_TITLE),
        ("error", &rule.error, MAX_MESSAGE),
        ("promptTitle", &rule.prompt_title, MAX_TITLE),
        ("prompt", &rule.prompt, MAX_MESSAGE),
    ] {
        if text.as_deref().is_some_and(|text| units(text) > limit) {
            return Err(invalid(format!("{name} takes at most {limit} characters")));
        }
    }
    if rule
        .formulas()
        .any(|formula| formula.trim().is_empty() || formula.len() > MAX_FORMULA_BYTES)
    {
        return Err(invalid("a formula cannot be empty or this long"));
    }
    if !rule
        .formulas()
        .chain(&rule.values)
        .chain(&rule.error_title)
        .chain(&rule.error)
        .chain(&rule.prompt_title)
        .chain(&rule.prompt)
        .all(|text| xml_text(text))
    {
        return Err(invalid("a rule cannot hold control characters"));
    }
    Ok(())
}

/// `rule` as the workbook keeps it, once it is one Excel accepts on `sheet`.
#[doc(hidden)]
pub fn authored_data_validation(
    wb: &Workbook,
    sheet: SheetId,
    rule: &DataValidationRule,
) -> Result<DataValidationRule, OpError> {
    let mut rule = rule.clone();
    for text in [
        &mut rule.error_title,
        &mut rule.error,
        &mut rule.prompt_title,
        &mut rule.prompt,
    ] {
        if text.as_deref() == Some("") {
            *text = None;
        }
    }
    for formula in rule.formulas_mut() {
        let text = formula.trim();
        *formula = text.strip_prefix('=').unwrap_or(text).trim().to_owned();
    }
    let list = rule.kind == DataValidationType::List;
    if list {
        if rule.values.is_empty()
            && let Some(Ok(Expr::Text(text))) =
                rule.formula1.as_deref().map(parse_formula_for_rewrite)
        {
            rule.values = text.split(',').map(str::to_owned).collect();
            rule.formula1 = None;
        }
        for value in &mut rule.values {
            *value = value.trim().to_owned();
        }
    } else {
        rule.in_cell_dropdown = true;
    }
    check_data_validation(&rule)?;
    let mut bounds = Vec::new();
    for formula in rule.formulas() {
        if units(formula) > MAX_RULE_TEXT {
            return Err(invalid("a formula takes at most 255 characters"));
        }
        let expr = parse_formula_for_rewrite(formula).map_err(|error| {
            invalid(format!(
                "cannot read formula {formula:?}: {error}{}",
                if list && !formula.contains('[') {
                    "; give typed list entries as values"
                } else {
                    ""
                }
            ))
        })?;
        check_references(wb, &expr)?;
        if list {
            check_list_source(wb, sheet, formula, &expr)?;
        } else if rule.kind != DataValidationType::Custom {
            bounds.push(check_bound(rule.kind, formula, &expr)?);
        }
    }
    if let [Some(low), Some(high)] = bounds[..]
        && low > high
    {
        return Err(invalid("formula1 cannot be larger than formula2"));
    }
    Ok(rule)
}

fn check_references(wb: &Workbook, expr: &Expr) -> Result<(), OpError> {
    let mut result = Ok(());
    visit(expr, &mut |expr| {
        let problem = match expr {
            Expr::TableRef { .. } => Some("a rule cannot name a table; name its cells".to_owned()),
            Expr::ArrayLiteral { .. } => Some("a rule cannot hold an array constant".to_owned()),
            Expr::Ref {
                sheet: Some(name), ..
            }
            | Expr::Range {
                sheet: Some(name), ..
            }
            | Expr::ColumnRange {
                sheet: Some(name), ..
            }
            | Expr::RowRange {
                sheet: Some(name), ..
            }
            | Expr::Name {
                scope: Some(name), ..
            } => {
                if name.contains('[') {
                    Some("a rule cannot refer to another workbook".to_owned())
                } else if !wb
                    .sheets
                    .iter()
                    .any(|sheet| sheet_names_equal(&sheet.name, name))
                {
                    Some(format!(
                        "a rule refers to sheet {name}, which does not exist"
                    ))
                } else {
                    None
                }
            }
            _ => None,
        };
        if let Some(problem) = problem
            && result.is_ok()
        {
            result = Err(invalid(problem));
        }
    });
    result
}

fn check_list_source(
    wb: &Workbook,
    owner: SheetId,
    formula: &str,
    expr: &Expr,
) -> Result<(), OpError> {
    match expr {
        Expr::Range { range, .. }
            if range.start.row != range.end.row && range.start.col != range.end.col =>
        {
            Err(invalid(
                "a list reads its values from one row or one column",
            ))
        }
        Expr::ColumnRange { range, .. } if range.start != range.end => Err(invalid(
            "a list reads its values from one row or one column",
        )),
        Expr::RowRange { range, .. } if range.start != range.end => Err(invalid(
            "a list reads its values from one row or one column",
        )),
        Expr::Name { scope, name } => {
            let scope = match scope {
                Some(scope) => wb
                    .sheets
                    .iter()
                    .position(|sheet| sheet_names_equal(&sheet.name, scope))
                    .map(|index| SheetId(index as u32)),
                None => Some(owner),
            };
            let known = wb.defined_names.iter().any(|defined| {
                (defined.local_sheet.is_none() || defined.local_sheet == scope)
                    && defined.name.to_lowercase() == name.to_lowercase()
            });
            if known {
                Ok(())
            } else {
                Err(invalid(format!(
                    "a list refers to the name {name}, which does not exist; give typed entries as values"
                )))
            }
        }
        Expr::Ref { .. }
        | Expr::Range { .. }
        | Expr::ColumnRange { .. }
        | Expr::RowRange { .. }
        | Expr::RangeJoin { .. }
        | Expr::FuncCall { .. } => Ok(()),
        _ => Err(invalid(format!(
            "a list reads a range, a name or a function that gives one, not {formula}"
        ))),
    }
}

/// The literal value of a bound, once it is one `kind` can compare with.
fn check_bound(
    kind: DataValidationType,
    formula: &str,
    expr: &Expr,
) -> Result<Option<f64>, OpError> {
    let value = match expr {
        Expr::Number(value) => Some(*value),
        Expr::Unary {
            op: xlsx_calc::parser::UnaryOp::Neg,
            expr,
        } => match **expr {
            Expr::Number(value) => Some(-value),
            _ => None,
        },
        _ => None,
    };
    let separated = |separator: char| {
        let mut parts = formula.split(separator);
        parts.clone().count() == 3
            && parts.all(|part| !part.is_empty() && part.bytes().all(|b| b.is_ascii_digit()))
    };
    if kind == DataValidationType::Date && (separated('-') || separated('/')) {
        return Err(invalid(format!(
            "{formula} is a calculation, not a date; write it as DATE(year,month,day)"
        )));
    }
    match expr {
        Expr::Range { .. } | Expr::ColumnRange { .. } | Expr::RowRange { .. } => {
            return Err(invalid("a bound is one value or one cell"));
        }
        Expr::Text(_) | Expr::Bool(_) => {
            return Err(invalid(format!(
                "a {} rule compares with a number, a cell or a formula, not {formula}",
                kind.as_str()
            )));
        }
        _ => {}
    }
    if matches!(
        kind,
        DataValidationType::Whole | DataValidationType::TextLength
    ) && value.is_some_and(|value| value.fract() != 0.0)
    {
        return Err(invalid(format!(
            "a {} rule compares with whole numbers, not {formula}",
            kind.as_str()
        )));
    }
    if kind != DataValidationType::Whole
        && kind != DataValidationType::Decimal
        && value.is_some_and(|value| value < 0.0)
    {
        return Err(invalid(format!(
            "a {} rule cannot compare with {formula}",
            kind.as_str()
        )));
    }
    if kind == DataValidationType::Time && value.is_some_and(|value| value >= 1.0) {
        return Err(invalid(format!(
            "a time is a part of a day below 1, not {formula}; write it as TIME(hour,minute,second)"
        )));
    }
    Ok(value)
}

fn visit(expr: &Expr, see: &mut dyn FnMut(&Expr)) {
    see(expr);
    match expr {
        Expr::Unary { expr, .. } | Expr::Percent(expr) => visit(expr, see),
        Expr::Binary { lhs, rhs, .. } => {
            visit(lhs, see);
            visit(rhs, see);
        }
        Expr::RangeJoin { start, end } => {
            visit(start, see);
            visit(end, see);
        }
        Expr::FuncCall { args, .. } => args.iter().for_each(|arg| visit(arg, see)),
        _ => {}
    }
}

/// `range` with plain corners in order, once it lies on the grid.
#[doc(hidden)]
pub fn data_validation_range(range: CellRange) -> Result<CellRange, OpError> {
    let plain = |cell: CellRef| CellRef::new(cell.row, cell.col);
    let range = CellRange::new(plain(range.start), plain(range.end));
    if range.end.row >= MAX_ROWS || range.end.col >= MAX_COLS {
        return Err(invalid("a data validation range is outside the sheet"));
    }
    Ok(range)
}

/// `edit` on the cells outside `cut`. Each block they form reads its rule from its own first cell,
/// so no later edit meets a reference that only the cells taken away had.
fn without(edit: &DataValidationEdit, cut: CellRange) -> Option<Vec<DataValidationEdit>> {
    if !edit.range.overlaps(&cut) {
        return Some(vec![edit.clone()]);
    }
    let from = edit.range.start;
    let blocks = edit.range.without(cut).into_iter().map(|range| {
        let mut rule = edit.rule.clone();
        for formula in rule.iter_mut().flat_map(DataValidationRule::formulas_mut) {
            *formula = rebased(formula, from, range.start)?;
        }
        Some(DataValidationEdit { range, rule })
    });
    blocks.collect()
}

pub(crate) fn edit_data_validations(
    wb: &mut Workbook,
    sheet: SheetId,
    range: CellRange,
    rule: Option<&DataValidationRule>,
) -> Result<Vec<Op>, OpError> {
    wb.sheet(sheet).ok_or(OpError::SheetNotFound(sheet))?;
    let range = data_validation_range(range)?;
    let rule = rule
        .map(|rule| authored_data_validation(wb, sheet, rule))
        .transpose()?;
    let Sheet {
        name,
        data_validation_edits: edits,
        ..
    } = &mut wb.sheets[sheet.0 as usize];
    let from = edits
        .iter()
        .position(|edit| edit.range.overlaps(&range))
        .unwrap_or(edits.len());
    let mut kept = Vec::with_capacity(edits.len() - from);
    for edit in &edits[from..] {
        kept.extend(without(edit, range).ok_or_else(|| unrewritable(name))?);
    }
    if from + kept.len() >= MAX_DATA_VALIDATION_EDITS {
        return Err(invalid("the sheet has too many data validation edits"));
    }
    let previous = edits.split_off(from);
    edits.extend(kept);
    edits.push(DataValidationEdit { range, rule });
    Ok(vec![Op::SetDataValidations {
        sheet,
        from: from as u32,
        edits: previous,
    }])
}

/// Replaces the edits of `sheet` from the first one that differs, returning
/// the op that puts the old ones back.
pub(crate) fn replace_data_validations(
    wb: &mut Workbook,
    sheet: SheetId,
    from: usize,
    edits: Vec<DataValidationEdit>,
) -> Result<Op, OpError> {
    let current = &mut wb
        .sheet_mut(sheet)
        .ok_or(OpError::SheetNotFound(sheet))?
        .data_validation_edits;
    if from > current.len() || from + edits.len() > MAX_DATA_VALIDATION_EDITS {
        return Err(invalid("data validation edits do not fit the sheet"));
    }
    let previous = current.split_off(from);
    current.extend(edits);
    Ok(Op::SetDataValidations {
        sheet,
        from: from as u32,
        edits: previous,
    })
}

pub(crate) fn unrewritable(sheet: &str) -> OpError {
    OpError::InvalidDataValidation(format!(
        "a data validation on sheet '{sheet}' cannot be rewritten for this sheet edit"
    ))
}

/// Moves every sheet's validation edits through a row or column edit, returning
/// the ops that put the old ones back.
pub(crate) fn remap_data_validations(wb: &mut Workbook, op: &Op) -> Result<Vec<Op>, OpError> {
    if wb
        .sheets
        .iter()
        .all(|sheet| sheet.data_validation_edits.is_empty())
    {
        return Ok(Vec::new());
    }
    let target = match *op {
        Op::InsertRows { sheet, .. }
        | Op::DeleteRows { sheet, .. }
        | Op::InsertCols { sheet, .. }
        | Op::DeleteCols { sheet, .. }
        | Op::MoveRows { sheet, .. }
        | Op::MoveCols { sheet, .. } => sheet,
        _ => return Ok(Vec::new()),
    };
    let names = sheet_names(wb);
    let sheets = ProposalSheets::new(&names);
    let planned = plan(wb, None, |owner, edit| {
        let mut edit = edit.clone();
        if owner == target {
            let Some((range, anchor)) =
                moved_range(edit.range, op).map_err(|()| unrewritable(&names[owner.0 as usize]))?
            else {
                return Ok(None);
            };
            let range = match &edit.rule {
                Some(_) => range,
                None => with_inserted(edit.range, range, op),
            };
            if anchor != edit.range.start {
                for formula in edit
                    .rule
                    .iter_mut()
                    .flat_map(DataValidationRule::formulas_mut)
                {
                    *formula = rebased(formula, edit.range.start, anchor)
                        .ok_or_else(|| unrewritable(&names[owner.0 as usize]))?;
                }
            }
            edit.range = range;
        }
        for formula in edit
            .rule
            .iter_mut()
            .flat_map(DataValidationRule::formulas_mut)
        {
            *formula = sheets
                .remap(formula, owner, op)
                .filter(|formula| formula.len() <= MAX_FORMULA_BYTES)
                .ok_or_else(|| unrewritable(&names[owner.0 as usize]))?;
        }
        Ok(Some(edit))
    })?;
    let mut restores = Vec::new();
    // undoing an insert deletes the tracks again, which shortens a span the
    // grid edge had cut, so the old edits come back even where none changed
    if matches!(op, Op::InsertRows { .. } | Op::InsertCols { .. }) {
        for (index, sheet) in wb.sheets.iter().enumerate() {
            let owner = SheetId(index as u32);
            if !sheet.data_validation_edits.is_empty()
                && planned.iter().all(|(sheet, _)| *sheet != owner)
            {
                restores.push(Op::SetDataValidations {
                    sheet: owner,
                    from: 0,
                    edits: sheet.data_validation_edits.clone(),
                });
            }
        }
    }
    for (sheet, edits) in planned {
        restores.push(replace_data_validations(wb, sheet, 0, edits)?);
    }
    Ok(restores)
}

fn sheet_names(wb: &Workbook) -> Vec<String> {
    wb.sheets.iter().map(|sheet| sheet.name.clone()).collect()
}

/// Every sheet's validation edits with each formula put through `rewrite`,
/// listed by their index in `wb` and only where one changed.
pub(crate) fn rewritten_data_validations(
    wb: &Workbook,
    skip: Option<usize>,
    rewrite: &dyn Fn(&str) -> Option<String>,
) -> Result<Vec<(SheetId, Vec<DataValidationEdit>)>, OpError> {
    plan(wb, skip, |owner, edit| {
        let mut edit = edit.clone();
        for formula in edit
            .rule
            .iter_mut()
            .flat_map(DataValidationRule::formulas_mut)
        {
            *formula = rewrite(formula)
                .filter(|formula| formula.len() <= MAX_FORMULA_BYTES)
                .ok_or_else(|| unrewritable(&wb.sheets[owner.0 as usize].name))?;
        }
        Ok(Some(edit))
    })
}

/// [`rewritten_data_validations`] for a sheet rename.
pub(crate) fn renamed_data_validations(
    wb: &Workbook,
    sheet: SheetId,
    name: &str,
) -> Result<Vec<(SheetId, Vec<DataValidationEdit>)>, OpError> {
    let names = sheet_names(wb);
    let sheets = ProposalSheets::new(&names);
    let op = Op::RenameSheet {
        sheet,
        name: name.to_owned(),
    };
    rewritten_data_validations(wb, None, &|formula| sheets.remap(formula, sheet, &op))
}

type Planned = Vec<(SheetId, Vec<DataValidationEdit>)>;

fn plan(
    wb: &Workbook,
    skip: Option<usize>,
    mut edited: impl FnMut(SheetId, &DataValidationEdit) -> Result<Option<DataValidationEdit>, OpError>,
) -> Result<Planned, OpError> {
    let mut planned = Vec::new();
    for (index, sheet) in wb.sheets.iter().enumerate() {
        if skip == Some(index) || sheet.data_validation_edits.is_empty() {
            continue;
        }
        let owner = SheetId(index as u32);
        let mut edits = Vec::with_capacity(sheet.data_validation_edits.len());
        for edit in &sheet.data_validation_edits {
            edits.extend(edited(owner, edit)?);
        }
        if edits != sheet.data_validation_edits {
            planned.push((owner, edits));
        }
    }
    Ok(planned)
}

/// `range` after `op`, with the cell that is its first one afterwards as it
/// was addressed before; `None` when no cell is left, an error when the cells
/// no longer form one range.
fn moved_range(range: CellRange, op: &Op) -> Result<Option<(CellRange, CellRef)>, ()> {
    let CellRange { start, end } = range;
    let rows = (start.row, end.row);
    let cols = (start.col, end.col);
    let (rows, cols) = match *op {
        Op::InsertRows { at, count, .. } => (inserted(rows, at, count, MAX_ROWS), kept(cols)),
        Op::InsertCols { at, count, .. } => (kept(rows), inserted(cols, at, count, MAX_COLS)),
        Op::DeleteRows { at, count, .. } => (deleted(rows, at, count), kept(cols)),
        Op::DeleteCols { at, count, .. } => (kept(rows), deleted(cols, at, count)),
        Op::MoveRows {
            row, count, before, ..
        } => (moved(rows, row, count, before)?, kept(cols)),
        Op::MoveCols {
            col, count, before, ..
        } => (kept(rows), moved(cols, col, count, before)?),
        _ => (kept(rows), kept(cols)),
    };
    let (Some(rows), Some(cols)) = (rows, cols) else {
        return Ok(None);
    };
    Ok(Some((
        CellRange {
            start: CellRef::new(rows.first, cols.first),
            end: CellRef::new(rows.last, cols.last),
        },
        CellRef::new(rows.anchor, cols.anchor),
    )))
}

/// `now`, where the cleared cells `range` are after `op`, with the rows or columns `op` puts in at
/// their edge: a rule taken from the cells beside them does not reach the new ones.
fn with_inserted(range: CellRange, mut now: CellRange, op: &Op) -> CellRange {
    type Ends = (u32, u32);
    let grown = |(first, last): Ends, (start, end): Ends, at: u32, count: u32, limit: u32| {
        if first == at {
            (at, end)
        } else if last + 1 == at {
            (start, end.saturating_add(count).min(limit - 1))
        } else {
            (start, end)
        }
    };
    match *op {
        Op::InsertRows { at, count, .. } => {
            let (rows, moved) = (
                (range.start.row, range.end.row),
                (now.start.row, now.end.row),
            );
            (now.start.row, now.end.row) = grown(rows, moved, at, count, MAX_ROWS);
        }
        Op::InsertCols { at, count, .. } => {
            let (cols, moved) = (
                (range.start.col, range.end.col),
                (now.start.col, now.end.col),
            );
            (now.start.col, now.end.col) = grown(cols, moved, at, count, MAX_COLS);
        }
        _ => {}
    }
    now
}

/// A span of rows or columns after an edit, and where its first one was.
struct Span {
    first: u32,
    last: u32,
    anchor: u32,
}

fn kept((first, last): (u32, u32)) -> Option<Span> {
    Some(Span {
        first,
        last,
        anchor: first,
    })
}

fn inserted((first, last): (u32, u32), at: u32, count: u32, limit: u32) -> Option<Span> {
    let shift = |index: u32| {
        if index < at {
            index
        } else {
            index.saturating_add(count)
        }
    };
    (shift(first) < limit).then(|| Span {
        first: shift(first),
        last: shift(last).min(limit - 1),
        anchor: first,
    })
}

fn deleted((first, last): (u32, u32), at: u32, count: u32) -> Option<Span> {
    let end = at.saturating_add(count);
    let anchor = if (at..end).contains(&first) {
        end
    } else {
        first
    };
    let survivor = if (at..end).contains(&last) {
        at.checked_sub(1)?
    } else {
        last
    };
    let shift = |index: u32| if index >= end { index - count } else { index };
    (anchor <= survivor).then(|| Span {
        first: shift(anchor),
        last: shift(survivor),
        anchor,
    })
}

fn moved((first, last): (u32, u32), at: u32, count: u32, before: u32) -> Result<Option<Span>, ()> {
    let mut starts = [first, at, at.saturating_add(count), before]
        .into_iter()
        .filter(|start| (first..=last).contains(start))
        .collect::<Vec<_>>();
    starts.sort_unstable();
    starts.dedup();
    let mut pieces = starts
        .iter()
        .enumerate()
        .map(|(index, &start)| {
            let len = starts.get(index + 1).map_or(last + 1, |next| *next) - start;
            (move_axis(start, at, count, before), len, start)
        })
        .collect::<Vec<_>>();
    pieces.sort_unstable();
    if pieces
        .windows(2)
        .any(|pair| pair[0].0 + pair[0].1 != pair[1].0)
    {
        return Err(());
    }
    let (first_now, _, anchor) = pieces[0];
    Ok(Some(Span {
        first: first_now,
        last: first_now + (last - first),
        anchor,
    }))
}

/// `formula` as read from `to` instead of `from`, naming the cells it named
/// for `to`.
fn rebased(formula: &str, from: CellRef, to: CellRef) -> Option<String> {
    let expr = parse_formula_for_rewrite(formula).ok()?;
    let shift = Shift {
        rows: i64::from(to.row) - i64::from(from.row),
        cols: i64::from(to.col) - i64::from(from.col),
    };
    let mut changed = false;
    let rebased = shift.expr(&expr, &mut changed);
    Some(if changed {
        rebased.to_formula()
    } else {
        formula.to_owned()
    })
}

struct Shift {
    rows: i64,
    cols: i64,
}

impl Shift {
    fn axis(index: u32, by: i64, absolute: bool, limit: u32) -> Option<u32> {
        if absolute {
            return Some(index);
        }
        u32::try_from(i64::from(index) + by)
            .ok()
            .filter(|index| *index < limit)
    }

    fn cell(&self, cell: CellRef) -> Option<CellRef> {
        Some(CellRef {
            row: Self::axis(cell.row, self.rows, cell.abs_row, MAX_ROWS)?,
            col: Self::axis(cell.col, self.cols, cell.abs_col, MAX_COLS)?,
            ..cell
        })
    }

    fn reference(&self, expr: &Expr) -> Option<Expr> {
        Some(match expr {
            Expr::Ref { sheet, cell } => Expr::Ref {
                sheet: sheet.clone(),
                cell: self.cell(*cell)?,
            },
            Expr::Range { sheet, range } => Expr::Range {
                sheet: sheet.clone(),
                range: CellRange {
                    start: self.cell(range.start)?,
                    end: self.cell(range.end)?,
                },
            },
            Expr::ColumnRange { sheet, range } => Expr::ColumnRange {
                sheet: sheet.clone(),
                range: ColumnRange {
                    start: Self::axis(range.start, self.cols, range.abs_start, MAX_COLS)?,
                    end: Self::axis(range.end, self.cols, range.abs_end, MAX_COLS)?,
                    ..*range
                },
            },
            Expr::RowRange { sheet, range } => Expr::RowRange {
                sheet: sheet.clone(),
                range: RowRange {
                    start: Self::axis(range.start, self.rows, range.abs_start, MAX_ROWS)?,
                    end: Self::axis(range.end, self.rows, range.abs_end, MAX_ROWS)?,
                    ..*range
                },
            },
            _ => expr.clone(),
        })
    }

    fn expr(&self, expr: &Expr, changed: &mut bool) -> Expr {
        match expr {
            Expr::Unary { op, expr } => Expr::Unary {
                op: *op,
                expr: Box::new(self.expr(expr, changed)),
            },
            Expr::Percent(expr) => Expr::Percent(Box::new(self.expr(expr, changed))),
            Expr::Binary { op, lhs, rhs } => Expr::Binary {
                op: *op,
                lhs: Box::new(self.expr(lhs, changed)),
                rhs: Box::new(self.expr(rhs, changed)),
            },
            Expr::RangeJoin { start, end } => Expr::RangeJoin {
                start: Box::new(self.expr(start, changed)),
                end: Box::new(self.expr(end, changed)),
            },
            Expr::FuncCall { name, func, args } => Expr::FuncCall {
                name: name.clone(),
                func: *func,
                args: args.iter().map(|arg| self.expr(arg, changed)).collect(),
            },
            _ => {
                let shifted = self
                    .reference(expr)
                    .unwrap_or(Expr::Error(xlsx_model::ErrorValue::Ref));
                *changed |= shifted != *expr;
                shifted
            }
        }
    }
}

#[cfg(test)]
#[path = "data_validations_tests.rs"]
mod tests;
