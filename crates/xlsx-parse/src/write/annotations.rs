//! Comments and data validations follow a sheet's row and column edits. The model holds
//! neither: validations stay in the preserved worksheet (`dataValidations` and the x14 ones in
//! `extLst`), and comments, threaded comments and their legacy VML notes in parts of their own.
//! Each is patched in place through the sheet's [`SheetAxes`]: a range widens over tracks
//! inserted inside it and narrows over deleted ones, as a formula range does, and a validation
//! formula keeps its relative offsets from the validation anchor and follows the sheet axes for
//! absolute references. A comment or validation every cell of which was deleted is dropped, as
//! Excel drops it. An annotation the edit cannot place is an error; only bytes that move change.

use std::borrow::Cow;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use xlsx_calc::parser::{Expr, parse_formula_for_rewrite};
use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::sheet_qualifier::sheet_names_equal;
use xlsx_model::{CellRange, CellRef, ErrorValue, SheetId, Workbook};

use crate::axis::{AxisMap, SheetAxes};
use crate::package::{
    PreservedPackage, PreservedSheet, XmlTemplate, parse_relationships, relationship_part_path,
};
use crate::xml::{attr, find_entry, formula_text, resolve_entity, resolve_part_name};
use crate::{MAX_DEPTH, ParseError};

/// Each current sheet's name with where its source rows and columns sit now.
pub(super) type SheetAxesByName<'a> = Vec<(&'a str, Option<&'a SheetAxes>)>;

pub(super) fn sheet_axes_by_name<'a>(
    wb: &'a Workbook,
    sheet_axes: &'a [Option<SheetAxes>],
) -> SheetAxesByName<'a> {
    wb.sheets
        .iter()
        .enumerate()
        .map(|(index, sheet)| {
            (
                sheet.name.as_str(),
                sheet_axes.get(index).and_then(Option::as_ref),
            )
        })
        .collect()
}

/// A span of a part's text and what replaces it.
type Edit = (Range<usize>, String);

#[derive(Clone, Copy, Debug)]
enum Refusal {
    /// Every cell of an x14 validation group was deleted, which would leave its `ext` empty.
    Deleted,
    PushedOffSheet,
    /// The markup does not read as anchors this patch can move.
    Unreadable,
}

impl Refusal {
    fn in_part(self, part: &str) -> ParseError {
        let message = match self {
            Self::Deleted => format!("{part} holds a data validation on cells this edit deletes"),
            Self::PushedOffSheet => {
                format!("{part} holds an annotation this insert would push off the sheet")
            }
            Self::Unreadable => return cannot_follow(part),
        };
        ParseError::UnsupportedEdit(message)
    }
}

/// `template` with its data validation ranges moved and their formulas rebased.
pub(super) fn followed_validations(
    template: &XmlTemplate,
    part: &str,
    axes: Option<&SheetAxes>,
    sheets: &SheetAxesByName<'_>,
) -> Result<Option<XmlTemplate>, ParseError> {
    if axes.is_none_or(SheetAxes::is_identity)
        && sheets
            .iter()
            .all(|(_, axes)| axes.is_none_or(SheetAxes::is_identity))
    {
        return Ok(None);
    }
    let follower = Follower {
        axes,
        sheets,
        certain: false,
    };
    let mut patched = None;
    for (index, child) in template.children.iter().enumerate() {
        let in_extension = match child.local_name.as_str() {
            "dataValidations" => false,
            "extLst" => true,
            _ => continue,
        };
        if !template.is_root_child_named(child, &child.local_name) {
            continue;
        }
        let bytes = follower
            .fragment(&child.bytes, in_extension)
            .map_err(|refusal| refusal.in_part(part))?;
        if let Some(bytes) = bytes {
            patched.get_or_insert_with(|| template.clone()).children[index].bytes = bytes;
        }
    }
    Ok(patched)
}

/// `formulas` of `sheet` in source coordinates, naming the same cells after the row and column
/// edits in `sheet_axes`; `None` when one cannot be read or written back, or the edits leave open
/// where one of its ranges ends.
#[doc(hidden)]
pub fn followed_formulas(
    wb: &Workbook,
    sheet_axes: &[Option<SheetAxes>],
    sheet: SheetId,
    formulas: Vec<String>,
) -> Option<Vec<String>> {
    if formulas.is_empty() || sheet_axes.iter().flatten().all(SheetAxes::is_identity) {
        return Some(formulas);
    }
    let sheets = sheet_axes_by_name(wb, sheet_axes);
    let follower = Follower {
        axes: sheet_axes.get(sheet.0 as usize)?.as_ref(),
        sheets: &sheets,
        certain: true,
    };
    let origin = CellRef::new(0, 0);
    let anchors = Anchors {
        before: origin,
        after: origin,
    };
    let follow = |formula: String| {
        let expr = parse_formula_for_rewrite(&formula).ok()?;
        let mut changed = false;
        let moved = follower.follow(&expr, anchors, &mut changed).ok()?;
        if !changed {
            return Some(formula);
        }
        let written = parse_formula_for_rewrite(&expr.to_formula()).ok()?;
        (written == expr).then(|| moved.to_formula())
    };
    formulas.into_iter().map(follow).collect()
}

/// The comment, threaded comment and VML parts of `sheet` whose anchors `axes` moves, patched.
fn followed_comment_parts(
    package: &PreservedPackage,
    sheet: &PreservedSheet,
    axes: &SheetAxes,
) -> Result<Vec<(String, Vec<u8>)>, ParseError> {
    if axes.is_identity() {
        return Ok(Vec::new());
    }
    let Some(relationships) = package.part_bytes(&relationship_part_path(&sheet.path)) else {
        return Ok(Vec::new());
    };
    let relationships =
        parse_relationships(relationships).map_err(|_| cannot_follow(&sheet.path))?;
    let base = sheet.path.rsplit_once('/').map_or("", |(base, _)| base);
    let mut moved = Vec::new();
    for relationship in relationships {
        let element: &[u8] = if relationship.has_type("comments") {
            b"comment"
        } else if relationship.has_type("threadedComment") {
            b"threadedComment"
        } else if relationship.has_type("vmlDrawing") {
            b"ClientData"
        } else {
            continue;
        };
        if relationship
            .attribute("TargetMode")
            .is_some_and(|mode| mode.eq_ignore_ascii_case("external"))
        {
            continue;
        }
        let Some(target) = relationship.target() else {
            continue;
        };
        let path = resolve_part_name(base, target);
        let Some((path, bytes)) = find_entry(&package.parts, &path) else {
            continue;
        };
        let patched = if element == b"ClientData" {
            follow_notes(bytes, axes)
        } else {
            follow_comment_refs(bytes, element, axes)
        }
        .map_err(|refusal| refusal.in_part(path))?;
        if let Some(bytes) = patched
            && !moved.iter().any(|(seen, _)| *seen == path)
        {
            moved.push((path.to_owned(), bytes));
        }
    }
    Ok(moved)
}

/// Every comment part of the claimed sheets that the edits move, patched; a part two sheets
/// claim must move the same way for both.
pub(super) fn followed_comment_parts_of(
    package: &PreservedPackage,
    claimed: &[Option<usize>],
    sheet_axes: &[Option<SheetAxes>],
) -> Result<Vec<(String, Vec<u8>)>, ParseError> {
    let mut moved: Vec<(String, Vec<u8>)> = Vec::new();
    for (index, origin) in claimed.iter().enumerate() {
        let (Some(sheet), Some(axes)) = (
            origin.and_then(|origin| package.sheets.get(origin)),
            sheet_axes.get(index).and_then(Option::as_ref),
        ) else {
            continue;
        };
        for (path, bytes) in followed_comment_parts(package, sheet, axes)? {
            match moved.iter().find(|(seen, _)| *seen == path) {
                Some((_, other)) if *other != bytes => {
                    return Err(ParseError::UnsupportedEdit(format!(
                        "{path} is shared by two sheets whose rows and columns moved differently"
                    )));
                }
                Some(_) => {}
                None => moved.push((path, bytes)),
            }
        }
    }
    Ok(moved)
}

fn cannot_follow(part: &str) -> ParseError {
    ParseError::UnsupportedEdit(format!(
        "{part} cannot follow the row and column edits on its sheet"
    ))
}

/// Moves validation ranges and rebases their formulas and the stops of color scales.
struct Follower<'a> {
    axes: Option<&'a SheetAxes>,
    sheets: &'a SheetAxesByName<'a>,
    /// Whether a range whose end the edits leave open is refused.
    certain: bool,
}

#[derive(Clone, Copy)]
enum Content {
    Formula,
    Sqref,
}

#[derive(Clone, Copy)]
struct Anchors {
    before: CellRef,
    after: CellRef,
}

/// A `dataValidations` element being read: where it starts, its `count`, the edits before it, and
/// how many validations it holds and drops.
struct Group {
    start: usize,
    edits: usize,
    count: Option<Range<usize>>,
    held: usize,
    dropped: usize,
}

impl Group {
    /// Recounts the group once its validations are read, or drops it when none is left. An
    /// extension group cannot go: the `ext` around it would be left empty.
    fn close(self, end: usize, edits: &mut Vec<Edit>, in_extension: bool) -> Result<(), Refusal> {
        if self.dropped == 0 {
            return Ok(());
        }
        if self.dropped == self.held {
            if in_extension {
                return Err(Refusal::Deleted);
            }
            edits.truncate(self.edits);
            edits.push((self.start..end, String::new()));
        } else if let Some(count) = self.count {
            edits.push((count, (self.held - self.dropped).to_string()));
        }
        Ok(())
    }
}

/// A `dataValidation` element being read: where it starts, the edits before it, and whether every
/// cell it covers was deleted.
struct Validation {
    start: usize,
    edits: usize,
    dropped: bool,
    anchors: Option<Anchors>,
    formulas: Vec<(Range<usize>, String)>,
}

impl Follower<'_> {
    /// One `dataValidations` or `extLst` child with its validation ranges and formulas moved and
    /// the validations with no cell left dropped; `None` when nothing changes. Extension content
    /// outside an x14 validation is left alone.
    fn fragment(&self, bytes: &[u8], in_extension: bool) -> Result<Option<Vec<u8>>, Refusal> {
        let source = std::str::from_utf8(bytes).map_err(|_| Refusal::Unreadable)?;
        let (mut reader, offset) = xml_reader(source);
        let mut stack: Vec<Vec<u8>> = Vec::new();
        let mut text: Option<(usize, String, Content)> = None;
        let mut edits = Vec::new();
        let mut group: Option<Group> = None;
        let mut validation: Option<Validation> = None;
        loop {
            let start = offset + reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
            let end = offset + reader.buffer_position() as usize;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    if text.is_some() {
                        return Err(Refusal::Unreadable);
                    }
                    let empty = matches!(event, Event::Empty(_));
                    let name = element.local_name().as_ref().to_vec();
                    match name.as_slice() {
                        b"dataValidations" if !empty && group.is_none() => {
                            group = Some(Group {
                                start,
                                edits: edits.len(),
                                count: attribute_span(source, element, b"count")?
                                    .map(|(span, _)| span),
                                held: 0,
                                dropped: 0,
                            });
                        }
                        b"dataValidation" if validation.is_none() => {
                            group.as_mut().ok_or(Refusal::Unreadable)?.held += 1;
                            let mut opened = Validation {
                                start,
                                edits: edits.len(),
                                dropped: false,
                                anchors: None,
                                formulas: Vec::new(),
                            };
                            if !in_extension
                                && let Some((span, value)) =
                                    attribute_span(source, element, b"sqref")?
                            {
                                self.sqref(&mut opened, value, span, &mut edits)?;
                            }
                            validation = Some(opened);
                        }
                        _ => {}
                    }
                    if empty {
                        if name == b"dataValidation" {
                            self.close_validation(
                                validation.take(),
                                end,
                                &mut edits,
                                group.as_mut(),
                            )?;
                        }
                        continue;
                    }
                    let in_validation = validation.is_some();
                    let content = match name.as_slice() {
                        b"f" if in_extension && in_validation => Some(Content::Formula),
                        b"sqref" if in_extension && in_validation => Some(Content::Sqref),
                        b"formula1" | b"formula2"
                            if !in_extension
                                && stack
                                    .last()
                                    .is_some_and(|parent| parent == b"dataValidation") =>
                        {
                            Some(Content::Formula)
                        }
                        _ => None,
                    };
                    text = content.map(|content| (end, String::new(), content));
                    stack.push(name);
                    if stack.len() > MAX_DEPTH {
                        return Err(Refusal::Unreadable);
                    }
                }
                Event::Text(value) => {
                    if let Some((_, collected, _)) = text.as_mut() {
                        let value = value.xml10_content().map_err(|_| Refusal::Unreadable)?;
                        collected.push_str(&value);
                    }
                }
                Event::CData(value) => {
                    if let Some((_, collected, _)) = text.as_mut() {
                        let raw = value.into_inner();
                        collected
                            .push_str(std::str::from_utf8(&raw).map_err(|_| Refusal::Unreadable)?);
                    }
                }
                Event::GeneralRef(reference) => {
                    if let Some((_, collected, _)) = text.as_mut() {
                        let name = reference.decode().map_err(|_| Refusal::Unreadable)?;
                        collected
                            .push_str(&resolve_entity(&name).map_err(|_| Refusal::Unreadable)?);
                    }
                }
                Event::End(element) => {
                    let name = element.local_name();
                    if stack.pop().as_deref() != Some(name.as_ref()) {
                        return Err(Refusal::Unreadable);
                    }
                    if let Some((content_start, value, content)) = text.take() {
                        let validation = validation.as_mut().ok_or(Refusal::Unreadable)?;
                        let span = content_start..start;
                        match content {
                            Content::Formula => validation.formulas.push((span, value)),
                            Content::Sqref => self.sqref(validation, &value, span, &mut edits)?,
                        }
                    }
                    match name.as_ref() {
                        b"dataValidation" => {
                            self.close_validation(
                                validation.take(),
                                end,
                                &mut edits,
                                group.as_mut(),
                            )?;
                        }
                        b"dataValidations" => {
                            if let Some(group) = group.take() {
                                group.close(end, &mut edits, in_extension)?;
                            }
                        }
                        _ => {}
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if text.is_some() || !stack.is_empty() {
            return Err(Refusal::Unreadable);
        }
        Ok(splice(source, edits))
    }

    /// Moves the ranges and records the first range's anchor before and after the edit.
    fn sqref(
        &self,
        validation: &mut Validation,
        value: &str,
        span: Range<usize>,
        edits: &mut Vec<Edit>,
    ) -> Result<(), Refusal> {
        let Some(axes) = self.axes.filter(|axes| !axes.is_identity()) else {
            let origin = CellRef::new(0, 0);
            validation.anchors = Some(Anchors {
                before: origin,
                after: origin,
            });
            return Ok(());
        };
        if value.trim().is_empty() {
            return Ok(());
        }
        let mut changed = false;
        let mut first = None;
        let mut moved = Vec::new();
        for range in value.split_whitespace() {
            let range = CellRange::parse_a1(range).map_err(|_| Refusal::Unreadable)?;
            first.get_or_insert(range.start);
            let after = moved_range(axes, range)?;
            changed |= after != Some(range);
            moved.extend(after);
        }
        if let (Some(before), Some(after)) = (first, moved.first()) {
            let after = CellRef {
                row: axes
                    .rows
                    .source(after.start.row)
                    .ok_or(Refusal::Unreadable)?,
                col: axes
                    .cols
                    .source(after.start.col)
                    .ok_or(Refusal::Unreadable)?,
                ..after.start
            };
            validation.anchors = Some(Anchors { before, after });
        } else {
            validation.dropped = true;
            return Ok(());
        }
        if changed {
            edits.push((
                span,
                moved
                    .iter()
                    .map(CellRange::to_a1)
                    .collect::<Vec<_>>()
                    .join(" "),
            ));
        }
        Ok(())
    }

    fn close_validation(
        &self,
        validation: Option<Validation>,
        end: usize,
        edits: &mut Vec<Edit>,
        group: Option<&mut Group>,
    ) -> Result<(), Refusal> {
        let validation = validation.ok_or(Refusal::Unreadable)?;
        if validation.dropped {
            edits.truncate(validation.edits);
            edits.push((validation.start..end, String::new()));
            group.ok_or(Refusal::Unreadable)?.dropped += 1;
        } else if let Some(anchors) = validation.anchors {
            let unedited = self.axes.is_none_or(SheetAxes::is_identity);
            for (span, value) in validation.formulas {
                if unedited && !value.contains('!') {
                    continue;
                }
                if let Some(moved) = self.formula(&value, anchors)? {
                    edits.push((span, formula_text(&moved)));
                }
            }
        }
        Ok(())
    }

    /// The rebased formula text, if any reference moved.
    fn formula(&self, value: &str, anchors: Anchors) -> Result<Option<String>, Refusal> {
        let expr = parse_formula_for_rewrite(value).map_err(|_| Refusal::Unreadable)?;
        let mut changed = false;
        let moved = self.follow(&expr, anchors, &mut changed)?;
        Ok(changed.then(|| moved.to_formula()))
    }

    fn axes_of(&self, sheet: &Option<String>) -> Result<Option<&SheetAxes>, Refusal> {
        let Some(name) = sheet else {
            return Ok(self.axes);
        };
        let mut named = self
            .sheets
            .iter()
            .filter(|(candidate, _)| sheet_names_equal(candidate, name));
        match (named.next(), named.next()) {
            (Some((_, axes)), None) => Ok(*axes),
            // another workbook's sheet; a 3-D span covers sheets each moved its own way
            (None, _) if !name.contains(':') => Ok(None),
            _ => Err(Refusal::Unreadable),
        }
    }

    fn formula_axes(
        &self,
        sheet: &Option<String>,
        anchors: Anchors,
    ) -> Result<FormulaAxes<'_>, Refusal> {
        let axes = self.axes_of(sheet)?;
        Ok(FormulaAxes {
            rows: FormulaAxis {
                map: axes.map(|axes| &axes.rows),
                offset: anchors.after.row as i32 - anchors.before.row as i32,
                limit: MAX_ROWS,
                certain: self.certain,
            },
            cols: FormulaAxis {
                map: axes.map(|axes| &axes.cols),
                offset: anchors.after.col as i32 - anchors.before.col as i32,
                limit: MAX_COLS,
                certain: self.certain,
            },
        })
    }

    fn follow(&self, expr: &Expr, anchors: Anchors, changed: &mut bool) -> Result<Expr, Refusal> {
        Ok(match expr {
            Expr::Ref { sheet, cell } => followed_reference(
                expr,
                changed,
                *cell,
                self.formula_axes(sheet, anchors)?.cell(*cell),
                |cell| Expr::Ref {
                    sheet: sheet.clone(),
                    cell,
                },
            ),
            Expr::Range { sheet, range } => followed_reference(
                expr,
                changed,
                *range,
                self.formula_axes(sheet, anchors)?.range(*range)?,
                |range| Expr::Range {
                    sheet: sheet.clone(),
                    range,
                },
            ),
            Expr::ColumnRange { sheet, range } => followed_reference(
                expr,
                changed,
                (range.start, range.end),
                self.formula_axes(sheet, anchors)?
                    .cols
                    .range((range.start, range.abs_start), (range.end, range.abs_end))?,
                |(start, end)| Expr::ColumnRange {
                    sheet: sheet.clone(),
                    range: xlsx_calc::ColumnRange {
                        start,
                        end,
                        ..*range
                    },
                },
            ),
            Expr::RowRange { sheet, range } => followed_reference(
                expr,
                changed,
                (range.start, range.end),
                self.formula_axes(sheet, anchors)?
                    .rows
                    .range((range.start, range.abs_start), (range.end, range.abs_end))?,
                |(start, end)| Expr::RowRange {
                    sheet: sheet.clone(),
                    range: xlsx_calc::RowRange {
                        start,
                        end,
                        ..*range
                    },
                },
            ),
            Expr::RangeJoin { start, end } => match (joined_cell(start), joined_cell(end)) {
                (Some((sheet, first, left)), Some((other, last, right))) if sheet == other => {
                    let range = CellRange {
                        start: first,
                        end: last,
                    };
                    followed_reference(
                        expr,
                        changed,
                        range,
                        self.formula_axes(sheet, anchors)?.range(range)?,
                        |range| Expr::RangeJoin {
                            start: grouped_cell(sheet, range.start, left),
                            end: grouped_cell(sheet, range.end, right),
                        },
                    )
                }
                _ => Expr::RangeJoin {
                    start: Box::new(self.follow(start, anchors, changed)?),
                    end: Box::new(self.follow(end, anchors, changed)?),
                },
            },
            Expr::Unary { op, expr } => Expr::Unary {
                op: *op,
                expr: Box::new(self.follow(expr, anchors, changed)?),
            },
            Expr::Percent(expr) => Expr::Percent(Box::new(self.follow(expr, anchors, changed)?)),
            Expr::Binary { op, lhs, rhs } => Expr::Binary {
                op: *op,
                lhs: Box::new(self.follow(lhs, anchors, changed)?),
                rhs: Box::new(self.follow(rhs, anchors, changed)?),
            },
            Expr::FuncCall { name, func, args } => Expr::FuncCall {
                name: name.clone(),
                func: *func,
                args: args
                    .iter()
                    .map(|arg| self.follow(arg, anchors, changed))
                    .collect::<Result<_, _>>()?,
            },
            _ => expr.clone(),
        })
    }
}

fn joined_cell(mut expr: &Expr) -> Option<(&Option<String>, CellRef, usize)> {
    let mut groups = 0;
    while let Expr::FuncCall { name, args, .. } = expr
        && name.is_empty()
        && let [inner] = args.as_slice()
    {
        groups += 1;
        expr = inner;
    }
    match expr {
        Expr::Ref { sheet, cell } => Some((sheet, *cell, groups)),
        _ => None,
    }
}

fn grouped_cell(sheet: &Option<String>, cell: CellRef, groups: usize) -> Box<Expr> {
    let mut expr = Expr::Ref {
        sheet: sheet.clone(),
        cell,
    };
    for _ in 0..groups {
        expr = Expr::func_call("", vec![expr]);
    }
    Box::new(expr)
}

fn followed_reference<T: PartialEq>(
    expr: &Expr,
    changed: &mut bool,
    before: T,
    after: Option<T>,
    build: impl FnOnce(T) -> Expr,
) -> Expr {
    if after.as_ref() == Some(&before) {
        return expr.clone();
    }
    *changed = true;
    after.map_or(Expr::Error(ErrorValue::Ref), build)
}

struct FormulaAxis<'a> {
    map: Option<&'a AxisMap>,
    offset: i32,
    limit: u32,
    certain: bool,
}

impl FormulaAxis<'_> {
    /// The source track a component names once the formula is read from the surviving anchor:
    /// a relative one shifts by as much as the anchor's source track did.
    fn source(&self, index: u32, absolute: bool) -> Option<u32> {
        if absolute {
            return Some(index);
        }
        index
            .checked_add_signed(self.offset)
            .filter(|&index| index < self.limit)
    }

    fn component(&self, index: u32, absolute: bool) -> Option<u32> {
        let index = self.source(index, absolute)?;
        self.map.map_or(Some(index), |axis| axis.current(index))
    }

    fn range(
        &self,
        (first, abs_first): (u32, bool),
        (last, abs_last): (u32, bool),
    ) -> Result<Option<(u32, u32)>, Refusal> {
        if (first, last) == (0, self.limit - 1) {
            return Ok(Some((first, last)));
        }
        let reversed = first > last;
        let first = self.source(first, abs_first);
        let last = self.source(last, abs_last);
        let (Some(first), Some(last)) = (first, last) else {
            return Ok(None);
        };
        let moved = match self.map {
            Some(map) if self.certain => {
                let source = first.min(last)..first.max(last) + 1;
                let hull = map.hull(source).ok_or(Refusal::Unreadable)?;
                (!hull.is_empty()).then(|| (hull.start, hull.end - 1))
            }
            Some(map) => span(map, first, last)?,
            None => Some((first.min(last), first.max(last))),
        };
        if first <= last {
            return Ok(moved);
        }
        if moved.is_some() && abs_first != abs_last && !reversed {
            return Err(Refusal::Unreadable);
        }
        Ok(moved.map(|(low, high)| (high, low)))
    }
}

struct FormulaAxes<'a> {
    rows: FormulaAxis<'a>,
    cols: FormulaAxis<'a>,
}

impl FormulaAxes<'_> {
    fn cell(&self, cell: CellRef) -> Option<CellRef> {
        Some(CellRef {
            row: self.rows.component(cell.row, cell.abs_row)?,
            col: self.cols.component(cell.col, cell.abs_col)?,
            ..cell
        })
    }

    fn range(&self, range: CellRange) -> Result<Option<CellRange>, Refusal> {
        let (Some((start_row, end_row)), Some((start_col, end_col))) = (
            self.rows.range(
                (range.start.row, range.start.abs_row),
                (range.end.row, range.end.abs_row),
            )?,
            self.cols.range(
                (range.start.col, range.start.abs_col),
                (range.end.col, range.end.abs_col),
            )?,
        ) else {
            return Ok(None);
        };
        Ok(Some(CellRange {
            start: CellRef {
                row: start_row,
                col: start_col,
                ..range.start
            },
            end: CellRef {
                row: end_row,
                col: end_col,
                ..range.end
            },
        }))
    }
}

fn moved_cell(axes: &SheetAxes, cell: CellRef) -> Result<Option<CellRef>, Refusal> {
    if cell.row >= MAX_ROWS || cell.col >= MAX_COLS {
        return Err(Refusal::Unreadable);
    }
    check_annotation_bounds(
        axes,
        CellRange {
            start: cell,
            end: cell,
        },
    )?;
    let (Some(row), Some(col)) = (axes.rows.current(cell.row), axes.cols.current(cell.col)) else {
        return Ok(None);
    };
    Ok(Some(CellRef { row, col, ..cell }))
}

fn check_annotation_bounds(axes: &SheetAxes, range: CellRange) -> Result<(), Refusal> {
    let rows = range.start.row..range.end.row + 1;
    let cols = range.start.col..range.end.col + 1;
    let rows_evicted = axes.rows.has_evicted(rows.clone());
    let cols_evicted = axes.cols.has_evicted(cols.clone());
    if (rows_evicted && (cols_evicted || !axes.cols.current_ranges_bounded(cols).is_empty()))
        || (cols_evicted && !axes.rows.current_ranges_bounded(rows).is_empty())
    {
        return Err(Refusal::PushedOffSheet);
    }
    Ok(())
}

/// `range` after the edits; `None` when every row or every column of it was deleted.
fn moved_range(axes: &SheetAxes, range: CellRange) -> Result<Option<CellRange>, Refusal> {
    check_annotation_bounds(axes, range)?;
    let (Some(rows), Some(cols)) = (
        span(&axes.rows, range.start.row, range.end.row)?,
        span(&axes.cols, range.start.col, range.end.col)?,
    ) else {
        return Ok(None);
    };
    Ok(Some(CellRange {
        start: CellRef {
            row: rows.0,
            col: cols.0,
            ..range.start
        },
        end: CellRef {
            row: rows.1,
            col: cols.1,
            ..range.end
        },
    }))
}

/// The current span of source tracks `first..=last`, wide enough to take the tracks inserted
/// between them; `None` when all of them were deleted. A track move splits a span it does not
/// carry whole, which no single range can follow.
fn span(axis: &AxisMap, first: u32, last: u32) -> Result<Option<(u32, u32)>, Refusal> {
    let (first, last) = (first.min(last), first.max(last));
    let pieces = axis.current_ranges(first..last + 1);
    let (Some(head), Some(tail)) = (pieces.first(), pieces.last()) else {
        return Ok(None);
    };
    if axis.is_monotone() {
        Ok(Some((head.start, tail.end - 1)))
    } else if pieces.len() == 1 && head.len() as u64 == u64::from(last - first) + 1 {
        Ok(Some((head.start, head.end - 1)))
    } else {
        Err(Refusal::Unreadable)
    }
}

/// A comments or threaded comments part with each `element`'s `ref` moved through `axes`, and
/// the ones on a deleted cell dropped, as Excel drops them.
fn follow_comment_refs(
    bytes: &[u8],
    element: &[u8],
    axes: &SheetAxes,
) -> Result<Option<Vec<u8>>, Refusal> {
    let source = std::str::from_utf8(bytes).map_err(|_| Refusal::Unreadable)?;
    let (mut reader, offset) = xml_reader(source);
    let mut edits = Vec::new();
    let mut dropping = None;
    loop {
        let start = offset + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = offset + reader.buffer_position() as usize;
        match event {
            Event::Start(ref comment) | Event::Empty(ref comment)
                if comment.local_name().as_ref() == element =>
            {
                let (span, value) =
                    attribute_span(source, comment, b"ref")?.ok_or(Refusal::Unreadable)?;
                let at = CellRef::parse_a1(value).map_err(|_| Refusal::Unreadable)?;
                match moved_cell(axes, at)? {
                    Some(moved) if moved == at => {}
                    Some(moved) => edits.push((span, moved.to_a1())),
                    None if matches!(event, Event::Empty(_)) => {
                        edits.push((start..end, String::new()));
                    }
                    None => dropping = Some(start),
                }
            }
            Event::End(comment) if comment.local_name().as_ref() == element => {
                if let Some(from) = dropping.take() {
                    edits.push((from..end, String::new()));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(splice(source, edits))
}

/// A legacy VML drawing with each note's `x:Row` and `x:Column` moved through `axes`, and its
/// `x:Anchor` box moved by as much, so it keeps its place and size beside its cell. The shape of
/// a note on a deleted cell is dropped; shapes that are not notes are left alone.
fn follow_notes(bytes: &[u8], axes: &SheetAxes) -> Result<Option<Vec<u8>>, Refusal> {
    let source = std::str::from_utf8(bytes).map_err(|_| Refusal::Unreadable)?;
    let (mut reader, offset) = xml_reader(source);
    // VML from older writers leaves tags such as `<br>` open
    reader.config_mut().check_end_names = false;
    let mut shape: Option<(usize, bool)> = None;
    let mut note: Option<Note> = None;
    let mut field: Option<usize> = None;
    let mut edits = Vec::new();
    loop {
        let start = offset + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = offset + reader.buffer_position() as usize;
        match event {
            Event::Start(element) => match element.local_name().as_ref() {
                b"shape" => shape = Some((start, false)),
                b"ClientData" => {
                    let kind = attr(&element, b"ObjectType").map_err(|_| Refusal::Unreadable)?;
                    note = (kind.as_deref() == Some("Note")).then(Note::default);
                }
                b"Anchor" | b"Row" | b"Column" if note.is_some() => field = Some(end),
                _ => {}
            },
            Event::End(element) => {
                let content = field.take().map(|content| content..start);
                match element.local_name().as_ref() {
                    b"shape" => {
                        if let Some((from, true)) = shape.take() {
                            edits.push((from..end, String::new()));
                        }
                    }
                    b"ClientData" => {
                        if let Some(note) = note.take() {
                            match note.follow(source, axes)? {
                                Some(moved) => edits.extend(moved),
                                None => shape.as_mut().ok_or(Refusal::Unreadable)?.1 = true,
                            }
                        }
                    }
                    name => {
                        if let Some(note) = note.as_mut() {
                            match name {
                                b"Anchor" => note.anchor = content,
                                b"Row" => note.row = content,
                                b"Column" => note.col = content,
                                _ => {}
                            }
                        }
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(splice(source, edits))
}

/// Where one note's `x:Anchor`, `x:Row` and `x:Column` text sits in its part.
#[derive(Default)]
struct Note {
    anchor: Option<Range<usize>>,
    row: Option<Range<usize>>,
    col: Option<Range<usize>>,
}

impl Note {
    /// The edits that move the note with its cell; `None` when its cell was deleted.
    fn follow(self, source: &str, axes: &SheetAxes) -> Result<Option<Vec<Edit>>, Refusal> {
        let (Some(row), Some(col)) = (self.row, self.col) else {
            return Err(Refusal::Unreadable);
        };
        let [row] = numbers::<1>(source, row)?;
        let [col] = numbers::<1>(source, col)?;
        let at = CellRef::new(row.1, col.1);
        let Some(moved) = moved_cell(axes, at)? else {
            return Ok(None);
        };
        if moved == at {
            return Ok(Some(Vec::new()));
        }
        let rows = i64::from(moved.row) - i64::from(at.row);
        let cols = i64::from(moved.col) - i64::from(at.col);
        let mut edits = vec![
            (row.0, moved.row.to_string()),
            (col.0, moved.col.to_string()),
        ];
        if let Some(anchor) = self.anchor {
            let anchor = numbers::<8>(source, anchor)?;
            for (index, (span, value)) in anchor.into_iter().enumerate() {
                let (delta, limit) = match index {
                    0 | 4 => (cols, MAX_COLS),
                    2 | 6 => (rows, MAX_ROWS),
                    _ => continue,
                };
                let value = (i64::from(value) + delta).clamp(0, i64::from(limit) - 1);
                edits.push((span, value.to_string()));
            }
        }
        Ok(Some(edits))
    }
}

/// The `N` comma-separated whole numbers in `source[span]`, each with where it sits.
fn numbers<const N: usize>(
    source: &str,
    span: Range<usize>,
) -> Result<[(Range<usize>, u32); N], Refusal> {
    let text = source.get(span.clone()).ok_or(Refusal::Unreadable)?;
    let mut found = Vec::with_capacity(N);
    let mut offset = 0;
    for token in text.split(',') {
        let trimmed = token.trim();
        let start = span.start + offset + (token.len() - token.trim_start().len());
        let value = trimmed.parse::<u32>().map_err(|_| Refusal::Unreadable)?;
        found.push((start..start + trimmed.len(), value));
        offset += token.len() + 1;
    }
    found.try_into().map_err(|_| Refusal::Unreadable)
}

fn xml_reader(source: &str) -> (Reader<&[u8]>, usize) {
    let body = source.strip_prefix('\u{feff}').unwrap_or(source);
    (Reader::from_str(body), source.len() - body.len())
}

/// The span and raw text of attribute `name` on an element read from `source`.
fn attribute_span<'s>(
    source: &'s str,
    element: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<(Range<usize>, &'s str)>, Refusal> {
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|_| Refusal::Unreadable)?;
        if attribute.key.local_name().as_ref() != name {
            continue;
        }
        let Cow::Borrowed(value) = attribute.value else {
            return Err(Refusal::Unreadable);
        };
        let start = (value.as_ptr() as usize)
            .checked_sub(source.as_ptr() as usize)
            .ok_or(Refusal::Unreadable)?;
        let span = start..start + value.len();
        let text = source
            .get(span.clone())
            .filter(|text| text.as_bytes() == value)
            .ok_or(Refusal::Unreadable)?;
        return Ok(Some((span, text)));
    }
    Ok(None)
}

/// `source` with each span replaced, or `None` when there is nothing to replace. Spans never
/// overlap.
fn splice(source: &str, mut edits: Vec<Edit>) -> Option<Vec<u8>> {
    if edits.is_empty() {
        return None;
    }
    edits.sort_by_key(|(span, _)| span.start);
    let mut out = source.to_owned();
    for (span, replacement) in edits.into_iter().rev() {
        out.replace_range(span, &replacement);
    }
    Some(out.into_bytes())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rows_inserted(at: u32, count: u32) -> SheetAxes {
        let mut axes = SheetAxes::default();
        axes.rows.insert(at, count);
        axes
    }

    #[test]
    fn a_span_widens_over_inserted_tracks_and_narrows_over_deleted_ones() {
        let mut axis = AxisMap::identity(100);
        axis.insert(3, 2);
        assert_eq!(span(&axis, 1, 4).unwrap(), Some((1, 6)));
        assert_eq!(span(&axis, 3, 4).unwrap(), Some((5, 6)));
        assert_eq!(span(&axis, 0, 2).unwrap(), Some((0, 2)));
        axis.delete(5, 2);
        assert_eq!(span(&axis, 3, 4).unwrap(), None);
        assert_eq!(span(&axis, 2, 5).unwrap(), Some((2, 5)));
    }

    #[test]
    fn a_track_move_that_splits_a_span_is_refused() {
        let mut axis = AxisMap::identity(100);
        axis.move_block(4, 1, 10);
        assert!(span(&axis, 2, 6).is_err());
        assert_eq!(span(&axis, 20, 30).unwrap(), Some((20, 30)));
    }

    #[test]
    fn a_stop_formula_follows_its_cells_or_is_unknown() {
        let mut wb = Workbook::default();
        wb.sheets.push(xlsx_model::Sheet::new("Data"));
        wb.sheets.push(xlsx_model::Sheet::new("Lists"));
        let mut lists = SheetAxes::default();
        lists.rows.insert(5, 1);
        lists.rows.delete(6, 2);
        lists.rows.delete(1, 1);
        let axes = [Some(rows_inserted(0, 1)), Some(lists)];
        let followed = |formula: &str| {
            let formulas = vec![formula.to_owned()];
            followed_formulas(&wb, &axes, SheetId(0), formulas).map(|formulas| formulas.concat())
        };
        for (formula, after) in [
            ("$A$3", "$A$4"),
            ("SUM(A1:A3)/2", "SUM(A2:A4)/2"),
            ("Data!B1+Lists!B1", "Data!B2+Lists!B1"),
            ("MAX($A$1:$A$1048576)", "MAX($A$1:$A$1048576)"),
            ("MAX(Lists!$A$1:$A$2)", "MAX(Lists!$A$1)"),
            ("MAX(Lists!$A$1:$A$9)", "MAX(Lists!$A$1:$A$7)"),
            ("Lists!$A$2", "#REF!"),
            ("5", "5"),
        ] {
            assert_eq!(followed(formula).as_deref(), Some(after), "{formula}");
        }
        for formula in [
            "SUM(1,",
            "IF($C$1>0,$C$1,)",
            "SUM(Data:Lists!A1)",
            "MAX(Lists!$A$1:$A$6)",
        ] {
            assert_eq!(followed(formula), None, "{formula}");
        }
    }

    #[test]
    fn a_validation_formula_keeps_its_text_unless_a_reference_moves() {
        let axes = rows_inserted(4, 1);
        let sheets = vec![("Data", Some(&axes)), ("Lists", None)];
        let follower = Follower {
            axes: Some(&axes),
            sheets: &sheets,
            certain: false,
        };
        let anchors = Anchors {
            before: CellRef::new(4, 2),
            after: CellRef::new(4, 2),
        };
        let formula = |text: &str| follower.formula(text, anchors).unwrap();
        assert_eq!(formula("AND($A$1>0, Lists!$A$9)"), None);
        assert_eq!(formula(r#""a,b,c""#), None);
        assert_eq!(
            formula("SUM(A3:A6)>Data!B9"),
            Some("SUM(A3:A7)>Data!B10".into())
        );
        assert_eq!(formula("C5>B2"), Some("C6>B2".into()));
        assert_eq!(
            formula("COUNTIF($C:$C,C5)<2"),
            Some("COUNTIF($C:$C,C6)<2".into())
        );
    }

    #[test]
    fn validation_deletion_clips_grouped_endpoints_as_one_range() {
        let mut axes = SheetAxes::default();
        axes.rows.delete(0, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        let anchors = Anchors {
            before: CellRef::new(4, 2),
            after: CellRef::new(4, 2),
        };
        assert_eq!(
            follower.formula("(SUM(((A1)):(B4))>0)", anchors).unwrap(),
            Some("(SUM(((A1)):(B3))>0)".into())
        );
    }

    #[test]
    fn validation_formulas_keep_relative_offsets_from_the_surviving_anchor() {
        let standard = concat!(
            r#"<dataValidations count="2"><dataValidation type="custom" sqref="C3:C10">"#,
            "<formula1>ISNUMBER(C3)</formula1></dataValidation>",
            r#"<dataValidation type="custom" sqref="C3:C10">"#,
            "<formula1>AND($A3,$A$1,C1)</formula1></dataValidation></dataValidations>",
        );
        let extended = concat!(
            r#"<extLst><ext><x14:dataValidations count="2"><x14:dataValidation type="custom">"#,
            "<x14:formula1><xm:f>ISNUMBER(C3)</xm:f></x14:formula1>",
            "<xm:sqref>C3:C10</xm:sqref></x14:dataValidation>",
            r#"<x14:dataValidation type="custom">"#,
            "<x14:formula1><xm:f>AND($A3,$A$1,C1)</xm:f></x14:formula1>",
            "<xm:sqref>C3:C10</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>",
        );
        let mut delete_first = SheetAxes::default();
        delete_first.rows.delete(0, 1);
        let mut delete_anchor = SheetAxes::default();
        delete_anchor.rows.delete(2, 1);
        let insert_above = rows_inserted(1, 1);
        let sheets = Vec::new();
        for (in_extension, xml) in [(false, standard), (true, extended)] {
            for (axes, sqref, formula, mixed) in [
                (&delete_anchor, "C3:C9", "ISNUMBER(C3)", "AND($A3,$A$1,C2)"),
                (
                    &delete_first,
                    "C2:C9",
                    "ISNUMBER(C2)",
                    "AND($A2,#REF!,#REF!)",
                ),
                (&insert_above, "C4:C11", "ISNUMBER(C4)", "AND($A4,$A$1,C1)"),
            ] {
                let follower = Follower {
                    axes: Some(axes),
                    sheets: &sheets,
                    certain: false,
                };
                let moved = follower
                    .fragment(xml.as_bytes(), in_extension)
                    .unwrap()
                    .unwrap();
                assert_eq!(
                    String::from_utf8(moved).unwrap(),
                    xml.replace("C3:C10", sqref)
                        .replace("ISNUMBER(C3)", formula)
                        .replace("AND($A3,$A$1,C1)", mixed)
                );
            }
        }
    }

    #[test]
    fn a_validation_uses_the_next_range_as_anchor_when_the_first_is_deleted() {
        let xml = concat!(
            r#"<dataValidations count="1"><dataValidation type="custom" sqref="C3 F7:F8">"#,
            "<formula1>AND($A3,C$1)</formula1></dataValidation></dataValidations>",
        );
        let mut axes = SheetAxes::default();
        axes.rows.delete(2, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        let moved = follower.fragment(xml.as_bytes(), false).unwrap().unwrap();
        assert_eq!(
            String::from_utf8(moved).unwrap(),
            xml.replace("C3 F7:F8", "F6:F7")
                .replace("AND($A3,C$1)", "AND($A6,F$1)")
        );
    }

    #[test]
    fn validation_ranges_whose_mixed_endpoints_would_swap_are_refused() {
        let mut axes = SheetAxes::default();
        axes.rows.delete(2, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        for (sqref, formula) in [("C3 C1:C2", "SUM($B$2:B3)"), ("C3 C6:C7", "SUM(4:$5)")] {
            let xml = format!(
                "<dataValidations count=\"1\"><dataValidation type=\"custom\" sqref=\"{sqref}\">\
                 <formula1>{formula}</formula1></dataValidation></dataValidations>"
            );
            let refused = follower.fragment(xml.as_bytes(), false);
            assert!(matches!(refused, Err(Refusal::Unreadable)), "{formula}");
        }
    }

    #[test]
    fn unreadable_validation_formulas_on_an_unedited_sheet_are_preserved() {
        let xml = concat!(
            r#"<dataValidations count="1"><dataValidation type="custom" sqref="B2:B10">"#,
            "<formula1>{}</formula1></dataValidation></dataValidations>",
        );
        let axes = rows_inserted(0, 1);
        let unedited = SheetAxes::default();
        for own in [None, Some(&unedited)] {
            let sheets = vec![("Sheet1", Some(&axes)), ("Sheet2", own)];
            let follower = Follower {
                axes: own,
                sheets: &sheets,
                certain: false,
            };
            for formula in [
                "$A$1#",
                "",
                "SUM(Sheet2!B2:Sheet2!A1)",
                "SUM(Sheet2!$B$2:Sheet2!A1)",
            ] {
                let fragment = xml.replace("{}", formula);
                let moved = follower.fragment(fragment.as_bytes(), false).unwrap();
                assert_eq!(moved, None, "{formula:?}");
            }
            let fragment = xml.replace("{}", "Sheet1!$A$1#");
            let refused = follower.fragment(fragment.as_bytes(), false);
            assert!(matches!(refused, Err(Refusal::Unreadable)));
        }
    }

    #[test]
    fn validations_with_empty_sqref_are_preserved_on_an_edited_sheet() {
        let standard = concat!(
            r#"<dataValidations count="1"><dataValidation type="any" sqref="" prompt="Note"/>"#,
            "</dataValidations>",
        );
        let extended = concat!(
            r#"<extLst><ext><x14:dataValidations count="1"><x14:dataValidation type="any">"#,
            "<xm:sqref></xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>",
        );
        let axes = rows_inserted(0, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        for (in_extension, xml) in [(false, standard), (true, extended)] {
            let moved = follower.fragment(xml.as_bytes(), in_extension).unwrap();
            assert_eq!(moved, None);
        }
    }

    #[test]
    fn a_self_closing_extension_group_does_not_count_the_next_groups_validations() {
        let removed = "<x14:dataValidation><xm:sqref>A3</xm:sqref></x14:dataValidation>";
        let xml = format!(
            concat!(
                r#"<extLst><ext><x14:dataValidations count="0"/></ext>"#,
                r#"<ext><x14:dataValidations count="2">{}"#,
                "<x14:dataValidation><xm:sqref>B4</xm:sqref></x14:dataValidation>",
                "</x14:dataValidations></ext></extLst>",
            ),
            removed,
        );
        let mut axes = SheetAxes::default();
        axes.rows.delete(2, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        let moved = follower.fragment(xml.as_bytes(), true).unwrap().unwrap();
        assert_eq!(
            String::from_utf8(moved).unwrap(),
            xml.replace("count=\"2\"", "count=\"1\"")
                .replace(removed, "")
                .replace("B4", "B3")
        );
    }

    #[test]
    fn a_bom_preserves_offsets_when_annotations_are_dropped_and_moved() {
        let mut axes = SheetAxes::default();
        axes.rows.delete(2, 1);
        let follower = Follower {
            axes: Some(&axes),
            sheets: &Vec::new(),
            certain: false,
        };
        let comments = concat!(
            "\u{feff}<comments><commentList>",
            r#"<comment ref="A3"><text>Drop</text></comment>"#,
            r#"<comment ref="B5"><text>Keep</text></comment></commentList></comments>"#,
        );
        let threads = comments
            .replace("comment ref", "threadedComment ref")
            .replace("</comment>", "</threadedComment>");
        let dropped = concat!(
            r#"<v:shape><x:ClientData ObjectType="Note">"#,
            "<x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>",
        );
        let notes = format!(
            concat!(
                "\u{feff}",
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml""#,
                r#" xmlns:x="urn:schemas-microsoft-com:office:excel">{}"#,
                r#"<v:shape><x:ClientData ObjectType="Note">"#,
                "<x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>",
            ),
            dropped,
        );
        let fragment = concat!(
            "\u{feff}",
            r#"<dataValidations count="2"><dataValidation sqref="A3"/>"#,
            r#"<dataValidation sqref="B5"><formula1>B5</formula1>"#,
            "</dataValidation></dataValidations>",
        );
        let cases = [
            (
                follow_comment_refs(comments.as_bytes(), b"comment", &axes),
                comments
                    .replace("<comment ref=\"A3\"><text>Drop</text></comment>", "")
                    .replace("B5", "B4"),
            ),
            (
                follow_comment_refs(threads.as_bytes(), b"threadedComment", &axes),
                threads
                    .replace(
                        r#"<threadedComment ref="A3"><text>Drop</text></threadedComment>"#,
                        "",
                    )
                    .replace("B5", "B4"),
            ),
            (
                follow_notes(notes.as_bytes(), &axes),
                notes
                    .replace(dropped, "")
                    .replace("<x:Row>4</x:Row>", "<x:Row>3</x:Row>"),
            ),
            (
                follower.fragment(fragment.as_bytes(), false),
                fragment
                    .replace("count=\"2\"", "count=\"1\"")
                    .replace("<dataValidation sqref=\"A3\"/>", "")
                    .replace("B5", "B4"),
            ),
        ];
        for (moved, expected) in cases {
            let moved = moved.unwrap().unwrap();
            assert_eq!(moved, expected.as_bytes());
            let mut reader = Reader::from_reader(moved.as_slice());
            while !matches!(reader.read_event().unwrap(), Event::Eof) {}
        }
    }

    #[test]
    fn notes_move_with_their_cell_and_keep_the_box_size() {
        let vml = "<xml><v:shape><x:ClientData ObjectType=\"Note\"><x:Anchor>1, 15, 3, 2, 3, 15, 7, 4</x:Anchor><x:Row>3</x:Row><x:Column>1</x:Column></x:ClientData></v:shape><v:shape><x:ClientData ObjectType=\"Checkbox\"><x:Row>9</x:Row></x:ClientData></v:shape></xml>";
        let moved = follow_notes(vml.as_bytes(), &rows_inserted(0, 2))
            .unwrap()
            .unwrap();
        assert_eq!(
            String::from_utf8(moved).unwrap(),
            vml.replace("1, 15, 3, 2, 3, 15, 7, 4", "1, 15, 5, 2, 3, 15, 9, 4")
                .replace("<x:Row>3</x:Row>", "<x:Row>5</x:Row>")
        );
        assert!(
            follow_notes(vml.as_bytes(), &rows_inserted(4, 2))
                .unwrap()
                .is_none()
        );
    }
}
