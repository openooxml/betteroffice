//! Comments and data validations follow a sheet's row and column edits. The model holds
//! neither: validations stay in the preserved worksheet (`dataValidations` and the x14 ones in
//! `extLst`), and comments, threaded comments and their legacy VML notes in parts of their own.
//! Each is patched in place through the sheet's [`SheetAxes`]: a range widens over tracks
//! inserted inside it and narrows over deleted ones, as a formula range does, and a validation
//! formula follows the axes of the sheets it reads. A comment or validation every cell of which
//! was deleted is dropped, as Excel drops it. What cannot be placed exactly (a range a track move
//! splits, markup that does not read) is an error, which the edit-time check turns into a refused
//! edit; only bytes that move change.

use std::borrow::Cow;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use xlsx_calc::parser::{Expr, parse_formula_for_rewrite};
use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::sheet_qualifier::sheet_names_equal;
use xlsx_model::{CellRange, CellRef, ErrorValue, Workbook};

use crate::axis::{AxisMap, SheetAxes};
use crate::package::{
    PreservedPackage, PreservedSheet, XmlTemplate, parse_relationships, relationship_part_path,
};
use crate::xml::{attr, formula_text, resolve_entity, resolve_part_name};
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
    /// The markup does not read as anchors this patch can move.
    Unreadable,
}

/// `template` with its data validations moved through `axes` and their formulas through the
/// axes of the sheets they read; `None` when nothing moves.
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
    let follower = Follower { axes, sheets };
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
        let bytes =
            follower
                .fragment(&child.bytes, in_extension)
                .map_err(|refusal| match refusal {
                    Refusal::Deleted => ParseError::UnsupportedEdit(format!(
                        "{part} holds a data validation on cells this edit deletes"
                    )),
                    Refusal::Unreadable => cannot_follow(part),
                })?;
        if let Some(bytes) = bytes {
            patched.get_or_insert_with(|| template.clone()).children[index].bytes = bytes;
        }
    }
    Ok(patched)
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
        let Some(bytes) = package.part_bytes(&path) else {
            continue;
        };
        let patched = if element == b"ClientData" {
            follow_notes(bytes, axes)
        } else {
            follow_comment_refs(bytes, element, axes)
        }
        .map_err(|_| cannot_follow(&path))?;
        if let Some(bytes) = patched
            && !moved.iter().any(|(seen, _)| *seen == path)
        {
            moved.push((path, bytes));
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

/// Moves validation ranges through one sheet's axes and validation formulas through the axes of
/// the sheets they name.
struct Follower<'a> {
    axes: Option<&'a SheetAxes>,
    sheets: &'a SheetAxesByName<'a>,
}

#[derive(Clone, Copy)]
enum Content {
    Formula,
    Sqref,
}

enum Sqref {
    Kept,
    Moved(String),
    /// Every cell of every range was deleted.
    Deleted,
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
}

/// Drops a validation that covers no cell any more, with the edits made inside it.
fn close_validation(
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
    }
    Ok(())
}

impl Follower<'_> {
    /// One `dataValidations` or `extLst` child with its validation ranges and formulas moved and
    /// the validations with no cell left dropped; `None` when nothing changes. Extension content
    /// outside an x14 validation is left alone.
    fn fragment(&self, bytes: &[u8], in_extension: bool) -> Result<Option<Vec<u8>>, Refusal> {
        let source = std::str::from_utf8(bytes).map_err(|_| Refusal::Unreadable)?;
        let mut reader = Reader::from_str(source);
        let mut stack: Vec<Vec<u8>> = Vec::new();
        let mut text: Option<(usize, String, Content)> = None;
        let mut edits = Vec::new();
        let mut group: Option<Group> = None;
        let mut validation: Option<Validation> = None;
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
            let end = reader.buffer_position() as usize;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    if text.is_some() {
                        return Err(Refusal::Unreadable);
                    }
                    let name = element.local_name().as_ref().to_vec();
                    match name.as_slice() {
                        b"dataValidations" if group.is_none() => {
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
                            };
                            if !in_extension
                                && let Some((span, value)) =
                                    attribute_span(source, element, b"sqref")?
                            {
                                match self.sqref(value)? {
                                    Sqref::Kept => {}
                                    Sqref::Moved(moved) => edits.push((span, moved)),
                                    Sqref::Deleted => opened.dropped = true,
                                }
                            }
                            validation = Some(opened);
                        }
                        _ => {}
                    }
                    if matches!(event, Event::Empty(_)) {
                        if name == b"dataValidation" {
                            close_validation(validation.take(), end, &mut edits, group.as_mut())?;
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
                        match content {
                            Content::Formula => {
                                if let Some(moved) = self.formula(&value)? {
                                    edits.push((content_start..start, formula_text(&moved)));
                                }
                            }
                            Content::Sqref => match self.sqref(&value)? {
                                Sqref::Kept => {}
                                Sqref::Moved(moved) => edits.push((content_start..start, moved)),
                                Sqref::Deleted => {
                                    validation.as_mut().ok_or(Refusal::Unreadable)?.dropped = true;
                                }
                            },
                        }
                    }
                    match name.as_ref() {
                        b"dataValidation" => {
                            close_validation(validation.take(), end, &mut edits, group.as_mut())?;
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

    /// A space-separated list of ranges moved through the sheet's axes, without the ranges every
    /// cell of which was deleted.
    fn sqref(&self, value: &str) -> Result<Sqref, Refusal> {
        let Some(axes) = self.axes.filter(|axes| !axes.is_identity()) else {
            return Ok(Sqref::Kept);
        };
        let mut changed = false;
        let mut moved = Vec::new();
        for range in value.split_whitespace() {
            let range = CellRange::parse_a1(range).map_err(|_| Refusal::Unreadable)?;
            let after = moved_range(axes, range)?;
            changed |= after != Some(range);
            moved.extend(after);
        }
        Ok(if moved.is_empty() {
            Sqref::Deleted
        } else if changed {
            Sqref::Moved(
                moved
                    .iter()
                    .map(CellRange::to_a1)
                    .collect::<Vec<_>>()
                    .join(" "),
            )
        } else {
            Sqref::Kept
        })
    }

    /// Formula text with every reference moved through the axes of the sheet it names;
    /// `None` when none moves.
    fn formula(&self, value: &str) -> Result<Option<String>, Refusal> {
        let expr = parse_formula_for_rewrite(value).map_err(|_| Refusal::Unreadable)?;
        let mut changed = false;
        let moved = self.follow(&expr, &mut changed)?;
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

    fn follow(&self, expr: &Expr, changed: &mut bool) -> Result<Expr, Refusal> {
        Ok(match expr {
            Expr::Ref { sheet, cell } => match self.axes_of(sheet)? {
                Some(axes) => match moved_cell(axes, *cell) {
                    Some(after) if after == *cell => expr.clone(),
                    after => replaced(
                        changed,
                        after.map(|cell| Expr::Ref {
                            sheet: sheet.clone(),
                            cell,
                        }),
                    ),
                },
                None => expr.clone(),
            },
            Expr::Range { sheet, range } => match self.axes_of(sheet)? {
                Some(axes) => match moved_range(axes, *range)? {
                    Some(after) if after == *range => expr.clone(),
                    after => replaced(
                        changed,
                        after.map(|range| Expr::Range {
                            sheet: sheet.clone(),
                            range,
                        }),
                    ),
                },
                None => expr.clone(),
            },
            Expr::ColumnRange { sheet, range } => match self.axes_of(sheet)? {
                Some(axes) => match span(&axes.cols, range.start, range.end)? {
                    Some((start, end)) if (start, end) == (range.start, range.end) => expr.clone(),
                    after => replaced(
                        changed,
                        after.map(|(start, end)| Expr::ColumnRange {
                            sheet: sheet.clone(),
                            range: xlsx_calc::ColumnRange {
                                start,
                                end,
                                ..*range
                            },
                        }),
                    ),
                },
                None => expr.clone(),
            },
            Expr::RowRange { sheet, range } => match self.axes_of(sheet)? {
                Some(axes) => match span(&axes.rows, range.start, range.end)? {
                    Some((start, end)) if (start, end) == (range.start, range.end) => expr.clone(),
                    after => replaced(
                        changed,
                        after.map(|(start, end)| Expr::RowRange {
                            sheet: sheet.clone(),
                            range: xlsx_calc::RowRange {
                                start,
                                end,
                                ..*range
                            },
                        }),
                    ),
                },
                None => expr.clone(),
            },
            // two cell ends are one span, which widens and narrows as a whole
            Expr::RangeJoin { start, end } => match (start.as_ref(), end.as_ref()) {
                (
                    Expr::Ref { sheet, cell: first },
                    Expr::Ref {
                        sheet: other,
                        cell: last,
                    },
                ) if sheet == other => match self.axes_of(sheet)? {
                    Some(axes) => {
                        let range = CellRange {
                            start: *first,
                            end: *last,
                        };
                        match moved_range(axes, range)? {
                            Some(after) if after == range => expr.clone(),
                            after => replaced(
                                changed,
                                after.map(|range| Expr::RangeJoin {
                                    start: Box::new(Expr::Ref {
                                        sheet: sheet.clone(),
                                        cell: range.start,
                                    }),
                                    end: Box::new(Expr::Ref {
                                        sheet: sheet.clone(),
                                        cell: range.end,
                                    }),
                                }),
                            ),
                        }
                    }
                    None => expr.clone(),
                },
                _ => Expr::RangeJoin {
                    start: Box::new(self.follow(start, changed)?),
                    end: Box::new(self.follow(end, changed)?),
                },
            },
            Expr::Unary { op, expr } => Expr::Unary {
                op: *op,
                expr: Box::new(self.follow(expr, changed)?),
            },
            Expr::Percent(expr) => Expr::Percent(Box::new(self.follow(expr, changed)?)),
            Expr::Binary { op, lhs, rhs } => Expr::Binary {
                op: *op,
                lhs: Box::new(self.follow(lhs, changed)?),
                rhs: Box::new(self.follow(rhs, changed)?),
            },
            Expr::FuncCall { name, func, args } => Expr::FuncCall {
                name: name.clone(),
                func: *func,
                args: args
                    .iter()
                    .map(|arg| self.follow(arg, changed))
                    .collect::<Result<_, _>>()?,
            },
            _ => expr.clone(),
        })
    }
}

/// What a moved reference becomes: `#REF!` once every cell it named was deleted.
fn replaced(changed: &mut bool, after: Option<Expr>) -> Expr {
    *changed = true;
    after.unwrap_or(Expr::Error(ErrorValue::Ref))
}

fn moved_cell(axes: &SheetAxes, cell: CellRef) -> Option<CellRef> {
    Some(CellRef {
        row: axes.rows.current(cell.row)?,
        col: axes.cols.current(cell.col)?,
        ..cell
    })
}

/// `range` after the edits; `None` when every row or every column of it was deleted.
fn moved_range(axes: &SheetAxes, range: CellRange) -> Result<Option<CellRange>, Refusal> {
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
    let mut reader = Reader::from_str(source);
    let mut edits = Vec::new();
    let mut dropping = None;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = reader.buffer_position() as usize;
        match event {
            Event::Start(ref comment) | Event::Empty(ref comment)
                if comment.local_name().as_ref() == element =>
            {
                let (span, value) =
                    attribute_span(source, comment, b"ref")?.ok_or(Refusal::Unreadable)?;
                let at = CellRef::parse_a1(value).map_err(|_| Refusal::Unreadable)?;
                match moved_cell(axes, at) {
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
    let mut reader = Reader::from_str(source);
    // VML from older writers leaves tags such as `<br>` open
    reader.config_mut().check_end_names = false;
    let mut shape: Option<(usize, bool)> = None;
    let mut note: Option<Note> = None;
    let mut field: Option<usize> = None;
    let mut edits = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| Refusal::Unreadable)?;
        let end = reader.buffer_position() as usize;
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
        let Some(moved) = moved_cell(axes, at) else {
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
    fn a_validation_formula_keeps_its_text_unless_a_reference_moves() {
        let axes = rows_inserted(4, 1);
        let sheets = vec![("Data", Some(&axes)), ("Lists", None)];
        let follower = Follower {
            axes: Some(&axes),
            sheets: &sheets,
        };
        let formula = |text: &str| follower.formula(text).unwrap();
        assert_eq!(formula("AND(A1>0, Lists!$A$9)"), None);
        assert_eq!(formula(r#""a,b,c""#), None);
        assert_eq!(
            formula("SUM(A3:A6)>Data!B9"),
            Some("SUM(A3:A7)>Data!B10".into())
        );
        assert_eq!(
            formula("COUNTIF($C:$C,C5)<2"),
            Some("COUNTIF($C:$C,C6)<2".into())
        );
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
