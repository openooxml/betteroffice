use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use serde_json::Value;

use crate::paragraph_identity::{
    ParagraphOccurrence, attribute, paragraph_occurrences, tags, unescaped,
};

use super::context::RecordedParagraphs;
use super::paragraph_ids::S13TablePatch;
use super::s13::element_span;
use super::splice::{
    deleted_table, holds_markers, keeps_table_ranges, recorded_entries, xml_positions,
};

type Edit = (Range<usize>, u8, String);

#[derive(Default)]
pub(super) struct TableEdits {
    pub edits: Vec<Edit>,
    pub paragraphs: BTreeSet<u32>,
    pub inserted: BTreeSet<usize>,
    pub reasons: Vec<String>,
}

struct Child<'a> {
    name: &'a str,
    span: Range<usize>,
}

fn children(xml: &str) -> Option<Vec<Child<'_>>> {
    let mut result = Vec::new();
    let mut depth = 0usize;
    for tag in tags(xml)? {
        if tag.end {
            depth = depth.checked_sub(1)?;
        } else {
            if depth == 1 {
                let span = element_span(&xml[tag.range.start..], &[])?;
                result.push(Child {
                    name: tag.name,
                    span: tag.range.start + span.start..tag.range.start + span.end,
                });
            }
            depth += usize::from(!tag.empty);
        }
    }
    Some(result)
}

fn named(xml: &str, name: &str) -> Option<Vec<Range<usize>>> {
    Some(
        children(xml)?
            .into_iter()
            .filter(|child| child.name == name)
            .map(|child| child.span)
            .collect(),
    )
}

fn patch_child(
    xml: &str,
    name: &str,
    replacement: Option<&str>,
    rank: fn(&str) -> usize,
) -> Option<String> {
    let parts = children(xml)?;
    let mut output = xml.to_owned();
    if let Some(child) = parts.iter().find(|child| child.name == name) {
        output.replace_range(child.span.clone(), replacement.unwrap_or_default());
    } else if let Some(replacement) = replacement {
        let scanned = tags(xml)?;
        let root = scanned.first()?;
        if root.empty {
            let opening = xml.strip_suffix("/>")?;
            output = format!("{opening}>{replacement}</{}>", root.name);
        } else {
            let at = parts
                .iter()
                .find(|child| rank(child.name) > rank(name))
                .map_or(scanned.last()?.range.start, |child| child.span.start);
            output.insert_str(at, replacement);
        }
    }
    Some(output)
}

fn stories(row: &Value) -> Option<Vec<&str>> {
    row["cells"]
        .as_array()?
        .iter()
        .map(|cell| cell["story"].as_str())
        .collect()
}

fn changed_key(before: &Value, after: &Value, ignored: &[&str]) -> Option<String> {
    let old = before.as_object()?;
    let new = after.as_object()?;
    old.keys()
        .chain(new.keys())
        .find(|key| !ignored.contains(&key.as_str()) && old.get(*key) != new.get(*key))
        .cloned()
}

fn row_reason(before: &Value, after: &Value) -> Option<String> {
    if let Some(key) = changed_key(&before["trPr"], &after["trPr"], &[]) {
        return Some(format!("table:{key}"));
    }
    for (old, cell) in before["cells"]
        .as_array()?
        .iter()
        .zip(after["cells"].as_array()?)
    {
        if let Some(key) = changed_key(&old["tcPr"], &cell["tcPr"], &[]) {
            return Some(format!("table:{key}"));
        }
    }
    None
}

struct Paragraphs<'a> {
    source: &'a str,
    source_paragraphs: Vec<ParagraphOccurrence>,
    target: &'a str,
    recorded: &'a RecordedParagraphs,
    rendered: &'a BTreeMap<u32, String>,
    target_entries: BTreeMap<usize, Option<usize>>,
    insertion_indices: BTreeMap<usize, usize>,
}

impl<'a> Paragraphs<'a> {
    fn new(
        source: &'a str,
        target: &'a str,
        recorded: &'a RecordedParagraphs,
        rendered: &'a BTreeMap<u32, String>,
    ) -> Option<Self> {
        let target_paragraphs = paragraph_occurrences(target)?;
        let entries = recorded_entries(target, recorded)?;
        let insertion_indices = recorded
            .order
            .iter()
            .enumerate()
            .filter(|(_, ordinal)| ordinal.is_none())
            .enumerate()
            .map(|(index, (at, _))| (at, index))
            .collect();
        Some(Self {
            source,
            source_paragraphs: paragraph_occurrences(source)?,
            target,
            recorded,
            rendered,
            insertion_indices,
            target_entries: target_paragraphs
                .iter()
                .zip(entries)
                .map(|(paragraph, entry)| (paragraph.tag.start, entry))
                .collect(),
        })
    }

    fn replacement(&self, target: Range<usize>) -> Option<String> {
        let mut result = self.target[target.clone()].to_owned();
        for (start, entry) in self.target_entries.range(target.clone()).rev() {
            let Some(ordinal) = entry.and_then(|entry| self.recorded.order[entry]) else {
                continue;
            };
            let xml = self.rendered.get(&ordinal)?;
            let span = element_span(&self.target[*start..], &[])?;
            result.replace_range(*start - target.start..*start + span.end - target.start, xml);
        }
        Some(result)
    }

    /// The paragraphs written in `target` that the source lacks, by their index among those.
    fn insertions(&self, target: Range<usize>) -> impl Iterator<Item = usize> + '_ {
        self.target_entries
            .range(target)
            .filter_map(|(_, entry)| self.insertion_indices.get(entry.as_ref()?).copied())
    }
}

fn table_rank(name: &str) -> usize {
    [
        "w:tblStyle",
        "w:tblpPr",
        "w:tblOverlap",
        "w:bidiVisual",
        "w:tblStyleRowBandSize",
        "w:tblStyleColBandSize",
        "w:tblW",
        "w:jc",
        "w:tblCellSpacing",
        "w:tblInd",
        "w:tblBorders",
        "w:shd",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
        "w:tblCaption",
        "w:tblDescription",
        "w:tblPrChange",
    ]
    .iter()
    .position(|candidate| *candidate == name)
    .unwrap_or(usize::MAX)
}

fn table_property(key: &str) -> Option<&'static str> {
    Some(match key {
        "styleId" => "w:tblStyle",
        "floating" => "w:tblpPr",
        "overlap" => "w:tblOverlap",
        "bidi" => "w:bidiVisual",
        "width" | "widthType" => "w:tblW",
        "justification" => "w:jc",
        "cellSpacing" => "w:tblCellSpacing",
        "indent" => "w:tblInd",
        "borders" => "w:tblBorders",
        "shading" => "w:shd",
        "tableLayout" | "layout" => "w:tblLayout",
        "cellMargins" => "w:tblCellMar",
        "look" => "w:tblLook",
        "styleRowBandSize" => "w:tblStyleRowBandSize",
        "styleColBandSize" => "w:tblStyleColBandSize",
        "caption" => "w:tblCaption",
        "description" => "w:tblDescription",
        "tblPrChange" => "w:tblPrChange",
        _ => return None,
    })
}

fn metadata_edits(
    source: &str,
    target: &str,
    offset: usize,
    patch: &S13TablePatch,
) -> Option<Vec<(Range<usize>, u8, String)>> {
    if changed_key(&patch.before, &patch.after, &["rows", "grid", "tblPr"]).is_some() {
        return None;
    }
    let mut edits = Vec::new();
    if patch.before["grid"] != patch.after["grid"] {
        let old = named(source, "w:tblGrid")?;
        let new = named(target, "w:tblGrid")?;
        let mut replacement = new
            .first()
            .map_or(String::new(), |span| target[span.clone()].to_owned());
        // A tracked change of the grid holds the older grid, which stays the same.
        if !replacement.is_empty()
            && let Some(grid) = old.first().map(|span| &source[span.clone()])
            && let Some(change) = named(grid, "w:tblGridChange")?.first()
        {
            let change = Some(&grid[change.clone()]);
            replacement = patch_child(&replacement, "w:tblGridChange", change, |_| 0)?;
        }
        let span = old.first().cloned().unwrap_or_else(|| {
            let at = named(source, "w:tr")
                .and_then(|rows| rows.first().cloned())
                .map_or(source.len(), |row| row.start);
            at..at
        });
        edits.push((offset + span.start..offset + span.end, 0, replacement));
    }
    let before = patch.before["tblPr"].as_object()?;
    let after = patch.after["tblPr"].as_object()?;
    let mut properties = BTreeSet::new();
    for key in before.keys().chain(after.keys()) {
        if before.get(key) == after.get(key) {
            continue;
        }
        if key == "_originalFormatting" {
            let empty = serde_json::Map::new();
            let old = before.get(key).and_then(Value::as_object).unwrap_or(&empty);
            let new = after.get(key).and_then(Value::as_object).unwrap_or(&empty);
            for key in old.keys().chain(new.keys()) {
                if old.get(key) != new.get(key) && key != "styleCascade" {
                    properties.insert(table_property(key)?);
                }
            }
        } else {
            properties.insert(table_property(key)?);
        }
    }
    if !properties.is_empty() {
        let old = named(source, "w:tblPr")?;
        let new = named(target, "w:tblPr")?;
        let original = old
            .first()
            .map_or("<w:tblPr/>", |span| &source[span.clone()]);
        let written = new
            .first()
            .map_or("<w:tblPr/>", |span| &target[span.clone()]);
        let mut patched = original.to_owned();
        let mut properties: Vec<_> = properties.into_iter().collect();
        crate::sort::sort_by_key(&mut properties, &|name| table_rank(name));
        for name in properties {
            let child = named(written, name)?;
            let replacement = child.first().map(|span| &written[span.clone()]);
            patched = patch_child(&patched, name, replacement, table_rank)?;
        }
        let span = old.first().cloned().unwrap_or_else(|| {
            let at = tags(source)
                .and_then(|tags| tags.first().map(|tag| tag.range.end))
                .unwrap_or_default();
            at..at
        });
        if patched != original {
            edits.push((offset + span.start..offset + span.end, 0, patched));
        }
    }
    Some(edits)
}

#[derive(Clone, Copy, Default, PartialEq)]
enum Merge {
    #[default]
    None,
    Restart,
    Continue,
}

#[derive(Clone, Default)]
struct Cell {
    span: Range<usize>,
    /// What follows its properties.
    content: Range<usize>,
    /// Its first grid column and how many it covers.
    grid: (usize, usize),
    merge: Merge,
}

#[derive(Clone, Default)]
struct Row {
    span: Range<usize>,
    /// The table's child holding it: the row itself or a content control around it.
    child: Range<usize>,
    /// Where its properties end.
    cells_at: usize,
    /// The grid columns before and after its cells.
    skipped: [usize; 2],
    cells: Vec<Cell>,
}

impl Row {
    /// Whether both rows place their cells the same way on the grid.
    fn aligned(&self, other: &Row) -> bool {
        let place = |cell: &Cell| (cell.grid, cell.merge);
        self.skipped == other.skipped
            && self
                .cells
                .iter()
                .map(place)
                .eq(other.cells.iter().map(place))
    }

    /// What `xml` holds before each cell of the row and behind the last one, up to the row's end.
    fn gaps<'x>(&self, xml: &'x str) -> Option<Vec<&'x str>> {
        let starts = self.cells.iter().map(|cell| cell.span.start);
        let ends = self.cells.iter().map(|cell| cell.span.end);
        std::iter::once(self.cells_at)
            .chain(ends)
            .zip(starts.chain([self.span.end]))
            .map(|(from, to)| xml.get(from..to))
            .collect()
    }

    /// The cells of the model row `value`, which may leave out those merged into the one above.
    fn modelled(&self, value: &Value) -> Option<Vec<&Cell>> {
        let count = value["cells"].as_array()?.len();
        let cells: Vec<_> = (self.cells.iter())
            .filter(|cell| self.cells.len() == count || cell.merge != Merge::Continue)
            .collect();
        (cells.len() == count).then_some(cells)
    }
}

/// A table outside paragraphs, with the rows, cells and paragraphs that are its own, not those of
/// a table nested in it.
#[derive(Clone, Default)]
struct Table {
    span: Range<usize>,
    rows: Vec<Row>,
    own: BTreeSet<u32>,
    /// Every paragraph in it, also in nested tables.
    paragraphs: Range<u32>,
}

/// Where an element stands in the innermost table around it.
#[derive(Clone, PartialEq)]
enum Level {
    /// In the table, within this child of it if any.
    Table(Option<Range<usize>>),
    Row,
    RowProperties,
    Cell,
    CellProperties,
    Paragraph,
    Other,
}

fn tables(xml: &str) -> Option<Vec<Table>> {
    let positions = xml_positions(xml)?;
    let starts: Vec<usize> = positions
        .paragraphs
        .iter()
        .map(|at| positions.elements[*at].1.start)
        .collect();
    let ordinal = |at: usize| starts.partition_point(|start| *start < at) as u32;
    let value = |span: &Range<usize>| {
        let element = &xml[span.clone()];
        let tag = tags(element)?.into_iter().next()?;
        attribute(&tag, "w:val").and_then(|range| unescaped(element, range))
    };
    let count = |span: &Range<usize>| value(span).and_then(|value| value.parse::<usize>().ok());
    let opened = |span: &Range<usize>| {
        let tags = tags(&xml[span.clone()])?;
        Some(span.start + tags.first()?.range.end)
    };
    let mut found: Vec<Table> = Vec::new();
    let mut places: Vec<(Option<usize>, Level)> = Vec::with_capacity(positions.elements.len());
    for (name, span, parent) in &positions.elements {
        let (table, level) =
            parent.map_or((None, Level::Other), |parent: usize| places[parent].clone());
        let mut place = (table, Level::Other);
        if level == Level::Paragraph {
            places.push((table, level));
            continue;
        }
        if *name == "w:tbl" {
            found.push(Table {
                span: span.clone(),
                paragraphs: ordinal(span.start)..ordinal(span.end),
                ..Table::default()
            });
            places.push((Some(found.len() - 1), Level::Table(None)));
            continue;
        }
        if *name == "w:p" {
            if let Some(table) = table {
                found[table].own.insert(ordinal(span.start));
            }
            places.push((table, Level::Paragraph));
            continue;
        }
        if let Some(table) = table {
            let rows = &mut found[table].rows;
            let wrapper = matches!(*name, "w:sdt" | "w:sdtContent" | "w:customXml");
            place.1 = match (*name, level) {
                ("w:tr", Level::Table(child)) => {
                    rows.push(Row {
                        span: span.clone(),
                        child: child.unwrap_or_else(|| span.clone()),
                        cells_at: opened(span)?,
                        ..Row::default()
                    });
                    Level::Row
                }
                (_, Level::Table(child)) if wrapper => {
                    Level::Table(Some(child.unwrap_or_else(|| span.clone())))
                }
                ("w:trPr", Level::Row) => {
                    rows.last_mut()?.cells_at = span.end;
                    Level::RowProperties
                }
                ("w:tblPrEx", Level::Row) => {
                    rows.last_mut()?.cells_at = span.end;
                    Level::Other
                }
                ("w:tc", Level::Row) => {
                    let end = span.end.checked_sub("</w:tc>".len())?;
                    let start = opened(span)?;
                    let row = rows.last_mut()?;
                    let column = (row.cells.last()).map_or(row.skipped[0], |cell| {
                        cell.grid.0.saturating_add(cell.grid.1)
                    });
                    row.cells.push(Cell {
                        span: span.clone(),
                        content: start..end.max(start),
                        grid: (column, 1),
                        ..Cell::default()
                    });
                    Level::Cell
                }
                (_, Level::Row) if wrapper => Level::Row,
                ("w:gridBefore" | "w:gridAfter", Level::RowProperties) => {
                    let side = usize::from(*name == "w:gridAfter");
                    rows.last_mut()?.skipped[side] = count(span).unwrap_or(0);
                    Level::Other
                }
                ("w:tcPr", Level::Cell) => {
                    rows.last_mut()?.cells.last_mut()?.content.start = span.end;
                    Level::CellProperties
                }
                ("w:gridSpan", Level::CellProperties) => {
                    rows.last_mut()?.cells.last_mut()?.grid.1 = count(span).unwrap_or(1).max(1);
                    Level::Other
                }
                ("w:vMerge", Level::CellProperties) => {
                    rows.last_mut()?.cells.last_mut()?.merge = match value(span).as_deref() {
                        Some("restart") => Merge::Restart,
                        _ => Merge::Continue,
                    };
                    Level::Other
                }
                (_, Level::Cell) => Level::Cell,
                _ => Level::Other,
            };
        }
        places.push(place);
    }
    Some(found)
}

/// The table each of `patches` changes and the one written for it, unless it was deleted.
fn located(
    source: &str,
    target: &str,
    recorded: &RecordedParagraphs,
    patches: &[S13TablePatch],
) -> Option<Vec<(Table, Option<Table>)>> {
    if patches.is_empty() {
        return Some(Vec::new());
    }
    let source_tables = tables(source)?;
    let target_tables = tables(target)?;
    let written: BTreeMap<u32, u32> = recorded_entries(target, recorded)?
        .into_iter()
        .enumerate()
        .filter_map(|(at, entry)| Some((recorded.order[entry?]?, at as u32)))
        .collect();
    let mut used = BTreeSet::new();
    patches
        .iter()
        .map(|patch| {
            let table = source_tables
                .iter()
                .find(|table| table.own.contains(&patch.ordinal))?;
            if !used.insert(table.span.start) {
                return None;
            }
            let targets = table
                .own
                .iter()
                .filter_map(|ordinal| written.get(ordinal))
                .map(|at| {
                    target_tables
                        .iter()
                        .position(|table| table.own.contains(at))
                })
                .collect::<Option<BTreeSet<_>>>()?;
            let target = match (targets.len(), patch.after.is_null()) {
                (0, true) => None,
                (1, false) => Some(target_tables[*targets.first()?].clone()),
                _ => return None,
            };
            Some((table.clone(), target))
        })
        .collect()
}

/// The source span of the table each of `patches` changes, and the span it was written at unless
/// it was deleted.
pub(super) fn patch_spans(
    source: &str,
    target: &str,
    recorded: &RecordedParagraphs,
    patches: &[S13TablePatch],
) -> Option<Vec<(Range<usize>, Option<Range<usize>>)>> {
    Some(
        located(source, target, recorded, patches)?
            .into_iter()
            .map(|(source, target)| (source.span, target.map(|table| table.span)))
            .collect(),
    )
}

/// The source ordinals of the paragraphs in each table that `patches` give other cells, and
/// whether it is deleted, leaving only the permission markers that reach out of it.
pub(super) fn patched_paragraphs(
    source: &str,
    patches: &[S13TablePatch],
) -> Option<Vec<(Range<u32>, bool)>> {
    if patches.iter().all(keeps_cells) {
        return Some(Vec::new());
    }
    let tables = tables(source)?;
    Some(
        patches
            .iter()
            .filter(|patch| !keeps_cells(patch))
            .filter_map(|patch| {
                let table = (tables.iter()).find(|table| table.own.contains(&patch.ordinal))?;
                let deleted =
                    patch.after.is_null() && deleted_table(&source[table.span.clone()]).is_some();
                Some((table.paragraphs.clone(), deleted))
            })
            .collect(),
    )
}

/// Whether the table still holds the same cells in the same places.
pub(super) fn keeps_cells(patch: &S13TablePatch) -> bool {
    let cells = |table: &Value| -> Option<Vec<Vec<String>>> {
        let rows = table["rows"].as_array()?.iter();
        rows.map(|row| Some(stories(row)?.into_iter().map(str::to_owned).collect()))
            .collect()
    };
    cells(&patch.before).is_some_and(|before| Some(before) == cells(&patch.after))
}

/// The paragraphs of the tables whose cells changed, which are written with their table.
#[derive(Default)]
pub(super) struct Restructured {
    paragraphs: Vec<Range<u32>>,
    /// Those the source lacks, by their index among the recorded ones.
    pub inserted: BTreeSet<usize>,
}

impl Restructured {
    pub fn holds(&self, ordinal: u32) -> bool {
        self.paragraphs.iter().any(|table| table.contains(&ordinal))
    }
}

pub(super) fn restructured(
    source: &str,
    target: &str,
    recorded: &RecordedParagraphs,
    patches: &[S13TablePatch],
) -> Option<Restructured> {
    let mut result = Restructured::default();
    if patches.iter().all(keeps_cells) {
        return Some(result);
    }
    let rendered = BTreeMap::new();
    let paragraphs = Paragraphs::new(source, target, recorded, &rendered)?;
    for (patch, (table, written)) in patches
        .iter()
        .zip(located(source, target, recorded, patches)?)
    {
        if keeps_cells(patch) {
            continue;
        }
        result.paragraphs.push(table.paragraphs);
        if let Some(written) = written {
            result.inserted.extend(paragraphs.insertions(written.span));
        }
    }
    Some(result)
}

fn applied(source: &str, range: Range<usize>, mut edits: Vec<Edit>) -> Option<String> {
    edits.sort_by_key(|(span, rank, _)| (span.start, *rank));
    let mut output = String::with_capacity(range.len());
    let mut cursor = range.start;
    for (span, _, xml) in edits {
        output.push_str(source.get(cursor..span.start)?);
        output.push_str(&xml);
        cursor = span.end;
    }
    output.push_str(source.get(cursor..range.end)?);
    Some(output)
}

/// Whether both cells are written with the same properties: a fill neither changed since the
/// source comes from the table style, which gives it by position.
fn same_properties(before: &Value, after: &Value) -> bool {
    let fill = ["backgroundColor", "_originalResolvedFill"];
    let kept = |cell: &Value| cell["tcPr"][fill[0]] == cell["tcPr"][fill[1]];
    let ignored: &[&str] = if kept(before) && kept(after) {
        &fill
    } else {
        &[]
    };
    before["tcPr"] == after["tcPr"]
        || (before["tcPr"].is_object()
            && after["tcPr"].is_object()
            && changed_key(&before["tcPr"], &after["tcPr"], ignored).is_none())
}

/// For each of `rows`, the story above each cell that the model leaves out as merged into it.
fn covering<'v>(rows: &[Row], values: &'v [Value]) -> Option<Vec<Vec<Option<&'v str>>>> {
    let mut above = BTreeMap::new();
    rows.iter()
        .zip(values)
        .map(|(row, value)| {
            let whole = row.modelled(value)?.len() == row.cells.len();
            let mut stories = stories(value)?.into_iter();
            row.cells
                .iter()
                .map(|cell| {
                    if !whole && cell.merge == Merge::Continue {
                        return Some(above.get(&cell.grid.0).copied());
                    }
                    above.insert(cell.grid.0, stories.next()?);
                    Some(None)
                })
                .collect()
        })
        .collect()
}

/// A row, its model value and the stories that cover its cells: see [`covering`].
#[derive(Clone, Copy)]
struct Placed<'r> {
    row: &'r Row,
    value: &'r Value,
    covered: &'r [Option<&'r str>],
}

/// Writes a table whose cells changed, keeping the source of every row and cell that did not.
struct Rewriter<'a> {
    paragraphs: &'a Paragraphs<'a>,
    removed: &'a BTreeSet<u32>,
    /// The edits of the tables written so far, nested ones first.
    edits: Vec<Edit>,
    /// The spans of those tables in the source and as written.
    done: Vec<(Range<usize>, Range<usize>)>,
}

impl Rewriter<'_> {
    /// `range` of the source with its paragraphs and nested tables as they are written.
    fn render(&mut self, range: Range<usize>) -> Option<String> {
        let source = self.paragraphs.source;
        let (mut edits, rest): (Vec<Edit>, Vec<Edit>) = std::mem::take(&mut self.edits)
            .into_iter()
            .partition(|(span, _, _)| range.start <= span.start && span.end <= range.end);
        self.edits = rest;
        let nested: Vec<_> = edits.iter().map(|(span, _, _)| span.clone()).collect();
        let occurrences = &self.paragraphs.source_paragraphs;
        let first = occurrences.partition_point(|at| at.tag.start < range.start);
        for paragraph in &occurrences[first..] {
            if paragraph.tag.start >= range.end {
                break;
            }
            let Some(xml) = self.paragraphs.rendered.get(&paragraph.ordinal) else {
                continue;
            };
            let start = paragraph.tag.start;
            if nested.iter().any(|span| span.contains(&start)) {
                continue;
            }
            let end = start + element_span(&source[start..], &[])?.end;
            if source[start..end] != *xml {
                edits.push((start..end, 2, xml.clone()));
            }
        }
        applied(source, range, edits)
    }

    /// Whether the cell was written with the paragraphs it holds in the source.
    fn same_paragraphs(&self, old: &Cell, new: &Cell) -> bool {
        let paragraphs = self.paragraphs;
        let occurrences = &paragraphs.source_paragraphs;
        let first = occurrences.partition_point(|at| at.tag.start < old.span.start);
        let source = occurrences[first..]
            .iter()
            .take_while(|paragraph| paragraph.tag.start < old.span.end)
            .filter(|paragraph| {
                (paragraphs.rendered.contains_key(&paragraph.ordinal)
                    || self.removed.contains(&paragraph.ordinal))
                    && !(self.done.iter()).any(|(span, _)| span.contains(&paragraph.tag.start))
            })
            .map(|paragraph| Some(paragraph.ordinal));
        let written = paragraphs
            .target_entries
            .range(new.span.clone())
            .filter(|(start, _)| !self.done.iter().any(|(_, span)| span.contains(start)))
            .filter_map(|(_, entry)| Some(paragraphs.recorded.order[(*entry)?]));
        source.eq(written)
    }

    fn row(
        &mut self,
        old: Placed<'_>,
        new: Placed<'_>,
        cells: &BTreeMap<&str, (&Cell, &Value)>,
        steady: &BTreeSet<&str>,
    ) -> Option<String> {
        let paragraphs = self.paragraphs;
        let (before, after) = (old.value, new.value);
        let mut values = after["cells"].as_array()?.iter();
        let whole = new.row.modelled(after)?.len() == new.row.cells.len();
        let kept: Vec<_> = (new.row.cells.iter())
            .zip(new.covered)
            .map(|(cell, covered)| {
                if !whole && cell.merge == Merge::Continue {
                    // The model does not hold what a cell merged into the one above contains.
                    let owner = (*covered)?;
                    let mut sources = old.row.cells.iter().zip(old.covered);
                    let (source, _) = sources.find(|(_, covered)| **covered == Some(owner))?;
                    return Some((source, source.grid == cell.grid && steady.contains(owner)));
                }
                let value = values.next()?;
                let (source, before) = *cells.get(value["story"].as_str()?)?;
                self.same_paragraphs(source, cell).then_some((
                    source,
                    (source.grid.1, source.merge) == (cell.grid.1, cell.merge)
                        && same_properties(before, value),
                ))
            })
            .collect();
        let (old, new) = (old.row, new.row);
        let same_row = before["trPr"] == after["trPr"];
        let same_cells = old.aligned(new) && stories(before)? == stories(after)?;
        if same_row && same_cells && kept.iter().all(|cell| cell.is_some_and(|(_, same)| same)) {
            return self.render(old.span.clone());
        }
        let mut output = if same_row {
            paragraphs.source[old.span.start..old.cells_at].to_owned()
        } else {
            paragraphs.target[new.span.start..new.cells_at].to_owned()
        };
        // The model moves the bookmarks between cells when it removes one of them.
        let mut gaps = if same_cells {
            old.gaps(paragraphs.source)?
        } else {
            new.gaps(paragraphs.target)?
        }
        .into_iter();
        for (cell, source) in new.cells.iter().zip(kept) {
            output.push_str(gaps.next()?);
            output.push_str(&match source {
                Some((source, true)) => self.render(source.span.clone())?,
                Some((source, false)) => format!(
                    "{}{}</w:tc>",
                    &paragraphs.target[cell.span.start..cell.content.start],
                    self.render(source.content.clone())?
                ),
                None => paragraphs.replacement(cell.span.clone())?,
            });
        }
        output.push_str(gaps.next()?);
        Some(output)
    }

    fn table(&mut self, patch: &S13TablePatch, old: &Table, new: &Table) -> Option<Vec<Edit>> {
        let paragraphs = self.paragraphs;
        let source = paragraphs.source;
        let before = patch.before["rows"].as_array()?;
        let after = patch.after["rows"].as_array()?;
        if old.rows.len() != before.len() || new.rows.len() != after.len() {
            return None;
        }
        let mut edits = metadata_edits(
            &source[old.span.clone()],
            &paragraphs.target[new.span.clone()],
            old.span.start,
            patch,
        )?;
        let mut cells = BTreeMap::new();
        let mut homes = BTreeMap::new();
        for (at, (row, value)) in old.rows.iter().zip(before).enumerate() {
            for ((cell, value), story) in (row.modelled(value)?.into_iter())
                .zip(value["cells"].as_array()?)
                .zip(stories(value)?)
            {
                cells.insert(story, (cell, value));
                homes.insert(story, at);
            }
        }
        // What the lines of a merged cell mean to the ones below hangs on the table's shape.
        let shaped = keeps_cells(patch);
        let steady: BTreeSet<&str> = (after.iter())
            .filter(|_| shaped)
            .flat_map(|row| row["cells"].as_array().into_iter().flatten())
            .filter_map(|value| {
                let story = value["story"].as_str()?;
                same_properties(cells.get(story)?.1, value).then_some(story)
            })
            .collect();
        let covered = [covering(&old.rows, before)?, covering(&new.rows, after)?];
        let mut free: BTreeSet<usize> = (0..old.rows.len()).collect();
        let mut origins = after
            .iter()
            .map(|row| {
                let homes = stories(row)?
                    .into_iter()
                    .filter_map(|story| homes.get(story));
                Some(homes.copied().find(|home| free.remove(home)))
            })
            .collect::<Option<Vec<_>>>()?;
        // A row that is covered whole follows the one above, unless content of its own was deleted.
        let mut owner = None;
        for (at, row) in after.iter().enumerate() {
            if !stories(row)?.is_empty() {
                owner = origins[at].map(|origin| (at, origin));
            } else if let Some((first, origin)) = owner {
                let from = origin + at - first;
                let kept = old.rows.get(from).is_some_and(|row| {
                    let paragraphs = &paragraphs.source_paragraphs;
                    let first = paragraphs.partition_point(|at| at.tag.start < row.span.start);
                    (paragraphs[first..].iter())
                        .take_while(|paragraph| paragraph.tag.start < row.span.end)
                        .all(|paragraph| !self.removed.contains(&paragraph.ordinal))
                });
                if kept && free.remove(&from) {
                    origins[at] = Some(from);
                }
            }
        }
        let rows = origins
            .iter()
            .enumerate()
            .map(|(at, origin)| match origin {
                Some(origin) => self.row(
                    Placed {
                        row: &old.rows[*origin],
                        value: &before[*origin],
                        covered: &covered[0][*origin],
                    },
                    Placed {
                        row: &new.rows[at],
                        value: &after[at],
                        covered: &covered[1][at],
                    },
                    &cells,
                    &steady,
                ),
                None => paragraphs.replacement(new.rows[at].span.clone()),
            })
            .collect::<Option<Vec<_>>>()?;
        if origins.iter().flatten().is_sorted() {
            for &at in &free {
                let child = &old.rows[at].child;
                let shared = (old.rows.iter().enumerate())
                    .any(|(other, row)| row.child == *child && !free.contains(&other));
                let span = if shared { &old.rows[at].span } else { child };
                if edits.iter().all(|(edit, _, _)| edit != span) {
                    edits.push((span.clone(), 2, String::new()));
                }
            }
            let mut place = old.rows.first()?.child.start;
            for (at, (origin, xml)) in origins.iter().zip(rows).enumerate() {
                let Some(origin) = origin.map(|origin| &old.rows[origin]) else {
                    edits.push((place..place, 1, xml));
                    continue;
                };
                if source[origin.span.clone()] != xml {
                    edits.push((origin.span.clone(), 2, xml));
                }
                let next = origins[at + 1..].iter().flatten().next();
                place = if next.is_some_and(|next| old.rows[*next].child == origin.child) {
                    origin.span.end
                } else {
                    origin.child.end
                };
            }
            return Some(edits);
        }
        // Rows in another order move with the content control around them, if it holds one row.
        if old
            .rows
            .windows(2)
            .any(|pair| pair[0].child == pair[1].child)
        {
            return None;
        }
        let end = old.rows.last()?.child.end;
        let mut slots = old.rows.iter().map(|row| row.child.clone());
        for (origin, xml) in origins.iter().zip(rows) {
            let xml = origin.map_or(xml.clone(), |origin| {
                let row = &old.rows[origin];
                [
                    &source[row.child.start..row.span.start],
                    &xml,
                    &source[row.span.end..row.child.end],
                ]
                .concat()
            });
            edits.push((slots.next().unwrap_or(end..end), 2, xml));
        }
        edits.extend(slots.map(|slot| (slot, 2, String::new())));
        Some(edits)
    }
}

/// The edits for the tables `patches` change, none of which touches a byte outside its table.
pub(super) fn patch_tables(
    source: &str,
    target: &str,
    recorded: &RecordedParagraphs,
    patches: &[S13TablePatch],
    rendered: &BTreeMap<u32, String>,
    removed: &BTreeSet<u32>,
) -> Option<TableEdits> {
    let mut result = TableEdits::default();
    if patches.is_empty() {
        return Some(result);
    }
    let paragraphs = Paragraphs::new(source, target, recorded, rendered)?;
    let mut tables: Vec<_> = patches
        .iter()
        .zip(located(source, target, recorded, patches)?)
        .collect();
    // A nested table starts behind the one around it, which takes its edits over.
    tables.sort_by_key(|(_, (table, _))| std::cmp::Reverse(table.span.start));
    let mut rewriter = Rewriter {
        paragraphs: &paragraphs,
        removed,
        edits: Vec::new(),
        done: Vec::new(),
    };
    for (patch, (old, new)) in &tables {
        if keeps_cells(patch) {
            let rows = patch.before["rows"].as_array()?.iter();
            let changed = rows
                .zip(patch.after["rows"].as_array()?)
                .filter(|(before, after)| before != after);
            result.reasons.extend(changed.map(|(before, after)| {
                row_reason(before, after).unwrap_or_else(|| "table:properties".to_owned())
            }));
        }
        let edits = match new {
            Some(new) => {
                let kept = rewriter.table(patch, old, new).filter(|edits| {
                    let model = &target[new.span.clone()];
                    applied(source, old.span.clone(), edits.clone())
                        .and_then(|xml| holds_markers(&source[old.span.clone()], &xml, model))
                        .unwrap_or_default()
                });
                match kept {
                    Some(edits) => edits,
                    None => {
                        let xml = paragraphs.replacement(new.span.clone())?;
                        vec![(old.span.clone(), 2, xml)]
                    }
                }
            }
            None => vec![(
                old.span.clone(),
                2,
                deleted_table(&source[old.span.clone()])?,
            )],
        };
        rewriter
            .edits
            .retain(|(span, _, _)| span.start < old.span.start || span.end > old.span.end);
        let written = applied(source, old.span.clone(), edits.clone())?;
        if !keeps_table_ranges(&source[old.span.clone()], &written)? {
            return None;
        }
        rewriter.edits.extend(edits);
        result.paragraphs.extend(old.paragraphs.clone());
        if let Some(new) = new {
            result
                .inserted
                .extend(paragraphs.insertions(new.span.clone()));
        }
        let new = new.as_ref().map_or(0..0, |new| new.span.clone());
        rewriter.done.push((old.span.clone(), new));
    }
    result.edits = rewriter.edits;
    Some(result)
}
