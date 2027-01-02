//! Native table-structure operations over the yrs structural-table embed.
//!
//! A table is one map-backed unit in its parent story. Its `tblPr`, `grid`, and
//! `rows` fields are JSON-shaped [`Any`] values; every authored cell points at
//! an independent flat story. Since the three structural fields are atomic in
//! the persisted schema, each operation snapshots them, validates the grid,
//! rewrites them together in one transaction, and creates/removes cell stories
//! in that same transaction.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;
use std::sync::Arc;

use serde::{Deserialize, Serialize};
use serde_json::Value;
use yrs::types::Attrs;
use yrs::types::text::YChange;
use yrs::{
    Any, Assoc, Map, MapPrelim, MapRef, Out, ReadTxn, Text, TextRef, Transact, TransactionMut,
};

use crate::identity::IdAllocator;
use crate::op::{OpError, OpResult};
use crate::ops::{SuggestionEnds, paragraph_content_before, utf16_len};
use crate::seed::{any_from_value, border_side_sources, same_any};
use crate::sticky_positions::{sticky_index, sticky_offset};
use crate::{
    DEL, EditCtx, EditingDoc, HYPERLINK, INS, KIND_KEY, PARA_ID, PILCROW_KIND, ParagraphIdOrigin,
    Position, STORIES, check_position, insertion_attrs, is_identity_key, is_pilcrow, map_string,
    out_len, revision_value, story_ref,
};

pub(crate) mod formatting;
pub(crate) mod style;

const TR_INS: &str = "trIns";
const TR_DEL: &str = "trDel";

/// Story-local locator for one structural table embed.
///
/// `table_index` is the zero-based table ordinal in the parent story (the same
/// `t{n}` ordinal used when the initial cell-story IDs are minted).
#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableLocator {
    pub story: String,
    pub table_index: u32,
}

impl TableLocator {
    pub fn new(story: impl Into<String>, table_index: u32) -> Self {
        Self {
            story: story.into(),
            table_index,
        }
    }
}

/// One cell addressed in the table's resolved rectangular grid.
#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellLoc {
    pub story: String,
    pub table_index: u32,
    pub row: u32,
    pub column: u32,
}

impl CellLoc {
    pub fn new(story: impl Into<String>, table_index: u32, row: u32, column: u32) -> Self {
        Self {
            story: story.into(),
            table_index,
            row,
            column,
        }
    }

    pub fn table(&self) -> TableLocator {
        TableLocator::new(self.story.clone(), self.table_index)
    }
}

/// Anchor-cell to head-cell rectangular selection.
#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableRange {
    pub anchor: CellLoc,
    pub head: CellLoc,
}

impl TableRange {
    pub fn new(anchor: CellLoc, head: CellLoc) -> Self {
        Self { anchor, head }
    }

    pub fn cell(at: CellLoc) -> Self {
        Self {
            anchor: at.clone(),
            head: at,
        }
    }
}

/// Common receipt returned by every native table mutation.
#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableReceipt {
    pub table: TableLocator,
    pub rows: u32,
    pub columns: u32,
    pub created_story_ids: Vec<String>,
    pub deleted_story_ids: Vec<String>,
    /// Existing stories whose content changed: the table's story, plus a merge's surviving cell.
    #[serde(default)]
    pub changed_story_ids: Vec<String>,
    pub new_para_ids: Vec<String>,
    pub deleted_table: bool,
    #[serde(default)]
    pub revision_ids: Vec<String>,
}

#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableFragmentReceipt {
    pub table: TableLocator,
    pub rows: u32,
    pub columns: u32,
    pub created_story_ids: Vec<String>,
    pub deleted_story_ids: Vec<String>,
    #[serde(default)]
    pub changed_story_ids: Vec<String>,
    pub new_para_ids: Vec<String>,
    pub deleted_table: bool,
    #[serde(default)]
    pub revision_ids: Vec<String>,
    pub after: FragmentCaret,
}

/// Caret position right after an inserted table fragment's embed.
#[derive(Clone, Debug, Eq, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FragmentCaret {
    pub story: String,
    pub para_id: String,
    pub offset: u32,
}

#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub(crate) enum TableRowChangeKind {
    Insertion,
    Deletion,
    TableInsertion,
    TableDeletion,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub(crate) struct TableRowChange {
    pub revision_id: String,
    pub kind: TableRowChangeKind,
    pub author: String,
    pub date: String,
    pub start: u32,
    /// The first row that carries the change; none for a change of the whole table.
    pub row: Option<usize>,
}

#[derive(Clone, Debug, PartialEq)]
struct CellData {
    tc_pr: HashMap<String, Any>,
    story: String,
}

/// Row properties to set; an omitted one keeps its value.
#[derive(Clone, Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RowFormat {
    pub height: Option<RowHeight>,
    /// Keeps the row on one page (`w:cantSplit`).
    pub cant_split: Option<bool>,
}

/// A row height in twips; `Auto` removes the row's own height.
#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum RowHeight {
    Auto,
    AtLeast(f64),
    Exact(f64),
}

#[derive(Clone, Debug, PartialEq)]
struct RowData {
    tr_pr: HashMap<String, Any>,
    cells: Vec<CellData>,
}

#[derive(Clone, Debug)]
struct TableData {
    tbl_pr: HashMap<String, Any>,
    grid: Vec<Any>,
    rows: Vec<RowData>,
}

#[derive(Clone, Debug)]
struct CellAnchor {
    row: usize,
    column: usize,
    rowspan: usize,
    colspan: usize,
    cell_index: usize,
    cell: CellData,
}

#[derive(Clone, Copy, Debug)]
struct Rect {
    top: usize,
    bottom: usize,
    left: usize,
    right: usize,
}

#[derive(Clone)]
enum StoryInsert {
    Text(String),
    Embed(Vec<(String, Any)>),
}

#[derive(Clone)]
struct StoryChunk {
    insert: StoryInsert,
    attrs: Attrs,
}

fn invalid(message: impl Into<String>) -> OpError {
    OpError::InvalidTable(message.into())
}

fn any_map(value: &Any, detail: &str) -> OpResult<HashMap<String, Any>> {
    match value {
        Any::Map(map) => Ok(map.as_ref().clone()),
        _ => Err(invalid(format!("{detail} must be a map"))),
    }
}

fn any_array(value: &Any, detail: &str) -> OpResult<Vec<Any>> {
    match value {
        Any::Array(values) => Ok(values.to_vec()),
        _ => Err(invalid(format!("{detail} must be an array"))),
    }
}

fn any_string(value: Option<&Any>, detail: &str) -> OpResult<String> {
    match value {
        Some(Any::String(value)) => Ok(value.to_string()),
        _ => Err(invalid(format!("{detail} must be a string"))),
    }
}

fn any_usize(value: Option<&Any>, default: usize, detail: &str) -> OpResult<usize> {
    let number = match value {
        None | Some(Any::Null | Any::Undefined) => return Ok(default),
        Some(Any::Number(value)) => *value,
        Some(Any::BigInt(value)) => *value as f64,
        _ => return Err(invalid(format!("{detail} must be a positive integer"))),
    };
    if !number.is_finite() || number < 1.0 || number.fract() != 0.0 {
        return Err(invalid(format!("{detail} must be a positive integer")));
    }
    Ok(number as usize)
}

fn any_number(value: Option<&Any>) -> Option<f64> {
    match value {
        Some(Any::Number(value)) if value.is_finite() => Some(*value),
        Some(Any::BigInt(value)) => Some(*value as f64),
        _ => None,
    }
}

fn row_revision_parts(value: &Any) -> Option<(String, String, String)> {
    let Any::Map(map) = value else {
        return None;
    };
    let id = match map.get("id").or_else(|| map.get("revisionId")) {
        Some(Any::String(value)) => value.to_string(),
        Some(Any::Number(value)) if value.is_finite() => value.to_string(),
        Some(Any::BigInt(value)) => value.to_string(),
        _ => return None,
    };
    let string = |key: &str| match map.get(key) {
        Some(Any::String(value)) => value.to_string(),
        _ => String::new(),
    };
    Some((id, string("author"), string("date")))
}

fn matching_row_revision(value: Option<&Any>, filter: Option<&str>) -> Option<Any> {
    let value = value?.clone();
    if value == Any::Null {
        return None;
    }
    match filter {
        None => Some(value),
        Some(filter) => row_revision_parts(&value)
            .filter(|(id, ..)| id == filter)
            .map(|_| value),
    }
}

fn record_row_revision(resolved: &mut Vec<String>, value: Option<&Any>) {
    let Some((id, ..)) = value.and_then(row_revision_parts) else {
        return;
    };
    if !resolved.contains(&id) {
        resolved.push(id);
    }
}

fn read_table<T: ReadTxn>(map: &MapRef, txn: &T) -> OpResult<TableData> {
    read_payload(crate::unavailable_tables::table_payload(map, txn))
}

fn read_payload(payload: Option<crate::unavailable_tables::TablePayload>) -> OpResult<TableData> {
    let payload = payload.ok_or(OpError::TableUnavailable)?;
    let plain = |value: Out, key: &str| match value {
        Out::Any(value) => Ok(value),
        _ => Err(invalid(format!("table is missing {key}"))),
    };
    table_data(
        &plain(payload.tbl_pr, "tblPr")?,
        &plain(payload.grid, "grid")?,
        &plain(payload.rows, "rows")?,
    )
}

fn table_data(tbl_pr: &Any, grid: &Any, rows: &Any) -> OpResult<TableData> {
    let tbl_pr = any_map(tbl_pr, "tblPr")?;
    let grid = any_array(grid, "grid")?;
    let row_values = any_array(rows, "rows")?;
    if row_values.is_empty() {
        return Err(invalid("table must contain at least one row"));
    }
    let mut rows = Vec::with_capacity(row_values.len());
    for (row_index, row_value) in row_values.iter().enumerate() {
        let row = any_map(row_value, &format!("row {row_index}"))?;
        let tr_pr = any_map(
            row.get("trPr")
                .ok_or_else(|| invalid(format!("row {row_index} is missing trPr")))?,
            &format!("row {row_index} trPr"),
        )?;
        let cells = any_array(
            row.get("cells")
                .ok_or_else(|| invalid(format!("row {row_index} is missing cells")))?,
            &format!("row {row_index} cells"),
        )?
        .into_iter()
        .enumerate()
        .map(|(cell_index, cell_value)| {
            let cell = any_map(&cell_value, &format!("row {row_index} cell {cell_index}"))?;
            let tc_pr = any_map(
                cell.get("tcPr").ok_or_else(|| {
                    invalid(format!("row {row_index} cell {cell_index} is missing tcPr"))
                })?,
                &format!("row {row_index} cell {cell_index} tcPr"),
            )?;
            let story = any_string(
                cell.get("story"),
                &format!("row {row_index} cell {cell_index} story"),
            )?;
            Ok(CellData { tc_pr, story })
        })
        .collect::<OpResult<Vec<_>>>()?;
        rows.push(RowData { tr_pr, cells });
    }
    let data = TableData { tbl_pr, grid, rows };
    anchors(&data)?;
    Ok(data)
}

fn to_any_map(map: HashMap<String, Any>) -> Any {
    Any::Map(Arc::new(map))
}

fn to_any_array(values: Vec<Any>) -> Any {
    Any::Array(Arc::from(values))
}

/// Word's largest table indent in twips, 22 inches.
const MAX_TABLE_INDENT: f64 = 31_680.0;

/// Sets or removes a table property where seeding puts it, in `_originalFormatting`: earlier
/// versions in a shared document draw and save it from there. A table inserted by an edit has no
/// `_originalFormatting`, and gaining one would end the drawing of its style.
fn set_own_table_property(tbl_pr: &mut HashMap<String, Any>, key: &str, value: Option<Any>) {
    let mut original = match tbl_pr.get("_originalFormatting") {
        Some(Any::Map(original)) => Some(original.as_ref().clone()),
        _ => None,
    };
    let own = original.as_mut().unwrap_or(&mut *tbl_pr);
    match value {
        Some(value) => own.insert(key.to_owned(), value),
        None => own.remove(key),
    };
    if let Some(original) = original {
        tbl_pr.insert("_originalFormatting".to_owned(), to_any_map(original));
    }
}

/// Merges physical border edges into a cell's `tcPr.borders`. A `None` value
/// drops that edge; an emptied object drops the whole key. A left or right
/// edge replaces the start or end line the cell holds on that side, which is
/// the other one in a right-to-left table.
fn merge_cell_borders<'a>(
    cell: &mut CellData,
    edges: impl IntoIterator<Item = (&'a str, &'a Option<Any>)>,
    bidi: bool,
) {
    let none = None;
    let sides = edges.into_iter().flat_map(|(edge, value)| {
        let logical = match (edge, bidi) {
            ("left", false) | ("right", true) => Some(("start", &none)),
            ("right", false) | ("left", true) => Some(("end", &none)),
            _ => None,
        };
        logical.into_iter().chain([(edge, value)])
    });
    merge_cell_sides(cell, "borders", sides);
}

/// Merges sides into the map under `key` of a cell's `tcPr`; `None` removes a
/// side, and a map left empty is removed.
fn merge_cell_sides<'a>(
    cell: &mut CellData,
    key: &str,
    sides: impl IntoIterator<Item = (&'a str, &'a Option<Any>)>,
) {
    let mut merged = cell
        .tc_pr
        .get(key)
        .and_then(|value| match value {
            Any::Map(map) => Some(map.as_ref().clone()),
            _ => None,
        })
        .unwrap_or_default();
    for (side, value) in sides {
        match value {
            Some(value) => merged.insert(side.to_owned(), value.clone()),
            None => merged.remove(side),
        };
    }
    if merged.is_empty() {
        cell.tc_pr.remove(key);
    } else {
        cell.tc_pr.insert(key.to_owned(), to_any_map(merged));
    }
}

/// An authored border; a `none` or `nil` side keeps only its style, since
/// line size, spacing and color mean nothing on a side that draws no line.
fn authored_border(value: &Any) -> Any {
    match value {
        Any::Map(map) => match map.get("style") {
            Some(Any::String(style)) if matches!(style.as_ref(), "none" | "nil") => to_any_map(
                HashMap::from([("style".to_owned(), Any::from(style.as_ref()))]),
            ),
            _ => value.clone(),
        },
        _ => value.clone(),
    }
}

/// The bottom side a command writes on a merged cell that was opened with the side `opened`, while
/// its last row drew another line. It never equals `opened`, so that line no longer counts.
fn written_bottom(value: Option<&Any>, opened: &Any) -> Any {
    let none = || to_any_map(HashMap::from([("style".to_owned(), Any::from("none"))]));
    let value = value.filter(|value| !matches!(value, Any::Null));
    let value = value.cloned().unwrap_or_else(none);
    match &value {
        Any::Map(side) if same_any(&value, opened) => {
            let mut side = side.as_ref().clone();
            let space = side.remove("space");
            if any_number(space.as_ref()) != Some(0.0) {
                side.insert("space".to_owned(), Any::Number(0.0));
            }
            to_any_map(side)
        }
        _ => value,
    }
}

/// The edge of a new table that cannot take the Table Grid style: the rules of that style, a
/// single 0.5pt (`w:sz="4"`) black line.
fn default_edge() -> Any {
    to_any_map(HashMap::from([
        ("style".to_owned(), Any::from("single")),
        ("size".to_owned(), Any::Number(4.0)),
        (
            "color".to_owned(),
            to_any_map(HashMap::from([("rgb".to_owned(), Any::from("000000"))])),
        ),
    ]))
}

fn row_values(rows: &[RowData]) -> Vec<Any> {
    rows.iter()
        .map(|row| {
            let cells = row
                .cells
                .iter()
                .map(|cell| {
                    to_any_map(HashMap::from([
                        ("tcPr".to_owned(), to_any_map(cell.tc_pr.clone())),
                        ("story".to_owned(), Any::from(cell.story.as_str())),
                    ]))
                })
                .collect();
            to_any_map(HashMap::from([
                ("trPr".to_owned(), to_any_map(row.tr_pr.clone())),
                ("cells".to_owned(), to_any_array(cells)),
            ]))
        })
        .collect()
}

/// The style of a table, when it turns on `key` of its `trPr` or `tcPr` somewhere.
fn style_turning_on<'a>(
    source: Option<&'a crate::seed::SourceMetadata>,
    data: &TableData,
    properties: &str,
    key: &str,
) -> Option<crate::seed::UnseededTableStyle<'a>> {
    let source = source?;
    let style_id = match data.tbl_pr.get("styleId") {
        Some(Any::String(id)) => Some(id.as_ref()),
        _ => None,
    };
    if !source.table_style_turns_on(style_id, properties, key) {
        return None;
    }
    let table = crate::bridge::style_table(&data.tbl_pr, &data.grid, &row_values(&data.rows));
    Some(source.unseeded_table_style(table, None))
}

fn write_table(txn: &mut TransactionMut<'_>, map: &MapRef, data: &TableData) {
    map.insert(txn, "tblPr", to_any_map(data.tbl_pr.clone()));
    map.insert(txn, "grid", to_any_array(data.grid.clone()));
    write_rows(txn, map, data);
}

fn write_rows(txn: &mut TransactionMut<'_>, map: &MapRef, data: &TableData) {
    formatting::clear(txn, map);
    map.insert(txn, "rows", to_any_array(row_values(&data.rows)));
}

fn span(cell: &CellData) -> OpResult<(usize, usize)> {
    Ok((
        any_usize(cell.tc_pr.get("rowspan"), 1, "rowspan")?,
        any_usize(cell.tc_pr.get("colspan"), 1, "colspan")?,
    ))
}

fn set_spans(cell: &mut CellData, rowspan: usize, colspan: usize) {
    cell.tc_pr
        .insert("rowspan".to_owned(), Any::Number(rowspan as f64));
    cell.tc_pr
        .insert("colspan".to_owned(), Any::Number(colspan as f64));
    // `gridSpan`/`vMerge` are OOXML serialization details. The canonical yrs
    // model stores resolved `colspan`/`rowspan`; yrsToDocument reconstructs
    // the OOXML continuation cells on save.
    cell.tc_pr.remove("gridSpan");
    cell.tc_pr.remove("vMerge");
}

const MAX_FRAGMENT_ROWS: usize = 1000;
const MAX_FRAGMENT_COLUMNS: usize = 1000;
const MAX_FRAGMENT_CELLS: usize = 10_000;
const MAX_FRAGMENT_DEPTH: usize = 8;

struct FragmentText {
    text: String,
    attrs: Attrs,
}

struct FragmentTabBreak {
    kind: &'static str,
    payload: Vec<(String, Any)>,
    attrs: Attrs,
}

struct FragmentPilcrow {
    props: Vec<(String, Any)>,
    attrs: Attrs,
}

struct FragmentNested {
    table: FragmentTable,
    attrs: Attrs,
}

enum FragmentSegment {
    Text(FragmentText),
    TabBreak(FragmentTabBreak),
    Pilcrow(FragmentPilcrow),
    Table(FragmentNested),
}

struct FragmentCell {
    tc_pr: HashMap<String, Any>,
    content: Vec<FragmentSegment>,
    shading: Option<String>,
}

struct FragmentRow {
    tr_pr: HashMap<String, Any>,
    cells: Vec<FragmentCell>,
}

struct FragmentTable {
    tbl_pr: HashMap<String, Any>,
    grid: Vec<Any>,
    rows: Vec<FragmentRow>,
}

#[derive(Default)]
struct FragmentBuild {
    created_story_ids: Vec<String>,
    new_para_ids: Vec<String>,
    revision_ids: HashMap<String, String>,
}

impl FragmentBuild {
    fn attrs<T: ReadTxn>(&mut self, doc: &EditingDoc, txn: &T, attrs: &Attrs) -> Attrs {
        attrs
            .iter()
            .map(|(key, value)| (key.clone(), self.value(doc, txn, key, value)))
            .collect()
    }

    fn properties<T: ReadTxn>(
        &mut self,
        doc: &EditingDoc,
        txn: &T,
        properties: &HashMap<String, Any>,
    ) -> HashMap<String, Any> {
        properties
            .iter()
            .map(|(key, value)| (key.clone(), self.value(doc, txn, key, value)))
            .collect()
    }

    fn value<T: ReadTxn>(&mut self, doc: &EditingDoc, txn: &T, key: &str, value: &Any) -> Any {
        let mut value = value.clone();
        self.remap_revisions(doc, txn, key, &mut value);
        value
    }

    fn remap_revisions<T: ReadTxn>(
        &mut self,
        doc: &EditingDoc,
        txn: &T,
        key: &str,
        value: &mut Any,
    ) {
        if matches!(
            key,
            "ins"
                | "del"
                | "rPrChange"
                | "pPrChange"
                | "pPrIns"
                | "pPrDel"
                | "trIns"
                | "trDel"
                | "cellMarker"
        ) && let Some((id, ..)) = crate::queries::revision_parts(value)
            && let Any::Map(values) = value
        {
            let values = Arc::make_mut(values);
            let identity = match values.get("info") {
                Some(Any::Map(info)) => info.as_ref(),
                _ => values,
            };
            let key = if identity.contains_key("id") {
                "id"
            } else {
                "revisionId"
            };
            let id = self
                .revision_ids
                .entry(id)
                .or_insert_with(|| doc.next_id(txn));
            let id = Any::from(id.as_str());
            if let Some(Any::Map(info)) = values.get_mut("info") {
                Arc::make_mut(info).insert(key.to_owned(), id);
            } else {
                values.insert(key.to_owned(), id);
            }
        }
        match value {
            Any::Array(values) => {
                for value in Arc::make_mut(values) {
                    self.remap_revisions(doc, txn, key, value);
                }
            }
            Any::Map(values) => {
                for (key, value) in Arc::make_mut(values) {
                    self.remap_revisions(doc, txn, key, value);
                }
            }
            _ => {}
        }
    }
}

fn json_shaped(value: &Value) -> bool {
    match value {
        Value::Null | Value::Bool(_) | Value::String(_) => true,
        Value::Number(number) => number.as_f64().is_some_and(f64::is_finite),
        Value::Array(items) => items.iter().all(json_shaped),
        Value::Object(map) => map.values().all(json_shaped),
    }
}

fn fragment_any(value: &Value, detail: &str) -> OpResult<Any> {
    if !json_shaped(value) {
        return Err(invalid(format!("{detail} is not JSON-shaped")));
    }
    Any::from_json(&value.to_string())
        .map_err(|error| invalid(format!("{detail} is not JSON-shaped: {error:?}")))
}

fn fragment_object<'a>(
    value: &'a Value,
    detail: &str,
) -> OpResult<&'a serde_json::Map<String, Value>> {
    value
        .as_object()
        .ok_or_else(|| invalid(format!("{detail} must be an object")))
}

fn sanitize_fragment_hyperlink(value: &Value, detail: &str) -> OpResult<Any> {
    match value {
        Value::String(href) => Ok(Any::Map(Arc::new(HashMap::from([(
            "href".to_owned(),
            Any::from(href.as_str()),
        )])))),
        Value::Object(map) => {
            let href = map
                .get("href")
                .and_then(Value::as_str)
                .ok_or_else(|| invalid(format!("{detail} hyperlink requires a string href")))?;
            let mut link = HashMap::from([("href".to_owned(), Any::from(href))]);
            if let Some(Value::String(tooltip)) = map.get("tooltip") {
                link.insert("tooltip".to_owned(), Any::from(tooltip.as_str()));
            }
            if let Some(Value::Bool(history)) = map.get("history") {
                link.insert("history".to_owned(), Any::Bool(*history));
            }
            Ok(Any::Map(Arc::new(link)))
        }
        _ => Err(invalid(format!("{detail} hyperlink must be an object"))),
    }
}

fn sanitize_fragment_attrs(value: Option<&Value>, detail: &str) -> OpResult<Attrs> {
    let Some(entries) = value else {
        return Ok(Attrs::new());
    };
    let map = entries
        .as_object()
        .ok_or_else(|| invalid(format!("{detail} attributes must be an object")))?;
    let mut attrs = Attrs::new();
    for (key, entry) in map {
        if key == INS || key == DEL {
            continue;
        }
        if key == HYPERLINK {
            attrs.insert(
                Arc::from(HYPERLINK),
                sanitize_fragment_hyperlink(entry, detail)?,
            );
            continue;
        }
        attrs.insert(
            Arc::from(key.as_str()),
            fragment_any(entry, &format!("{detail} attribute {key:?}"))?,
        );
    }
    Ok(attrs)
}

fn fragment_deleted(attributes: Option<&Value>) -> bool {
    attributes
        .and_then(Value::as_object)
        .and_then(|map| map.get("del"))
        .is_some_and(|stamp| !stamp.is_null())
}

fn validate_fragment_table(
    value: &Value,
    depth: usize,
    remaining: &mut usize,
) -> OpResult<(FragmentTable, usize)> {
    if depth > MAX_FRAGMENT_DEPTH {
        return Err(invalid("table nesting exceeds eight levels"));
    }
    let object = fragment_object(value, "table")?;
    // A copied table carries the compatibility mode of the document it came
    // from. Word lays out the pasted table with the destination's mode, which
    // a table without one takes from the layout environment.
    let tbl_pr = match object.get("tblPr") {
        Some(Value::Object(map)) => map
            .iter()
            .filter(|(key, _)| key.as_str() != "compatibilityMode")
            .map(|(key, entry)| Ok((key.clone(), fragment_any(entry, "tblPr entry")?)))
            .collect::<OpResult<HashMap<String, Any>>>()?,
        _ => return Err(invalid("table tblPr must be an object")),
    };
    let grid = match object.get("grid") {
        Some(Value::Array(items)) => items
            .iter()
            .map(|entry| fragment_any(entry, "grid entry"))
            .collect::<OpResult<Vec<Any>>>()?,
        _ => return Err(invalid("table grid must be an array")),
    };
    let rows = match object.get("rows") {
        Some(Value::Array(rows)) if !rows.is_empty() => rows,
        _ => return Err(invalid("table must contain at least one row")),
    };
    if rows.len() > MAX_FRAGMENT_ROWS {
        return Err(invalid("table holds more than 1000 rows"));
    }
    let mut validated = Vec::with_capacity(rows.len());
    for (index, row) in rows.iter().enumerate() {
        validated.push(validate_fragment_row(
            row,
            depth,
            remaining,
            &format!("row {index}"),
        )?);
    }
    let valid = FragmentTable {
        tbl_pr,
        grid,
        rows: validated,
    };
    let columns = validation_anchors(&valid, depth)?;
    Ok((valid, columns))
}

fn validate_fragment_row(
    value: &Value,
    depth: usize,
    remaining: &mut usize,
    detail: &str,
) -> OpResult<FragmentRow> {
    let object = fragment_object(value, detail)?;
    let tr_pr = match object.get("trPr") {
        Some(Value::Object(map)) => map
            .iter()
            .map(|(key, entry)| {
                Ok((
                    key.clone(),
                    fragment_any(entry, &format!("{detail} trPr entry"))?,
                ))
            })
            .collect::<OpResult<HashMap<String, Any>>>()?,
        _ => return Err(invalid(format!("{detail} trPr must be an object"))),
    };
    let cells = match object.get("cells") {
        Some(Value::Array(cells)) => cells,
        _ => return Err(invalid(format!("{detail} cells must be an array"))),
    };
    if cells.len() > MAX_FRAGMENT_COLUMNS {
        return Err(invalid(format!("{detail} holds more than 1000 cells")));
    }
    let mut validated = Vec::with_capacity(cells.len());
    for (index, cell) in cells.iter().enumerate() {
        validated.push(validate_fragment_cell(
            cell,
            depth,
            remaining,
            &format!("{detail} cell {index}"),
        )?);
    }
    Ok(FragmentRow {
        tr_pr,
        cells: validated,
    })
}

fn validate_fragment_cell(
    value: &Value,
    depth: usize,
    remaining: &mut usize,
    detail: &str,
) -> OpResult<FragmentCell> {
    let object = fragment_object(value, detail)?;
    let tc_pr = match object.get("tcPr") {
        Some(Value::Object(map)) => map
            .iter()
            .map(|(key, entry)| {
                Ok((
                    key.clone(),
                    fragment_any(entry, &format!("{detail} tcPr entry"))?,
                ))
            })
            .collect::<OpResult<HashMap<String, Any>>>()?,
        _ => return Err(invalid(format!("{detail} tcPr must be an object"))),
    };
    for (key, cap) in [
        ("rowspan", MAX_FRAGMENT_ROWS),
        ("colspan", MAX_FRAGMENT_COLUMNS),
    ] {
        let span = any_usize(tc_pr.get(key), 1, key)?;
        if span > cap {
            return Err(invalid(format!("{detail} {key} exceeds {cap}")));
        }
    }
    if *remaining == 0 {
        return Err(invalid("fragment holds more than 10000 cells"));
    }
    *remaining -= 1;
    let shading = match object.get("shading") {
        None => None,
        Some(Value::String(color)) => {
            let plain = color.trim_start_matches('#');
            if plain.len() != 6 || !plain.bytes().all(|byte| byte.is_ascii_hexdigit()) {
                return Err(invalid(format!(
                    "{detail} shading must be a six-digit hex color"
                )));
            }
            Some(plain.to_owned())
        }
        Some(_) => {
            return Err(invalid(format!(
                "{detail} shading must be a six-digit hex color"
            )));
        }
    };
    let content = match object.get("content") {
        Some(Value::Array(items)) if !items.is_empty() => items,
        _ => {
            return Err(invalid(format!(
                "{detail} content must be a non-empty array"
            )));
        }
    };
    let mut validated = Vec::with_capacity(content.len());
    for (index, segment) in content.iter().enumerate() {
        if let Some(segment) = validate_fragment_segment(
            segment,
            depth,
            remaining,
            &format!("{detail} segment {index}"),
        )? {
            validated.push(segment);
        }
    }
    if validated.is_empty() {
        return Err(invalid(format!(
            "{detail} content must be a non-empty array"
        )));
    }
    if !matches!(validated.last(), Some(FragmentSegment::Pilcrow(_))) {
        return Err(invalid(format!("{detail} content must end with a pilcrow")));
    }
    Ok(FragmentCell {
        tc_pr,
        content: validated,
        shading,
    })
}

fn validate_fragment_segment(
    value: &Value,
    depth: usize,
    remaining: &mut usize,
    detail: &str,
) -> OpResult<Option<FragmentSegment>> {
    let object = fragment_object(value, detail)?;
    let kind = object
        .get("kind")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid(format!("{detail} requires a string kind")))?;
    let attrs = sanitize_fragment_attrs(object.get("attributes"), detail)?;
    match kind {
        "text" => {
            if fragment_deleted(object.get("attributes")) {
                return Ok(None);
            }
            let text = object
                .get("text")
                .and_then(Value::as_str)
                .ok_or_else(|| invalid(format!("{detail} requires text")))?;
            if text.is_empty() || text.contains(['\n', '\r', '\u{000B}', '\u{2028}', '\u{2029}']) {
                return Err(invalid(format!(
                    "{detail} text must be non-empty without line breaks"
                )));
            }
            let text = super::text::xml_text(text);
            let mut merged = attrs;
            if let Some(format) = object.get("format") {
                let map = format
                    .as_object()
                    .ok_or_else(|| invalid(format!("{detail} format must be an object")))?;
                let delta = crate::format::parse_inline_format_delta(map)
                    .map_err(|error| invalid(format!("{detail} format is invalid: {error}")))?;
                let mut lowered = delta
                    .to_attrs()
                    .map_err(|error| invalid(format!("{detail} format is invalid: {error}")))?;
                if matches!(delta.font_family, crate::Patch::Set(_))
                    && !delta.other.contains_key("fontFamily")
                    && let Some(fonts) = lowered.get("fontFamily")
                {
                    let fonts = crate::format::merge_font_family(
                        merged.get("fontFamily"),
                        fonts,
                        lowered
                            .get("complexScript")
                            .or_else(|| merged.get("complexScript")),
                        &text,
                        (0, utf16_len(&text)),
                    );
                    lowered.insert(Arc::from("fontFamily"), fonts);
                }
                for (key, entry) in lowered {
                    if entry == Any::Null {
                        merged.remove(&key);
                    } else {
                        merged.insert(key, entry);
                    }
                }
            }
            if text.is_empty() {
                return Ok(None);
            }
            Ok(Some(FragmentSegment::Text(FragmentText {
                text: text.into_owned(),
                attrs: merged,
            })))
        }
        "tab" | "break" => {
            let mut payload = Vec::new();
            if let Some(entries) = object.get("payload") {
                let map = entries
                    .as_object()
                    .ok_or_else(|| invalid(format!("{detail} payload must be an object")))?;
                for (key, entry) in map {
                    if key == KIND_KEY {
                        continue;
                    }
                    payload.push((
                        key.clone(),
                        fragment_any(entry, &format!("{detail} payload entry"))?,
                    ));
                }
            }
            Ok(Some(FragmentSegment::TabBreak(FragmentTabBreak {
                kind: if kind == "tab" { "tab" } else { "break" },
                payload,
                attrs,
            })))
        }
        "pilcrow" => {
            let mut props = Vec::new();
            if let Some(entries) = object.get("properties") {
                let map = entries
                    .as_object()
                    .ok_or_else(|| invalid(format!("{detail} properties must be an object")))?;
                for (key, entry) in map {
                    if is_identity_key(key) {
                        continue;
                    }
                    props.push((
                        key.clone(),
                        fragment_any(entry, &format!("{detail} property {key:?}"))?,
                    ));
                }
            }
            Ok(Some(FragmentSegment::Pilcrow(FragmentPilcrow {
                props,
                attrs,
            })))
        }
        "table" => {
            let nested = object
                .get("table")
                .ok_or_else(|| invalid(format!("{detail} requires a table")))?;
            let (table, _) = validate_fragment_table(nested, depth + 1, remaining)?;
            Ok(Some(FragmentSegment::Table(FragmentNested {
                table,
                attrs,
            })))
        }
        _ => Err(invalid(format!(
            "{detail} has an unknown segment kind {kind:?}"
        ))),
    }
}

fn validation_anchors(valid: &FragmentTable, depth: usize) -> OpResult<usize> {
    let mut rows = Vec::with_capacity(valid.rows.len());
    for (row_index, row) in valid.rows.iter().enumerate() {
        let mut cells = Vec::with_capacity(row.cells.len());
        for (cell_index, cell) in row.cells.iter().enumerate() {
            cells.push(CellData {
                tc_pr: cell.tc_pr.clone(),
                story: format!("frag:{depth}:{row_index}:{cell_index}"),
            });
        }
        rows.push(RowData {
            tr_pr: row.tr_pr.clone(),
            cells,
        });
    }
    let data = TableData {
        tbl_pr: valid.tbl_pr.clone(),
        grid: valid.grid.clone(),
        rows,
    };
    let (cell_anchors, columns) = anchors(&data)?;
    if columns > MAX_FRAGMENT_COLUMNS {
        return Err(invalid("table holds more than 1000 columns"));
    }
    if cell_anchors.is_empty() {
        return Err(invalid("table must contain at least one cell"));
    }
    for (row_index, row) in data.rows.iter().enumerate() {
        if row.cells.is_empty()
            && (0..columns).any(|column| covering(&cell_anchors, row_index, column).is_none())
        {
            return Err(invalid(format!(
                "row {row_index} is not covered by a merged cell"
            )));
        }
    }
    Ok(columns)
}

fn caret_after_insert(
    story: &TextRef,
    txn: &TransactionMut<'_>,
    story_id: &str,
    insert_index: u32,
) -> OpResult<FragmentCaret> {
    let mut offset = 0u32;
    let mut para_start = 0u32;
    let mut fallback: Option<(String, u32)> = None;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if let Out::YMap(map) = &diff.insert
            && is_pilcrow(map, txn)
        {
            let para_id = map_string(map, txn, PARA_ID).unwrap_or_default();
            fallback = Some((para_id.clone(), para_start));
            if offset > insert_index {
                return Ok(FragmentCaret {
                    story: story_id.to_owned(),
                    para_id,
                    offset: insert_index + 1 - para_start,
                });
            }
            para_start = offset + 1;
        }
        offset += len;
    }
    let (para_id, start) = fallback.unwrap_or_default();
    Ok(FragmentCaret {
        story: story_id.to_owned(),
        para_id,
        offset: insert_index + 1 - start,
    })
}

fn omitted_columns(row: &RowData, key: &str) -> OpResult<usize> {
    let value = row.tr_pr.get(key).or_else(|| {
        let Any::Map(original) = row.tr_pr.get("_originalFormatting")? else {
            return None;
        };
        original.get(key)
    });
    if matches!(value, None | Some(Any::Null | Any::Undefined)) {
        return Ok(0);
    }
    let count = any_number(value).ok_or_else(|| invalid(format!("invalid {key}")))?;
    if count < 0.0 || count.fract() != 0.0 || count > MAX_FRAGMENT_COLUMNS as f64 {
        return Err(invalid(format!("invalid {key}")));
    }
    Ok(count as usize)
}

const BACKGROUND: &str = "backgroundColor";
const RESOLVED_FILL: &str = "_originalResolvedFill";

/// The fill, if any, that a cell shows from the table style; `None` when it has its own shading.
fn style_fill(cell: &CellData) -> Option<Option<Any>> {
    let own = matches!(cell.tc_pr.get("_originalFormatting"),
        Some(Any::Map(original)) if original.contains_key("shading"));
    let fill = cell.tc_pr.get(BACKGROUND);
    (!own && fill == cell.tc_pr.get(RESOLVED_FILL)).then(|| fill.cloned())
}

/// Whether the file merges a cell with the one above it, also where it keeps its own story.
fn continues_merge(cell: &CellData) -> bool {
    matches!(cell.tc_pr.get("_originalFormatting"),
        Some(Any::Map(original)) if original.get("vMerge") == Some(&Any::from("continue")))
}

fn row_cell_ends(rows: usize, anchors: &[CellAnchor]) -> Vec<usize> {
    let mut ends = vec![0; rows];
    for anchor in anchors {
        for end in &mut ends[anchor.row..anchor.row + anchor.rowspan] {
            *end = (*end).max(anchor.column + anchor.colspan);
        }
    }
    ends
}

/// The grid columns a row whose cells end at `end` skips on each side, with the width it states.
fn omissions(end: usize) -> [(&'static str, &'static str, usize); 2] {
    [
        ("gridBefore", "widthBefore", 0),
        ("gridAfter", "widthAfter", end),
    ]
}

/// Sets the widths a row states for the columns it skips to what `grid` gives those columns.
/// Columns as wide as in `before` keep what the row states.
fn refresh_omission_widths(
    row: &mut RowData,
    end: usize,
    before: &[Any],
    grid: &[Any],
) -> OpResult<()> {
    for (key, width, start) in omissions(end) {
        let count = omitted_columns(row, key)?;
        if count == 0 {
            continue;
        }
        let skipped = start..start + count;
        if before
            .get(skipped.clone())
            .is_some_and(|before| grid.get(skipped) == Some(before))
        {
            continue;
        }
        let columns = grid.iter().skip(start).take(count);
        let sum = columns.filter_map(|w| any_number(Some(w))).sum();
        let holder = if row.tr_pr.contains_key(width) {
            &mut row.tr_pr
        } else if let Some(Any::Map(original)) = row.tr_pr.get_mut("_originalFormatting") {
            Arc::make_mut(original)
        } else {
            continue;
        };
        if let Some(Any::Map(stated)) = holder.get_mut(width) {
            let stated = Arc::make_mut(stated);
            stated.insert("type".to_owned(), Any::from("dxa"));
            stated.insert("value".to_owned(), Any::Number(sum));
        }
    }
    Ok(())
}

fn resize_omissions(
    row: &mut RowData,
    end: usize,
    range: Range<usize>,
    replacement: usize,
    grid: &[Any],
) -> OpResult<()> {
    for (key, width, start) in omissions(end) {
        let count = omitted_columns(row, key)?;
        let left = range.start.max(start);
        let overlap = range.end.min(start + count).saturating_sub(left);
        if overlap == 0 || (replacement > 0 && overlap != range.len()) {
            continue;
        }
        let count = count - overlap + replacement;
        let mut fmt = match row.tr_pr.remove("_originalFormatting") {
            Some(Any::Map(map)) => (*map).clone(),
            _ => HashMap::new(),
        };
        row.tr_pr.remove(key);
        let measurement = row.tr_pr.remove(width).or(fmt.remove(width));
        fmt.remove(key);
        if count > 0 {
            fmt.insert(key.to_owned(), Any::Number(count as f64));
            // A split leaves the omission as wide as it was, a deletion does not.
            if let Some(Any::Map(mut value)) = measurement
                && (replacement > 0 || value.get("type") != Some(&Any::from("pct")))
            {
                if value.get("type") == Some(&Any::from("dxa")) {
                    let first = start.min(range.start);
                    let widths = &grid[first..first + count];
                    let sum = widths.iter().filter_map(|w| any_number(Some(w))).sum();
                    Arc::make_mut(&mut value).insert("value".to_owned(), Any::Number(sum));
                }
                fmt.insert(width.to_owned(), Any::Map(value));
            }
        }
        row.tr_pr
            .insert("_originalFormatting".into(), to_any_map(fmt));
    }
    Ok(())
}

fn anchors(data: &TableData) -> OpResult<(Vec<CellAnchor>, usize)> {
    let mut occupied: Vec<Vec<bool>> = vec![Vec::new(); data.rows.len()];
    let mut result = Vec::new();
    let mut total_columns = data.grid.len();
    let mut seen_stories = HashSet::new();
    for (row_index, row) in data.rows.iter().enumerate() {
        let mut column = omitted_columns(row, "gridBefore")?;
        for (cell_index, cell) in row.cells.iter().enumerate() {
            while occupied[row_index].get(column).copied().unwrap_or(false) {
                column += 1;
            }
            let (rowspan, colspan) = span(cell)?;
            if colspan > MAX_FRAGMENT_COLUMNS {
                return Err(invalid(format!(
                    "cell {} exceeds the column limit",
                    cell.story
                )));
            }
            let row_end = row_index.checked_add(rowspan).ok_or_else(|| {
                invalid(format!("cell {} spans beyond the final row", cell.story))
            })?;
            if row_end > data.rows.len() {
                return Err(invalid(format!(
                    "cell {} spans beyond the final row",
                    cell.story
                )));
            }
            let column_end = column
                .checked_add(colspan)
                .ok_or_else(|| invalid(format!("cell {} exceeds the column limit", cell.story)))?;
            if column_end > MAX_FRAGMENT_COLUMNS {
                return Err(invalid(format!(
                    "cell {} exceeds the column limit",
                    cell.story
                )));
            }
            if !seen_stories.insert(cell.story.clone()) {
                return Err(invalid(format!(
                    "cell story {:?} is referenced more than once",
                    cell.story
                )));
            }
            for row_slot in occupied.iter_mut().skip(row_index).take(rowspan) {
                if row_slot.len() < column + colspan {
                    row_slot.resize(column + colspan, false);
                }
                if row_slot[column..column + colspan].iter().any(|used| *used) {
                    return Err(invalid(format!(
                        "cell {} overlaps another cell",
                        cell.story
                    )));
                }
                row_slot[column..column + colspan].fill(true);
            }
            result.push(CellAnchor {
                row: row_index,
                column,
                rowspan,
                colspan,
                cell_index,
                cell: cell.clone(),
            });
            column += colspan;
            total_columns = total_columns.max(column);
        }
        let row_end = column.max(occupied[row_index].len()) + omitted_columns(row, "gridAfter")?;
        if row_end > MAX_FRAGMENT_COLUMNS {
            return Err(invalid("row exceeds the column limit"));
        }
        total_columns = total_columns.max(row_end);
    }
    if total_columns == 0 {
        return Err(invalid("table must contain at least one column"));
    }
    Ok((result, total_columns))
}

fn covering<'a>(anchors: &'a [CellAnchor], row: usize, column: usize) -> Option<&'a CellAnchor> {
    anchors.iter().find(|anchor| {
        anchor.row <= row
            && row < anchor.row + anchor.rowspan
            && anchor.column <= column
            && column < anchor.column + anchor.colspan
    })
}

fn table_at<T: ReadTxn>(txn: &T, locator: &TableLocator) -> OpResult<(TextRef, MapRef, u32)> {
    let story = match story_ref(txn, &locator.story) {
        Ok(story) => story,
        Err(crate::EditError::CellHasNoStory(_)) => {
            return Err(OpError::UnknownTable {
                story: locator.story.clone(),
                table_index: locator.table_index,
            });
        }
        Err(error) => return Err(error.into()),
    };
    let mut offset = 0u32;
    let mut table_index = 0u32;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if let Out::YMap(map) = diff.insert
            && map_string(&map, txn, KIND_KEY).as_deref() == Some("table")
        {
            if table_index == locator.table_index {
                return Ok((story, map, offset));
            }
            table_index += 1;
        }
        offset += len;
    }
    Err(OpError::UnknownTable {
        story: locator.story.clone(),
        table_index: locator.table_index,
    })
}

fn checked_rect(data: &TableData, range: &TableRange) -> OpResult<Rect> {
    if range.anchor.story != range.head.story || range.anchor.table_index != range.head.table_index
    {
        return Err(invalid("a cell range must stay inside one table"));
    }
    let locator = range.anchor.table();
    if locator.story != range.anchor.story {
        return Err(invalid("invalid table range locator"));
    }
    let (cell_anchors, columns) = anchors(data)?;
    let rows = data.rows.len();
    let anchor_row = range.anchor.row as usize;
    let anchor_column = range.anchor.column as usize;
    let head_row = range.head.row as usize;
    let head_column = range.head.column as usize;
    if anchor_row >= rows || head_row >= rows || anchor_column >= columns || head_column >= columns
    {
        return Err(invalid(format!(
            "cell range is outside the {rows}x{columns} table"
        )));
    }
    if covering(&cell_anchors, anchor_row, anchor_column).is_none()
        || covering(&cell_anchors, head_row, head_column).is_none()
    {
        return Err(invalid("cell range points at an unoccupied grid slot"));
    }
    let mut rect = Rect {
        top: anchor_row.min(head_row),
        bottom: anchor_row.max(head_row) + 1,
        left: anchor_column.min(head_column),
        right: anchor_column.max(head_column) + 1,
    };
    // A cell selection expands across a merged cell rather than selecting a
    // fraction of it. Repeat until every intersecting span is fully enclosed.
    loop {
        let before = (rect.top, rect.bottom, rect.left, rect.right);
        for anchor in &cell_anchors {
            let intersects = anchor.row < rect.bottom
                && anchor.row + anchor.rowspan > rect.top
                && anchor.column < rect.right
                && anchor.column + anchor.colspan > rect.left;
            if intersects {
                rect.top = rect.top.min(anchor.row);
                rect.bottom = rect.bottom.max(anchor.row + anchor.rowspan);
                rect.left = rect.left.min(anchor.column);
                rect.right = rect.right.max(anchor.column + anchor.colspan);
            }
        }
        if before == (rect.top, rect.bottom, rect.left, rect.right) {
            return Ok(rect);
        }
    }
}

fn selected_anchors(data: &TableData, range: &TableRange) -> OpResult<Vec<CellAnchor>> {
    let rect = checked_rect(data, range)?;
    let (cell_anchors, _) = anchors(data)?;
    Ok(cell_anchors
        .into_iter()
        .filter(|anchor| {
            anchor.row >= rect.top
                && anchor.row + anchor.rowspan <= rect.bottom
                && anchor.column >= rect.left
                && anchor.column + anchor.colspan <= rect.right
        })
        .collect())
}

/// A cell's own `w:noWrap`, which may turn off that of the table style.
fn own_no_wrap(tc_pr: &HashMap<String, Any>) -> Option<bool> {
    if tc_pr.get("noWrap") == Some(&Any::Bool(true)) {
        return Some(true);
    }
    let Some(Any::Map(original)) = tc_pr.get("_originalFormatting") else {
        return None;
    };
    // `noWrap` of the cell is false both without the property and with one that is off.
    (original.get("noWrap") == Some(&Any::Bool(false))).then_some(false)
}

/// Whether the source of a cell, or of the one it was added beside, turns no-wrap off. Opening a
/// file stores a no-wrap in every cell, so a cell without one was cleared since.
fn source_turns_no_wrap_off(source: Option<&crate::seed::SourceMetadata>, cell: &CellData) -> bool {
    if !cell.tc_pr.contains_key("noWrap") {
        return false;
    }
    let story = match cell.tc_pr.get("_sourceCellStory") {
        Some(Any::String(story)) => story.as_ref(),
        _ => cell.story.as_str(),
    };
    source.is_some_and(|source| source.turns_no_wrap_off(story))
}

/// Turns no-wrap of a cell off. `inherited` is whether the table style turns it on.
fn turn_off_no_wrap(tc_pr: &mut HashMap<String, Any>, inherited: bool) {
    match own_no_wrap(tc_pr) {
        Some(false) => return,
        None if !inherited => return,
        _ => {}
    }
    if inherited {
        let mut original = match tc_pr.get("_originalFormatting") {
            Some(Any::Map(original)) => original.as_ref().clone(),
            _ => HashMap::new(),
        };
        original.insert("noWrap".to_owned(), Any::Bool(false));
        tc_pr.insert("_originalFormatting".to_owned(), to_any_map(original));
    }
    tc_pr.insert("noWrap".to_owned(), Any::Bool(false));
}

/// Leaves no-wrap of a cell to its table again, also when an edit turned it off against the style.
fn clear_no_wrap(tc_pr: &mut HashMap<String, Any>) {
    tc_pr.remove("noWrap");
    let Some(Any::Map(original)) = tc_pr.get("_originalFormatting") else {
        return;
    };
    if original.get("noWrap") != Some(&Any::Bool(false)) {
        return;
    }
    let mut original = original.as_ref().clone();
    original.remove("noWrap");
    if original.is_empty() {
        tc_pr.remove("_originalFormatting");
    } else {
        tc_pr.insert("_originalFormatting".to_owned(), to_any_map(original));
    }
}

/// Whether opening a file wrote the margins of a table into each of its cells that states none,
/// which it does unless a row has margins of its own.
fn seeds_table_margins(rows: &[RowData]) -> bool {
    !rows
        .iter()
        .any(|row| match row.tr_pr.get("_originalFormatting") {
            Some(Any::Map(original)) => {
                !matches!(original.get("cellMargins"), None | Some(Any::Null))
            }
            _ => false,
        })
}

/// Whether the stored margins of a cell are only those of its table.
fn follows_table_margins(cell: &CellData, tbl_pr: &HashMap<String, Any>) -> bool {
    let own = match cell.tc_pr.get("_originalFormatting") {
        Some(Any::Map(original)) => original.contains_key("margins"),
        _ => false,
    };
    !own && cell.tc_pr.contains_key("margins")
        && cell.tc_pr.get("margins") == tbl_pr.get("cellMargins")
}

fn style_no_wrap(style: &crate::seed::UnseededTableStyle<'_>, anchor: &CellAnchor) -> bool {
    style.turns_on(
        "tcPr",
        "noWrap",
        anchor.row,
        anchor.column,
        anchor.column + anchor.colspan,
        anchor.rowspan,
    )
}

/// A row's own `w:cantSplit`, which may turn off that of the table style.
fn own_cant_split(row: &RowData) -> Option<bool> {
    let Some(Any::Map(original)) = row.tr_pr.get("_originalFormatting") else {
        return None;
    };
    match original.get("cantSplit") {
        Some(Any::Bool(value)) => Some(*value),
        _ => None,
    }
}

/// `inherited` is whether the table style keeps the row on one page.
fn format_row(row: &mut RowData, format: &RowFormat, inherited: bool) {
    let height = match format.height {
        Some(RowHeight::AtLeast(value)) => Some((value, "atLeast")),
        Some(RowHeight::Exact(value)) => Some((value, "exact")),
        _ => None,
    };
    if let Some((value, rule)) = height {
        row.tr_pr.insert("height".to_owned(), Any::Number(value));
        row.tr_pr.insert("heightRule".to_owned(), Any::from(rule));
    } else if format.height.is_some() {
        row.tr_pr.remove("height");
        row.tr_pr.remove("heightRule");
    }
    if let Some(cant_split) = format.cant_split
        && own_cant_split(row).unwrap_or(inherited) != cant_split
    {
        let mut original = match row.tr_pr.get("_originalFormatting") {
            Some(Any::Map(original)) => original.as_ref().clone(),
            _ => HashMap::new(),
        };
        if cant_split || inherited {
            original.insert("cantSplit".to_owned(), Any::Bool(cant_split));
        } else {
            original.remove("cantSplit");
        }
        row.tr_pr
            .insert("_originalFormatting".to_owned(), Any::Map(original.into()));
    }
}

fn reset_cell_spans(mut cell: CellData) -> CellData {
    let source_story = Any::from(cell.story.as_str());
    cell.tc_pr
        .entry("_sourceCellStory".to_owned())
        .or_insert(source_story);
    set_spans(&mut cell, 1, 1);
    cell.tc_pr.remove("colwidth");
    cell.tc_pr.remove("cellMarker");
    // The rest tells the cell's own shading from the table style's, as in the source cell.
    if let Some(Any::Map(original)) = cell.tc_pr.get_mut("_originalFormatting") {
        let original = Arc::make_mut(original);
        original.remove("gridSpan");
        original.remove("vMerge");
    }
    cell
}

/// A cell that an edit adds beside `source`: its look without the diagonals it draws,
/// which cross out that one cell.
fn added_cell(source: CellData) -> CellData {
    let mut cell = reset_cell_spans(source);
    clear_diagonals(&mut cell.tc_pr);
    cell
}

fn clear_diagonals(tc_pr: &mut HashMap<String, Any>) {
    let Some(Any::Map(borders)) = tc_pr.get("borders") else {
        return;
    };
    let drawn = |side: &&str| match borders.get(*side) {
        Some(Any::Map(line)) => !matches!(
            line.get("style"),
            Some(Any::String(style)) if matches!(style.as_ref(), "none" | "nil")
        ),
        _ => false,
    };
    let diagonals: Vec<&str> = ["tl2br", "tr2bl"].into_iter().filter(drawn).collect();
    if diagonals.is_empty() {
        return;
    }
    let mut kept = borders.as_ref().clone();
    for side in diagonals {
        kept.remove(side);
    }
    if kept.is_empty() {
        tc_pr.remove("borders");
    } else {
        tc_pr.insert("borders".to_owned(), to_any_map(kept));
    }
}

/// `tr_pr` for a row synthesized from it, without the source row's own
/// `w:tr` attributes (`w14:paraId`, `w:rsid*`).
pub(crate) fn fresh_row_properties(mut tr_pr: HashMap<String, Any>) -> HashMap<String, Any> {
    tr_pr.remove("_extraAttributes");
    if let Some(Any::Map(original)) = tr_pr.get("_originalFormatting")
        && original.contains_key("hiddenContentOnly")
    {
        let mut original = original.as_ref().clone();
        original.remove("hiddenContentOnly");
        tr_pr.insert("_originalFormatting".to_owned(), Any::Map(original.into()));
    }
    tr_pr
}

fn reconstruct_rows(
    rows: Vec<RowData>,
    mut cell_anchors: Vec<CellAnchor>,
) -> OpResult<Vec<RowData>> {
    cell_anchors.sort_by_key(|anchor| (anchor.row, anchor.column));
    let mut result: Vec<RowData> = rows
        .into_iter()
        .map(|row| RowData {
            tr_pr: row.tr_pr,
            cells: Vec::new(),
        })
        .collect();
    for anchor in cell_anchors {
        if anchor.row >= result.len() {
            return Err(invalid("cell anchor lies beyond the final row"));
        }
        let mut cell = anchor.cell;
        set_spans(&mut cell, anchor.rowspan, anchor.colspan);
        result[anchor.row].cells.push(cell);
    }
    Ok(result)
}

fn table_base(locator: &TableLocator) -> String {
    format!("{}:t{}", locator.story, locator.table_index)
}

/// Story ids without the `~{client}` suffix of an edit-born cell, so a slot is fresh only when
/// no replica's cell holds it, live or removed: a removed id keeps its tombstone, and a cell
/// minted under it again would be born removed. Ids a live table names count too, present or not,
/// so a new cell never takes the id of a cell that lost its story.
fn story_ids<T: ReadTxn>(txn: &T) -> HashSet<String> {
    let mut ids: HashSet<String> = txn
        .get_map(STORIES)
        .map(|stories| {
            stories
                .iter(txn)
                .map(|(id, _)| bare_story_id(id).to_owned())
                .collect()
        })
        .unwrap_or_default();
    if let Some(removed) = txn.get_map(crate::REMOVED_STORIES) {
        ids.extend(
            removed
                .iter(txn)
                .map(|(id, _)| bare_story_id(id).to_owned()),
        );
    }
    ids.extend(
        crate::empty_cells::named_cell_ids(txn)
            .iter()
            .map(|id| bare_story_id(id).to_owned()),
    );
    ids
}

pub(crate) fn bare_story_id(id: &str) -> &str {
    let Some((bare, client)) = id.rsplit_once('~') else {
        return id;
    };
    let digits = !client.is_empty() && client.bytes().all(|byte| byte.is_ascii_digit());
    if digits { bare } else { id }
}

fn fresh_row_slot(used: &HashSet<String>, base: &str, start: usize, columns: usize) -> usize {
    (start..)
        .find(|row| (0..columns).all(|column| !used.contains(&format!("{base}:r{row}c{column}"))))
        .expect("usize address space cannot be exhausted by story ids")
}

fn fresh_table_slot(used: &HashSet<String>, story: &str, start: usize) -> usize {
    (start..)
        .find(|slot| {
            let prefix = format!("{story}:t{slot}:");
            !used.iter().any(|id| id.starts_with(&prefix))
        })
        .expect("usize address space cannot be exhausted by story ids")
}

fn fresh_column_slot(used: &HashSet<String>, base: &str, rows: usize, start: usize) -> usize {
    (start..)
        .find(|column| (0..rows).all(|row| !used.contains(&format!("{base}:r{row}c{column}"))))
        .expect("usize address space cannot be exhausted by story ids")
}

/// A cell story id minted by an edit. The `~{client}` suffix keeps it apart from the cell a
/// concurrent replica mints for the same slot; ids read from a document carry none.
fn fresh_cell_story(
    used: &mut HashSet<String>,
    base: &str,
    row: usize,
    mut column: usize,
    client: u64,
) -> String {
    loop {
        let candidate = format!("{base}:r{row}c{column}");
        if used.insert(candidate.clone()) {
            return format!("{candidate}~{client}");
        }
        column += 1;
    }
}

fn create_cell_story(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    ids: &mut IdAllocator,
    story_id: &str,
) -> OpResult<String> {
    let stories = txn
        .get_map(STORIES)
        .expect("stories root is declared by EditingDoc::new");
    if stories.contains_key(txn, story_id) {
        return Err(OpError::StoryExists(story_id.to_owned()));
    }
    let para_id = ids.session_key(doc, txn);
    let story = crate::insert_story(txn, &stories, story_id);
    let pilcrow = story.insert_embed_with_attributes(
        txn,
        0,
        MapPrelim::default(),
        insertion_attrs(None, None),
    );
    pilcrow.insert(txn, KIND_KEY, crate::PILCROW_KIND);
    pilcrow.insert(txn, crate::PARA_ID, para_id.as_str());
    ids.bind(txn, &pilcrow, &para_id, ParagraphIdOrigin::Authored);
    Ok(para_id)
}

fn remove_story_exact(txn: &mut TransactionMut<'_>, story_id: &str, deleted: &mut Vec<String>) {
    if story_ref(txn, story_id).is_ok() {
        crate::mark_story_removed(txn, story_id);
        deleted.push(story_id.to_owned());
    }
}

fn remove_story_tree(txn: &mut TransactionMut<'_>, story_id: &str, deleted: &mut Vec<String>) {
    let stories = txn
        .get_map(STORIES)
        .expect("stories root is declared by EditingDoc::new");
    let prefix = format!("{story_id}:");
    let mut ids: Vec<String> = crate::live_stories(&stories, txn)
        .map(|(id, _)| id.to_string())
        .filter(|id| id == story_id || id.starts_with(&prefix))
        .collect();
    // Children first is easier to inspect in receipts and avoids temporarily
    // leaving a descendant whose parent has already vanished.
    ids.sort_by_key(|id| std::cmp::Reverse(id.len()));
    for id in ids {
        remove_story_exact(txn, &id, deleted);
    }
}

fn snapshot_story<T: ReadTxn>(story: &TextRef, txn: &T) -> OpResult<Vec<StoryChunk>> {
    story
        .diff(txn, YChange::identity)
        .into_iter()
        .map(|diff| {
            let attrs = diff.attributes.as_deref().cloned().unwrap_or_default();
            let insert = match diff.insert {
                Out::Any(Any::String(text)) => StoryInsert::Text(text.to_string()),
                Out::YMap(map) => {
                    let entries = map
                        .iter(txn)
                        .map(|(key, value)| match value {
                            Out::Any(value) => Ok((key.to_string(), value)),
                            _ => Err(invalid("a story embed property must be JSON-shaped")),
                        })
                        .collect::<OpResult<Vec<_>>>()?;
                    StoryInsert::Embed(entries)
                }
                _ => return Err(invalid("cell story contains an unsupported shared value")),
            };
            Ok(StoryChunk { insert, attrs })
        })
        .collect()
}

struct MergedCommentRange {
    index: usize,
    start: u32,
    end: u32,
    start_assoc: Assoc,
    end_assoc: Assoc,
}

struct MergedComment {
    comment: MapRef,
    anchors: Vec<Any>,
    ranges: Vec<MergedCommentRange>,
}

fn merged_comments<T: ReadTxn>(
    txn: &T,
    offsets: &HashMap<String, u32>,
) -> OpResult<Vec<MergedComment>> {
    let mut moved = Vec::new();
    let Some(comments) = txn.get_map(crate::COMMENTS) else {
        return Ok(moved);
    };
    for (_, value) in comments.iter(txn) {
        let Out::YMap(comment) = value else {
            continue;
        };
        let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
            continue;
        };
        let mut ranges = Vec::new();
        for (index, encoded) in anchors.iter().enumerate() {
            let Any::Map(fields) = encoded else {
                continue;
            };
            let Some(Any::String(story)) = fields.get("story") else {
                continue;
            };
            let Some(offset) = offsets.get(story.as_ref()) else {
                continue;
            };
            let anchor = crate::decode_anchor(encoded).map_err(OpError::from)?;
            let source = story_ref(txn, &anchor.story).map_err(OpError::from)?;
            let start = sticky_offset(&anchor.start, txn)
                .ok_or_else(|| OpError::InvalidComment("start anchor no longer resolves".into()))?;
            let end = sticky_offset(&anchor.end, txn)
                .ok_or_else(|| OpError::InvalidComment("end anchor no longer resolves".into()))?;
            if start.index > source.len(txn) || end.index > source.len(txn) {
                return Err(OpError::InvalidComment("anchor exceeds its story".into()));
            }
            ranges.push(MergedCommentRange {
                index,
                start: offset + start.index,
                end: offset + end.index,
                start_assoc: anchor.start.assoc,
                end_assoc: anchor.end.assoc,
            });
        }
        if !ranges.is_empty() {
            moved.push(MergedComment {
                comment,
                anchors: anchors.to_vec(),
                ranges,
            });
        }
    }
    Ok(moved)
}

fn move_merged_comments(
    txn: &mut TransactionMut<'_>,
    destination: &TextRef,
    story_id: &str,
    comments: Vec<MergedComment>,
) {
    for mut comment in comments {
        for range in comment.ranges {
            let start = sticky_index(destination, txn, range.start, range.start_assoc)
                .expect("merged comment start lies in appended content");
            let end = sticky_index(destination, txn, range.end, range.end_assoc)
                .expect("merged comment end lies in appended content");
            comment.anchors[range.index] = crate::anchor_value(story_id, &start, &end);
        }
        comment
            .comment
            .insert(txn, "anchors", to_any_array(comment.anchors));
    }
}

fn append_story(txn: &mut TransactionMut<'_>, destination: &TextRef, chunks: &[StoryChunk]) {
    let mut at = destination.len(txn);
    for chunk in chunks {
        match &chunk.insert {
            StoryInsert::Text(text) => {
                destination.insert_with_attributes(txn, at, text, chunk.attrs.clone());
                at += text.encode_utf16().count() as u32;
            }
            StoryInsert::Embed(entries) => {
                let map = destination.insert_embed_with_attributes(
                    txn,
                    at,
                    MapPrelim::default(),
                    chunk.attrs.clone(),
                );
                for (key, value) in entries {
                    map.insert(txn, key.clone(), value.clone());
                }
                at += 1;
            }
        }
    }
}

/// Paragraph properties a merge may drop with an empty paragraph. Numbering, revisions and
/// unknown properties are not among them.
fn presentation_only(key: &str) -> bool {
    matches!(
        key,
        "defaultTextFormatting"
            | "hangingIndent"
            | "lineSpacing"
            | "lineSpacingRule"
            | "spaceAfter"
            | "spaceBefore"
            | "spacingExplicit"
            | "widowControl"
            | "alignment"
            | "pStyle"
            | "styleId"
            | "indentLeft"
            | "indentRight"
            | "indentFirstLine"
            | "contextualSpacing"
            | "keepNext"
            | "keepLines"
            | "snapToGrid"
            | "tabs"
            | "cnfStyle"
            | "beforeAutospacing"
            | "afterAutospacing"
            | "bidi"
            | "spaceBeforeLines"
            | "spaceAfterLines"
            | "suppressAutoHyphens"
            | "indentLeftChars"
            | "indentRightChars"
            | "indentFirstLineChars"
            | "hangingIndentChars"
            | "textAlignment"
            | "adjustRightInd"
            | "autoSpaceDE"
            | "autoSpaceDN"
    )
}

fn plain_run(value: &Any) -> bool {
    matches!(value, Any::Map(run) if run.keys().all(|key| matches!(key.as_str(),
        "language" | "bold" | "italic" | "color" | "fontSize" | "fontFamily" | "fonts"
        | "boldCs" | "italicCs" | "fontSizeCs" | "styleId" | "rtl" | "cs" | "noProof"
        | "strike" | "doubleStrike" | "smallCaps" | "allCaps" | "kerning" | "underline"
        | "spacing" | "highlight" | "fontFamilyCs" | "characterSpacing"
    )))
}

fn plain_paragraph_format(value: &Out) -> bool {
    matches!(value, Out::Any(Any::Map(fields)) if fields.iter().all(|(key, value)| {
        presentation_only(key) || (key == "runProperties" && plain_run(value))
    }))
}

/// The written width of a cell in twips. One in percent, which a cell without a written width
/// also has, is left as it is.
fn written_width(cell: &CellData) -> Option<f64> {
    let twips = cell.tc_pr.get("widthType") == Some(&Any::from("dxa"));
    any_number(cell.tc_pr.get("width")).filter(|width| twips && *width > 0.0)
}

/// Leaves a piece of a split cell its columns' share of the written width.
fn share_written_width(piece: &mut CellAnchor, grid: &[Any], split: Range<usize>) {
    let sum = |columns: Range<usize>| -> Option<f64> {
        let widths = grid.get(columns)?.iter();
        widths
            .map(|width| any_number(Some(width)).filter(|width| *width > 0.0))
            .sum()
    };
    let end = piece.column + piece.colspan;
    if let Some(width) = written_width(&piece.cell)
        && let Some(whole) = sum(split.clone())
        && let Some(left) = sum(split.start..piece.column)
        && let Some(right) = sum(split.start..end)
    {
        let share = (width * right / whole).round() - (width * left / whole).round();
        piece
            .cell
            .tc_pr
            .insert("width".to_owned(), Any::Number(share.max(1.0)));
    }
}

/// The stories a comment or a raw inline mark points into.
fn anchored_stories<T: ReadTxn>(txn: &T) -> HashSet<String> {
    let mut stories = HashSet::new();
    let mut add = |anchor: &Any| {
        if let Any::Map(fields) = anchor
            && let Some(Any::String(story)) = fields.get("story")
        {
            stories.insert(story.to_string());
        }
    };
    if let Some(comments) = txn.get_map(crate::COMMENTS) {
        for (_, value) in comments.iter(txn) {
            if let Out::YMap(comment) = value
                && let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors")
            {
                anchors.iter().for_each(&mut add);
            }
        }
    }
    if let Some(marks) = txn.get_map(crate::RAW_INLINES) {
        for (_, value) in marks.iter(txn) {
            if let Out::Any(mark) = value {
                add(&mark);
            }
        }
    }
    stories
}

/// The ID of the paragraph of a cell story that is only the empty one every cell needs.
fn blank_cell_paragraph<T: ReadTxn>(story: &TextRef, txn: &T) -> Option<String> {
    if story.len(txn) != 1 {
        return None;
    }
    let diffs = story.diff(txn, YChange::identity);
    let diff = diffs.first()?;
    let Out::YMap(map) = &diff.insert else {
        return None;
    };
    let plain = diff
        .attributes
        .as_ref()
        .is_none_or(|attrs| attrs.is_empty())
        && is_pilcrow(map, txn)
        && map.iter(txn).all(|(key, value)| {
            is_identity_key(key)
                || presentation_only(key)
                || (key == "_originalFormatting" && plain_paragraph_format(&value))
                || (key == "_originalRunBoundaries" && only_empty_runs(&value))
        });
    plain.then(|| map_string(map, txn, PARA_ID).unwrap_or_default())
}

fn only_empty_runs(value: &Out) -> bool {
    matches!(value, Out::Any(Any::Array(runs)) if runs.iter().all(|run| {
        matches!(run, Any::Map(fields)
            if matches!(fields.get("text"), Some(Any::String(text)) if text.is_empty())
                && fields.iter().all(|(key, value)| {
                    key == "text" || (key == "formatting" && plain_run(value))
                }))
    }))
}

/// The widths of the grid columns when each of them states one.
fn stated_grid(data: &TableData, columns: usize) -> Option<Vec<f64>> {
    let stated = |width| any_number(Some(width)).filter(|width| *width > 0.0);
    let grid: Option<Vec<f64>> = data.grid.iter().map(stated).collect();
    grid.filter(|grid| grid.len() == columns)
}

/// Whether a cell or the columns a row skips take a share of the table.
fn takes_share(row: &RowData) -> bool {
    let pct = Some(&Any::from("pct"));
    let stated = |map: &HashMap<String, Any>, key: &str| match map.get("_originalFormatting") {
        Some(Any::Map(original)) => original.get(key).cloned(),
        _ => None,
    };
    let skipped = |key: &str| {
        let width = row.tr_pr.get(key).cloned().or(stated(&row.tr_pr, key));
        matches!(width, Some(Any::Map(width)) if width.get("type") == pct)
    };
    // Seeding gives a cell without a width its columns' share in whole percents. A share that a
    // file states is kept beside it, and one that a command states is in fiftieths of a percent.
    let share = |cell: &CellData| {
        cell.tc_pr.get("widthType") == pct
            && (stated(&cell.tc_pr, "width").is_some()
                || any_number(cell.tc_pr.get("width")).is_some_and(|share| share > 100.0))
    };
    row.cells.iter().any(share) || ["widthBefore", "widthAfter"].into_iter().any(skipped)
}

/// The table's twip width over its grid's, or `None` when it has no twip width. Columns without a
/// width and cells of a share of the table take theirs from that width, which then stays.
fn width_over_grid(data: &TableData, columns: usize) -> Option<f64> {
    let grid: f64 = stated_grid(data, columns)?.iter().sum();
    if data.rows.iter().any(takes_share) {
        return None;
    }
    let width = any_number(data.tbl_pr.get("width")).filter(|width| *width > 0.0)?;
    let twips = data.tbl_pr.get("widthType") == Some(&Any::from("dxa"));
    twips.then(|| width / grid)
}

/// Widens or narrows a cell in twips whose columns were `before` wide together and are `after` now.
/// Only where the table follows its grid: in one that keeps its total the others would lose width.
fn follow_columns(cell: &mut CellData, before: f64, after: f64) {
    if cell.tc_pr.get("widthType") == Some(&Any::from("dxa"))
        && let Some(width) = any_number(cell.tc_pr.get("width"))
    {
        let width = Any::Number((width * after / before).round());
        cell.tc_pr.insert("width".to_owned(), width);
    }
}

fn grid_width(data: &TableData) -> f64 {
    data.grid
        .iter()
        .filter_map(|width| any_number(Some(width)))
        .sum()
}

/// Widens or narrows the table with its grid, keeping the ratio [`width_over_grid`] found.
fn follow_grid(data: &mut TableData, ratio: Option<f64>) {
    if let Some(ratio) = ratio {
        let width = (grid_width(data) * ratio).round();
        data.tbl_pr.insert("width".to_owned(), Any::Number(width));
    }
}

fn ensure_grid(data: &mut TableData, columns: usize) {
    if data.grid.len() == columns
        && data
            .grid
            .iter()
            .all(|width| any_number(Some(width)).is_some_and(|width| width > 0.0))
    {
        return;
    }
    let table_width = any_number(data.tbl_pr.get("width"))
        .filter(|width| *width > 0.0)
        .or_else(|| {
            let widths: Vec<f64> = data
                .grid
                .iter()
                .filter_map(|width| any_number(Some(width)))
                .collect();
            (!widths.is_empty()).then(|| widths.iter().sum())
        })
        .unwrap_or(9360.0);
    let width = (table_width / columns.max(1) as f64).floor().max(1.0);
    data.grid = vec![Any::Number(width); columns];
}

/// Adds the columns that the grid lacks and keeps the widths it has. The new ones share what is left
/// of the table's width, or else are as wide as the others on average.
fn complete_grid(data: &mut TableData, columns: usize) {
    let known = data.grid.len();
    if known >= columns {
        return;
    }
    let taken: f64 = data
        .grid
        .iter()
        .filter_map(|width| any_number(Some(width)))
        .sum();
    let twips = match data.tbl_pr.get("widthType") {
        Some(Any::String(unit)) => unit.as_ref() == "dxa",
        _ => true,
    };
    let width = any_number(data.tbl_pr.get("width"))
        .filter(|_| twips)
        .map(|table| (table - taken) / (columns - known) as f64)
        .filter(|width| *width >= 1.0)
        .or_else(|| (taken > 0.0).then(|| taken / known as f64))
        .unwrap_or(9360.0 / columns as f64)
        .floor()
        .max(1.0);
    data.grid.resize(columns, Any::Number(width));
}

/// Gives each cell the dxa width of the grid columns it spans, and each row that of those it skips
/// when they differ from the grid `before`.
fn refresh_cell_widths(
    data: &mut TableData,
    before: &[Any],
    mut cell_anchors: Vec<CellAnchor>,
) -> OpResult<()> {
    for anchor in &mut cell_anchors {
        let width: f64 = data.grid[anchor.column..anchor.column + anchor.colspan]
            .iter()
            .filter_map(|value| any_number(Some(value)))
            .sum();
        anchor
            .cell
            .tc_pr
            .insert("width".to_owned(), Any::Number(width));
        anchor
            .cell
            .tc_pr
            .insert("widthType".to_owned(), Any::from("dxa"));
    }
    let ends = row_cell_ends(data.rows.len(), &cell_anchors);
    for (row, end) in data.rows.iter_mut().zip(ends) {
        refresh_omission_widths(row, end, before, &data.grid)?;
    }
    data.rows = reconstruct_rows(std::mem::take(&mut data.rows), cell_anchors)?;
    Ok(())
}

fn receipt(
    locator: TableLocator,
    data: Option<&TableData>,
    created_story_ids: Vec<String>,
    deleted_story_ids: Vec<String>,
    new_para_ids: Vec<String>,
) -> OpResult<TableReceipt> {
    let (rows, columns, deleted_table) = if let Some(data) = data {
        let (_, columns) = anchors(data)?;
        (data.rows.len() as u32, columns as u32, false)
    } else {
        (0, 0, true)
    };
    Ok(TableReceipt {
        changed_story_ids: vec![locator.story.clone()],
        table: locator,
        rows,
        columns,
        created_story_ids,
        deleted_story_ids,
        new_para_ids,
        deleted_table,
        revision_ids: Vec::new(),
    })
}

fn remove_row_at(
    txn: &mut TransactionMut<'_>,
    data: &mut TableData,
    row: usize,
    deleted: &mut Vec<String>,
) -> OpResult<()> {
    let (cell_anchors, _) = anchors(data)?;
    let mut kept = Vec::new();
    for mut anchor in cell_anchors {
        let end = anchor.row + anchor.rowspan;
        if anchor.row > row {
            anchor.row -= 1;
            kept.push(anchor);
        } else if anchor.row == row && anchor.rowspan == 1 {
            remove_story_tree(txn, &anchor.cell.story, deleted);
        } else if anchor.row <= row && row < end {
            anchor.rowspan -= 1;
            if anchor.row == row {
                anchor.row = row;
            }
            kept.push(anchor);
        } else {
            kept.push(anchor);
        }
    }
    data.rows.remove(row);
    data.rows = reconstruct_rows(std::mem::take(&mut data.rows), kept)?;
    Ok(())
}

fn rows_without_deletion(data: &TableData, rows: std::ops::Range<usize>) -> Vec<usize> {
    rows.filter(|&row| matching_row_revision(data.rows[row].tr_pr.get(TR_DEL), None).is_none())
        .collect()
}

pub(crate) fn table_removed_in_view<T: ReadTxn>(table: &MapRef, txn: &T, accept: bool) -> bool {
    let Ok(data) = read_table(table, txn) else {
        return false;
    };
    let key = if accept { TR_DEL } else { TR_INS };
    data.rows
        .iter()
        .all(|row| matching_row_revision(row.tr_pr.get(key), None).is_some())
}

pub(crate) fn table_revisions<T: ReadTxn>(table: &MapRef, txn: &T) -> [Option<Any>; 2] {
    let Ok(data) = read_table(table, txn) else {
        return [None, None];
    };
    [TR_INS, TR_DEL].map(|key| {
        let stamp = data.rows.first()?.tr_pr.get(key)?;
        data.rows
            .iter()
            .all(|row| row.tr_pr.get(key).and_then(row_revision_parts).is_some())
            .then(|| stamp.clone())
    })
}

pub(crate) fn table_revision_stamps<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
) -> Vec<(String, String, String)> {
    if map_string(map, txn, KIND_KEY).as_deref() != Some("table") {
        return Vec::new();
    }
    let Ok(data) = read_table(map, txn) else {
        return Vec::new();
    };
    data.rows
        .iter()
        .flat_map(|row| {
            [TR_INS, TR_DEL]
                .into_iter()
                .filter_map(move |key| row.tr_pr.get(key).and_then(row_revision_parts))
        })
        .collect()
}

/// Collects structural row revisions at their containing table embed. Multiple
/// rows from one table insertion intentionally collapse to one entry when they
/// share a revision id, matching the sidebar's "Inserted table" grouping.
pub(crate) fn table_row_changes<T: ReadTxn>(story: &TextRef, txn: &T) -> Vec<TableRowChange> {
    let mut changes = Vec::new();
    let mut offset = 0u32;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if let Out::YMap(map) = diff.insert {
            push_table_row_changes(&map, txn, offset, &mut changes);
        }
        offset += len;
    }
    changes
}

/// The stories of the cells of each row of `table`.
pub(crate) fn row_stories<T: ReadTxn>(table: &MapRef, txn: &T) -> Vec<Vec<String>> {
    let Some(Out::Any(Any::Array(rows))) = table.get(txn, "rows") else {
        return Vec::new();
    };
    let stories = |row: &Any| {
        let Any::Map(row) = row else {
            return Vec::new();
        };
        let Some(Any::Array(cells)) = row.get("cells") else {
            return Vec::new();
        };
        let story = |cell: &Any| match cell {
            Any::Map(cell) => match cell.get("story") {
                Some(Any::String(story)) => Some(story.to_string()),
                _ => None,
            },
            _ => None,
        };
        cells.iter().filter_map(story).collect()
    };
    rows.iter().map(stories).collect()
}

/// [`table_row_changes`] of the one embed `map` at story index `offset`, if it is a table.
pub(crate) fn push_table_row_changes<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
    offset: u32,
    changes: &mut Vec<TableRowChange>,
) {
    if map_string(map, txn, KIND_KEY).as_deref() != Some("table") {
        return;
    }
    let Ok(data) = read_table(map, txn) else {
        return;
    };
    for (key, row_kind, table_kind) in [
        (
            TR_INS,
            TableRowChangeKind::Insertion,
            TableRowChangeKind::TableInsertion,
        ),
        (
            TR_DEL,
            TableRowChangeKind::Deletion,
            TableRowChangeKind::TableDeletion,
        ),
    ] {
        let (at, revisions): (Vec<usize>, Vec<(String, String, String)>) = data
            .rows
            .iter()
            .enumerate()
            .filter_map(|(at, row)| Some((at, row.tr_pr.get(key).and_then(row_revision_parts)?)))
            .unzip();
        let whole_table = revisions.len() == data.rows.len()
            && revisions
                .first()
                .is_some_and(|first| revisions.iter().all(|revision| revision == first));
        if whole_table {
            let (revision_id, author, date) = revisions[0].clone();
            changes.push(TableRowChange {
                revision_id,
                kind: table_kind,
                author,
                date,
                start: offset,
                row: None,
            });
            continue;
        }
        for (row, (revision_id, author, date)) in at.into_iter().zip(revisions) {
            if changes.iter().any(|change: &TableRowChange| {
                change.start == offset
                    && change.kind == row_kind
                    && change.revision_id == revision_id
            }) {
                continue;
            }
            changes.push(TableRowChange {
                revision_id,
                kind: row_kind,
                author,
                date,
                start: offset,
                row: Some(row),
            });
        }
    }
}

/// Resolves every matching `trIns`/`trDel` in one story. Row removals also
/// delete the row's now-unreachable cell-story trees; removing every row
/// removes the structural table embed itself.
pub(crate) fn resolve_table_row_revisions(
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    story_id: &str,
    accept: bool,
    span: Option<(u32, u32)>,
    filter: Option<&str>,
    resolved: &mut Vec<String>,
) -> OpResult<u32> {
    let (span_start, span_end) = span.unwrap_or((0, u32::MAX));
    let mut tables = Vec::new();
    let mut offset = 0u32;
    let mut table_index = 0u32;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        if let Out::YMap(map) = diff.insert
            && map_string(&map, txn, KIND_KEY).as_deref() == Some("table")
        {
            if offset >= span_start && offset < span_end {
                tables.push((offset, table_index, map));
            }
            table_index += 1;
        }
        offset += len;
    }

    let mut removed_tables = 0;
    for (table_offset, table_index, table) in tables.into_iter().rev() {
        let mut data = match read_table(&table, txn) {
            Err(OpError::TableUnavailable) => continue,
            read => read?,
        };
        let mut remove = Vec::new();
        let mut changed = false;
        for (row_index, row) in data.rows.iter_mut().enumerate() {
            let ins = matching_row_revision(row.tr_pr.get(TR_INS), filter);
            let del = matching_row_revision(row.tr_pr.get(TR_DEL), filter);
            let remove_row = if accept { del.is_some() } else { ins.is_some() };
            if remove_row {
                record_row_revision(resolved, if accept { del.as_ref() } else { ins.as_ref() });
                remove.push(row_index);
                changed = true;
            } else if accept && ins.is_some() {
                record_row_revision(resolved, ins.as_ref());
                row.tr_pr.remove(TR_INS);
                changed = true;
            } else if !accept && del.is_some() {
                record_row_revision(resolved, del.as_ref());
                row.tr_pr.remove(TR_DEL);
                changed = true;
            }
        }
        if !changed {
            continue;
        }
        if remove.len() == data.rows.len() {
            let locator = TableLocator::new(story_id, table_index);
            delete_table_in_txn(txn, &locator, story, table_offset, &data)?;
            removed_tables += 1;
            continue;
        }
        let mut deleted = Vec::new();
        for row in remove.into_iter().rev() {
            remove_row_at(txn, &mut data, row, &mut deleted)?;
        }
        write_table(txn, &table, &data);
    }
    Ok(removed_tables)
}

/// Refuses to delete the cells of `cells` that `gone` names when one of them holds a content control
/// locked against deletion.
fn refuse_undeletable_cells<T: ReadTxn>(
    txn: &T,
    cells: &[CellAnchor],
    gone: impl Fn(&CellAnchor) -> bool,
) -> OpResult<()> {
    let stories = cells
        .iter()
        .filter(|anchor| gone(anchor))
        .map(|anchor| anchor.cell.story.clone())
        .collect();
    if crate::policy::hold_undeletable(txn, stories) {
        return Err(OpError::LockedSdt);
    }
    Ok(())
}

fn delete_table_in_txn(
    txn: &mut TransactionMut<'_>,
    locator: &TableLocator,
    parent_story: &TextRef,
    table_index: u32,
    data: &TableData,
) -> OpResult<TableReceipt> {
    let mut deleted = Vec::new();
    for row in &data.rows {
        for cell in &row.cells {
            remove_story_tree(txn, &cell.story, &mut deleted);
        }
    }
    parent_story.remove_range(txn, table_index, 1);
    receipt(locator.clone(), None, Vec::new(), deleted, Vec::new())
}

impl EditingDoc {
    /// The table at `locator` for a command that changes it, refused when a content control around
    /// it locks its contents.
    fn table_to_change<T: ReadTxn>(
        &self,
        txn: &T,
        locator: &TableLocator,
    ) -> OpResult<(TextRef, MapRef, u32)> {
        let found = table_at(txn, locator)?;
        self.refuse_locked(txn, &locator.story)?;
        Ok(found)
    }

    /// The payload of `locator`'s table embed, as [`EditingDoc::story_segments`]
    /// gives it, without reading the rest of the story's segments.
    pub fn table_payload(&self, locator: &TableLocator) -> OpResult<BTreeMap<String, Any>> {
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, locator)?;
        Ok(crate::embed_payload(&table, &txn))
    }

    /// Whether the look of `locator`'s table, or of its style, formats the first row as a header.
    pub fn table_has_header_row(&self, locator: &TableLocator) -> OpResult<bool> {
        let tbl_pr = match self.table_payload(locator)?.remove("tblPr") {
            Some(Any::Map(tbl_pr)) => tbl_pr,
            _ => Arc::default(),
        };
        Ok(crate::seed::table_has_header_row(
            &crate::bridge::style_table(&tbl_pr, &[], &[]),
            self.source_metadata().as_deref(),
        ))
    }

    /// Every style option of `locator`'s table, as its own look or else that of its style sets it.
    pub fn table_look(&self, locator: &TableLocator) -> OpResult<Value> {
        let tbl_pr = match self.table_payload(locator)?.remove("tblPr") {
            Some(Any::Map(tbl_pr)) => tbl_pr,
            _ => Arc::default(),
        };
        Ok(style::table_look(
            &tbl_pr,
            self.source_metadata().as_deref(),
        ))
    }

    /// The rows of `locator`'s table that a bookmark, comment, field or permission with an end in
    /// one of them covers beyond that row, and all rows when an end sits between two rows.
    /// Read from the source package, so ranges made since it was opened do not count.
    pub fn table_rows_sharing_ranges(&self, locator: &TableLocator) -> OpResult<Vec<u32>> {
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, locator)?;
        let data = read_table(&table, &txn)?;
        Ok((self.rows_sharing_ranges(&txn, locator, &data).into_iter())
            .map(|row| row as u32)
            .collect())
    }

    fn rows_sharing_ranges<T: ReadTxn>(
        &self,
        txn: &T,
        locator: &TableLocator,
        data: &TableData,
    ) -> BTreeSet<usize> {
        let xml = || {
            let part = self.source_metadata()?.read().story_part(&locator.story)?;
            let bytes = self.source_index()?.bytes();
            let package = ooxml_opc::RetainedPackage::from_bytes(bytes).ok()?;
            let at = package.parts().position(|(path, _)| path == part)?;
            Some((String::from_utf8(package.read(at).ok()?).ok()?, part))
        };
        let Some((xml, part)) = xml() else {
            return BTreeSet::new();
        };
        let cells: HashMap<&str, usize> = (data.rows.iter().enumerate())
            .flat_map(|(at, row)| row.cells.iter().map(move |cell| (cell.story.as_str(), at)))
            .collect();
        let mut opened = vec![BTreeSet::new(); data.rows.len()];
        for (story, ordinals) in self.seeded_ordinals_by_story() {
            // The story of a content control or of a cell in the cell starts with the cell's.
            let mut holders = std::iter::successors(Some(story.as_str()), |story| {
                story.rsplit_once(':').map(|(outer, _)| outer)
            });
            if let Some(row) = holders.find_map(|story| cells.get(story)) {
                opened[*row].extend(ordinals);
            }
        }
        // A paragraph can leave the cell it was opened in, and it can lose its key: a range that
        // either answer finds counts.
        let now = self.ordinals_in_rows(txn, &part, &cells, data.rows.len());
        [opened, now]
            .iter()
            .filter_map(|rows| docx_parse::row_ranges::rows_sharing_ranges(&xml, rows))
            .flatten()
            .collect()
    }

    /// Story-global position of the table embed. Used by wasm awareness state
    /// to make a cell selection sticky without putting it in the document.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn table_embed_index(&self, locator: &TableLocator) -> OpResult<u32> {
        let txn = self.yrs_doc().transact();
        table_at(&txn, locator).map(|(_, _, index)| index)
    }

    /// Resolves the table ordinal currently sitting at a sticky story index.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn table_locator_at_index(
        &self,
        story_id: &str,
        target_index: u32,
    ) -> OpResult<TableLocator> {
        let txn = self.yrs_doc().transact();
        let story = story_ref(&txn, story_id).map_err(OpError::from)?;
        let mut offset = 0u32;
        let mut ordinal = 0u32;
        for diff in story.diff(&txn, YChange::identity) {
            let len = out_len(&diff.insert);
            if let Out::YMap(map) = diff.insert
                && map_string(&map, &txn, KIND_KEY).as_deref() == Some("table")
            {
                if offset == target_index {
                    return Ok(TableLocator::new(story_id, ordinal));
                }
                ordinal += 1;
            }
            offset += len;
        }
        Err(OpError::UnknownTable {
            story: story_id.to_owned(),
            table_index: ordinal,
        })
    }

    /// Canonicalizes a grid location to the covering cell's anchor and story.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn resolve_cell_identity(&self, loc: &CellLoc) -> OpResult<(CellLoc, String)> {
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, &loc.table())?;
        let data = read_table(&table, &txn)?;
        let (cell_anchors, columns) = anchors(&data)?;
        let row = loc.row as usize;
        let column = loc.column as usize;
        if row >= data.rows.len() || column >= columns {
            return Err(invalid(format!(
                "cell {},{} is outside the {}x{} table",
                loc.row,
                loc.column,
                data.rows.len(),
                columns
            )));
        }
        let anchor = covering(&cell_anchors, row, column)
            .ok_or_else(|| invalid("cell location points at an unoccupied grid slot"))?;
        Ok((
            CellLoc::new(
                loc.story.clone(),
                loc.table_index,
                anchor.row as u32,
                anchor.column as u32,
            ),
            anchor.cell.story.clone(),
        ))
    }

    /// Finds a cell by stable cell-story identity, falling back to a clamped
    /// grid coordinate if the selected cell was removed by a local edit.
    #[cfg_attr(not(feature = "wasm"), allow(dead_code))]
    pub(crate) fn cell_loc_for_story(
        &self,
        locator: &TableLocator,
        cell_story: &str,
        fallback_row: u32,
        fallback_column: u32,
    ) -> OpResult<CellLoc> {
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, locator)?;
        let data = read_table(&table, &txn)?;
        let (cell_anchors, columns) = anchors(&data)?;
        if let Some(anchor) = cell_anchors
            .iter()
            .find(|anchor| anchor.cell.story == cell_story)
        {
            return Ok(CellLoc::new(
                locator.story.clone(),
                locator.table_index,
                anchor.row as u32,
                anchor.column as u32,
            ));
        }
        let row = (fallback_row as usize).min(data.rows.len() - 1);
        let column = (fallback_column as usize).min(columns - 1);
        let anchor = covering(&cell_anchors, row, column)
            .or_else(|| cell_anchors.last())
            .ok_or_else(|| invalid("table has no resolvable cells"))?;
        Ok(CellLoc::new(
            locator.story.clone(),
            locator.table_index,
            anchor.row as u32,
            anchor.column as u32,
        ))
    }

    /// Inserts a rectangular structural table at a story position. Each cell
    /// receives an independent one-paragraph story. In suggesting mode every
    /// row carries the same `trIns` revision, so one resolve action accepts or
    /// rejects the complete table insertion.
    pub fn insert_table(
        &self,
        ctx: &EditCtx,
        mut at: Position,
        rows: u32,
        columns: u32,
    ) -> OpResult<TableReceipt> {
        if rows == 0 || columns == 0 {
            return Err(invalid("table dimensions must be positive"));
        }
        self.refuse_content_write(&at.story)?;
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let revision_id = ctx.is_suggesting().then(|| self.next_id(&txn));
        let story = story_ref(&txn, &at.story)?;
        check_position(&story, &txn, at.index)?;
        at.index = crate::ops::code_point_range(&story, &txn, at.index, at.index).0;
        let split_para_id = if paragraph_content_before(&story, &txn, at.index) {
            let split = self.split_paragraph_in_transaction(
                ctx,
                &mut txn,
                at.clone(),
                None,
                revision_id.clone(),
            )?;
            at.index += 1;
            Some(split.into_new_id())
        } else {
            None
        };

        let mut ordinal = 0u32;
        let mut offset = 0u32;
        for diff in story.diff(&txn, YChange::identity) {
            if offset >= at.index {
                break;
            }
            if let Out::YMap(map) = &diff.insert
                && map_string(map, &txn, KIND_KEY).as_deref() == Some("table")
            {
                ordinal += 1;
            }
            offset += out_len(&diff.insert);
        }
        let locator = TableLocator::new(at.story.clone(), ordinal);
        let mut used = story_ids(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let table_slot = fresh_table_slot(&used, &at.story, ordinal as usize);
        let base = format!("{}:t{table_slot}", at.story);
        let mut created_story_ids = Vec::with_capacity((rows * columns) as usize);
        let mut new_para_ids = Vec::with_capacity((rows * columns) as usize + 1);
        new_para_ids.extend(split_para_id);
        let revision = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let source = self.source_metadata();
        // A copy in a document without the style, or a peer without the file, has only the borders
        // of the cells. Row and column edits keep those in place, so a style that draws its edges
        // differently is not taken.
        let style = source.as_deref().and_then(|source| {
            let id = source.table_style_named("Table Grid")?;
            Some((source.uniform_table_edge(&id)?, id))
        });
        let (edge, style) = match style {
            Some((edge, id)) => (any_from_value(edge).map_err(invalid)?, Some(id)),
            None => (default_edge(), None),
        };
        let sides = ["top", "bottom", "left", "right"];
        let borders = to_any_map(sides.map(|side| (side.to_owned(), edge.clone())).into());
        let mut table_rows = Vec::with_capacity(rows as usize);
        for row in 0..rows as usize {
            let mut cells = Vec::with_capacity(columns as usize);
            for column in 0..columns as usize {
                let story_id = fresh_cell_story(&mut used, &base, row, column, self.client_id());
                let para_id = create_cell_story(self, &mut txn, &mut ids, &story_id)?;
                let tc_pr = HashMap::from([
                    ("rowspan".to_owned(), Any::Number(1.0)),
                    ("colspan".to_owned(), Any::Number(1.0)),
                    ("borders".to_owned(), borders.clone()),
                ]);
                cells.push(CellData {
                    tc_pr,
                    story: story_id.clone(),
                });
                created_story_ids.push(story_id);
                new_para_ids.push(para_id);
            }
            let mut tr_pr = HashMap::new();
            if let Some(revision) = revision.as_ref() {
                tr_pr.insert(TR_INS.to_owned(), revision.clone());
            }
            table_rows.push(RowData { tr_pr, cells });
        }
        let width = (9360.0 / columns as f64).floor().max(1.0);
        let mut tbl_pr = HashMap::from([
            ("width".to_owned(), Any::Number(9360.0)),
            ("widthType".to_owned(), Any::from("dxa")),
        ]);
        if let Some(style) = style {
            tbl_pr.insert("styleId".to_owned(), Any::from(style));
        }
        let data = TableData {
            tbl_pr,
            grid: vec![Any::Number(width); columns as usize],
            rows: table_rows,
        };
        let ends = SuggestionEnds::at(&story, &txn, at.index, None);
        let table = story.insert_embed_with_attributes(
            &mut txn,
            at.index,
            MapPrelim::default(),
            insertion_attrs(None, None),
        );
        ends.write(&mut txn, &story, at.index + 1);
        table.insert(&mut txn, KIND_KEY, "table");
        write_table(&mut txn, &table, &data);
        let mut receipt = receipt(
            locator,
            Some(&data),
            created_story_ids,
            Vec::new(),
            new_para_ids,
        )?;
        receipt.revision_ids = revision_id.into_iter().collect();
        Ok(receipt)
    }

    pub fn validate_table_fragment(fragment: &Value) -> OpResult<()> {
        let mut remaining = MAX_FRAGMENT_CELLS;
        validate_fragment_table(fragment, 1, &mut remaining)?;
        Ok(())
    }

    /// Inserts a clipboard table fragment at a story position, creating one
    /// story per cell with the fragment's content. Mirrors [`EditingDoc::insert_table`].
    pub fn insert_table_fragment(
        &self,
        ctx: &EditCtx,
        mut at: Position,
        fragment: &Value,
    ) -> OpResult<TableFragmentReceipt> {
        let mut remaining = MAX_FRAGMENT_CELLS;
        let (valid, columns) = validate_fragment_table(fragment, 1, &mut remaining)?;
        self.refuse_content_write(&at.story)?;
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let revision_id = ctx.is_suggesting().then(|| self.next_id(&txn));
        let story = story_ref(&txn, &at.story)?;
        check_position(&story, &txn, at.index)?;
        at.index = crate::ops::code_point_range(&story, &txn, at.index, at.index).0;
        let split_para_id = if paragraph_content_before(&story, &txn, at.index) {
            let split = self.split_paragraph_in_transaction(
                ctx,
                &mut txn,
                at.clone(),
                None,
                revision_id.clone(),
            )?;
            at.index += 1;
            Some(split.into_new_id())
        } else {
            None
        };
        let mut ordinal = 0u32;
        let mut offset = 0u32;
        for diff in story.diff(&txn, YChange::identity) {
            if offset >= at.index {
                break;
            }
            if let Out::YMap(map) = &diff.insert
                && map_string(map, &txn, KIND_KEY).as_deref() == Some("table")
            {
                ordinal += 1;
            }
            offset += out_len(&diff.insert);
        }
        let locator = TableLocator::new(at.story.clone(), ordinal);
        let mut used = story_ids(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let slot = fresh_table_slot(&used, &at.story, ordinal as usize);
        let revision = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let mut build = FragmentBuild::default();
        build.new_para_ids.extend(split_para_id);
        let data = self.insert_fragment_table_data(
            &mut txn,
            &mut ids,
            &mut used,
            &story,
            &at.story,
            at.index,
            slot,
            &valid,
            revision.as_ref(),
            insertion_attrs(None, None),
            &mut build,
        )?;
        let after = caret_after_insert(&story, &txn, &at.story, at.index)?;
        debug_assert_eq!(data.rows.len() as u32, valid.rows.len() as u32);
        Ok(TableFragmentReceipt {
            table: locator,
            rows: data.rows.len() as u32,
            columns: columns as u32,
            created_story_ids: build.created_story_ids,
            deleted_story_ids: Vec::new(),
            changed_story_ids: vec![at.story.clone()],
            new_para_ids: build.new_para_ids,
            deleted_table: false,
            revision_ids: revision_id.into_iter().collect(),
            after,
        })
    }

    /// Builds one validated table's rows, creating each cell story with the
    /// fragment's content, then inserts the table embed. Nested tables
    /// recurse under their cell story.
    #[allow(clippy::too_many_arguments)]
    fn insert_fragment_table_data(
        &self,
        txn: &mut TransactionMut<'_>,
        ids: &mut IdAllocator,
        used: &mut HashSet<String>,
        parent: &TextRef,
        parent_story_id: &str,
        index: u32,
        slot: usize,
        valid: &FragmentTable,
        revision: Option<&Any>,
        embed_attrs: Attrs,
        build: &mut FragmentBuild,
    ) -> OpResult<TableData> {
        let base = format!("{parent_story_id}:t{slot}");
        let mut table_rows = Vec::with_capacity(valid.rows.len());
        for (row_index, row) in valid.rows.iter().enumerate() {
            let mut cells = Vec::with_capacity(row.cells.len());
            for (cell_index, cell) in row.cells.iter().enumerate() {
                let story_id =
                    fresh_cell_story(used, &base, row_index, cell_index, self.client_id());
                let stories = txn
                    .get_map(STORIES)
                    .expect("stories root is declared by EditingDoc::new");
                if stories.contains_key(txn, &story_id) {
                    return Err(OpError::StoryExists(story_id));
                }
                let cell_story = crate::insert_story(txn, &stories, story_id.as_str());
                build.created_story_ids.push(story_id.clone());
                self.write_fragment_content(
                    txn,
                    ids,
                    used,
                    &cell_story,
                    &story_id,
                    &cell.content,
                    revision,
                    build,
                )?;
                let rowspan = any_usize(cell.tc_pr.get("rowspan"), 1, "rowspan")?;
                let colspan = any_usize(cell.tc_pr.get("colspan"), 1, "colspan")?;
                let mut data = CellData {
                    tc_pr: build.properties(self, txn, &cell.tc_pr),
                    story: story_id,
                };
                // The source that a copied cell names may be a cell of another document.
                if data.tc_pr.contains_key("_sourceCellStory")
                    && data.tc_pr.get("noWrap") == Some(&Any::Bool(false))
                {
                    data.tc_pr.remove("noWrap");
                }
                set_spans(&mut data, rowspan, colspan);
                if let Some(shading) = cell.shading.as_ref() {
                    data.tc_pr.insert(
                        "backgroundColor".to_owned(),
                        Any::from(shading.trim_start_matches('#')),
                    );
                }
                cells.push(data);
            }
            let mut tr_pr = fresh_row_properties(row.tr_pr.clone());
            tr_pr.remove(TR_INS);
            tr_pr.remove(TR_DEL);
            let mut tr_pr = build.properties(self, txn, &tr_pr);
            if let Some(stamp) = revision {
                tr_pr.insert(TR_INS.to_owned(), stamp.clone());
            }
            table_rows.push(RowData { tr_pr, cells });
        }
        let mut tbl_pr = build.properties(self, txn, &valid.tbl_pr);
        if tbl_pr.is_empty() {
            tbl_pr.insert("width".to_owned(), Any::Number(9360.0));
            tbl_pr.insert("widthType".to_owned(), Any::from("dxa"));
        }
        let mut data = TableData {
            tbl_pr,
            grid: valid.grid.clone(),
            rows: table_rows,
        };
        let (_, columns) = anchors(&data)?;
        ensure_grid(&mut data, columns);
        let ends = SuggestionEnds::at(parent, txn, index, embed_attrs.get(INS));
        let table =
            parent.insert_embed_with_attributes(txn, index, MapPrelim::default(), embed_attrs);
        ends.write(txn, parent, index + 1);
        table.insert(txn, KIND_KEY, "table");
        write_table(txn, &table, &data);
        Ok(data)
    }

    /// Writes validated cell content into a fresh cell story. Every pilcrow
    /// is minted a fresh paragraph id; nested tables recurse.
    #[allow(clippy::too_many_arguments)]
    fn write_fragment_content(
        &self,
        txn: &mut TransactionMut<'_>,
        ids: &mut IdAllocator,
        used: &mut HashSet<String>,
        story: &TextRef,
        story_id: &str,
        content: &[FragmentSegment],
        revision: Option<&Any>,
        build: &mut FragmentBuild,
    ) -> OpResult<()> {
        let mut at = 0u32;
        let mut nested = 0usize;
        for segment in content {
            let attrs = match segment {
                FragmentSegment::Text(part) => &part.attrs,
                FragmentSegment::TabBreak(part) => &part.attrs,
                FragmentSegment::Pilcrow(part) => &part.attrs,
                FragmentSegment::Table(part) => &part.attrs,
            };
            let attrs = build.attrs(self, txn, attrs);
            match segment {
                FragmentSegment::Text(part) => {
                    story.insert_with_attributes(txn, at, part.text.as_str(), attrs);
                    at += part.text.encode_utf16().count() as u32;
                }
                FragmentSegment::TabBreak(part) => {
                    let map =
                        story.insert_embed_with_attributes(txn, at, MapPrelim::default(), attrs);
                    map.insert(txn, KIND_KEY, part.kind);
                    for (key, value) in &part.payload {
                        let value = build.value(self, txn, key, value);
                        map.insert(txn, key.clone(), value);
                    }
                    at += 1;
                }
                FragmentSegment::Pilcrow(part) => {
                    let key = ids.session_key(self, txn);
                    let map =
                        story.insert_embed_with_attributes(txn, at, MapPrelim::default(), attrs);
                    map.insert(txn, KIND_KEY, PILCROW_KIND);
                    map.insert(txn, PARA_ID, key.as_str());
                    for (prop_key, prop_value) in &part.props {
                        let value = build.value(self, txn, prop_key, prop_value);
                        map.insert(txn, prop_key.clone(), value);
                    }
                    ids.bind(txn, &map, &key, ParagraphIdOrigin::Authored);
                    build.new_para_ids.push(key);
                    at += 1;
                }
                FragmentSegment::Table(part) => {
                    let slot = fresh_table_slot(used, story_id, nested);
                    nested += 1;
                    let mut embed_attrs = insertion_attrs(None, None);
                    embed_attrs.extend(attrs);
                    self.insert_fragment_table_data(
                        txn,
                        ids,
                        used,
                        story,
                        story_id,
                        at,
                        slot,
                        &part.table,
                        revision,
                        embed_attrs,
                        build,
                    )?;
                    at += 1;
                }
            }
        }
        Ok(())
    }

    /// Inserts a row above (`after = false`) or below (`after = true`) the
    /// cell's covering row. Spans crossing the insertion boundary grow by one.
    pub fn insert_row(&self, ctx: &EditCtx, at: &CellLoc, after: bool) -> OpResult<TableReceipt> {
        let locator = at.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let revision_id = ctx.is_suggesting().then(|| self.next_id(&txn));
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_payload(crate::unavailable_tables::raw_table_payload(&table, &txn))?;
        let (mut cell_anchors, columns) = anchors(&data)?;
        let original_anchors = cell_anchors.clone();
        let target = covering(&cell_anchors, at.row as usize, at.column as usize)
            .ok_or_else(|| invalid("insert-row target is outside the table"))?;
        let boundary = if after {
            target.row + target.rowspan
        } else {
            target.row
        };
        let skips = |row: usize| -> OpResult<[usize; 2]> {
            let row = &data.rows[row];
            Ok([
                omitted_columns(row, "gridBefore")?,
                omitted_columns(row, "gridAfter")?,
            ])
        };
        let mut template_row = target.row.min(data.rows.len() - 1);
        if after && skips(template_row)? != [0, 0] {
            template_row = boundary - 1;
        }
        let [skip_before, skip_after] = skips(template_row)?;
        let mut tr_pr = data.rows[template_row].tr_pr.clone();
        formatting::apply_template_format(&table, &txn, template_row, &mut tr_pr);
        let mut tr_pr = fresh_row_properties(tr_pr);
        tr_pr.remove(TR_INS);
        tr_pr.remove(TR_DEL);
        if let Some(revision_id) = revision_id.as_ref() {
            tr_pr.insert(
                TR_INS.to_owned(),
                revision_value(revision_id, &ctx.revision_author()),
            );
        }
        let used = story_ids(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let base = table_base(&locator);
        let row_slot = fresh_row_slot(&used, &base, data.rows.len(), columns);
        let mut used = used;
        let mut created = Vec::new();
        let mut new_para_ids = Vec::new();
        let mut inserted_anchors = Vec::new();

        for anchor in &mut cell_anchors {
            if anchor.row < boundary && boundary < anchor.row + anchor.rowspan {
                anchor.rowspan += 1;
            } else if anchor.row >= boundary {
                anchor.row += 1;
            }
        }

        for column in skip_before..columns - skip_after {
            let covered_by_crossing_span = cell_anchors.iter().any(|anchor| {
                anchor.row < boundary
                    && boundary < anchor.row + anchor.rowspan
                    && anchor.column <= column
                    && column < anchor.column + anchor.colspan
            });
            if covered_by_crossing_span {
                continue;
            }
            let template = covering(&original_anchors, template_row, column)
                .map(|anchor| anchor.cell.clone())
                .unwrap_or(CellData {
                    tc_pr: HashMap::new(),
                    story: String::new(),
                });
            let story_id = fresh_cell_story(&mut used, &base, row_slot, column, self.client_id());
            let source = template.story.clone();
            let mut cell = added_cell(template);
            formatting::note_copied(&table, &txn, &source, &mut cell);
            cell.story = story_id.clone();
            inserted_anchors.push(CellAnchor {
                row: boundary,
                column,
                rowspan: 1,
                colspan: 1,
                cell_index: 0,
                cell,
            });
            created.push(story_id);
        }

        data.rows.insert(
            boundary,
            RowData {
                tr_pr,
                cells: Vec::new(),
            },
        );
        cell_anchors.extend(inserted_anchors);
        data.rows = reconstruct_rows(data.rows, cell_anchors)?;
        let previous_grid = data.grid.clone();
        ensure_grid(&mut data, columns);
        anchors(&data)?;
        for story_id in &created {
            new_para_ids.push(create_cell_story(self, &mut txn, &mut ids, story_id)?);
        }
        if data.grid != previous_grid {
            table.insert(&mut txn, "grid", to_any_array(data.grid.clone()));
        }
        table.insert(&mut txn, "rows", to_any_array(row_values(&data.rows)));
        let mut receipt = receipt(locator, Some(&data), created, Vec::new(), new_para_ids)?;
        receipt.revision_ids = revision_id.into_iter().collect();
        Ok(receipt)
    }

    /// Inserts a column left (`after = false`) or right (`after = true`) of
    /// the target cell. A colspan crossing the boundary grows by one.
    pub fn insert_column(
        &self,
        ctx: &EditCtx,
        at: &CellLoc,
        after: bool,
    ) -> OpResult<TableReceipt> {
        let locator = at.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_payload(crate::unavailable_tables::raw_table_payload(&table, &txn))?;
        let (mut cell_anchors, columns) = anchors(&data)?;
        let original_anchors = cell_anchors.clone();
        let target = covering(&cell_anchors, at.row as usize, at.column as usize)
            .ok_or_else(|| invalid("insert-column target is outside the table"))?;
        let boundary = if after {
            target.column + target.colspan
        } else {
            target.column
        };
        let used = story_ids(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let base = table_base(&locator);
        let column_slot = fresh_column_slot(&used, &base, data.rows.len(), columns);
        let mut used = used;
        let mut created = Vec::new();
        let mut new_para_ids = Vec::new();

        let ratio = width_over_grid(&data, columns);
        let grid = stated_grid(&data, columns).filter(|_| ratio.is_some());
        for anchor in &mut cell_anchors {
            if anchor.column < boundary && boundary < anchor.column + anchor.colspan {
                if let Some(grid) = &grid {
                    let covered = &grid[anchor.column..anchor.column + anchor.colspan];
                    let width = covered.iter().sum();
                    follow_columns(&mut anchor.cell, width, width + grid[boundary - 1]);
                }
                anchor.colspan += 1;
            } else if anchor.column >= boundary {
                anchor.column += 1;
            }
        }

        let mut inserted = Vec::new();
        for row in 0..data.rows.len() {
            let covered_by_crossing_span = cell_anchors.iter().any(|anchor| {
                anchor.column < boundary
                    && boundary < anchor.column + anchor.colspan
                    && anchor.row <= row
                    && row < anchor.row + anchor.rowspan
            });
            if covered_by_crossing_span {
                continue;
            }
            let template_column = if boundary == 0 {
                0
            } else {
                (boundary - 1).min(columns - 1)
            };
            let template = covering(&original_anchors, row, template_column)
                .map(|anchor| anchor.cell.clone())
                .unwrap_or(CellData {
                    tc_pr: HashMap::new(),
                    story: String::new(),
                });
            let story_id = fresh_cell_story(&mut used, &base, row, column_slot, self.client_id());
            let source = template.story.clone();
            let mut cell = added_cell(template);
            formatting::note_copied(&table, &txn, &source, &mut cell);
            cell.story = story_id.clone();
            inserted.push(CellAnchor {
                row,
                column: boundary,
                rowspan: 1,
                colspan: 1,
                cell_index: 0,
                cell,
            });
            created.push(story_id);
        }
        cell_anchors.extend(inserted);
        data.rows = reconstruct_rows(data.rows, cell_anchors)?;
        ensure_grid(&mut data, columns);
        let inserted_width = if boundary > 0 {
            data.grid[boundary - 1].clone()
        } else {
            data.grid[0].clone()
        };
        data.grid.insert(boundary, inserted_width);
        let previous_width = data.tbl_pr.get("width").cloned();
        follow_grid(&mut data, ratio);
        anchors(&data)?;
        for story_id in &created {
            new_para_ids.push(create_cell_story(self, &mut txn, &mut ids, story_id)?);
        }
        if data.tbl_pr.get("width") != previous_width.as_ref() {
            table.insert(&mut txn, "tblPr", to_any_map(data.tbl_pr.clone()));
        }
        table.insert(&mut txn, "grid", to_any_array(data.grid.clone()));
        table.insert(&mut txn, "rows", to_any_array(row_values(&data.rows)));
        receipt(locator, Some(&data), created, Vec::new(), new_para_ids)
    }

    /// Marks `rows` deleted under one revision, leaving their content in place. Without rows
    /// nothing changes and the receipt names no revision.
    fn suggest_row_deletion(
        &self,
        ctx: &EditCtx,
        txn: &mut TransactionMut<'_>,
        locator: TableLocator,
        table: &MapRef,
        mut data: TableData,
        rows: Vec<usize>,
    ) -> OpResult<TableReceipt> {
        if rows.is_empty() {
            let mut unchanged = receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())?;
            unchanged.changed_story_ids.clear();
            return Ok(unchanged);
        }
        let revision_id = self.next_id(txn);
        let revision = revision_value(&revision_id, &ctx.revision_author());
        for row in rows {
            data.rows[row]
                .tr_pr
                .insert(TR_DEL.to_owned(), revision.clone());
        }
        write_table(txn, table, &data);
        let mut receipt = receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())?;
        receipt.revision_ids.push(revision_id);
        Ok(receipt)
    }

    /// Deletes every row touched by `range`. Cells crossing the deletion band
    /// shrink; a cell anchored in a deleted row but extending below it moves to
    /// the first surviving row. Deleting every row removes the whole table.
    /// While suggesting, a row that is already marked as deleted keeps its mark.
    pub fn delete_row(&self, ctx: &EditCtx, range: &TableRange) -> OpResult<TableReceipt> {
        let locator = range.anchor.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (parent_story, table, table_story_index) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let rect = checked_rect(&data, range)?;
        let rows = if ctx.is_suggesting() {
            rows_without_deletion(&data, rect.top..rect.bottom)
        } else {
            (rect.top..rect.bottom).collect()
        };
        refuse_undeletable_cells(&txn, &anchors(&data)?.0, |anchor| {
            rows.binary_search(&anchor.row).is_ok() && anchor.row + anchor.rowspan <= rect.bottom
        })?;
        if ctx.is_suggesting() {
            return self.suggest_row_deletion(ctx, &mut txn, locator, &table, data, rows);
        }
        if rect.top == 0 && rect.bottom == data.rows.len() {
            return delete_table_in_txn(
                &mut txn,
                &locator,
                &parent_story,
                table_story_index,
                &data,
            );
        }
        let removed_rows = rect.bottom - rect.top;
        let (cell_anchors, _) = anchors(&data)?;
        let mut kept = Vec::new();
        let mut deleted = Vec::new();
        for mut anchor in cell_anchors {
            let start = anchor.row;
            let end = anchor.row + anchor.rowspan;
            let overlap = end.min(rect.bottom).saturating_sub(start.max(rect.top));
            if overlap == 0 {
                if anchor.row >= rect.bottom {
                    anchor.row -= removed_rows;
                }
                kept.push(anchor);
            } else if overlap == anchor.rowspan {
                remove_story_tree(&mut txn, &anchor.cell.story, &mut deleted);
            } else {
                anchor.rowspan -= overlap;
                if start >= rect.top {
                    anchor.row = rect.top;
                }
                kept.push(anchor);
            }
        }
        data.rows.drain(rect.top..rect.bottom);
        data.rows = reconstruct_rows(data.rows, kept)?;
        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), Vec::new(), deleted, Vec::new())
    }

    /// Deletes every grid column touched by `range`. Colspans crossing the
    /// deletion band shrink. Deleting all columns removes the whole table.
    /// Refused while suggesting, as no mark could bring the removed cells back.
    pub fn delete_column(&self, ctx: &EditCtx, range: &TableRange) -> OpResult<TableReceipt> {
        if ctx.is_suggesting() {
            return Err(invalid("a column deletion cannot be suggested"));
        }
        let locator = range.anchor.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (parent_story, table, table_story_index) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let rect = checked_rect(&data, range)?;
        let (cell_anchors, columns) = anchors(&data)?;
        refuse_undeletable_cells(&txn, &cell_anchors, |anchor| {
            anchor.column >= rect.left && anchor.column + anchor.colspan <= rect.right
        })?;
        if rect.left == 0 && rect.right == columns {
            return delete_table_in_txn(
                &mut txn,
                &locator,
                &parent_story,
                table_story_index,
                &data,
            );
        }
        let removed_columns = rect.right - rect.left;
        let ends = row_cell_ends(data.rows.len(), &cell_anchors);
        let ratio = width_over_grid(&data, columns);
        let grid = stated_grid(&data, columns).filter(|_| ratio.is_some());
        let mut kept = Vec::new();
        let mut deleted = Vec::new();
        for mut anchor in cell_anchors {
            let start = anchor.column;
            let end = anchor.column + anchor.colspan;
            let overlap = end.min(rect.right).saturating_sub(start.max(rect.left));
            if overlap == 0 {
                if anchor.column >= rect.right {
                    anchor.column -= removed_columns;
                }
                kept.push(anchor);
            } else if overlap == anchor.colspan {
                remove_story_tree(&mut txn, &anchor.cell.story, &mut deleted);
            } else {
                if let Some(grid) = &grid {
                    let width = grid[start..end].iter().sum::<f64>();
                    let left = start.max(rect.left);
                    let removed = grid[left..left + overlap].iter().sum::<f64>();
                    follow_columns(&mut anchor.cell, width, width - removed);
                }
                anchor.colspan -= overlap;
                if start >= rect.left {
                    anchor.column = rect.left;
                }
                kept.push(anchor);
            }
        }
        let remaining = row_cell_ends(data.rows.len(), &kept);
        data.rows = reconstruct_rows(data.rows, kept)?;
        ensure_grid(&mut data, columns);
        data.grid.drain(rect.left..rect.right);
        follow_grid(&mut data, ratio);
        for (i, end) in ends.into_iter().enumerate().rev() {
            let row = &mut data.rows[i];
            let skips = omitted_columns(row, "gridBefore")? + omitted_columns(row, "gridAfter")?;
            if skips > 0 && end > 0 && remaining[i] == 0 {
                data.rows.remove(i);
            } else {
                resize_omissions(row, end, rect.left..rect.right, 0, &data.grid)?;
            }
        }
        if data.rows.is_empty() {
            parent_story.remove_range(&mut txn, table_story_index, 1);
            return receipt(locator, None, Vec::new(), deleted, Vec::new());
        }
        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), Vec::new(), deleted, Vec::new())
    }

    /// Removes the structural embed and every cell story reachable beneath it.
    /// While suggesting, every row is marked deleted instead, as Word does, except
    /// rows with a pending deletion, which keep it as a change of its own; a table
    /// without readable rows cannot carry the marks and is refused.
    pub fn delete_table(&self, ctx: &EditCtx, locator: &TableLocator) -> OpResult<TableReceipt> {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (parent_story, table, table_story_index) = table_at(&txn, locator)?;
        let data = match read_table(&table, &txn) {
            Err(OpError::TableUnavailable) if !ctx.is_suggesting() => {
                parent_story.remove_range(&mut txn, table_story_index, 1);
                return receipt(locator.clone(), None, Vec::new(), Vec::new(), Vec::new());
            }
            read => read?,
        };
        self.refuse_locked(&txn, &locator.story)?;
        if ctx.is_suggesting() {
            let rows = rows_without_deletion(&data, 0..data.rows.len());
            refuse_undeletable_cells(&txn, &anchors(&data)?.0, |anchor| {
                rows.binary_search(&anchor.row).is_ok()
            })?;
            return self.suggest_row_deletion(ctx, &mut txn, locator.clone(), &table, data, rows);
        }
        if crate::policy::undeletable(&txn, &table) {
            return Err(OpError::LockedSdt);
        }
        delete_table_in_txn(&mut txn, locator, &parent_story, table_story_index, &data)
    }

    /// Merges a rectangular range into its top-left cell. Source cell stories
    /// are appended (paragraph-for-paragraph, preserving attrs and embeds) to
    /// the survivor before being marked removed.
    pub fn merge_cells(&self, ctx: &EditCtx, range: &TableRange) -> OpResult<TableReceipt> {
        let locator = range.anchor.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let rect = checked_rect(&data, range)?;
        let (cell_anchors, _) = anchors(&data)?;
        let mut selected: Vec<CellAnchor> = cell_anchors
            .iter()
            .filter(|anchor| {
                anchor.row >= rect.top
                    && anchor.row + anchor.rowspan <= rect.bottom
                    && anchor.column >= rect.left
                    && anchor.column + anchor.colspan <= rect.right
            })
            .cloned()
            .collect();
        selected.sort_by_key(|anchor| (anchor.row, anchor.column));
        if selected.len() < 2 {
            return Err(invalid("merge requires at least two cells"));
        }
        let target = selected
            .first()
            .cloned()
            .ok_or_else(|| invalid("merge range contains no cells"))?;
        if target.row != rect.top || target.column != rect.left {
            return Err(invalid("merge range does not have a top-left anchor cell"));
        }
        for row in rect.top..rect.bottom {
            for column in rect.left..rect.right {
                if covering(&cell_anchors, row, column).is_none() {
                    return Err(invalid("merge range contains an unoccupied grid slot"));
                }
            }
        }
        let destination = story_ref(&txn, &target.cell.story).map_err(OpError::from)?;
        let mut deleted = Vec::new();
        let source_ids: HashSet<String> = selected
            .iter()
            .skip(1)
            .map(|anchor| anchor.cell.story.clone())
            .collect();
        let anchored = anchored_stories(&txn);
        let mut blank = HashMap::new();
        for id in selected.iter().map(|anchor| &anchor.cell.story) {
            let story = story_ref(&txn, id).map_err(OpError::from)?;
            if !anchored.contains(id)
                && let Some(paragraph) = blank_cell_paragraph(&story, &txn)
            {
                blank.insert(id.clone(), paragraph);
            }
        }
        if !blank.is_empty()
            && let Some(source) = self.source_index()
        {
            source.retain_modelled(&mut blank);
        }
        let blank_target = blank.contains_key(&target.cell.story);
        let mut sources = Vec::new();
        let mut offsets = HashMap::new();
        let mut offset = if blank_target {
            0
        } else {
            destination.len(&txn)
        };
        for source in selected.iter().skip(1) {
            let source_story = story_ref(&txn, &source.cell.story).map_err(OpError::from)?;
            if blank.contains_key(&source.cell.story) {
                continue;
            }
            sources.push(snapshot_story(&source_story, &txn)?);
            offsets.insert(source.cell.story.clone(), offset);
            offset = offset
                .checked_add(source_story.len(&txn))
                .ok_or_else(|| invalid("merged story exceeds the length limit"))?;
        }
        let comments = merged_comments(&txn, &offsets)?;
        if blank_target && !sources.is_empty() {
            destination.remove_range(&mut txn, 0, 1);
        }
        for chunks in sources {
            append_story(&mut txn, &destination, &chunks);
        }
        move_merged_comments(&mut txn, &destination, &target.cell.story, comments);
        for source in selected.iter().skip(1) {
            remove_story_exact(&mut txn, &source.cell.story, &mut deleted);
        }
        let mut kept: Vec<CellAnchor> = cell_anchors
            .into_iter()
            .filter(|anchor| !source_ids.contains(&anchor.cell.story))
            .collect();
        let survivor = kept
            .iter_mut()
            .find(|anchor| anchor.cell.story == target.cell.story)
            .ok_or_else(|| invalid("merge survivor disappeared"))?;
        survivor.row = rect.top;
        survivor.column = rect.left;
        survivor.rowspan = rect.bottom - rect.top;
        survivor.colspan = rect.right - rect.left;
        let top_row = selected.iter().filter(|anchor| anchor.row == rect.top);
        let widths = top_row.map(|anchor| written_width(&anchor.cell));
        if let Some(width) = widths.sum::<Option<f64>>() {
            let tc_pr = &mut survivor.cell.tc_pr;
            tc_pr.insert("width".to_owned(), Any::Number(width));
        }
        data.rows = reconstruct_rows(data.rows, kept)?;
        write_table(&mut txn, &table, &data);
        let mut receipt = receipt(locator, Some(&data), Vec::new(), deleted, Vec::new())?;
        receipt.changed_story_ids.push(target.cell.story);
        Ok(receipt)
    }

    /// Splits the merged cell covering `at` back into one cell per grid slot.
    /// The original story remains in the top-left slot; all other slots get a
    /// fresh one-paragraph cell story.
    pub fn split_cell(&self, ctx: &EditCtx, at: &CellLoc) -> OpResult<TableReceipt> {
        self.split_cell_grid(ctx, at, None, None)
    }

    /// Splits the cell covering `at` into the requested rectangular grid.
    /// Omitting the dimensions preserves `split_cell`'s unmerge behavior.
    pub fn split_cell_grid(
        &self,
        ctx: &EditCtx,
        at: &CellLoc,
        rows: Option<u32>,
        columns: Option<u32>,
    ) -> OpResult<TableReceipt> {
        let locator = at.table();
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let (cell_anchors, existing_columns) = anchors(&data)?;
        let target_index = cell_anchors
            .iter()
            .position(|anchor| {
                anchor.row <= at.row as usize
                    && (at.row as usize) < anchor.row + anchor.rowspan
                    && anchor.column <= at.column as usize
                    && (at.column as usize) < anchor.column + anchor.colspan
            })
            .ok_or_else(|| invalid("split target is outside the table"))?;
        let target = cell_anchors[target_index].clone();
        story_ref(&txn, &target.cell.story).map_err(OpError::from)?;
        let requested_rows = rows.map(|value| value as usize).unwrap_or(target.rowspan);
        let requested_columns = columns
            .map(|value| value as usize)
            .unwrap_or(target.colspan);
        if requested_rows < target.rowspan || requested_columns < target.colspan {
            return Err(invalid("split dimensions cannot shrink the covered grid"));
        }
        if requested_rows == 0 || requested_columns == 0 {
            return Err(invalid("split dimensions must be positive"));
        }
        if requested_rows == 1 && requested_columns == 1 {
            return Err(invalid("cell is not merged"));
        }

        let delta_rows = requested_rows - target.rowspan;
        let delta_columns = requested_columns - target.colspan;
        let target_row_end = target.row + target.rowspan;
        let target_column_end = target.column + target.colspan;
        let ends = row_cell_ends(data.rows.len(), &cell_anchors);
        let mut next_anchors =
            Vec::with_capacity(cell_anchors.len() - 1 + requested_rows * requested_columns);
        for (index, mut anchor) in cell_anchors.into_iter().enumerate() {
            if index == target_index {
                continue;
            }
            let row_end = anchor.row + anchor.rowspan;
            let column_end = anchor.column + anchor.colspan;
            let row_intersects = anchor.row < target_row_end && row_end > target.row;
            let column_intersects = anchor.column < target_column_end && column_end > target.column;
            if anchor.row >= target_row_end {
                anchor.row += delta_rows;
            }
            if anchor.column >= target_column_end {
                anchor.column += delta_columns;
            }
            if delta_rows > 0 && row_intersects && row_end >= target_row_end && !column_intersects {
                anchor.rowspan += delta_rows;
            }
            if delta_columns > 0
                && column_intersects
                && column_end >= target_column_end
                && !row_intersects
            {
                anchor.colspan += delta_columns;
            }
            next_anchors.push(anchor);
        }

        let base = table_base(&locator);
        let mut used = story_ids(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let mut created = Vec::new();
        let mut new_para_ids = Vec::new();
        for row in target.row..target.row + requested_rows {
            for column in target.column..target.column + requested_columns {
                if row == target.row && column == target.column {
                    let cell = reset_cell_spans(target.cell.clone());
                    next_anchors.push(CellAnchor {
                        row,
                        column,
                        rowspan: 1,
                        colspan: 1,
                        cell_index: 0,
                        cell,
                    });
                    continue;
                }
                let story_id = fresh_cell_story(&mut used, &base, row, column, self.client_id());
                let mut cell = added_cell(target.cell.clone());
                cell.story = story_id.clone();
                next_anchors.push(CellAnchor {
                    row,
                    column,
                    rowspan: 1,
                    colspan: 1,
                    cell_index: 0,
                    cell,
                });
                created.push(story_id);
            }
        }

        let original_rows = data.rows.clone();
        data.rows = (0..original_rows.len() + delta_rows)
            .map(|row| {
                let tr_pr = if row < target_row_end {
                    original_rows[row].tr_pr.clone()
                } else if row < target.row + requested_rows {
                    fresh_row_properties(original_rows[target_row_end - 1].tr_pr.clone())
                } else {
                    original_rows[row - delta_rows].tr_pr.clone()
                };
                RowData {
                    tr_pr,
                    cells: Vec::new(),
                }
            })
            .collect();

        ensure_grid(&mut data, existing_columns);
        // Keep as many existing borders as possible while allowing one twip per segment.
        if delta_columns > 0 {
            let last = target_column_end - 1;
            let mut first = last;
            let mut count = delta_columns + 1;
            let mut width = any_number(Some(&data.grid[last])).unwrap_or_default();
            while first > target.column && width.round() < count as f64 {
                first -= 1;
                count += 1;
                width += any_number(Some(&data.grid[first])).unwrap_or_default();
            }
            let width = width.round().max(count as f64);
            let segment = (width / count as f64).floor();
            let remainder = width - segment * count as f64;
            let replacement = (0..count).map(|index| {
                Any::Number(segment + if (index as f64) < remainder { 1.0 } else { 0.0 })
            });
            data.grid.splice(first..target_column_end, replacement);
            for (i, end) in ends.into_iter().enumerate() {
                let i = if i < target_row_end {
                    i
                } else {
                    i + delta_rows
                };
                let range = last..target_column_end;
                resize_omissions(&mut data.rows[i], end, range, delta_columns + 1, &data.grid)?;
            }
        }
        for anchor in &mut next_anchors {
            if requested_columns > 1
                && (target.row..target.row + requested_rows).contains(&anchor.row)
                && (target.column..target.column + requested_columns).contains(&anchor.column)
            {
                let split = target.column..target_column_end + delta_columns;
                share_written_width(anchor, &data.grid, split);
            }
        }
        data.rows = reconstruct_rows(data.rows, next_anchors)?;
        anchors(&data)?;
        for story_id in &created {
            new_para_ids.push(create_cell_story(self, &mut txn, &mut ids, story_id)?);
        }
        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), created, Vec::new(), new_para_ids)
    }

    /// Sets or clears `tcPr.backgroundColor` for every cell in `range`.
    pub fn set_cell_shading(
        &self,
        ctx: &EditCtx,
        range: &TableRange,
        color: Option<&str>,
    ) -> OpResult<TableReceipt> {
        let patch = HashMap::from([(
            "backgroundColor".to_owned(),
            color
                .map(|value| Any::from(value.trim_start_matches('#')))
                .unwrap_or(Any::Null),
        )]);
        self.set_cell_text_format(ctx, range, &patch)
    }

    /// Generic cell-format passthrough. Keys are merged into `tcPr`; a JSON
    /// `null` removes a key. A `margins` object merges its sides into the
    /// cell's own, and a `null` side removes that side. This covers vertical
    /// alignment, margins, text direction, no-wrap, and future
    /// independently-authored cell properties. A `noWrap` of `false` also
    /// turns off the one of the table style.
    pub fn set_cell_text_format(
        &self,
        ctx: &EditCtx,
        range: &TableRange,
        patch: &HashMap<String, Any>,
    ) -> OpResult<TableReceipt> {
        for reserved in ["rowspan", "colspan", "gridSpan", "vMerge"] {
            if patch.contains_key(reserved) {
                return Err(invalid(format!(
                    "{reserved} is managed by merge/split operations"
                )));
            }
        }
        let locator = range.anchor.table();
        let source = self.source_metadata();
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let selected = selected_anchors(&data, range)?;
        let no_wrap_off = patch.get("noWrap") == Some(&Any::Bool(false));
        let style = if no_wrap_off {
            style_turning_on(source.as_deref(), &data, "tcPr", "noWrap")
        } else {
            None
        };
        let margins: Vec<(&str, Option<Any>)> = match patch.get("margins") {
            Some(Any::Map(sides)) => sides
                .iter()
                .map(|(side, value)| {
                    let keep = !matches!(value, Any::Null | Any::Undefined);
                    (side.as_str(), keep.then(|| value.clone()))
                })
                .collect(),
            _ => Vec::new(),
        };
        let seeded_margins = !margins.is_empty() && seeds_table_margins(&data.rows);
        let mut changed = false;
        for anchor in selected {
            let inherited = style
                .as_ref()
                .is_some_and(|style| style_no_wrap(style, &anchor))
                && !source_turns_no_wrap_off(source.as_deref(), &anchor.cell);
            let cell = &mut data.rows[anchor.row].cells[anchor.cell_index];
            let before = cell.tc_pr.clone();
            if seeded_margins && follows_table_margins(cell, &data.tbl_pr) {
                cell.tc_pr.remove("margins");
            }
            for (key, value) in patch {
                if key == "noWrap" && no_wrap_off {
                    turn_off_no_wrap(&mut cell.tc_pr, inherited);
                } else if key == "noWrap" && matches!(value, Any::Null | Any::Undefined) {
                    clear_no_wrap(&mut cell.tc_pr);
                } else if key == "backgroundColor" && matches!(value, Any::Null | Any::Undefined) {
                    style::clear_fill(&mut cell.tc_pr, &data.tbl_pr);
                } else if matches!(value, Any::Null | Any::Undefined) {
                    cell.tc_pr.remove(key);
                } else if key == "margins" && matches!(value, Any::Map(_)) {
                    merge_cell_sides(
                        cell,
                        key,
                        margins.iter().map(|(side, value)| (*side, value)),
                    );
                } else {
                    cell.tc_pr.insert(key.clone(), value.clone());
                }
            }
            changed |= cell.tc_pr != before;
        }
        if changed {
            write_table(&mut txn, &table, &data);
        }
        receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())
    }

    /// Whether the table style keeps the text of a cell from wrapping. The cell's own setting
    /// comes first.
    pub fn style_no_wrap(&self, at: &CellLoc) -> OpResult<bool> {
        let source = self.source_metadata();
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, &at.table())?;
        // Read on every caret move, so a table whose style has no such part is not read whole.
        let style_id = match table.get(&txn, "tblPr") {
            Some(Out::Any(Any::Map(tbl_pr))) => match tbl_pr.get("styleId") {
                Some(Any::String(id)) => Some(id.to_string()),
                _ => None,
            },
            _ => None,
        };
        if !source.as_deref().is_some_and(|source| {
            source.table_style_turns_on(style_id.as_deref(), "tcPr", "noWrap")
        }) {
            return Ok(false);
        }
        let data = read_table(&table, &txn)?;
        let Some(style) = style_turning_on(source.as_deref(), &data, "tcPr", "noWrap") else {
            return Ok(false);
        };
        let (anchors, _) = anchors(&data)?;
        Ok(
            covering(&anchors, at.row as usize, at.column as usize).is_some_and(|anchor| {
                style_no_wrap(&style, anchor)
                    && !source_turns_no_wrap_off(source.as_deref(), &anchor.cell)
            }),
        )
    }

    /// Merges the supplied border sides into every selected cell's
    /// `tcPr.borders`. `insideH`/`insideV` resolve per cell to the physical
    /// edges interior to the selection, the same mapping seeding uses to push
    /// `tblBorders` down. `tl2br`/`tr2bl` are the diagonals of each selected
    /// cell. An omitted side is left untouched, `style: "none"` authors an
    /// explicit no-border, and JSON `null` drops the authored side.
    pub fn set_cell_borders(
        &self,
        ctx: &EditCtx,
        range: &TableRange,
        borders: &HashMap<String, Any>,
    ) -> OpResult<TableReceipt> {
        let locator = range.anchor.table();
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let rect = checked_rect(&data, range)?;
        let selected = selected_anchors(&data, range)?;
        let (all, _) = anchors(&data)?;
        // A new grid has a style but no look and no formatting from a file. Where it lacks a
        // side, the style's line shows only to peers with the styles, so a dropped side draws none.
        let dropped = (data.tbl_pr.contains_key("styleId")
            && !data.tbl_pr.contains_key("look")
            && !data.tbl_pr.contains_key("_originalFormatting"))
        .then(|| to_any_map(HashMap::from([("style".to_owned(), Any::from("none"))])));

        let resolved: Vec<(&CellAnchor, Vec<(&'static str, Option<Any>)>)> = selected
            .iter()
            .map(|anchor| {
                let edges = border_side_sources(
                    anchor.row == rect.top,
                    anchor.row + anchor.rowspan == rect.bottom,
                    anchor.column == rect.left,
                    anchor.column + anchor.colspan == rect.right,
                )
                .into_iter()
                .chain([("tl2br", "tl2br"), ("tr2bl", "tr2bl")])
                .filter_map(|(edge, source)| {
                    let value = borders.get(source)?;
                    Some(match value {
                        Any::Null | Any::Undefined => (edge, dropped.clone()),
                        _ => (edge, Some(authored_border(value))),
                    })
                })
                .collect();
                (anchor, edges)
            })
            .collect();

        let source = self.source_metadata();
        let bidi = matches!(data.tbl_pr.get("bidi"), Some(Any::Bool(true)));
        let mut write = |cell: &CellAnchor, edge: &'static str, value: &Option<Any>| {
            let source = source.as_ref().filter(|_| edge == "bottom");
            let opened = source.and_then(|source| source.opened_merge_bottom(&cell.cell.story));
            let written = opened.map(|opened| Some(written_bottom(value.as_ref(), &opened)));
            merge_cell_borders(
                &mut data.rows[cell.row].cells[cell.cell_index],
                std::iter::once((edge, written.as_ref().unwrap_or(value))),
                bidi,
            );
        };
        for (anchor, edges) in &resolved {
            for (edge, value) in edges {
                write(anchor, edge, value);
            }
        }

        // Keep shared edges symmetric. A resolved edge is mirrored onto the
        // facing edge of every cell across it, including cells just outside
        // the selection.
        for (anchor, edges) in &resolved {
            for (edge, value) in edges {
                let (facing, slots): (&'static str, Vec<(usize, usize)>) = match *edge {
                    "top" if anchor.row > 0 => (
                        "bottom",
                        (anchor.column..anchor.column + anchor.colspan)
                            .map(|column| (anchor.row - 1, column))
                            .collect(),
                    ),
                    "bottom" => (
                        "top",
                        (anchor.column..anchor.column + anchor.colspan)
                            .map(|column| (anchor.row + anchor.rowspan, column))
                            .collect(),
                    ),
                    "left" if anchor.column > 0 => (
                        "right",
                        (anchor.row..anchor.row + anchor.rowspan)
                            .map(|row| (row, anchor.column - 1))
                            .collect(),
                    ),
                    "right" => (
                        "left",
                        (anchor.row..anchor.row + anchor.rowspan)
                            .map(|row| (row, anchor.column + anchor.colspan))
                            .collect(),
                    ),
                    _ => continue,
                };
                let mut neighbors = HashSet::new();
                for (row, column) in slots {
                    let Some(neighbor) = covering(&all, row, column) else {
                        continue;
                    };
                    if !neighbors.insert(neighbor.cell.story.clone()) {
                        continue;
                    }
                    write(neighbor, facing, value);
                }
            }
        }

        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())
    }

    /// Sets one authored grid-column width in twips and refreshes each cell's
    /// dxa width from the sum of the grid columns it spans.
    pub fn set_column_width(
        &self,
        ctx: &EditCtx,
        at: &CellLoc,
        width_twips: f64,
    ) -> OpResult<TableReceipt> {
        if !width_twips.is_finite() || width_twips <= 0.0 {
            return Err(OpError::InvalidFormatValue(
                "column width must be a positive finite twip value".to_owned(),
            ));
        }
        let locator = at.table();
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let (cell_anchors, columns) = anchors(&data)?;
        let column = at.column as usize;
        if column >= columns {
            return Err(invalid(format!("column {column} is outside the table")));
        }
        let before = data.grid.clone();
        ensure_grid(&mut data, columns);
        data.grid[column] = Any::Number(width_twips);
        refresh_cell_widths(&mut data, &before, cell_anchors)?;
        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())
    }

    /// Sets the widths in twips of the first grid columns as [`Self::set_column_width`] sets one,
    /// and writes the table once. Changes nothing when it already has them.
    pub fn set_column_widths(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        widths_twips: &[f64],
    ) -> OpResult<TableReceipt> {
        if widths_twips.is_empty()
            || !widths_twips
                .iter()
                .all(|width| width.is_finite() && *width > 0.0)
        {
            return Err(OpError::InvalidFormatValue(
                "column width must be a positive finite twip value".to_owned(),
            ));
        }
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let (cell_anchors, columns) = anchors(&data)?;
        if widths_twips.len() > columns {
            return Err(invalid(format!(
                "{} widths do not fit {columns} columns",
                widths_twips.len()
            )));
        }
        let before = (data.grid.clone(), data.rows.clone());
        complete_grid(&mut data, columns);
        for (column, width) in data.grid.iter_mut().zip(widths_twips) {
            *column = Any::Number(*width);
        }
        refresh_cell_widths(&mut data, &before.0, cell_anchors)?;
        if (&data.grid, &data.rows) != (&before.0, &before.1) {
            write_table(&mut txn, &table, &data);
        }
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    /// Sets one row's height in twips and its `w:hRule`, `atLeast` or `exact`.
    pub fn set_row_height(
        &self,
        ctx: &EditCtx,
        at: &CellLoc,
        height_twips: f64,
        rule: &str,
    ) -> OpResult<TableReceipt> {
        if !height_twips.is_finite() || height_twips <= 0.0 {
            return Err(OpError::InvalidFormatValue(
                "row height must be a positive finite twip value".to_owned(),
            ));
        }
        if !["atLeast", "exact"].contains(&rule) {
            return Err(OpError::InvalidFormatValue(format!(
                "invalid row height rule {rule}"
            )));
        }
        let locator = at.table();
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, &locator)?;
        let mut data = read_table(&table, &txn)?;
        let row = data
            .rows
            .get_mut(at.row as usize)
            .ok_or_else(|| invalid(format!("row {} is outside the table", at.row)))?;
        row.tr_pr
            .insert("height".to_owned(), Any::Number(height_twips));
        row.tr_pr.insert("heightRule".to_owned(), Any::from(rule));
        write_table(&mut txn, &table, &data);
        receipt(locator, Some(&data), Vec::new(), Vec::new(), Vec::new())
    }

    /// Puts the rows in `order`, which lists every current row index once and keeps leading
    /// repeating header rows first. Errors when the table has merged cells or suggested rows, or
    /// when a moved row is one of [`Self::table_rows_sharing_ranges`], or a content control around
    /// the table is locked. Shading that comes from the table style stays with the position, so
    /// banding is kept.
    pub fn reorder_rows(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        order: &[u32],
    ) -> OpResult<TableReceipt> {
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let columns = data.rows.first().map_or(0, |row| row.cells.len());
        let headers = (data.rows.iter())
            .take_while(|row| matches!(row.tr_pr.get("isHeader"), Some(Any::Bool(true))))
            .count();
        if order.len() != data.rows.len()
            || !(order.iter().take(headers).enumerate()).all(|(at, row)| at == *row as usize)
        {
            return Err(invalid("the row order must keep every row and the headers"));
        }
        for row in &data.rows {
            if row.tr_pr.contains_key(TR_INS) || row.tr_pr.contains_key(TR_DEL) {
                return Err(invalid("cannot reorder suggested rows"));
            }
            if row.cells.len() != columns
                || omitted_columns(row, "gridBefore")? != 0
                || omitted_columns(row, "gridAfter")? != 0
                || !(row.cells.iter())
                    .all(|cell| matches!(span(cell), Ok((1, 1))) && !continues_merge(cell))
            {
                return Err(invalid("cannot reorder rows with merged cells"));
            }
        }
        let moves = |row: &usize| order[*row] as usize != *row;
        if (0..order.len()).any(|row| moves(&row))
            && self
                .rows_sharing_ranges(&txn, locator, &data)
                .iter()
                .any(moves)
        {
            return Err(invalid("cannot reorder rows that share a range"));
        }
        let own_fill = |row: &RowData| row.cells.iter().any(|cell| style_fill(cell).is_none());
        let source = self
            .source_metadata()
            .filter(|_| data.rows.iter().any(own_fill));
        // What the style would show under a cell with its own shading, which hides it.
        let style = source.as_deref().map(|source| {
            source.unseeded_table_style(
                crate::bridge::style_table(&data.tbl_pr, &data.grid, &row_values(&data.rows)),
                (self.source_index())
                    .and_then(|index| serde_json::to_value(index.render_theme()).ok()),
            )
        });
        let style_fills: Vec<Vec<_>> = (data.rows.iter().enumerate())
            .map(|(at, row)| {
                (row.cells.iter().enumerate())
                    .map(|(column, cell)| {
                        style_fill(cell).or_else(|| {
                            let style = style.as_ref()?;
                            Some(style.cell(at, column, column + 1, 1).1.map(Any::from))
                        })
                    })
                    .collect()
            })
            .collect();
        let mut rows: Vec<_> = data.rows.into_iter().map(Some).collect();
        data.rows = order
            .iter()
            .map(|row| {
                (rows.get_mut(*row as usize).and_then(Option::take))
                    .ok_or_else(|| invalid("the row order names an unknown or repeated row"))
            })
            .collect::<OpResult<_>>()?;
        for (row, fills) in data.rows.iter_mut().zip(style_fills) {
            for (cell, fill) in row.cells.iter_mut().zip(fills) {
                if let (Some(fill), Some(_)) = (fill, style_fill(cell)) {
                    for key in [BACKGROUND, RESOLVED_FILL] {
                        match &fill {
                            Some(fill) => cell.tc_pr.insert(key.to_owned(), fill.clone()),
                            None => cell.tc_pr.remove(key),
                        };
                    }
                }
            }
        }
        write_rows(&mut txn, &table, &data);
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    /// The story of a table's first cell, which layout names the table by.
    pub(crate) fn first_cell_story(&self, locator: &TableLocator) -> OpResult<Option<String>> {
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, locator)?;
        let data = read_table(&table, &txn)?;
        Ok(data
            .rows
            .iter()
            .find_map(|row| row.cells.first())
            .map(|cell| cell.story.clone()))
    }

    /// Whether the style of a table keeps each of the rows `first..=last` on one page. A row's own
    /// setting comes first.
    pub fn style_cant_split(
        &self,
        locator: &TableLocator,
        first: u32,
        last: u32,
    ) -> OpResult<Vec<bool>> {
        let source = self.source_metadata();
        let txn = self.yrs_doc().transact();
        let (_, table, _) = table_at(&txn, locator)?;
        let payload = crate::unavailable_tables::table_payload(&table, &txn)
            .ok_or(OpError::TableUnavailable)?;
        let style_id = match &payload.tbl_pr {
            Out::Any(Any::Map(properties)) => match properties.get("styleId") {
                Some(Any::String(id)) => Some(id.as_ref()),
                _ => None,
            },
            _ => None,
        };
        let count = match &payload.rows {
            Out::Any(Any::Array(rows)) => rows.len(),
            _ => 0,
        };
        let rows = first as usize..count.min((last as usize).saturating_add(1));
        // The editor asks at every key in a table: rows are read only for a style that needs them.
        if !source
            .as_ref()
            .is_some_and(|source| source.table_style_turns_on(style_id, "trPr", "cantSplit"))
        {
            return Ok(rows.map(|_| false).collect());
        }
        let data = read_table(&table, &txn)?;
        let style = style_turning_on(source.as_deref(), &data, "trPr", "cantSplit");
        Ok(rows
            .map(|row| {
                style
                    .as_ref()
                    .is_some_and(|style| style.turns_on("trPr", "cantSplit", row, 0, 1, 1))
            })
            .collect())
    }

    /// Formats rows of a table, each entry the rows `first..=last`, and writes the table once.
    /// Changes nothing when they already have the format.
    pub fn set_row_formats(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        formats: &[(u32, u32, RowFormat)],
    ) -> OpResult<TableReceipt> {
        for (_, _, format) in formats {
            if let Some(RowHeight::AtLeast(value) | RowHeight::Exact(value)) = format.height
                && !(value.is_finite() && value > 0.0)
            {
                return Err(OpError::InvalidFormatValue(
                    "row height must be a positive finite twip value".to_owned(),
                ));
            }
        }
        let source = self.source_metadata();
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let style = if formats
            .iter()
            .any(|(.., format)| format.cant_split.is_some())
        {
            style_turning_on(source.as_deref(), &data, "trPr", "cantSplit")
        } else {
            None
        };
        let mut changed = BTreeSet::new();
        for (first, last, format) in formats {
            let rows = data
                .rows
                .get_mut(*first as usize..=*last as usize)
                .filter(|rows| !rows.is_empty())
                .ok_or_else(|| invalid(format!("rows {first} to {last} are outside the table")))?;
            for (index, row) in (*first as usize..).zip(rows) {
                let before = row.tr_pr.clone();
                let inherited = format.cant_split.is_some()
                    && style
                        .as_ref()
                        .is_some_and(|style| style.turns_on("trPr", "cantSplit", index, 0, 1, 1));
                format_row(row, format, inherited);
                if row.tr_pr != before {
                    changed.insert(index);
                }
            }
        }
        if !changed.is_empty() {
            formatting::write_row_formats(&mut txn, &table, &data, &changed);
        }
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    /// Repeats the first `count` rows at the top of every page the table runs
    /// onto (`w:tblHeader`) and stops every other row repeating. A cell merged
    /// down from these rows adds the rows it covers.
    pub fn set_table_header_rows(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        count: u32,
    ) -> OpResult<TableReceipt> {
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let mut count = count as usize;
        if count > data.rows.len() {
            return Err(invalid(format!(
                "{count} header rows exceed the table's {} rows",
                data.rows.len()
            )));
        }
        for anchor in anchors(&data)?.0 {
            if anchor.row < count {
                count = count.max(anchor.row + anchor.rowspan);
            }
        }
        let mut changed = false;
        for (index, row) in data.rows.iter_mut().enumerate() {
            let header = index < count;
            if matches!(row.tr_pr.get("isHeader"), Some(Any::Bool(true))) != header {
                row.tr_pr.insert("isHeader".to_owned(), Any::Bool(header));
                changed = true;
            }
        }
        if changed {
            write_rows(&mut txn, &table, &data);
        }
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    /// Sets the table-wide preferred width in twips (`tblPr.widthType = dxa`).
    pub fn set_table_width(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        width_twips: f64,
    ) -> OpResult<TableReceipt> {
        if !width_twips.is_finite() || width_twips <= 0.0 {
            return Err(OpError::InvalidFormatValue(
                "table width must be a positive finite twip value".to_owned(),
            ));
        }
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        data.tbl_pr
            .insert("width".to_owned(), Any::Number(width_twips));
        data.tbl_pr.insert("widthType".to_owned(), Any::from("dxa"));
        write_table(&mut txn, &table, &data);
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    /// Gives the first columns of a table the grid `widths` in twips, drops the grid columns no cell
    /// uses and leaves the width of the table and of its cells to autofit.
    pub fn fit_table_columns(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        widths: &[f64],
    ) -> OpResult<TableReceipt> {
        if widths.is_empty() || !widths.iter().all(|width| width.is_finite() && *width > 0.0) {
            return Err(OpError::InvalidFormatValue(
                "column widths must be positive finite twip values".to_owned(),
            ));
        }
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let (cell_anchors, columns) = anchors(&data)?;
        if widths.len() > columns {
            return Err(invalid(format!(
                "{} widths do not fit {columns} columns",
                widths.len()
            )));
        }
        complete_grid(&mut data, columns);
        data.grid.splice(
            ..widths.len().min(data.grid.len()),
            widths.iter().copied().map(Any::Number),
        );
        data.tbl_pr.remove("width");
        data.tbl_pr
            .insert("widthType".to_owned(), Any::from("auto"));
        if data.tbl_pr.get("tableLayout") == Some(&Any::from("fixed")) {
            data.tbl_pr
                .insert("tableLayout".to_owned(), Any::from("autofit"));
        }
        for cell in data.rows.iter_mut().flat_map(|row| &mut row.cells) {
            cell.tc_pr.insert("width".to_owned(), Any::Number(0.0));
            cell.tc_pr.insert("widthType".to_owned(), Any::from("auto"));
        }
        let ends = row_cell_ends(data.rows.len(), &cell_anchors);
        let mut used = widths.len();
        for (row, end) in data.rows.iter_mut().zip(ends) {
            let end = end.max(omitted_columns(row, "gridBefore")?);
            used = used.max(end + omitted_columns(row, "gridAfter")?);
            refresh_omission_widths(row, end, &[], &data.grid)?;
        }
        // The older formatting of a tracked change can still reach into the unused columns.
        let tracked = |properties: &HashMap<String, Any>, key: &str| {
            let changes = properties.get(key);
            matches!(changes, Some(Any::Array(changes)) if !changes.is_empty())
        };
        if !data.rows.iter().any(|row| {
            tracked(&row.tr_pr, "trPrChange")
                || row
                    .cells
                    .iter()
                    .any(|cell| tracked(&cell.tc_pr, "tcPrChange"))
        }) {
            data.grid.truncate(used);
        }
        write_table(&mut txn, &table, &data);
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }

    pub fn set_table_properties(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        patch: &HashMap<String, Any>,
    ) -> OpResult<TableReceipt> {
        for (key, value) in patch {
            let valid = match key.as_str() {
                "width" => {
                    matches!(value, Any::Null | Any::Undefined)
                        || any_number(Some(value))
                            .is_some_and(|width| width >= 0.0 && width.fract() == 0.0)
                }
                "widthType" => {
                    matches!(value, Any::Null | Any::Undefined)
                        || matches!(value, Any::String(kind) if ["auto", "dxa", "pct", "nil"].contains(&&**kind))
                }
                "justification" => {
                    matches!(value, Any::Null | Any::Undefined)
                        || matches!(value, Any::String(kind) if ["left", "center", "right"].contains(&&**kind))
                }
                "tableLayout" => {
                    matches!(value, Any::Null | Any::Undefined)
                        || matches!(value, Any::String(kind) if ["fixed", "autofit"].contains(&&**kind))
                }
                "indent" => {
                    matches!(value, Any::Null | Any::Undefined)
                        || any_number(Some(value)).is_some_and(|indent| {
                            indent.abs() <= MAX_TABLE_INDENT && indent.fract() == 0.0
                        })
                }
                "caption" | "description" => {
                    matches!(value, Any::Null | Any::Undefined | Any::String(_))
                }
                "look" => style::valid_look(value),
                "styleId" => match value {
                    Any::Null | Any::Undefined => true,
                    Any::String(id) => !id.is_empty(),
                    _ => false,
                },
                _ => false,
            };
            if !valid {
                return Err(OpError::InvalidFormatValue(format!(
                    "invalid table property {key}"
                )));
            }
        }
        let mut txn = self.transact_for(ctx);
        let (_, table, _) = self.table_to_change(&txn, locator)?;
        let mut data = read_table(&table, &txn)?;
        let before = data.tbl_pr.clone();
        let restyled = patch.contains_key("styleId") || patch.contains_key("look");
        let source = self.source_metadata();
        if restyled {
            style::release_style(&mut data, source.as_deref())?;
        }
        if let Some(style_id) = patch.get("styleId") {
            let source = source
                .as_deref()
                .ok_or_else(|| invalid("the styles of the document are not loaded"))?;
            style::change_style(&mut data, style_id, source, (&txn, &table))?;
        }
        for (key, value) in patch {
            match (key.as_str(), value) {
                ("styleId", _) => {}
                ("look", _) => {
                    let look = style::merged_look(&data.tbl_pr, value, source.as_deref());
                    data.tbl_pr.insert(key.clone(), look);
                }
                ("indent" | "caption" | "description", Any::Null | Any::Undefined) => {
                    set_own_table_property(&mut data.tbl_pr, key, None);
                }
                ("indent", _) => {
                    let indent = to_any_map(HashMap::from([
                        ("value".to_owned(), value.clone()),
                        ("type".to_owned(), Any::from("dxa")),
                    ]));
                    set_own_table_property(&mut data.tbl_pr, key, Some(indent));
                }
                ("caption" | "description", Any::String(text)) => {
                    let text = super::text::xml_text(text);
                    let text = (!text.is_empty()).then(|| Any::from(text.as_ref()));
                    set_own_table_property(&mut data.tbl_pr, key, text);
                }
                (_, Any::Null | Any::Undefined) => {
                    data.tbl_pr.remove(key);
                }
                _ => {
                    data.tbl_pr.insert(key.clone(), value.clone());
                }
            }
        }
        let auto = |props: &HashMap<String, Any>| matches!(props.get("widthType"), Some(Any::String(kind)) if &**kind == "auto");
        if auto(&data.tbl_pr) {
            data.tbl_pr.remove("width");
            if let Some(width) = before.get("width").filter(|_| auto(&before)) {
                data.tbl_pr.insert("width".to_owned(), width.clone());
            }
        }
        if restyled {
            let change = self.next_id(&txn);
            formatting::write_cell_styles(&mut txn, &table, &mut data, change);
        }
        if data.tbl_pr != before {
            table.insert(&mut txn, "tblPr", to_any_map(data.tbl_pr.clone()));
        }
        receipt(
            locator.clone(),
            Some(&data),
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )
    }
}

#[cfg(test)]
mod tests {
    use serde_json::Value;
    use yrs::Transact;

    use super::*;
    use crate::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
    use crate::{CanonicalItem, RawOp, project_story};

    fn direct() -> EditCtx {
        EditCtx::local("Ada", "2026-07-14T10:00:00Z")
    }

    fn suggesting() -> EditCtx {
        direct().suggesting()
    }

    fn seed_table() -> EditingDoc {
        let doc = EditingDoc::new(71);
        for (story, text) in [
            ("body:t0:r0c0", "A"),
            ("body:t0:r0c1", "B"),
            ("body:t0:r1c0", "C"),
            ("body:t0:r1c1", "D"),
        ] {
            doc.create_story(story, text, "Normal", "left").unwrap();
        }
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Delete { index: 0, len: 1 },
                RawOp::InsertEmbed {
                    index: 0,
                    kind: "table".to_owned(),
                    payload: vec![
                        (
                            "tblPr".to_owned(),
                            Any::from_json(r#"{"width":4000,"widthType":"dxa"}"#).unwrap(),
                        ),
                        (
                            "grid".to_owned(),
                            Any::from_json("[2000,2000]").unwrap(),
                        ),
                        (
                            "rows".to_owned(),
                            Any::from_json(
                                r#"[
                                  {"trPr":{"height":360},"cells":[
                                    {"tcPr":{"colspan":1,"rowspan":1,"noWrap":false},"story":"body:t0:r0c0"},
                                    {"tcPr":{"colspan":1,"rowspan":1,"noWrap":false},"story":"body:t0:r0c1"}
                                  ]},
                                  {"trPr":{"height":360},"cells":[
                                    {"tcPr":{"colspan":1,"rowspan":1,"noWrap":false},"story":"body:t0:r1c0"},
                                    {"tcPr":{"colspan":1,"rowspan":1,"noWrap":false},"story":"body:t0:r1c1"}
                                  ]}
                                ]"#,
                            )
                            .unwrap(),
                        ),
                    ],
                    attrs: Attrs::new(),
                },
            ],
            &direct(),
        )
        .unwrap();
        doc
    }

    fn table_value(doc: &EditingDoc) -> (Value, Value, Value) {
        let item = project_story(doc, "body").unwrap().remove(0);
        let CanonicalItem::Table { tbl_pr, grid, rows } = item else {
            panic!("expected canonical table");
        };
        (tbl_pr, grid, rows)
    }

    fn cell(row: u32, column: u32) -> CellLoc {
        CellLoc::new("body", 0, row, column)
    }

    fn edit_rows(doc: &EditingDoc, edit: impl FnOnce(&mut Vec<RowData>)) {
        let mut txn = doc.transact_for(&direct());
        let (_, table, _) = table_at(&txn, &TableLocator::new("body", 0)).unwrap();
        let mut data = read_table(&table, &txn).unwrap();
        edit(&mut data.rows);
        write_table(&mut txn, &table, &data);
    }

    #[test]
    fn reorder_moves_whole_rows_and_keeps_the_header_first() {
        let doc = seed_table();
        let table = TableLocator::new("body", 0);
        let before = table_value(&doc);
        for order in [vec![0, 0], vec![0], vec![1, 2]] {
            assert!(doc.reorder_rows(&direct(), &table, &order).is_err());
            assert_eq!(table_value(&doc), before);
        }
        doc.reorder_rows(&direct(), &table, &[1, 0]).unwrap();
        let after = table_value(&doc);
        assert_eq!((&after.0, &after.1), (&before.0, &before.1));
        assert_eq!(after.2[0], before.2[1]);
        assert_eq!(after.2[1], before.2[0]);

        edit_rows(&doc, |rows| {
            rows[0].tr_pr.insert("isHeader".to_owned(), Any::Bool(true));
        });
        assert!(doc.reorder_rows(&direct(), &table, &[1, 0]).is_err());
        doc.reorder_rows(&direct(), &table, &[0, 1]).unwrap();
        doc.set_table_header_rows(&direct(), &table, 0).unwrap();
        doc.reorder_rows(&direct(), &table, &[1, 0]).unwrap();
        doc.set_table_header_rows(&direct(), &table, 1).unwrap();
        assert!(doc.reorder_rows(&direct(), &table, &[1, 0]).is_err());
    }

    fn opened(rows: &str) -> EditingDoc {
        let grid = "<w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>";
        let body = format!("<w:tbl>{grid}{rows}</w:tbl><w:p/>");
        let doc = EditingDoc::new(86);
        let bytes = crate::seed::fixture::Package::new(&body).bytes();
        crate::seed_from_docx(&doc, &bytes).unwrap();
        doc
    }

    #[test]
    fn reorder_refuses_rows_that_a_merge_joins() {
        let table = TableLocator::new("body", 0);
        let row = |merge: &str, text: &str| {
            format!(
                "<w:tr><w:tc><w:tcPr>{merge}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>"
            )
        };
        let first = row(r#"<w:vMerge w:val="restart"/>"#, "a");
        for (below, cells) in [("", 0), ("hidden", 1)] {
            let below = match below {
                "" => "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>".to_owned(),
                text => row("<w:vMerge/>", text),
            };
            let doc = opened(&(first.clone() + &below + &row("", "c")));
            let before = table_value(&doc);
            assert_eq!(before.2[1]["cells"].as_array().unwrap().len(), cells);
            for order in [[2, 0, 1], [0, 2, 1]] {
                let refused = doc.reorder_rows(&direct(), &table, &order).unwrap_err();
                assert!(refused.to_string().contains("merged cells"), "{refused}");
            }
            assert_eq!(table_value(&doc), before);
        }
        let doc = opened(&(first + &row("", "b")));
        doc.reorder_rows(&direct(), &table, &[1, 0]).unwrap();
    }

    #[test]
    fn reorder_refuses_merged_cells_and_suggested_rows() {
        let table = TableLocator::new("body", 0);
        let doc = seed_table();
        doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(0, 1)))
            .unwrap();
        assert!(doc.reorder_rows(&direct(), &table, &[1, 0]).is_err());

        let doc = seed_table();
        doc.insert_row(&suggesting(), &cell(1, 0), true).unwrap();
        let before = table_value(&doc);
        assert!(doc.reorder_rows(&direct(), &table, &[0, 2, 1]).is_err());
        assert_eq!(table_value(&doc), before);
    }

    #[test]
    fn a_range_over_rows_of_content_controls_alone_is_shared() {
        let mark = |name: &str| format!(r#"<w:bookmark{name} w:id="4" w:name="m"/>"#);
        let control = |inside: &str| {
            format!("<w:sdt><w:sdtContent><w:p>{inside}</w:p></w:sdtContent></w:sdt>")
        };
        let row = |inside: String| format!("<w:tr><w:tc><w:tcPr/>{inside}</w:tc></w:tr>");
        let text = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let plain = row(control(&text("C")));
        for (first, second, shared) in [
            (
                text("B") + &mark("Start"),
                text("A") + &mark("End"),
                vec![0, 1],
            ),
            (text("B") + &mark("Start") + &mark("End"), text("A"), vec![]),
        ] {
            let rows = row(control(&first))
                + &row(format!(
                    "<w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>",
                    control(&second)
                ));
            let body = format!(
                "<w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>{rows}{plain}</w:tbl><w:p/>"
            );
            let doc = EditingDoc::new(86);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            let table = TableLocator::new("body", 0);
            assert_eq!(doc.table_rows_sharing_ranges(&table).unwrap(), shared);
            assert_eq!(
                doc.reorder_rows(&direct(), &table, &[1, 0, 2]).is_err(),
                !shared.is_empty()
            );
        }
    }

    #[test]
    fn reorder_keeps_a_colleagues_table_properties() {
        let baseline = seed_table();
        let state = baseline.encode_state_as_update_v1();
        let table = TableLocator::new("body", 0);
        let stories = |doc: &EditingDoc| {
            let (_, _, rows) = table_value(doc);
            [0, 1].map(|row| rows[row]["cells"][0]["story"].clone())
        };
        let [first, second] = stories(&baseline);
        for (rows_id, props_id) in [(72, 99), (99, 72)] {
            let rows_peer = EditingDoc::new(rows_id);
            rows_peer.apply_update_v1(&state).unwrap();
            let props_peer = EditingDoc::new(props_id);
            props_peer.apply_update_v1(&state).unwrap();
            rows_peer.reorder_rows(&direct(), &table, &[1, 0]).unwrap();
            let centered = HashMap::from([("justification".to_owned(), Any::from("center"))]);
            (props_peer.set_table_properties(&direct(), &table, &centered)).unwrap();
            let from_rows = rows_peer.encode_state_as_update_v1();
            let from_props = props_peer.encode_state_as_update_v1();
            rows_peer.apply_update_v1(&from_props).unwrap();
            props_peer.apply_update_v1(&from_rows).unwrap();
            for doc in [&rows_peer, &props_peer] {
                assert_eq!(table_value(doc).0["justification"], "center");
                assert_eq!(stories(doc), [second.clone(), first.clone()]);
            }
        }
    }

    #[test]
    fn a_range_over_rows_of_nested_tables_alone_is_shared_and_one_over_deleted_rows_is_not() {
        let mark = |name: &str| format!(r#"<w:bookmark{name} w:id="4" w:name="m"/>"#);
        let p = |text: &str, mark: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r>{mark}</w:p>");
        let row = |inside: String| format!("<w:tr><w:tc><w:tcPr/>{inside}</w:tc></w:tr>");
        let table = |rows: String| {
            format!("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>{rows}</w:tbl>")
        };
        let opened = |rows: String| {
            let body = format!("<w:p/>{}<w:p/>", table(rows));
            let doc = EditingDoc::new(88);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc
        };
        let at = TableLocator::new("body", 0);
        let nested = |text: &str, mark: &str| row(table(row(p(text, mark))));
        let doc = opened(nested("B", &mark("Start")) + &nested("A", &mark("End")));
        assert_eq!(doc.table_rows_sharing_ranges(&at).unwrap(), [0, 1]);
        assert!(doc.reorder_rows(&direct(), &at, &[1, 0]).is_err());

        let rows = [("B", ""), ("A", ""), ("X", "Start"), ("Y", "End")].map(|(text, name)| {
            let mark = if name.is_empty() {
                String::new()
            } else {
                mark(name)
            };
            row(p(text, &mark))
        });
        let doc = opened(rows.concat());
        assert_eq!(doc.table_rows_sharing_ranges(&at).unwrap(), [2, 3]);
        for _ in 0..2 {
            doc.delete_row(&direct(), &TableRange::cell(cell(2, 0)))
                .unwrap();
        }
        assert_eq!(doc.table_rows_sharing_ranges(&at).unwrap(), [0; 0]);
        doc.reorder_rows(&direct(), &at, &[1, 0]).unwrap();

        let rows = [("B", ""), ("X", "Start"), ("A", ""), ("Y", "End")].map(|(text, name)| {
            let mark = if name.is_empty() {
                String::new()
            } else {
                mark(name)
            };
            row(p(text, &mark))
        });
        let doc = opened(rows.concat());
        for first in [0, 2] {
            let pair = TableRange::new(cell(first, 0), cell(first + 1, 0));
            doc.merge_cells(&direct(), &pair).unwrap();
            doc.split_cell(&direct(), &cell(first, 0)).unwrap();
        }
        assert_eq!(doc.table_rows_sharing_ranges(&at).unwrap(), [0, 1, 2]);
        assert!(doc.reorder_rows(&direct(), &at, &[2, 0, 1, 3]).is_err());
    }

    #[test]
    fn a_range_keeps_its_rows_after_a_rejected_split_and_after_joined_paragraphs() {
        let p = |inside: &str| format!("<w:p><w:r><w:t>x</w:t></w:r>{inside}</w:p>");
        let row = |cells: &[String]| {
            let cells = (cells.iter()).map(|cell| format!("<w:tc><w:tcPr/>{cell}</w:tc>"));
            format!("<w:tr>{}</w:tr>", cells.collect::<String>())
        };
        let (start, end) = (
            p(r#"<w:bookmarkStart w:id="4" w:name="m"/>"#),
            p(r#"<w:bookmarkEnd w:id="4"/>"#),
        );
        let opened = |rows: [String; 2]| {
            let body = format!(
                "<w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>{}</w:tbl><w:p/>",
                rows.concat()
            );
            let doc = EditingDoc::new(89);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc
        };
        let at = TableLocator::new("body", 0);
        let story = |doc: &EditingDoc, row: usize| {
            let txn = doc.yrs_doc().transact();
            let (_, table, _) = table_at(&txn, &at).unwrap();
            read_table(&table, &txn).unwrap().rows[row].cells[0]
                .story
                .clone()
        };
        let refused = |doc: &EditingDoc| {
            let shared = doc.table_rows_sharing_ranges(&at).unwrap();
            (shared, doc.reorder_rows(&direct(), &at, &[1, 0]).is_err())
        };

        let doc = opened([row(&[start.clone(), p("")]), row(&[end.clone(), p("")])]);
        for at in [0, 1].map(|row| story(&doc, row)) {
            doc.split_paragraph(&suggesting(), Position::new(at.clone(), 1), None)
                .unwrap();
            assert_eq!(doc.paragraphs(&at).unwrap().len(), 2);
            let whole = crate::ChangeTarget::Range(crate::StoryRange::new(at.clone(), 0, 3));
            doc.reject_change(&direct(), &whole).unwrap();
            assert_eq!(doc.paragraphs(&at).unwrap().len(), 1);
        }
        let split = refused(&doc);

        let doc = opened([row(&[start, p("")]), row(&[p("") + &end, p("")])]);
        let below = story(&doc, 1);
        doc.delete_range(&direct(), crate::StoryRange::new(below.clone(), 1, 2))
            .unwrap();
        assert_eq!(doc.paragraphs(&below).unwrap().len(), 1);
        doc.merge_cells(&direct(), &TableRange::new(cell(0, 1), cell(1, 1)))
            .unwrap();
        doc.split_cell(&direct(), &cell(0, 1)).unwrap();
        assert_eq!([split, refused(&doc)], [(); 2].map(|()| (vec![0, 1], true)));
    }

    #[test]
    fn reorder_keeps_style_shading_in_place_and_moves_own_shading() {
        let doc = seed_table();
        edit_rows(&doc, |rows| {
            rows[0].cells[0].tc_pr.extend([
                (BACKGROUND.to_owned(), Any::from("DDDDDD")),
                (RESOLVED_FILL.to_owned(), Any::from("DDDDDD")),
            ]);
            rows[0].cells[1].tc_pr.extend([
                (BACKGROUND.to_owned(), Any::from("FF0000")),
                (RESOLVED_FILL.to_owned(), Any::from("DDDDDD")),
            ]);
        });
        doc.reorder_rows(&direct(), &TableLocator::new("body", 0), &[1, 0])
            .unwrap();
        let (_, _, rows) = table_value(&doc);
        for key in [BACKGROUND, RESOLVED_FILL] {
            assert_eq!(rows[0]["cells"][0]["tcPr"][key], "DDDDDD");
            assert_eq!(rows[1]["cells"][0]["tcPr"].get(key), None);
        }
        assert_eq!(rows[1]["cells"][1]["tcPr"][BACKGROUND], "FF0000");
        assert_eq!(rows[0]["cells"][1]["tcPr"].get(BACKGROUND), None);
    }

    #[test]
    fn cells_made_from_one_with_its_own_shading_keep_it_when_sorted() {
        let table = TableLocator::new("body", 0);
        let shaded = || {
            let doc = seed_table();
            edit_rows(&doc, |rows| {
                rows[0].cells[0].tc_pr.extend([
                    (BACKGROUND.to_owned(), Any::from("FF0000")),
                    (RESOLVED_FILL.to_owned(), Any::from("FF0000")),
                    (
                        "_originalFormatting".to_owned(),
                        Any::from_json(
                            r#"{"shading":{"fill":{"rgb":"FF0000"}},"gridSpan":2,"vMerge":"restart"}"#,
                        )
                        .unwrap(),
                    ),
                ]);
            });
            doc
        };
        let check = |doc: &EditingDoc, order: &[u32], red: &[(usize, usize)]| {
            doc.reorder_rows(&direct(), &table, order).unwrap();
            let (_, _, rows) = table_value(doc);
            for (row, cells) in rows.as_array().unwrap().iter().enumerate() {
                for (column, cell) in cells["cells"].as_array().unwrap().iter().enumerate() {
                    let own = red.contains(&(row, column));
                    let fill = cell["tcPr"].get(BACKGROUND).and_then(Value::as_str);
                    assert_eq!(fill, own.then_some("FF0000"), "{row} {column}");
                }
            }
            rows
        };
        let doc = shaded();
        doc.insert_row(&direct(), &cell(0, 0), true).unwrap();
        let rows = check(&doc, &[2, 0, 1], &[(1, 0), (2, 0)]);
        assert_eq!(
            rows[2]["cells"][0]["tcPr"]["_originalFormatting"],
            serde_json::json!({"shading": {"fill": {"rgb": "FF0000"}}})
        );

        let doc = shaded();
        doc.insert_column(&direct(), &cell(0, 0), true).unwrap();
        check(&doc, &[1, 0], &[(1, 0), (1, 1)]);

        let doc = shaded();
        doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(0, 1)))
            .unwrap();
        doc.split_cell(&direct(), &cell(0, 0)).unwrap();
        check(&doc, &[1, 0], &[(1, 0), (1, 1)]);
    }

    fn held_alone(cells: &[&str]) -> EditingDoc {
        let cells: String = cells
            .iter()
            .map(|cell| format!("<w:tc><w:tcPr/>{cell}</w:tc>"))
            .collect();
        let body = format!(
            "<w:p/><w:sdt><w:sdtContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl></w:sdtContent></w:sdt><w:p/>"
        );
        let doc = EditingDoc::new(84);
        let bytes = crate::seed::fixture::Package::new(&body).bytes();
        crate::seed_from_docx(&doc, &bytes).unwrap();
        doc
    }

    #[test]
    fn a_row_of_a_lone_table_has_its_change_listed_in_the_row() {
        for below in [false, true] {
            let doc = held_alone(&["<w:p/>"]);
            let only = CellLoc::new("body:sdt0", 0, 0, 0);
            let added = doc.insert_row(&suggesting(), &only, below).unwrap();
            let listed = doc.list_revisions().unwrap();
            assert_eq!(listed.len(), 1);
            let place = &listed[0].change.range.start;
            assert_eq!([place.story.as_str()], added.created_story_ids[..]);
        }
    }

    #[test]
    fn the_change_of_a_lone_table_has_its_place_again_after_an_undo() {
        let nested = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>";
        for (cells, left) in [
            (&[nested][..], &[][..]),
            (&[nested, "<w:p/>"][..], &["body:sdt0:t0:r0c1"][..]),
        ] {
            let doc = held_alone(cells);
            let row = TableRange::cell(CellLoc::new("body:sdt0", 0, 0, 0));
            doc.delete_row(&suggesting(), &row).unwrap();
            let places = || {
                let listed = doc.list_revisions().unwrap().into_iter();
                let places: Vec<_> = listed.map(|entry| entry.change.range.start).collect();
                assert!(places.iter().all(|place| doc.locate(place).is_ok()));
                places
            };
            let first = places();
            assert_eq!(first.len(), 1);
            let mut undo = doc.undo_manager();
            doc.delete_table(&direct(), &TableLocator::new("body:sdt0:t0:r0c0", 0))
                .unwrap();
            let now = places();
            let stories: Vec<_> = now.iter().map(|place| place.story.as_str()).collect();
            assert_eq!(stories, left);
            assert!(undo.undo());
            assert_eq!(places(), first);
        }
    }

    #[test]
    fn the_change_of_a_whole_lone_table_is_listed_in_the_first_row_with_a_paragraph() {
        let row = |content: &str| {
            let deleted = r#"<w:del w:id="7" w:author="Lin" w:date="2025-03-04T05:06:07Z"/>"#;
            format!("<w:tr><w:trPr>{deleted}</w:trPr><w:tc><w:tcPr/>{content}</w:tc></w:tr>")
        };
        let grid = "<w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>";
        let nested = format!("<w:tbl>{grid}<w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>");
        let rows = row(&nested) + &row("<w:p/>");
        let body = format!(
            "<w:p/><w:sdt><w:sdtContent><w:tbl>{grid}{rows}</w:tbl></w:sdtContent></w:sdt><w:p/>"
        );
        let doc = EditingDoc::new(85);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc.delete_table(&direct(), &TableLocator::new("body:sdt0:t0:r0c0", 0))
            .unwrap();
        let listed = doc.list_revisions().unwrap();
        assert_eq!(listed.len(), 1);
        assert_eq!(listed[0].change.kind, crate::ChangeKind::TableDeletion);
        assert_eq!(listed[0].change.range.start.story, "body:sdt0:t0:r1c0");
    }

    #[test]
    fn a_row_of_a_lone_table_merged_into_the_row_above_has_its_change_listed_there() {
        let doc = held_alone(&["<w:p/>"]);
        let at = |row| CellLoc::new("body:sdt0", 0, row, 0);
        doc.insert_row(&suggesting(), &at(0), true).unwrap();
        doc.merge_cells(&direct(), &TableRange::new(at(0), at(1)))
            .unwrap();
        let listed = doc.list_revisions().unwrap();
        assert_eq!(listed.len(), 1);
        let place = &listed[0].change.range.start;
        assert!(doc.locate(place).is_ok());
        assert_eq!(place.story, "body:sdt0:t0:r0c0");
    }

    #[test]
    fn the_place_of_a_lone_tables_change_follows_the_paragraphs_of_its_cell() {
        let mark = r#"<w:pPr><w:rPr><w:del w:id="5" w:author="Lin" w:date="2025-03-04T05:06:07Z"/></w:rPr></w:pPr>"#;
        let two = format!("<w:p>{mark}<w:r><w:t>One</w:t></w:r></w:p><w:p/>");
        let doc = held_alone(&[&two]);
        let lone = TableLocator::new("body:sdt0", 0);
        let row = TableRange::cell(CellLoc::new(&lone.story, 0, 0, 0));
        doc.delete_row(&suggesting(), &row).unwrap();
        let place = |doc: &EditingDoc| {
            let listed = doc.list_revisions().unwrap();
            let of_table = listed.iter().find(|entry| entry.story == lone.story);
            of_table.unwrap().change.range.start.clone()
        };
        let first = place(&doc);
        assert!(doc.locate(&first).is_ok());
        let mut undo = doc.undo_manager();
        let joined = crate::ChangeTarget::Revision("5".to_owned());
        doc.accept_change(&direct(), &joined).unwrap();
        assert!(doc.locate(&place(&doc)).is_ok());
        assert!(undo.undo());
        assert_eq!(place(&doc), first);
    }

    #[test]
    fn a_tracked_row_of_a_table_alone_in_a_content_control_is_listed() {
        let row = |marks: &str, content: &str| {
            format!("<w:tr><w:trPr>{marks}</w:trPr><w:tc><w:tcPr/>{content}</w:tc></w:tr>")
        };
        let deleted = r#"<w:del w:id="7" w:author="Lin" w:date="2025-03-04T05:06:07Z"/>"#;
        let held = |rows: String| {
            format!(
                "<w:sdt><w:sdtContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>{rows}</w:tbl></w:sdtContent></w:sdt>"
            )
        };
        let control = "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>".to_owned();
        for content in [
            "<w:p/>".to_owned(),
            control.clone(),
            held(row("", &control)),
        ] {
            let table = held(row(deleted, &content) + &row("", &content));
            let body = format!("<w:p/>{table}<w:p/>");
            let doc = EditingDoc::new(82);
            let bytes = crate::seed::fixture::Package::new(&body).bytes();
            crate::seed_from_docx(&doc, &bytes).unwrap();
            let listed = doc.list_revisions().unwrap();
            assert_eq!(listed.len(), 1, "{content}");
            assert_eq!(listed[0].change.author, "Lin");
            let place = &listed[0].change.range.start;
            assert!(doc.locate(place).is_ok(), "{content}: {place:?}");
        }
    }

    #[test]
    fn a_suggested_row_deletion_in_a_table_alone_in_a_cell_is_listed_and_rejected() {
        let inner = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{inner}</w:tc></w:tr></w:tbl><w:p/>"
        );
        let doc = EditingDoc::new(83);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let row = TableRange::cell(CellLoc::new("body:t0:r0c0", 0, 0, 0));
        let marked = doc.delete_row(&suggesting(), &row).unwrap();
        let listed = doc.list_revisions().unwrap();
        assert_eq!(listed.len(), 1);
        let place = &listed[0].change.range;
        assert_eq!(place.start.story, "body:t0:r0c0:t0:r0c0");
        assert_eq!(place.start, place.end);
        let target = crate::ChangeTarget::Revision(marked.revision_ids[0].clone());
        doc.reject_change(&direct(), &target).unwrap();
        assert!(doc.list_revisions().unwrap().is_empty());
    }

    #[test]
    fn merge_moves_comment_anchors_with_cell_text() {
        let doc = seed_table();
        let moved = doc
            .add_comment(
                &[
                    crate::StoryRange::new("body:t0:r0c1", 0, 1),
                    crate::StoryRange::new("body:t0:r1c1", 0, 1),
                ],
                "Ada",
                "2026-10-21",
                Any::from("note"),
            )
            .unwrap();
        let retained = doc
            .add_comment(
                &[crate::StoryRange::new("body:t0:r0c0", 0, 1)],
                "Ada",
                "2026-10-21",
                Any::from("keep"),
            )
            .unwrap();
        let before = doc.resolve_comment(&retained).unwrap();
        doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(1, 1)))
            .unwrap();
        let expected = vec![
            crate::ResolvedCommentAnchor {
                story: "body:t0:r0c0".to_owned(),
                start: 2,
                end: 3,
            },
            crate::ResolvedCommentAnchor {
                story: "body:t0:r0c0".to_owned(),
                start: 6,
                end: 7,
            },
        ];
        assert_eq!(doc.resolve_comment(&moved).unwrap(), expected);
        assert_eq!(doc.resolve_comment(&retained).unwrap(), before);
        assert_eq!(
            doc.paragraphs("body:t0:r0c0")
                .unwrap()
                .iter()
                .map(|paragraph| paragraph.text.as_str())
                .collect::<Vec<_>>(),
            ["A", "B", "C", "D"]
        );
        let replica = EditingDoc::new(72);
        replica
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(replica.resolve_comment(&moved).unwrap(), expected);
    }

    #[test]
    fn merge_uses_grid_before_and_preserves_unselected_cells() {
        let cell_xml =
            |text: &str| format!("<w:tc><w:tcPr/><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>");
        let body = format!(
            concat!(
                "<w:tbl><w:tblPr/><w:tblGrid>",
                "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>",
                "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>",
                "</w:tblGrid><w:tr>{}{}{}{}</w:tr>",
                "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/>",
                "<w:gridAfter w:val=\"1\"/></w:trPr>{}{}</w:tr>",
                "<w:tr>{}{}{}{}</w:tr></w:tbl>"
            ),
            cell_xml("Left"),
            cell_xml("A"),
            cell_xml("B"),
            cell_xml("Right"),
            cell_xml("C"),
            cell_xml("D"),
            cell_xml("Keep1"),
            cell_xml("Keep2"),
            cell_xml("Keep3"),
            cell_xml("Keep4"),
        );
        let bytes = crate::seed::fixture::Package::new(&body).bytes();
        let doc = EditingDoc::new(73);
        crate::seed_from_docx(&doc, &bytes).unwrap();
        let (_, _, before) = table_value(&doc);
        let receipt = doc
            .merge_cells(&direct(), &TableRange::new(cell(0, 1), cell(1, 2)))
            .unwrap();
        assert_eq!(receipt.columns, 4);
        let (_, _, after) = table_value(&doc);
        assert_eq!(after[0]["cells"][0], before[0]["cells"][0]);
        assert_eq!(after[0]["cells"][2], before[0]["cells"][3]);
        assert_eq!(after[2], before[2]);
        assert_eq!(after[1]["trPr"], before[1]["trPr"]);
        assert!(after[1]["cells"].as_array().unwrap().is_empty());
        assert_eq!(after[0]["cells"][1]["tcPr"]["rowspan"], 2);
        assert_eq!(after[0]["cells"][1]["tcPr"]["colspan"], 2);
        assert_eq!(
            doc.paragraphs("body:t0:r0c1")
                .unwrap()
                .iter()
                .map(|paragraph| paragraph.text.as_str())
                .collect::<Vec<_>>(),
            ["A", "B", "C", "D"]
        );
    }

    fn offset_xml(before: usize, after: usize, leading: i32, trailing: i32) -> String {
        let mut counts = String::new();
        let mut widths = String::new();
        let sides = [("Before", before, leading), ("After", after, trailing)];
        for (side, count, width) in sides {
            if count > 0 {
                counts.push_str(&format!(r#"<w:grid{side} w:val="{count}"/>"#));
                widths.push_str(&format!(r#"<w:w{side} w:w="{width}" w:type="dxa"/>"#));
            }
        }
        if counts.is_empty() {
            return String::new();
        }
        format!("<w:trPr>{counts}{widths}</w:trPr>")
    }

    fn offset_table(before: usize, after: usize, cells: usize) -> EditingDoc {
        let widths = [1000, 2000, 3000, 4000];
        let grid: String = widths
            .iter()
            .map(|w| format!(r#"<w:gridCol w:w="{w}"/>"#))
            .collect();
        let leading = widths[..before].iter().sum();
        let trailing = widths[4 - after..].iter().sum();
        let props = offset_xml(before, after, leading, trailing);
        let tc = "<w:tc><w:tcPr/><w:p/></w:tc>";
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid><w:tr>{}</w:tr>\
             <w:tr>{props}{}</w:tr></w:tbl>",
            tc.repeat(4),
            tc.repeat(cells),
        );
        let doc = EditingDoc::new(73);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc
    }

    fn row_properties_xml(doc: &EditingDoc, row: usize) -> String {
        let value = table_value(doc).2[row]["trPr"]["_originalFormatting"].clone();
        let fmt: Option<docx_parse::formatting::TableRowFormatting> =
            serde_json::from_value(value).unwrap();
        docx_parse::serializer::serialize_table_row_formatting(fmt.as_ref(), None, None)
    }

    #[test]
    fn insert_row_keeps_only_explicit_grid_offsets() {
        for (before, after, cells) in [(1, 0, 3), (0, 1, 3), (1, 1, 2), (0, 0, 4), (0, 0, 2)] {
            for below in [false, true] {
                let doc = offset_table(before, after, cells);
                let receipt = doc.insert_row(&direct(), &cell(1, 1), below).unwrap();
                assert_eq!(receipt.columns, 4);
                assert_eq!(receipt.created_story_ids.len(), 4 - before - after);
                let xml = row_properties_xml(&doc, if below { 2 } else { 1 });
                assert_eq!(xml, offset_xml(before, after, 1000, 4000));
            }
        }
    }

    #[test]
    fn insert_row_below_a_merged_cell_takes_the_offsets_of_the_row_above_it() {
        let tc = |merge: &str| format!("<w:tc><w:tcPr>{merge}</w:tcPr><w:p/></w:tc>");
        let (start, more) = (tc(r#"<w:vMerge w:val="restart"/>"#), tc("<w:vMerge/>"));
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}{}{start}</w:tr>\
             <w:tr>{}{more}{start}</w:tr><w:tr>{}{}{more}</w:tr></w:tbl>",
            r#"<w:gridCol w:w="1000"/>"#.repeat(3),
            offset_xml(0, 1, 0, 1000),
            tc(""),
            tc(""),
            tc(""),
            tc(""),
        );
        let doc = EditingDoc::new(73);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let receipt = doc.insert_row(&direct(), &cell(0, 1), true).unwrap();
        assert_eq!((receipt.rows, receipt.columns), (4, 3));
        assert_eq!(receipt.created_story_ids.len(), 2);
        assert_eq!(row_properties_xml(&doc, 2), "");
    }

    #[test]
    fn delete_column_shrinks_only_overlapping_grid_offsets() {
        for (before, after, left, right, leading, trailing) in [
            (1, 1, 0, 0, 0, 1),
            (1, 1, 3, 3, 1, 0),
            (1, 1, 1, 1, 1, 1),
            (2, 0, 1, 2, 1, 0),
            (0, 2, 1, 2, 0, 1),
        ] {
            let doc = offset_table(before, after, 2);
            let range = TableRange::new(cell(0, left), cell(0, right));
            let receipt = doc.delete_column(&direct(), &range).unwrap();
            assert_eq!(receipt.columns, 4 - (right - left + 1));
            let xml = row_properties_xml(&doc, 1);
            assert_eq!(xml, offset_xml(leading, trailing, 1000, 4000));
        }
    }

    #[test]
    fn split_cell_grid_expands_offsets_in_other_rows() {
        for (row, column, before, after) in [(0, 0, 3, 1), (0, 3, 1, 3), (1, 1, 1, 1)] {
            let doc = offset_table(1, 1, 2);
            let receipt = doc
                .split_cell_grid(&direct(), &cell(row, column), Some(2), Some(3))
                .unwrap();
            assert_eq!(receipt.columns, 6);
            let xml = row_properties_xml(&doc, 2);
            assert_eq!(xml, offset_xml(before, after, 1000, 4000));
        }
    }

    #[test]
    fn delete_column_drops_an_empty_offset_row_but_keeps_a_merge_continuation() {
        for merged in [false, true] {
            let doc = offset_table(1, 1, 2);
            if merged {
                doc.merge_cells(&direct(), &TableRange::new(cell(0, 1), cell(1, 1)))
                    .unwrap();
            }
            let range = TableRange::new(cell(0, if merged { 2 } else { 1 }), cell(0, 2));
            let receipt = doc.delete_column(&direct(), &range).unwrap();
            assert_eq!(receipt.rows, if merged { 2 } else { 1 });
        }
    }

    #[test]
    fn undo_restores_the_offset_row_a_column_deletion_removed() {
        let doc = offset_table(1, 1, 2);
        doc.insert_text(
            &direct(),
            Position::new("body:t0:r1c1", 0),
            "Kept",
            crate::FormatPolicy::Inherit,
        )
        .unwrap();
        let state = || {
            (
                project_story(&doc, "body").unwrap(),
                doc.story_ids_for_test(),
            )
        };
        let before = state();
        let mut undo = doc.undo_manager();
        let range = TableRange::new(cell(0, 1), cell(0, 2));
        assert_eq!(doc.delete_column(&direct(), &range).unwrap().rows, 1);
        let after = state();
        assert!(undo.undo());
        assert_eq!(state(), before);
        assert_eq!(doc.paragraphs("body:t0:r1c1").unwrap()[0].text, "Kept");
        assert!(undo.redo());
        assert_eq!(state(), after);
    }

    #[test]
    fn delete_column_removes_a_table_whose_rows_all_lose_their_cells() {
        let row = format!(
            "<w:tr>{}<w:tc><w:tcPr/><w:p/></w:tc></w:tr>",
            offset_xml(1, 0, 1000, 0)
        );
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid>{}</w:tbl>",
            r#"<w:gridCol w:w="1000"/>"#.repeat(2),
            row.repeat(2),
        );
        let doc = EditingDoc::new(73);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let state = || {
            (
                project_story(&doc, "body").unwrap(),
                doc.story_ids_for_test(),
            )
        };
        let before = state();
        let mut undo = doc.undo_manager();
        let range = TableRange::new(cell(0, 1), cell(0, 1));
        assert!(doc.delete_column(&direct(), &range).unwrap().deleted_table);
        assert_ne!(state(), before);
        assert!(undo.undo());
        assert_eq!(state(), before);
    }

    #[test]
    fn a_twip_table_width_follows_its_columns() {
        let table = |width: &str| {
            let doc = EditingDoc::new(74);
            let body = format!(
                r#"<w:tbl><w:tblPr>{width}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{}</w:tr></w:tbl>"#,
                "<w:tc><w:p/></w:tc>".repeat(3)
            );
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc
        };
        let width = |doc: &EditingDoc| table_value(doc).0["width"].as_f64();
        for (total, inserted, deleted) in [(5000, 6000.0, 3000.0), (6000, 7200.0, 3600.0)] {
            let xml = format!(r#"<w:tblW w:w="{total}" w:type="dxa"/>"#);
            let doc = table(&xml);
            doc.insert_column(&direct(), &cell(0, 1), true).unwrap();
            assert_eq!(width(&doc), Some(inserted));
            let doc = table(&xml);
            doc.delete_column(&direct(), &TableRange::cell(cell(0, 2)))
                .unwrap();
            assert_eq!(width(&doc), Some(deleted));
        }
        for xml in [
            r#"<w:tblW w:w="0" w:type="auto"/>"#,
            r#"<w:tblW w:w="5000" w:type="pct"/>"#,
        ] {
            let doc = table(xml);
            let before = table_value(&doc).0;
            doc.insert_column(&direct(), &cell(0, 1), true).unwrap();
            doc.delete_column(&direct(), &TableRange::cell(cell(0, 3)))
                .unwrap();
            assert_eq!(table_value(&doc).0, before);
        }
    }

    #[test]
    fn a_total_that_cells_or_columns_take_their_width_from_stays() {
        let table = |grid: [u32; 2], cells: [&str; 2]| {
            let doc = EditingDoc::new(74);
            let body = format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="{}"/><w:gridCol w:w="{}"/></w:tblGrid><w:tr><w:tc>{}<w:p/></w:tc><w:tc>{}<w:p/></w:tc></w:tr></w:tbl>"#,
                grid[0], grid[1], cells[0], cells[1]
            );
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc
        };
        let width = |doc: &EditingDoc| table_value(doc).0["width"].as_f64();
        let half = r#"<w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr>"#;
        let twips = r#"<w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>"#;
        let two = r#"<w:tcPr><w:tcW w:w="100" w:type="pct"/></w:tcPr>"#;
        for (cells, inserted, deleted) in [
            ([two, twips], 4000.0, 4000.0),
            ([twips, twips], 6000.0, 2000.0),
            (["", ""], 6000.0, 2000.0),
            ([half, twips], 4000.0, 4000.0),
            ([twips, half], 4000.0, 4000.0),
        ] {
            let doc = table([2000, 2000], cells);
            doc.insert_column(&direct(), &cell(0, 0), true).unwrap();
            assert_eq!(width(&doc), Some(inserted));
            let doc = table([2000, 2000], cells);
            doc.delete_column(&direct(), &TableRange::cell(cell(0, 1)))
                .unwrap();
            assert_eq!(width(&doc), Some(deleted));
        }
        for column in [0, 1] {
            let doc = table([4000, 0], [""; 2]);
            doc.delete_column(&direct(), &TableRange::cell(cell(0, column)))
                .unwrap();
            assert_eq!(width(&doc), Some(4000.0));
        }
    }

    #[test]
    fn a_heading_follows_the_columns_under_it() {
        let twips = |width: u32, more: &str| {
            format!(
                r#"<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{more}</w:tcPr><w:p/></w:tc>"#
            )
        };
        let heading = twips(5000, r#"<w:gridSpan w:val="2"/>"#);
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="7000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{heading}{}</w:tr><w:tr>{}{}{}</w:tr></w:tbl>"#,
            twips(2000, ""),
            twips(2000, ""),
            twips(3000, ""),
            twips(2000, "")
        );
        let doc = EditingDoc::new(74);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let opened = table_value(&doc);
        let widths = |doc: &EditingDoc| {
            let (table, _, rows) = table_value(doc);
            let heading = &rows[0]["cells"][0]["tcPr"];
            (
                table["width"].as_f64(),
                heading["width"].as_f64(),
                rows[0]["cells"][1]["tcPr"]["width"].as_f64(),
            )
        };
        doc.insert_column(&direct(), &cell(1, 0), true).unwrap();
        assert_eq!(widths(&doc), (Some(9000.0), Some(7000.0), Some(2000.0)));
        doc.delete_column(&direct(), &TableRange::cell(cell(1, 1)))
            .unwrap();
        assert_eq!(table_value(&doc), opened);
        doc.delete_column(&direct(), &TableRange::cell(cell(1, 0)))
            .unwrap();
        assert_eq!(widths(&doc), (Some(5000.0), Some(3000.0), Some(2000.0)));
    }

    #[test]
    fn a_heading_keeps_its_width_where_the_total_stays() {
        let body = concat!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/></w:tblGrid>"#,
            r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p/></w:tc></w:tr>"#,
            r#"<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"#
        );
        for delete in [false, true] {
            let doc = EditingDoc::new(74);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(body).bytes()).unwrap();
            if delete {
                doc.delete_column(&direct(), &TableRange::cell(cell(1, 0)))
                    .unwrap();
            } else {
                doc.insert_column(&direct(), &cell(1, 0), true).unwrap();
            }
            let (table, _, rows) = table_value(&doc);
            assert_eq!(table["width"].as_f64(), Some(6000.0));
            let heading = &rows[0]["cells"][0]["tcPr"]["width"];
            assert_eq!(heading.as_f64(), Some(3000.0));
        }
    }

    #[test]
    fn a_total_that_skipped_columns_take_a_share_of_stays() {
        let doc = EditingDoc::new(74);
        let cells = "<w:tc><w:p/></w:tc>".repeat(2);
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>{cells}<w:tc><w:p/></w:tc></w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1250" w:type="pct"/></w:trPr>{cells}</w:tr></w:tbl>"#
        );
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc.delete_column(&direct(), &TableRange::cell(cell(0, 2)))
            .unwrap();
        assert_eq!(table_value(&doc).0["width"].as_f64(), Some(8000.0));
    }

    /// Word 16.118 writes the same widths for a table as wide as the text of a Letter page.
    #[test]
    fn a_column_past_the_margin_leaves_the_others_their_widths() {
        let cell_xml =
            r#"<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr><w:p/></w:tc>"#.repeat(3);
        let column = r#"<w:gridCol w:w="3120"/>"#.repeat(3);
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>{column}</w:tblGrid><w:tr>{cell_xml}</w:tr></w:tbl>"#
        );
        let doc = EditingDoc::new(74);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let opened = table_value(&doc);
        let widths = |doc: &EditingDoc| {
            let (table, grid, rows) = table_value(doc);
            let grid = grid.as_array().unwrap().iter();
            let grid: Vec<_> = grid.map(|width| width.as_f64().unwrap()).collect();
            let cells = rows[0]["cells"].as_array().unwrap().iter();
            let cells: Vec<_> = cells
                .map(|cell| cell["tcPr"]["width"].as_f64().unwrap())
                .collect();
            (table["width"].as_f64().unwrap(), grid, cells)
        };
        doc.insert_column(&direct(), &cell(0, 1), true).unwrap();
        assert_eq!(widths(&doc), (12480.0, vec![3120.0; 4], vec![3120.0; 4]));
        doc.delete_column(&direct(), &TableRange::cell(cell(0, 2)))
            .unwrap();
        assert_eq!(table_value(&doc), opened);
    }

    #[test]
    fn delete_column_leaves_no_outdated_percentage_width() {
        let tc = "<w:tc><w:tcPr/><w:p/></w:tc>";
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}</w:tr><w:tr>{}{tc}</w:tr></w:tbl>",
            r#"<w:gridCol w:w="1000"/>"#.repeat(3),
            tc.repeat(3),
            r#"<w:trPr><w:gridBefore w:val="2"/><w:wBefore w:w="3333" w:type="pct"/></w:trPr>"#,
        );
        let doc = EditingDoc::new(73);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let range = TableRange::new(cell(0, 0), cell(0, 0));
        doc.delete_column(&direct(), &range).unwrap();
        assert_eq!(
            row_properties_xml(&doc, 1),
            r#"<w:trPr><w:gridBefore w:val="1"/></w:trPr>"#
        );
    }

    #[test]
    fn a_column_width_leaves_the_stated_width_of_other_skipped_columns() {
        let tc = "<w:tc><w:tcPr/><w:p/></w:tc>";
        let skips = r#"<w:gridBefore w:val="1"/><w:wBefore w:w="1250" w:type="pct"/>"#;
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}</w:tr><w:tr><w:trPr>{skips}</w:trPr>{}</w:tr></w:tbl>",
            r#"<w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/>"#,
            tc.repeat(3),
            tc.repeat(2),
        );
        let doc = EditingDoc::new(77);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let stated = |doc: &EditingDoc| row_properties_xml(doc, 1);
        doc.set_column_width(&direct(), &cell(0, 1), 3500.0)
            .unwrap();
        doc.set_column_width(&direct(), &cell(0, 2), 2500.0)
            .unwrap();
        let locator = TableLocator::new("body", 0);
        doc.set_column_widths(&direct(), &locator, &[2000.0, 3000.0, 3000.0])
            .unwrap();
        assert_eq!(stated(&doc), format!("<w:trPr>{skips}</w:trPr>"));
        doc.set_column_width(&direct(), &cell(0, 0), 2400.0)
            .unwrap();
        assert!(stated(&doc).contains(r#"<w:wBefore w:w="2400" w:type="dxa"/>"#));
    }

    #[test]
    fn fitting_columns_gives_skipped_columns_their_new_widths() {
        let locator = TableLocator::new("body", 0);
        for (before, after, cells) in [(1, 0, 3), (0, 1, 3), (1, 1, 2), (0, 2, 2), (0, 0, 4)] {
            let doc = offset_table(before, after, cells);
            let fitted = [100.0, 200.0, 300.0, 400.0];
            doc.fit_table_columns(&direct(), &locator, &fitted).unwrap();
            let trailing = [0, 400, 700][after];
            assert_eq!(
                row_properties_xml(&doc, 1),
                offset_xml(before, after, 100, trailing)
            );
        }
        for (stated, saved) in [
            (
                r#"<w:wBefore w:w="3333" w:type="pct"/>"#,
                r#"<w:wBefore w:w="100" w:type="dxa"/>"#,
            ),
            ("", ""),
        ] {
            let tc = "<w:tc><w:tcPr/><w:p/></w:tc>";
            let body = format!(
                "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{tc}{tc}</w:tr><w:tr>{}{tc}</w:tr></w:tbl>",
                r#"<w:gridCol w:w="1000"/>"#.repeat(2),
                format_args!(r#"<w:trPr><w:gridBefore w:val="1"/>{stated}</w:trPr>"#),
            );
            let doc = EditingDoc::new(77);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc.fit_table_columns(&direct(), &locator, &[100.0, 200.0])
                .unwrap();
            assert_eq!(
                row_properties_xml(&doc, 1),
                format!(r#"<w:trPr><w:gridBefore w:val="1"/>{saved}</w:trPr>"#)
            );
        }
    }

    #[test]
    fn fitting_columns_refuses_no_widths_and_changes_nothing() {
        let doc = offset_table(0, 0, 4);
        let state = doc.encode_state_as_update_v1();
        for widths in [&[][..], &[0.0], &[f64::NAN, 300.0]] {
            let refused = doc.fit_table_columns(&direct(), &TableLocator::new("body", 0), widths);
            assert!(refused.is_err(), "{widths:?}");
        }
        assert_eq!(doc.encode_state_as_update_v1(), state);
    }

    #[test]
    fn fitting_columns_completes_a_grid_and_keeps_the_widths_of_other_columns() {
        let after = |width: u32| {
            format!(
                r#"<w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="{width}" w:type="dxa"/></w:trPr>"#
            )
        };
        let percent = r#"<w:tblW w:w="500" w:type="pct"/>"#;
        let twips = r#"<w:tblW w:w="6000" w:type="dxa"/>"#;
        for (table_width, stored, last) in [
            ("", &[1500, 1500][..], 1500),
            (percent, &[3000, 3000], 3000),
            (twips, &[2000, 1500], 2500),
            (twips, &[0, 1500, 900], 900),
            (percent, &[0, 1500, 900], 900),
        ] {
            let grid: String = stored
                .iter()
                .map(|width| format!(r#"<w:gridCol w:w="{width}"/>"#))
                .collect();
            let body = format!(
                r#"<w:tbl><w:tblPr>{table_width}</w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr><w:tc><w:p/></w:tc><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr><w:tr>{}<w:tc><w:p/></w:tc><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
                after(900)
            );
            let doc = EditingDoc::new(79);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc.fit_table_columns(&direct(), &TableLocator::new("body", 0), &[300.0, 400.0])
                .unwrap();
            let grid = table_value(&doc).1;
            let grid: Vec<_> = grid.as_array().unwrap().iter().map(Value::as_f64).collect();
            assert_eq!(
                grid,
                [Some(300.0), Some(400.0), Some(f64::from(last))],
                "{table_width} {stored:?}"
            );
            assert_eq!(row_properties_xml(&doc, 1), after(last));
        }
    }

    #[test]
    fn fitting_columns_counts_skipped_ones_in_a_row_without_cells() {
        let doc = offset_table(2, 1, 1);
        let locator = TableLocator::new("body", 0);
        {
            let mut txn = doc.transact_for(&direct());
            let (_, table, _) = table_at(&txn, &locator).unwrap();
            let mut data = read_table(&table, &txn).unwrap();
            data.rows[1].cells.clear();
            write_table(&mut txn, &table, &data);
        }
        doc.fit_table_columns(&direct(), &locator, &[300.0, 400.0, 500.0, 600.0])
            .unwrap();
        assert_eq!(row_properties_xml(&doc, 1), offset_xml(2, 1, 700, 500));
    }

    #[test]
    fn fitting_columns_drops_grid_columns_that_no_cell_uses() {
        for (before, after, cells, kept) in [(0, 0, 4, 4), (0, 1, 3, 4), (0, 0, 2, 2)] {
            let doc = offset_table(before, after, cells);
            doc.delete_row(&direct(), &TableRange::cell(cell(0, 0)))
                .unwrap();
            doc.fit_table_columns(&direct(), &TableLocator::new("body", 0), &[300.0, 400.0])
                .unwrap();
            let grid = table_value(&doc).1;
            assert_eq!(
                grid.as_array().unwrap().len(),
                kept,
                "{before} {after} {cells}"
            );
        }
    }

    #[test]
    fn fitting_columns_keeps_unused_grid_columns_for_tracked_formatting() {
        let by = r#"w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z""#;
        let row = format!(
            r#"<w:trPr><w:trPrChange {by}><w:trPr><w:gridAfter w:val="1"/></w:trPr></w:trPrChange></w:trPr>"#
        );
        let cell = format!(
            r#"<w:tcPr><w:tcPrChange {by}><w:tcPr><w:gridSpan w:val="2"/></w:tcPr></w:tcPrChange></w:tcPr>"#
        );
        for (row, cell, kept) in [("", "", 2), (row.as_str(), "", 3), ("", cell.as_str(), 3)] {
            let body = format!(
                r#"<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{row}<w:tc><w:p/></w:tc><w:tc>{cell}<w:p/></w:tc></w:tr></w:tbl>"#,
                r#"<w:gridCol w:w="1000"/>"#.repeat(3)
            );
            let doc = EditingDoc::new(73);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            doc.fit_table_columns(&direct(), &TableLocator::new("body", 0), &[300.0, 400.0])
                .unwrap();
            let grid = table_value(&doc).1;
            assert_eq!(grid.as_array().unwrap().len(), kept, "{row}{cell}");
        }
    }

    #[test]
    fn splitting_a_cell_keeps_the_percentage_width_of_skipped_columns() {
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}</w:tr><w:tr>{}</w:tr></w:tbl>",
            r#"<w:gridCol w:w="1000"/><w:gridCol w:w="2000"/>"#,
            r#"<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc>"#,
            r#"<w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="3333" w:type="pct"/></w:trPr><w:tc><w:p/></w:tc>"#,
        );
        let doc = EditingDoc::new(76);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc.split_cell_grid(&direct(), &cell(0, 0), Some(1), Some(3))
            .unwrap();
        assert_eq!(
            row_properties_xml(&doc, 1),
            r#"<w:trPr><w:gridAfter w:val="2"/><w:wAfter w:w="3333" w:type="pct"/></w:trPr>"#
        );
    }

    #[test]
    fn a_table_payload_is_the_one_its_story_segment_carries() {
        let doc = seed_table();
        doc.insert_table(&direct(), Position::new("body", 1), 1, 2)
            .unwrap();
        let tables: Vec<_> = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                crate::SegmentContent::OtherEmbed { kind, payload } if kind == "table" => {
                    Some(payload)
                }
                _ => None,
            })
            .collect();
        assert_eq!(tables.len(), 2);
        for (index, payload) in tables.iter().enumerate() {
            assert_eq!(
                &doc.table_payload(&TableLocator::new("body", index as u32))
                    .unwrap(),
                payload
            );
        }
        assert!(matches!(
            doc.table_payload(&TableLocator::new("body", 2)),
            Err(OpError::UnknownTable { .. })
        ));
        assert!(matches!(
            doc.table_payload(&TableLocator::new("missing", 0)),
            Err(OpError::UnknownStory(_))
        ));
    }

    #[test]
    fn insert_row_creates_stories_and_still_lowers_to_layout_table() {
        let doc = seed_table();
        let receipt = doc.insert_row(&direct(), &cell(0, 0), true).unwrap();
        assert_eq!((receipt.rows, receipt.columns), (3, 2));
        assert_eq!(receipt.created_story_ids.len(), 2);
        assert!(
            receipt
                .created_story_ids
                .contains(&"body:t0:r2c0~71".to_owned())
        );
        assert!(
            receipt
                .created_story_ids
                .contains(&"body:t0:r2c1~71".to_owned())
        );
        for story in &receipt.created_story_ids {
            assert_eq!(doc.paragraphs(story).unwrap().len(), 1);
        }

        let (_, grid, rows) = table_value(&doc);
        assert_eq!(grid.as_array().unwrap().len(), 2);
        assert_eq!(rows.as_array().unwrap().len(), 3);
        let blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
        assert_eq!(blocks.len(), 1);
        let value = serde_json::to_value(&blocks).unwrap();
        assert_eq!(value[0]["kind"], "table");
        assert_eq!(value[0]["rows"].as_array().unwrap().len(), 3);
    }

    fn inserted(ctx: &EditCtx, rows: u32, columns: u32) -> EditingDoc {
        let doc = EditingDoc::new(74);
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc.insert_table(ctx, Position::new("body", 0), rows, columns)
            .unwrap();
        doc
    }

    #[test]
    fn insert_table_closes_its_anchor_paragraph_and_undo_restores_it() {
        for offset in [0, 2, 4] {
            let doc = EditingDoc::new(74);
            doc.create_story("body", "Seed", "Normal", "center")
                .unwrap();
            let before = project_story(&doc, "body").unwrap();
            let original_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
            let mut undo = doc.undo_manager();
            let receipt = doc
                .insert_table(&direct(), Position::new("body", offset), 2, 2)
                .unwrap();
            let blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
            let value = serde_json::to_value(&blocks).unwrap();
            let table_index = usize::from(offset > 0);
            assert_eq!(value[table_index]["kind"], "table");
            let paragraphs = doc.paragraphs("body").unwrap();
            let expected = match offset {
                0 => vec!["Seed"],
                2 => vec!["Se", "ed"],
                _ => vec!["Seed", ""],
            };
            assert_eq!(
                paragraphs
                    .iter()
                    .map(|p| p.text.as_str())
                    .collect::<Vec<_>>(),
                expected
            );
            assert_eq!(paragraphs[0].para_id, original_id);
            assert_eq!(receipt.new_para_ids.len(), 4 + table_index);
            assert!(undo.undo());
            assert_eq!(project_story(&doc, "body").unwrap(), before);
            assert_eq!(doc.story_ids_for_test(), vec!["body"]);
            assert!(undo.redo());
            assert!(yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).is_ok());
        }
    }

    #[test]
    fn rejecting_a_suggested_table_also_rejoins_its_split_paragraph() {
        let doc = EditingDoc::new(74);
        doc.create_story("body", "Seed", "Normal", "left").unwrap();
        let receipt = doc
            .insert_table(&suggesting(), Position::new("body", 2), 1, 1)
            .unwrap();
        assert!(yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).is_ok());
        doc.reject_change(
            &direct(),
            &crate::ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
        assert_eq!(doc.paragraphs("body").unwrap().len(), 1);
        assert_eq!(doc.paragraphs("body").unwrap()[0].text, "Seed");
        assert_eq!(doc.story_ids_for_test(), vec!["body"]);
    }

    #[test]
    fn revision_stamps_keep_distinct_dates_for_rows_sharing_a_revision() {
        for key in [TR_INS, TR_DEL] {
            let doc = seed_table();
            let stamp = |date: &str| {
                Any::from_json(&format!(
                    r#"{{"id":"shared","author":"Ada","date":"{date}"}}"#
                ))
                .unwrap()
            };
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let (_, table, _) = table_at(&txn, &TableLocator::new("body", 0)).unwrap();
                let mut data = read_table(&table, &txn).unwrap();
                data.rows[0]
                    .tr_pr
                    .insert(key.into(), stamp("2026-07-14T10:00:00Z"));
                data.rows[1]
                    .tr_pr
                    .insert(key.into(), stamp("2026-07-14T10:01:00Z"));
                write_table(&mut txn, &table, &data);
            }
            assert_eq!(
                doc.revision_stamps(&["shared".into()]).unwrap(),
                BTreeMap::from([(
                    "shared".into(),
                    std::collections::BTreeSet::from([
                        ("Ada".into(), "2026-07-14T10:00:00Z".into()),
                        ("Ada".into(), "2026-07-14T10:01:00Z".into()),
                    ]),
                )])
            );
        }
    }

    fn assert_grid_borders(doc: &EditingDoc) {
        let (_, _, rows) = table_value(doc);
        for row in rows.as_array().unwrap() {
            for cell in row["cells"].as_array().unwrap() {
                let borders = &cell["tcPr"]["borders"];
                for side in ["top", "bottom", "left", "right"] {
                    assert_eq!(borders[side]["style"], "single", "{side} of {cell}");
                    assert_eq!(borders[side]["size"], 4.0, "{side} of {cell}");
                    assert_eq!(borders[side]["color"]["rgb"], "000000", "{side} of {cell}");
                }
            }
        }
    }

    #[test]
    fn inserted_table_carries_word_default_grid_borders() {
        assert_grid_borders(&inserted(&direct(), 3, 2));
        assert_grid_borders(&inserted(&suggesting(), 3, 2));
    }

    #[test]
    fn inserted_table_keeps_grid_borders_when_rows_and_columns_grow() {
        let doc = inserted(&direct(), 2, 2);
        doc.insert_row(&direct(), &cell(1, 0), true).unwrap();
        doc.insert_column(&direct(), &cell(0, 1), true).unwrap();
        let (_, grid, rows) = table_value(&doc);
        assert_eq!(grid.as_array().unwrap().len(), 3);
        assert_eq!(rows.as_array().unwrap().len(), 3);
        assert_grid_borders(&doc);
    }

    #[test]
    fn inserted_table_paints_a_rule_on_every_cell_edge() {
        use docx_layout::display_list::{LineRole, Primitive};
        use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
        use docx_layout::types::{Input, LayoutOptions, MeasuredBlock, PageMargins, Size};

        let doc = inserted(&direct(), 2, 2);
        let mut blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
        let measures = measure_blocks(&mut blocks, 600.0, &MeasurementConfig::default()).unwrap();
        let mut input = Input {
            measured: blocks
                .into_iter()
                .zip(measures)
                .map(|(block, measure)| MeasuredBlock { block, measure })
                .collect(),
            options: LayoutOptions {
                page_size: Some(Size {
                    w: 816.0,
                    h: 1056.0,
                }),
                margins: Some(PageMargins {
                    top: 96.0,
                    right: 108.0,
                    bottom: 96.0,
                    left: 108.0,
                    header: None,
                    footer: None,
                }),
                ..LayoutOptions::default()
            },
        };
        let layout = docx_layout::compute_layout_input(&mut input).unwrap();
        let display_list = docx_layout::build_display_list(&input, &layout).unwrap();
        let rules: Vec<_> = display_list.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Line(line) if line.role == Some(LineRole::TableBorder) => Some(line),
                _ => None,
            })
            .collect();
        // A 2x2 grid draws three horizontal and three vertical rules, each
        // split into one segment per cell it borders.
        let horizontal = rules.iter().filter(|line| line.y1 == line.y2).count();
        let vertical = rules.iter().filter(|line| line.x1 == line.x2).count();
        assert_eq!((horizontal, vertical), (6, 6), "every grid edge is painted");
        for line in &rules {
            assert_eq!(line.color, "#000000");
            assert_eq!(line.stroke_width.as_f64(), Some(0.667));
        }
    }

    #[test]
    fn suggested_table_insert_shares_trins_and_resolves_as_one_revision() {
        let accepted = EditingDoc::new(72);
        accepted.create_story("body", "", "Normal", "left").unwrap();
        let inserted = accepted
            .insert_table(&suggesting(), Position::new("body", 0), 3, 2)
            .unwrap();
        assert_eq!((inserted.rows, inserted.columns), (3, 2));
        assert_eq!(inserted.created_story_ids.len(), 6);
        assert_eq!(inserted.revision_ids.len(), 1);
        let revision_id = inserted.revision_ids[0].clone();
        let (_, _, rows) = table_value(&accepted);
        for row in rows.as_array().unwrap() {
            assert_eq!(row["trPr"][TR_INS]["id"], revision_id);
        }
        let listed = accepted.list_revisions().unwrap();
        assert_eq!(
            listed
                .iter()
                .filter(|revision| revision.change.revision_id == revision_id)
                .count(),
            1
        );
        accepted
            .accept_change(
                &direct(),
                &crate::ChangeTarget::Revision(revision_id.clone()),
            )
            .unwrap();
        let (_, _, rows) = table_value(&accepted);
        assert_eq!(rows.as_array().unwrap().len(), 3);
        assert!(
            rows.as_array()
                .unwrap()
                .iter()
                .all(|row| row["trPr"].get(TR_INS).is_none())
        );

        let rejected = EditingDoc::new(73);
        rejected.create_story("body", "", "Normal", "left").unwrap();
        let inserted = rejected
            .insert_table(&suggesting(), Position::new("body", 0), 2, 2)
            .unwrap();
        rejected
            .reject_change(
                &direct(),
                &crate::ChangeTarget::Revision(inserted.revision_ids[0].clone()),
            )
            .unwrap();
        assert!(
            project_story(&rejected, "body")
                .unwrap()
                .iter()
                .all(|item| !matches!(item, CanonicalItem::Table { .. }))
        );
        for story in inserted.created_story_ids {
            assert!(matches!(
                rejected.paragraphs(&story),
                Err(crate::EditError::StoryNotFound(_))
            ));
        }
    }

    #[test]
    fn suggested_row_insertion_stamps_trins_and_accept_reject_resolve_it() {
        let accepted = seed_table();
        let inserted = accepted
            .insert_row(&suggesting(), &cell(0, 0), true)
            .unwrap();
        let revision_id = inserted.revision_ids[0].clone();
        let (_, _, rows) = table_value(&accepted);
        assert_eq!(rows.as_array().unwrap().len(), 3);
        assert_eq!(rows[1]["trPr"][TR_INS]["author"], "Ada");
        assert_eq!(rows[1]["trPr"][TR_INS]["id"], revision_id);
        accepted
            .accept_change(
                &direct(),
                &crate::ChangeTarget::Revision(revision_id.clone()),
            )
            .unwrap();
        let (_, _, rows) = table_value(&accepted);
        assert_eq!(rows.as_array().unwrap().len(), 3);
        assert!(rows[1]["trPr"].get(TR_INS).is_none());

        let rejected = seed_table();
        let inserted = rejected
            .insert_row(&suggesting(), &cell(0, 0), true)
            .unwrap();
        rejected
            .reject_change(
                &direct(),
                &crate::ChangeTarget::Revision(inserted.revision_ids[0].clone()),
            )
            .unwrap();
        let (_, _, rows) = table_value(&rejected);
        assert_eq!(rows.as_array().unwrap().len(), 2);
        for story in inserted.created_story_ids {
            assert!(matches!(
                rejected.paragraphs(&story),
                Err(crate::EditError::StoryNotFound(_))
            ));
        }
    }

    fn row_authors(doc: &EditingDoc) -> Vec<[Option<String>; 2]> {
        let (_, _, rows) = table_value(doc);
        let author = |row: &Value, key: &str| {
            row["trPr"][key]["author"]
                .as_str()
                .map(|name| name.to_owned())
        };
        let rows = rows.as_array().unwrap().iter();
        rows.map(|row| [author(row, TR_INS), author(row, TR_DEL)])
            .collect()
    }

    fn marks(rows: &[[&str; 2]]) -> Vec<[Option<String>; 2]> {
        let mark = |name: &str| (!name.is_empty()).then(|| name.to_owned());
        rows.iter().map(|row| row.map(mark)).collect()
    }

    #[test]
    fn suggested_row_deletion_keeps_the_earlier_marks_of_other_people() {
        let person = |name| EditCtx::local(name, "2026-01-02T00:00:00Z").suggesting();
        let id =
            |receipt: &TableReceipt| crate::ChangeTarget::Revision(receipt.revision_ids[0].clone());
        let row = |row| TableRange::cell(cell(row, 0));
        let every_row = TableRange::new(cell(0, 0), cell(2, 1));
        let suggested = || {
            let doc = seed_table();
            doc.insert_row(&person("Cy"), &cell(1, 0), true).unwrap();
            let bob = doc.delete_row(&person("Bob"), &row(1)).unwrap();
            let on_new = doc.delete_row(&person("Bob"), &row(2)).unwrap();
            let before = table_value(&doc);
            let ada = doc.delete_row(&suggesting(), &every_row).unwrap();
            (doc, before, id(&ada), id(&bob), id(&on_new))
        };

        let (doc, before, ada, bob, on_new) = suggested();
        let all = marks(&[["", "Ada"], ["", "Bob"], ["Cy", "Bob"]]);
        assert_eq!(row_authors(&doc), all);
        let state = table_value(&doc);
        let again = doc.delete_row(&suggesting(), &every_row).unwrap();
        assert!(again.revision_ids.is_empty() && again.changed_story_ids.is_empty());
        assert_eq!(table_value(&doc), state);
        doc.reject_change(&direct(), &ada).unwrap();
        assert_eq!(table_value(&doc), before);
        doc.reject_change(&direct(), &bob).unwrap();
        doc.reject_change(&direct(), &on_new).unwrap();
        let clean = marks(&[["", ""], ["", ""], ["Cy", ""]]);
        assert_eq!(row_authors(&doc), clean);

        let (doc, _, ada, bob, _) = suggested();
        doc.accept_change(&direct(), &bob).unwrap();
        assert_eq!(row_authors(&doc), marks(&[["", "Ada"], ["Cy", "Bob"]]));
        doc.accept_change(&direct(), &ada).unwrap();
        assert_eq!(row_authors(&doc), marks(&[["Cy", "Bob"]]));
    }

    #[test]
    fn undoing_a_suggested_row_deletion_leaves_the_earlier_mark_of_a_peer() {
        let person = |name| EditCtx::local(name, "2026-01-02T00:00:00Z").suggesting();
        let (bob, ada) = (seed_table(), EditingDoc::new(72));
        bob.delete_row(&person("Bob"), &TableRange::cell(cell(1, 0)))
            .unwrap();
        ada.apply_update_v1(&bob.encode_state_as_update_v1())
            .unwrap();
        let mut undo = ada.undo_manager();
        ada.delete_row(&person("Ada"), &TableRange::new(cell(0, 0), cell(1, 0)))
            .unwrap();
        assert_eq!(row_authors(&ada), marks(&[["", "Ada"], ["", "Bob"]]));
        assert!(undo.undo());
        bob.apply_update_v1(&ada.encode_state_as_update_v1())
            .unwrap();
        for doc in [&ada, &bob] {
            assert_eq!(row_authors(doc), marks(&[["", ""], ["", "Bob"]]));
        }
    }

    #[test]
    fn suggested_row_deletion_stamps_trdel_and_accept_reject_resolve_it() {
        let rejected = seed_table();
        let deletion = rejected
            .delete_row(&suggesting(), &TableRange::cell(cell(1, 0)))
            .unwrap();
        let revision_id = deletion.revision_ids[0].clone();
        assert_eq!(deletion.rows, 2, "suggested delete retains the row");
        let (_, _, rows) = table_value(&rejected);
        assert_eq!(rows[1]["trPr"][TR_DEL]["author"], "Ada");
        rejected
            .reject_change(&direct(), &crate::ChangeTarget::Revision(revision_id))
            .unwrap();
        let (_, _, rows) = table_value(&rejected);
        assert_eq!(rows.as_array().unwrap().len(), 2);
        assert!(rows[1]["trPr"].get(TR_DEL).is_none());

        let accepted = seed_table();
        let deletion = accepted
            .delete_row(&suggesting(), &TableRange::cell(cell(1, 0)))
            .unwrap();
        accepted
            .accept_change(
                &direct(),
                &crate::ChangeTarget::Revision(deletion.revision_ids[0].clone()),
            )
            .unwrap();
        let (_, _, rows) = table_value(&accepted);
        assert_eq!(rows.as_array().unwrap().len(), 1);
        assert!(matches!(
            accepted.paragraphs("body:t0:r1c0"),
            Err(crate::EditError::StoryNotFound(_))
        ));
    }

    #[test]
    fn suggested_table_deletion_marks_every_row_and_resolves_as_one_revision() {
        for accept in [true, false] {
            let doc = seed_table();
            let before = table_value(&doc);
            let deletion = doc
                .delete_table(&suggesting(), &cell(0, 0).table())
                .unwrap();
            assert!(!deletion.deleted_table && deletion.deleted_story_ids.is_empty());
            assert_eq!(deletion.revision_ids.len(), 1);
            let (_, _, rows) = table_value(&doc);
            assert_eq!(rows.as_array().unwrap().len(), 2);
            for row in rows.as_array().unwrap() {
                assert_eq!(row["trPr"][TR_DEL]["author"], "Ada");
                assert_eq!(row["trPr"][TR_DEL], rows[0]["trPr"][TR_DEL]);
            }

            let target = crate::ChangeTarget::Revision(deletion.revision_ids[0].clone());
            if accept {
                doc.accept_change(&direct(), &target).unwrap();
                assert!(
                    project_story(&doc, "body")
                        .unwrap()
                        .iter()
                        .all(|item| !matches!(item, CanonicalItem::Table { .. }))
                );
                assert!(matches!(
                    doc.paragraphs("body:t0:r1c0"),
                    Err(crate::EditError::StoryNotFound(_))
                ));
            } else {
                doc.reject_change(&direct(), &target).unwrap();
                assert_eq!(table_value(&doc), before);
            }
        }
    }

    #[test]
    fn suggested_table_deletion_leaves_an_earlier_row_deletion_apart() {
        let marks = |doc: &EditingDoc| -> Vec<Option<String>> {
            let (_, _, rows) = table_value(doc);
            let author = |row: &serde_json::Value| {
                let mark = &row["trPr"][TR_DEL];
                mark["author"].as_str().map(str::to_owned)
            };
            rows.as_array().unwrap().iter().map(author).collect()
        };
        for earlier in ["Bob", "Ada"] {
            let suggest = |doc: &EditingDoc| {
                doc.delete_table(&suggesting(), &cell(0, 0).table())
                    .unwrap()
            };
            // Each step resolves the table's or the row's deletion; `None` is an unmarked row.
            for (steps, expected) in [
                (
                    [("table", false), ("row", true)],
                    [vec![None, Some(earlier)], vec![None]],
                ),
                (
                    [("table", false), ("row", false)],
                    [vec![None, Some(earlier)], vec![None, None]],
                ),
                (
                    [("row", false), ("table", false)],
                    [vec![Some("Ada"), None], vec![None, None]],
                ),
                (
                    [("row", false), ("table", true)],
                    [vec![Some("Ada"), None], vec![None]],
                ),
                (
                    [("row", true), ("table", false)],
                    [vec![Some("Ada")], vec![None]],
                ),
                (
                    [("table", true), ("row", false)],
                    [vec![Some(earlier)], vec![None]],
                ),
                (
                    [("table", true), ("row", true)],
                    [vec![Some(earlier)], vec![]],
                ),
                (
                    [("row", true), ("table", true)],
                    [vec![Some("Ada")], vec![]],
                ),
            ] {
                let doc = seed_table();
                let author = EditCtx::local(earlier, "2026-01-02T00:00:00Z").suggesting();
                let row = doc
                    .delete_row(&author, &TableRange::cell(cell(1, 0)))
                    .unwrap();
                let table = suggest(&doc);
                assert_eq!(marks(&doc), [Some("Ada".into()), Some(earlier.into())]);
                let before = table_value(&doc);
                assert!(suggest(&doc).revision_ids.is_empty());
                assert_eq!(table_value(&doc), before);

                for ((which, accept), expected) in steps.into_iter().zip(expected) {
                    let receipt = if which == "row" { &row } else { &table };
                    let target = crate::ChangeTarget::Revision(receipt.revision_ids[0].clone());
                    if accept {
                        doc.accept_change(&direct(), &target).unwrap();
                    } else {
                        doc.reject_change(&direct(), &target).unwrap();
                    }
                    if expected.is_empty() {
                        let items = project_story(&doc, "body").unwrap();
                        let is_table =
                            |item: &CanonicalItem| matches!(item, CanonicalItem::Table { .. });
                        assert!(!items.iter().any(is_table), "{steps:?}");
                    } else {
                        let expected: Vec<_> = expected
                            .iter()
                            .map(|mark| mark.map(str::to_owned))
                            .collect();
                        assert_eq!(marks(&doc), expected, "{steps:?}");
                    }
                }
            }
        }
    }

    #[test]
    fn suggested_column_deletion_is_refused_without_a_change() {
        let doc = seed_table();
        let before = doc.encode_state_as_update_v1();
        for last in [0, 1] {
            let columns = TableRange::new(cell(0, 0), cell(1, last));
            assert!(doc.delete_column(&suggesting(), &columns).is_err());
        }
        assert_eq!(doc.encode_state_as_update_v1(), before);
    }

    #[test]
    fn suggested_table_deletion_keeps_the_mark_of_a_suggested_row() {
        let doc = seed_table();
        let bob = EditCtx::local("Bob", "2026-01-02T00:00:00Z").suggesting();
        let inserted = doc.insert_row(&bob, &cell(1, 0), true).unwrap();
        doc.delete_table(&suggesting(), &cell(0, 0).table())
            .unwrap();
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[2]["trPr"][TR_INS]["author"], "Bob");
        assert_eq!(rows[2]["trPr"][TR_DEL]["author"], "Ada");
        let insertion = crate::ChangeTarget::Revision(inserted.revision_ids[0].clone());
        doc.reject_change(&direct(), &insertion).unwrap();
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows.as_array().unwrap().len(), 2);
        assert_eq!(rows[1]["trPr"][TR_DEL]["author"], "Ada");
    }

    #[test]
    fn delete_column_removes_cell_stories_and_shrinks_grid() {
        let doc = seed_table();
        let receipt = doc
            .delete_column(&direct(), &TableRange::cell(cell(0, 1)))
            .unwrap();
        assert_eq!((receipt.rows, receipt.columns), (2, 1));
        assert_eq!(receipt.deleted_story_ids.len(), 2);
        assert!(matches!(
            doc.paragraphs("body:t0:r0c1"),
            Err(crate::EditError::StoryNotFound(_))
        ));
        let (_, grid, rows) = table_value(&doc);
        assert_eq!(grid.as_array().unwrap(), &[Value::from(2000)]);
        assert_eq!(rows[0]["cells"].as_array().unwrap().len(), 1);
        let blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
        let value = serde_json::to_value(blocks).unwrap();
        assert_eq!(value[0]["rows"][0]["cells"].as_array().unwrap().len(), 1);
    }

    #[test]
    fn insert_column_and_delete_row_keep_grid_and_stories_consistent() {
        let doc = seed_table();
        let inserted = doc.insert_column(&direct(), &cell(0, 0), false).unwrap();
        assert_eq!((inserted.rows, inserted.columns), (2, 3));
        assert_eq!(inserted.created_story_ids.len(), 2);
        assert!(
            inserted
                .created_story_ids
                .contains(&"body:t0:r0c2~71".to_owned())
        );
        assert!(
            inserted
                .created_story_ids
                .contains(&"body:t0:r1c2~71".to_owned())
        );
        let (_, grid, rows) = table_value(&doc);
        assert_eq!(grid.as_array().unwrap().len(), 3);
        assert_eq!(rows[0]["cells"].as_array().unwrap().len(), 3);

        let deleted = doc
            .delete_row(&direct(), &TableRange::cell(cell(1, 0)))
            .unwrap();
        assert_eq!((deleted.rows, deleted.columns), (1, 3));
        assert_eq!(deleted.deleted_story_ids.len(), 3);
        let blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
        let value = serde_json::to_value(blocks).unwrap();
        assert_eq!(value[0]["rows"].as_array().unwrap().len(), 1);
        assert_eq!(value[0]["rows"][0]["cells"].as_array().unwrap().len(), 3);
    }

    #[test]
    fn merge_then_split_updates_spans_and_cell_story_lifecycle() {
        let doc = seed_table();
        let range = TableRange::new(cell(0, 0), cell(1, 1));
        let merged = doc.merge_cells(&direct(), &range).unwrap();
        assert_eq!(merged.deleted_story_ids.len(), 3);
        assert_eq!(merged.changed_story_ids, ["body", "body:t0:r0c0"]);
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[0]["cells"].as_array().unwrap().len(), 1);
        assert_eq!(rows[1]["cells"].as_array().unwrap().len(), 0);
        assert_eq!(rows[0]["cells"][0]["tcPr"]["colspan"], 2);
        assert_eq!(rows[0]["cells"][0]["tcPr"]["rowspan"], 2);
        assert_eq!(doc.paragraphs("body:t0:r0c0").unwrap().len(), 4);

        let split = doc.split_cell(&direct(), &cell(0, 0)).unwrap();
        assert_eq!(split.created_story_ids.len(), 3);
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[0]["cells"].as_array().unwrap().len(), 2);
        assert_eq!(rows[1]["cells"].as_array().unwrap().len(), 2);
        for row in rows.as_array().unwrap() {
            for cell in row["cells"].as_array().unwrap() {
                assert_eq!(cell["tcPr"]["colspan"], 1);
                assert_eq!(cell["tcPr"]["rowspan"], 1);
            }
        }
        yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
    }

    #[test]
    fn set_table_properties_patches_width_type_and_justification() {
        let doc = seed_table();
        let at = TableLocator::new("body", 0);
        doc.set_table_properties(
            &direct(),
            &at,
            &HashMap::from([
                ("width".to_owned(), Any::Number(2500.0)),
                ("widthType".to_owned(), Any::from("pct")),
                ("justification".to_owned(), Any::from("center")),
            ]),
        )
        .unwrap();
        let (tbl_pr, _, _) = table_value(&doc);
        assert_eq!(tbl_pr["width"], 2500);
        assert_eq!(tbl_pr["widthType"], "pct");
        assert_eq!(tbl_pr["justification"], "center");
        doc.set_table_properties(
            &direct(),
            &at,
            &HashMap::from([
                ("width".to_owned(), Any::Null),
                ("widthType".to_owned(), Any::from("auto")),
                ("justification".to_owned(), Any::Null),
            ]),
        )
        .unwrap();
        let (tbl_pr, _, _) = table_value(&doc);
        assert_eq!(tbl_pr["width"], Value::Null);
        assert_eq!(tbl_pr["widthType"], "auto");
        assert_eq!(tbl_pr["justification"], Value::Null);
        assert!(
            doc.set_table_properties(
                &direct(),
                &at,
                &HashMap::from([("widthType".to_owned(), Any::from("wide")),])
            )
            .is_err()
        );
        assert!(
            doc.set_table_properties(
                &direct(),
                &at,
                &HashMap::from([("width".to_owned(), Any::Number(-1.0)),])
            )
            .is_err()
        );
        assert!(
            doc.set_table_properties(
                &direct(),
                &at,
                &HashMap::from([("width".to_owned(), Any::Number(2500.5)),])
            )
            .is_err()
        );
        let (tbl_pr, _, _) = table_value(&doc);
        assert_eq!(tbl_pr["width"], Value::Null);
        doc.set_table_properties(
            &direct(),
            &at,
            &HashMap::from([
                ("width".to_owned(), Any::Number(3000.0)),
                ("widthType".to_owned(), Any::from("dxa")),
            ]),
        )
        .unwrap();
        doc.set_table_properties(
            &direct(),
            &at,
            &HashMap::from([("widthType".to_owned(), Any::from("auto"))]),
        )
        .unwrap();
        let (tbl_pr, _, _) = table_value(&doc);
        assert_eq!(tbl_pr["width"], Value::Null);
        assert_eq!(tbl_pr["widthType"], "auto");
        assert!(
            doc.set_table_properties(
                &direct(),
                &at,
                &HashMap::from([("tableLayout".to_owned(), Any::from("wide")),])
            )
            .is_err()
        );
        assert!(
            doc.set_table_properties(
                &direct(),
                &at,
                &HashMap::from([("bidi".to_owned(), Any::from(true)),])
            )
            .is_err()
        );
        doc.set_table_properties(
            &direct(),
            &at,
            &HashMap::from([("tableLayout".to_owned(), Any::from("fixed"))]),
        )
        .unwrap();
        let (tbl_pr, _, _) = table_value(&doc);
        assert_eq!(tbl_pr["tableLayout"], "fixed");
    }

    #[test]
    fn set_row_height_sets_one_row_and_refuses_bad_input() {
        let doc = seed_table();
        doc.set_row_height(&direct(), &cell(0, 0), 720.0, "atLeast")
            .unwrap();
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[0]["trPr"]["height"].as_f64(), Some(720.0));
        assert_eq!(rows[0]["trPr"]["heightRule"], "atLeast");
        assert_eq!(rows[1]["trPr"]["height"].as_f64(), Some(360.0));
        assert!(rows[1]["trPr"].get("heightRule").is_none());
        doc.set_row_height(&direct(), &cell(0, 1), 400.0, "exact")
            .unwrap();
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[0]["trPr"]["height"].as_f64(), Some(400.0));
        assert_eq!(rows[0]["trPr"]["heightRule"], "exact");
        for (height, rule) in [
            (0.0, "atLeast"),
            (-1.0, "atLeast"),
            (f64::NAN, "atLeast"),
            (f64::INFINITY, "atLeast"),
            (720.0, "auto"),
        ] {
            assert!(
                doc.set_row_height(&direct(), &cell(0, 0), height, rule)
                    .is_err()
            );
        }
        assert!(
            doc.set_row_height(&direct(), &cell(99, 0), 720.0, "atLeast")
                .is_err()
        );
        let (_, _, rows) = table_value(&doc);
        assert_eq!(rows[0]["trPr"]["height"].as_f64(), Some(400.0));
    }

    #[test]
    fn set_column_widths_leaves_what_setting_each_column_does_in_one_update() {
        let (each, all) = (seed_table(), seed_table());
        let table = TableLocator::new("body", 0);
        let updates = std::rc::Rc::new(std::cell::Cell::new(0));
        let seen = updates.clone();
        let _observer = all
            .yrs_doc()
            .observe_update_v1(move |_, _| seen.set(seen.get() + 1))
            .unwrap();
        let columns = table_value(&all).1.as_array().unwrap().len();
        let widths: Vec<f64> = (0..columns).map(|column| 900.0 + column as f64).collect();
        for (column, width) in widths.iter().enumerate() {
            each.set_column_width(&direct(), &cell(0, column as u32), *width)
                .unwrap();
        }
        all.set_column_widths(&direct(), &table, &widths).unwrap();
        assert_eq!(updates.get(), 1);
        assert_eq!(table_value(&all), table_value(&each));
        all.set_column_widths(&direct(), &table, &widths).unwrap();
        assert_eq!(updates.get(), 1, "the same widths again");
        for bad in [vec![900.0; columns + 1], Vec::new()] {
            assert!(all.set_column_widths(&direct(), &table, &bad).is_err());
        }
        for bad in [0.0, f64::NAN] {
            let widths = vec![bad; columns];
            assert!(all.set_column_widths(&direct(), &table, &widths).is_err());
        }
        assert_eq!(updates.get(), 1);
        all.set_column_widths(&direct(), &table, &[700.0]).unwrap();
        let grid = table_value(&all).1;
        assert_eq!(grid[0].as_f64(), Some(700.0));
        assert_eq!(grid[1].as_f64(), Some(widths[1]));
    }

    #[test]
    fn widths_for_the_first_columns_leave_the_later_ones_as_they_are() {
        let row = "<w:tc><w:p/></w:tc>".repeat(3);
        let body = format!(
            "<w:tbl><w:tblPr><w:tblW w:w=\"4500\" w:type=\"dxa\"/></w:tblPr><w:tr>{row}</w:tr></w:tbl>"
        );
        let table = TableLocator::new("body", 0);
        for (stored, wide, unit, expected) in [
            (vec![], 4500.0, "dxa", [700, 1500, 1500]),
            (vec![1000.0, 2500.0], 4500.0, "dxa", [700, 2500, 1000]),
            (vec![1000.0, 2500.0], 3000.0, "dxa", [700, 2500, 1750]),
            (vec![1000.0, 2500.0, 400.0], 4500.0, "dxa", [700, 2500, 400]),
            (vec![1000.0, 2500.0], 5000.0, "pct", [700, 2500, 1750]),
            (vec![], 5000.0, "pct", [700, 3120, 3120]),
        ] {
            let doc = EditingDoc::new(74);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            {
                let mut txn = doc.transact_for(&direct());
                let (_, node, _) = table_at(&txn, &table).unwrap();
                let mut data = read_table(&node, &txn).unwrap();
                data.grid = stored.into_iter().map(Any::Number).collect();
                data.tbl_pr.insert("width".to_owned(), Any::Number(wide));
                data.tbl_pr.insert("widthType".to_owned(), Any::from(unit));
                write_table(&mut txn, &node, &data);
            }
            doc.set_column_widths(&direct(), &table, &[700.0]).unwrap();
            let value = table_value(&doc);
            assert_eq!(value.1, serde_json::json!(expected));
            for (column, width) in expected.into_iter().enumerate() {
                let cell = &value.2[0]["cells"][column];
                assert_eq!(cell["tcPr"]["width"], f64::from(width));
            }
        }
    }

    #[test]
    fn setting_column_widths_gives_skipped_columns_their_new_widths() {
        for (before, after, cells) in [(1, 0, 3), (0, 1, 3), (1, 1, 2), (0, 2, 2), (0, 0, 4)] {
            let doc = offset_table(before, after, cells);
            let table = TableLocator::new("body", 0);
            doc.set_column_widths(&direct(), &table, &[100.0, 200.0, 300.0, 400.0])
                .unwrap();
            let trailing = [0, 400, 700][after];
            assert_eq!(
                row_properties_xml(&doc, 1),
                offset_xml(before, after, 100, trailing)
            );
            for column in [0, 3] {
                doc.set_column_width(&direct(), &cell(0, column), 500.0)
                    .unwrap();
            }
            let trailing = [0, 500, 800][after];
            assert_eq!(
                row_properties_xml(&doc, 1),
                offset_xml(before, after, 500, trailing)
            );
        }
    }

    #[test]
    fn set_row_formats_changes_only_the_given_rows_and_properties() {
        let doc = seed_table();
        let table = TableLocator::new("body", 0);
        let set = |first, last, format: Value| {
            let format: RowFormat = serde_json::from_value(format).unwrap();
            doc.set_row_formats(&direct(), &table, &[(first, last, format)])
        };
        let before = table_value(&doc);
        set(
            1,
            1,
            serde_json::json!({"height": {"exact": 500}, "cantSplit": true}),
        )
        .unwrap();
        let (tbl_pr, grid, rows) = table_value(&doc);
        assert_eq!((&tbl_pr, &grid), (&before.0, &before.1));
        assert_eq!(rows[0], before.2[0]);
        assert_eq!(rows[1]["trPr"]["height"].as_f64(), Some(500.0));
        assert_eq!(rows[1]["trPr"]["heightRule"], "exact");
        assert_eq!(rows[1]["trPr"]["_originalFormatting"]["cantSplit"], true);
        set(0, 1, serde_json::json!({"height": "auto"})).unwrap();
        let (_, _, rows) = table_value(&doc);
        for row in rows.as_array().unwrap() {
            assert!(row["trPr"].get("height").is_none());
            assert!(row["trPr"].get("heightRule").is_none());
        }
        assert_eq!(rows[1]["trPr"]["_originalFormatting"]["cantSplit"], true);
        set(1, 1, serde_json::json!({"cantSplit": false})).unwrap();
        let (_, _, rows) = table_value(&doc);
        assert!(
            rows[1]["trPr"]["_originalFormatting"]
                .get("cantSplit")
                .is_none()
        );
        for (first, last, format) in [
            (0, 99, serde_json::json!({"cantSplit": true})),
            (1, 0, serde_json::json!({"cantSplit": true})),
            (0, 0, serde_json::json!({"height": {"atLeast": 0}})),
        ] {
            assert!(set(first, last, format).is_err());
        }
        assert_eq!(table_value(&doc).2, rows);
        let split = RowFormat {
            height: None,
            cant_split: Some(true),
        };
        assert!(
            doc.set_row_formats(&direct(), &table, &[(0, 0, split.clone()), (9, 9, split)])
                .is_err()
        );
        assert_eq!(table_value(&doc).2, rows);
        let version = doc.yrs_doc().transact().state_vector();
        set(
            1,
            1,
            serde_json::json!({"height": "auto", "cantSplit": false}),
        )
        .unwrap();
        assert_eq!(doc.yrs_doc().transact().state_vector(), version);
    }

    #[test]
    fn set_table_header_rows_marks_only_the_leading_rows() {
        let doc = seed_table();
        let table = TableLocator::new("body", 0);
        let headers = |doc: &EditingDoc| {
            let (_, _, rows) = table_value(doc);
            [0, 1].map(|row: usize| rows[row]["trPr"]["isHeader"] == true)
        };
        doc.set_table_header_rows(&direct(), &table, 1).unwrap();
        assert_eq!(headers(&doc), [true, false]);
        let state = doc.encode_state_as_update_v1();
        doc.set_table_header_rows(&direct(), &table, 1).unwrap();
        assert_eq!(doc.encode_state_as_update_v1(), state);
        doc.set_table_header_rows(&direct(), &table, 2).unwrap();
        assert_eq!(headers(&doc), [true, true]);
        assert!(doc.set_table_header_rows(&direct(), &table, 3).is_err());
        doc.set_table_header_rows(&direct(), &table, 0).unwrap();
        assert_eq!(headers(&doc), [false, false]);

        doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(1, 0)))
            .unwrap();
        doc.set_table_header_rows(&direct(), &table, 1).unwrap();
        assert_eq!(headers(&doc), [true, true]);
        doc.set_table_header_rows(&direct(), &table, 0).unwrap();
        assert_eq!(headers(&doc), [false, false]);
    }

    #[test]
    fn set_table_header_rows_keeps_a_colleagues_table_properties() {
        let baseline = seed_table();
        let state = baseline.encode_state_as_update_v1();
        let table = TableLocator::new("body", 0);
        for (rows_id, props_id) in [(72, 99), (99, 72)] {
            let rows_peer = EditingDoc::new(rows_id);
            rows_peer.apply_update_v1(&state).unwrap();
            let props_peer = EditingDoc::new(props_id);
            props_peer.apply_update_v1(&state).unwrap();
            rows_peer
                .set_table_header_rows(&direct(), &table, 1)
                .unwrap();
            props_peer
                .set_table_properties(
                    &direct(),
                    &table,
                    &HashMap::from([("justification".to_owned(), Any::from("center"))]),
                )
                .unwrap();
            let from_rows = rows_peer.encode_state_as_update_v1();
            let from_props = props_peer.encode_state_as_update_v1();
            rows_peer.apply_update_v1(&from_props).unwrap();
            props_peer.apply_update_v1(&from_rows).unwrap();
            for doc in [&rows_peer, &props_peer] {
                let (tbl_pr, _, rows) = table_value(doc);
                assert_eq!(tbl_pr["justification"], "center");
                assert_eq!(rows[0]["trPr"]["isHeader"], true);
            }
        }
    }

    type TableCommand = fn(&EditingDoc, &EditCtx, &TableLocator) -> OpResult<TableReceipt>;

    fn first(held: &TableLocator) -> CellLoc {
        CellLoc::new(held.story.clone(), held.table_index, 0, 0)
    }

    fn first_cell(held: &TableLocator) -> TableRange {
        TableRange::cell(first(held))
    }

    const EVERY_TABLE_COMMAND: [(&str, TableCommand); 19] = [
        ("insert_row", |doc, ctx, held| {
            doc.insert_row(ctx, &first(held), true)
        }),
        ("insert_column", |doc, ctx, held| {
            doc.insert_column(ctx, &first(held), true)
        }),
        ("delete_row", |doc, ctx, held| {
            doc.delete_row(ctx, &first_cell(held))
        }),
        ("delete_column", |doc, ctx, held| {
            doc.delete_column(ctx, &first_cell(held))
        }),
        ("delete_table", |doc, ctx, held| doc.delete_table(ctx, held)),
        ("merge_cells", |doc, ctx, held| {
            let second = CellLoc::new(held.story.clone(), held.table_index, 0, 1);
            doc.merge_cells(ctx, &TableRange::new(first(held), second))
        }),
        ("split_cell_grid", |doc, ctx, held| {
            doc.split_cell_grid(ctx, &first(held), Some(2), Some(1))
        }),
        ("set_cell_shading", |doc, ctx, held| {
            doc.set_cell_shading(ctx, &first_cell(held), Some("FF0000"))
        }),
        ("set_cell_text_format", |doc, ctx, held| {
            let turned = HashMap::from([("textDirection".to_owned(), Any::from("btLr"))]);
            doc.set_cell_text_format(ctx, &first_cell(held), &turned)
        }),
        ("set_cell_borders", |doc, ctx, held| {
            let top = HashMap::from([("top".to_owned(), line("FF0000"))]);
            doc.set_cell_borders(ctx, &first_cell(held), &top)
        }),
        ("set_column_width", |doc, ctx, held| {
            doc.set_column_width(ctx, &first(held), 1234.0)
        }),
        ("set_column_widths", |doc, ctx, held| {
            doc.set_column_widths(ctx, held, &[1234.0, 2345.0])
        }),
        ("set_row_height", |doc, ctx, held| {
            doc.set_row_height(ctx, &first(held), 500.0, "exact")
        }),
        ("set_row_formats", |doc, ctx, held| {
            let format = RowFormat {
                height: Some(RowHeight::Exact(500.0)),
                cant_split: Some(true),
            };
            doc.set_row_formats(ctx, held, &[(0, 0, format)])
        }),
        ("set_table_header_rows", |doc, ctx, held| {
            doc.set_table_header_rows(ctx, held, 1)
        }),
        ("reorder_rows", |doc, ctx, held| {
            doc.reorder_rows(ctx, held, &[1, 0])
        }),
        ("set_table_width", |doc, ctx, held| {
            doc.set_table_width(ctx, held, 3210.0)
        }),
        ("fit_table_columns", |doc, ctx, held| {
            doc.fit_table_columns(ctx, held, &[300.0, 400.0])
        }),
        ("set_table_properties", |doc, ctx, held| {
            let centred = HashMap::from([("justification".to_owned(), Any::from("center"))]);
            doc.set_table_properties(ctx, held, &centred)
        }),
    ];

    /// A table of two rows and two columns in a content control of the body with this `lock`.
    fn held_table(lock: &str) -> (EditingDoc, TableLocator) {
        let doc = seed_table();
        doc.create_story("body:sdt0", "", "Normal", "left").unwrap();
        let held = doc
            .insert_table(&direct(), Position::new("body:sdt0", 0), 2, 2)
            .unwrap()
            .table;
        doc.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 0,
                kind: "blockSdt".to_owned(),
                payload: vec![
                    ("story".to_owned(), Any::from("body:sdt0")),
                    ("lock".to_owned(), Any::from(lock)),
                ],
                attrs: Default::default(),
            }],
            &direct(),
        )
        .unwrap();
        (doc, held)
    }

    /// Another person locks the contents of the control in the body.
    fn lock_contents(doc: &EditingDoc) {
        let peer = EditingDoc::new(72);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        {
            let mut txn = peer.transact_for(&direct());
            let control = story_ref(&txn, "body")
                .unwrap()
                .diff(&txn, YChange::identity)
                .into_iter()
                .find_map(|part| match part.insert {
                    Out::YMap(map)
                        if map_string(&map, &txn, KIND_KEY).as_deref() == Some("blockSdt") =>
                    {
                        Some(map)
                    }
                    _ => None,
                })
                .unwrap();
            control.insert(&mut txn, "lock", "contentLocked");
        }
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
    }

    fn rows_of(doc: &EditingDoc, held: &TableLocator) -> usize {
        match &doc.table_payload(held).unwrap()["rows"] {
            Any::Array(rows) => rows.len(),
            _ => panic!("rows"),
        }
    }

    #[test]
    fn every_table_command_refuses_a_table_in_a_locked_control() {
        for (name, command) in EVERY_TABLE_COMMAND {
            for (lock, refused) in [
                ("contentLocked", true),
                ("sdtContentLocked", true),
                ("sdtLocked", false),
            ] {
                let (doc, held) = held_table(lock);
                let state = doc.encode_state_as_update_v1();
                if refused {
                    let result = command(&doc, &suggesting(), &held);
                    assert!(result.is_err(), "{name} {lock} suggesting");
                }
                match command(&doc, &direct(), &held) {
                    Err(OpError::LockedSdt) => assert!(refused, "{name} {lock}"),
                    result => assert!(!refused && result.is_ok(), "{name} {lock}: {result:?}"),
                }
                let same = doc.encode_state_as_update_v1() == state;
                assert_eq!(same, refused, "{name} {lock}");
            }
        }
    }

    #[test]
    fn every_table_command_changes_a_table_in_an_open_field_of_a_locked_control() {
        for (name, command) in EVERY_TABLE_COMMAND {
            let (doc, held) = held_table("unlocked");
            doc.create_story("body:sdt1", "", "Normal", "left").unwrap();
            let mut moved = None;
            {
                let mut txn = doc.transact_for(&direct());
                let body = story_ref(&txn, "body").unwrap();
                let (mut at, mut offset) = (0, 0);
                for part in body.diff(&txn, YChange::identity) {
                    if let Out::YMap(map) = &part.insert
                        && map_string(map, &txn, KIND_KEY).as_deref() == Some("blockSdt")
                    {
                        (at, moved) = (offset, map_string(map, &txn, "story"));
                    }
                    offset += out_len(&part.insert);
                }
                body.remove_range(&mut txn, at, 1);
            }
            for (story, child, lock) in [
                ("body:sdt1", moved.unwrap(), "unlocked"),
                ("body", "body:sdt1".to_owned(), "contentLocked"),
            ] {
                let payload = [("story", child.as_str()), ("lock", lock)];
                let embed = RawOp::InsertEmbed {
                    index: 0,
                    kind: "blockSdt".to_owned(),
                    payload: payload
                        .map(|(key, value)| (key.to_owned(), Any::from(value)))
                        .into(),
                    attrs: Default::default(),
                };
                doc.apply_raw_ops(story, vec![embed], &direct()).unwrap();
            }
            let state = doc.encode_state_as_update_v1();
            command(&doc, &direct(), &held).unwrap_or_else(|error| panic!("{name}: {error}"));
            assert!(doc.encode_state_as_update_v1() != state, "{name}");
        }
    }

    #[test]
    fn a_locked_control_leaves_undo_and_the_answers_to_changes_as_they_are() {
        let (doc, held) = held_table("sdtLocked");
        let mut undo = doc.undo_manager();
        doc.insert_row(&direct(), &first(&held), true).unwrap();
        lock_contents(&doc);
        assert!(doc.insert_row(&direct(), &first(&held), true).is_err());
        assert!(undo.undo());
        assert_eq!(rows_of(&doc, &held), 2);
        assert!(undo.redo());
        assert_eq!(rows_of(&doc, &held), 3);

        for (accept, inserted, deleted) in [(true, 3, 1), (false, 2, 2)] {
            for (insert, rows) in [(true, inserted), (false, deleted)] {
                let (doc, held) = held_table("sdtLocked");
                let change = if insert {
                    doc.insert_row(&suggesting(), &first(&held), true)
                } else {
                    doc.delete_row(&suggesting(), &first_cell(&held))
                };
                let id = change.unwrap().revision_ids[0].clone();
                lock_contents(&doc);
                let target = crate::ChangeTarget::Revision(id);
                if accept {
                    doc.accept_change(&direct(), &target).unwrap();
                } else {
                    doc.reject_change(&direct(), &target).unwrap();
                }
                assert_eq!(rows_of(&doc, &held), rows, "{accept} {insert}");
            }
        }
    }

    #[test]
    fn set_table_properties_does_not_rewrite_rows_or_grid() {
        let baseline = seed_table();
        let state = baseline.encode_state_as_update_v1();
        let rows_peer = EditingDoc::new(72);
        rows_peer.apply_update_v1(&state).unwrap();
        let props_peer = EditingDoc::new(99);
        props_peer.apply_update_v1(&state).unwrap();
        rows_peer
            .set_cell_borders(
                &direct(),
                &TableRange::cell(cell(0, 0)),
                &HashMap::from([("top".to_owned(), line("FF0000"))]),
            )
            .unwrap();
        rows_peer
            .set_column_width(&direct(), &cell(0, 0), 2400.0)
            .unwrap();
        props_peer
            .set_table_properties(
                &direct(),
                &TableLocator::new("body", 0),
                &HashMap::from([("justification".to_owned(), Any::from("center"))]),
            )
            .unwrap();
        let from_rows = rows_peer.encode_state_as_update_v1();
        let from_props = props_peer.encode_state_as_update_v1();
        rows_peer.apply_update_v1(&from_props).unwrap();
        props_peer.apply_update_v1(&from_rows).unwrap();
        for doc in [&rows_peer, &props_peer] {
            let (tbl_pr, grid, rows) = table_value(doc);
            assert_eq!(tbl_pr["justification"], "center");
            assert_eq!(grid[0], 2400);
            assert_eq!(
                rows[0]["cells"][0]["tcPr"]["borders"]["top"]["color"]["rgb"],
                "FF0000"
            );
        }
    }

    #[test]
    fn split_cell_grid_subdivides_an_ordinary_cell_and_adjusts_neighbors() {
        let doc = seed_table();
        let split = doc
            .split_cell_grid(&direct(), &cell(0, 0), Some(1), Some(2))
            .unwrap();
        assert_eq!((split.rows, split.columns), (2, 3));
        assert_eq!(split.created_story_ids.len(), 1);

        let (_, grid, rows) = table_value(&doc);
        assert_eq!(
            grid.as_array().unwrap(),
            &[Value::from(1000), Value::from(1000), Value::from(2000)]
        );
        assert_eq!(rows[0]["cells"].as_array().unwrap().len(), 3);
        assert_eq!(rows[1]["cells"].as_array().unwrap().len(), 2);
        assert_eq!(rows[1]["cells"][0]["tcPr"]["colspan"], 2);
        yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
    }

    #[test]
    fn splitting_a_merged_cell_further_keeps_the_borders_of_the_other_rows() {
        let row = "<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>";
        let body = format!(
            "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid>{}</w:tbl>",
            r#"<w:gridCol w:w="1000"/><w:gridCol w:w="3000"/><w:gridCol w:w="5000"/>"#,
            row.repeat(3)
        );
        let doc = EditingDoc::new(75);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(1, 1)))
            .unwrap();
        let split = doc
            .split_cell_grid(&direct(), &cell(0, 0), Some(3), Some(3))
            .unwrap();
        assert_eq!((split.rows, split.columns), (4, 4));
        let (_, grid, rows) = table_value(&doc);
        assert_eq!(grid, serde_json::json!([1000, 1500, 1500, 5000]));
        let spans = |row: usize, key: &str| -> Vec<Value> {
            let cells = rows[row]["cells"].as_array().unwrap().iter();
            cells.map(|cell| cell["tcPr"][key].clone()).collect()
        };
        assert_eq!(spans(3, "colspan"), [1, 2, 1]);
        assert_eq!(spans(0, "rowspan"), [1, 1, 1, 1]);
        assert_eq!(spans(1, "rowspan"), [1, 1, 1, 2]);
        yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
    }

    fn row_source_attributes(doc: &EditingDoc) -> Vec<Option<Value>> {
        let payload = doc.table_payload(&TableLocator::new("body", 0)).unwrap();
        let rows = serde_json::to_value(&payload["rows"]).unwrap();
        rows.as_array()
            .unwrap()
            .iter()
            .map(|row| row["trPr"].get("_extraAttributes").cloned())
            .collect()
    }

    #[test]
    fn synthesized_rows_do_not_repeat_source_row_attributes() {
        let body = concat!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#,
            r#"<w:tr w14:paraId="11111111" w14:textId="77777777" w:rsidR="00AA00BB">"#,
            "<w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        );
        let bytes = crate::seed::fixture::Package::new(body).bytes();
        let doc = EditingDoc::new(74);
        crate::seed_from_docx(&doc, &bytes).unwrap();
        let source = row_source_attributes(&doc).remove(0).unwrap();
        assert!(source.to_string().contains("w14:paraId"));

        doc.split_cell_grid(&direct(), &cell(0, 0), Some(3), Some(1))
            .unwrap();
        doc.insert_row(&direct(), &cell(0, 0), true).unwrap();

        let rows = row_source_attributes(&doc);
        assert_eq!(rows.len(), 4);
        assert_eq!(rows[0].as_ref(), Some(&source));
        assert!(rows[1..].iter().all(Option::is_none), "{rows:?}");
        let para_ids = rows
            .iter()
            .flatten()
            .flat_map(|attributes| attributes.as_array().unwrap())
            .filter(|attribute| attribute["name"] == "w14:paraId")
            .count();
        assert_eq!(para_ids, 1);
    }

    #[test]
    fn a_no_wrap_that_is_off_is_not_stored_when_a_file_is_opened() {
        let by = r#"w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z""#;
        let open = |off: &str| {
            let width = r#"<w:tcW w:w="2000" w:type="dxa"/>"#;
            let change = |before: &str| {
                format!("{width}<w:tcPrChange {by}><w:tcPr>{off}{before}</w:tcPr></w:tcPrChange>")
            };
            let cells = [
                off.to_owned(),
                format!(r#"{width}{off}<w:vAlign w:val="center"/>"#),
                change(""),
                change(r#"<w:vAlign w:val="bottom"/>"#),
            ]
            .map(|properties| format!("<w:tc><w:tcPr>{properties}</w:tcPr><w:p/></w:tc>"));
            let body = format!(
                "<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid><w:tr>{}</w:tr></w:tbl>",
                r#"<w:gridCol w:w="2000"/>"#.repeat(4),
                cells.concat()
            );
            let doc = EditingDoc::new(78);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            table_value(&doc)
        };
        assert_eq!(open(r#"<w:noWrap w:val="0"/>"#), open(""));
    }

    #[test]
    fn a_cleared_and_a_pasted_cell_follow_the_no_wrap_of_the_table_style() {
        let body = r#"<w:tbl><w:tblPr><w:tblStyle w:val="Look"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>"#;
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="Look"><w:name w:val="Look"/><w:tcPr><w:noWrap/></w:tcPr></w:style></w:styles>"#;
        let doc = EditingDoc::new(83);
        let package = crate::seed::fixture::Package::new(body).styles(styles);
        crate::seed_from_docx(&doc, &package.bytes()).unwrap();
        let follows = |table: u32| {
            doc.style_no_wrap(&CellLoc::new("body", table, 0, 0))
                .unwrap()
        };
        assert!(!follows(0));

        let mut fragment = fragment_table(vec![fragment_cell("A")]);
        fragment["tblPr"] = serde_json::json!({ "styleId": "Look" });
        fragment["rows"][0]["cells"][0]["tcPr"] =
            serde_json::json!({ "noWrap": false, "_sourceCellStory": "body:t0:r0c0" });
        doc.insert_table_fragment(&direct(), Position::new("body", 1), &fragment)
            .unwrap();
        assert_eq!([follows(0), follows(1)], [false, true]);

        let clear = HashMap::from([("noWrap".to_owned(), Any::Null)]);
        doc.set_cell_text_format(&direct(), &TableRange::cell(cell(0, 0)), &clear)
            .unwrap();
        assert!(follows(0));

        let cleared = table_value(&doc);
        let off = HashMap::from([("noWrap".to_owned(), Any::Bool(false))]);
        doc.set_cell_text_format(&direct(), &TableRange::cell(cell(0, 0)), &off)
            .unwrap();
        assert_ne!(table_value(&doc), cleared);
        doc.set_cell_text_format(&direct(), &TableRange::cell(cell(0, 0)), &clear)
            .unwrap();
        assert_eq!(table_value(&doc), cleared);
    }

    #[test]
    fn one_cell_margin_leaves_the_others_to_the_table() {
        let side = |name: &str, width: u32| format!(r#"<w:{name} w:w="{width}" w:type="dxa"/>"#);
        let body = format!(
            "<w:tbl><w:tblPr><w:tblCellMar>{}{}</w:tblCellMar></w:tblPr><w:tblGrid>{}</w:tblGrid><w:tr>{}{}</w:tr></w:tbl>",
            side("left", 108),
            side("right", 108),
            r#"<w:gridCol w:w="2000"/>"#.repeat(2),
            "<w:tc><w:tcPr/><w:p/></w:tc>",
            format_args!(
                "<w:tc><w:tcPr><w:tcMar>{}</w:tcMar></w:tcPr><w:p/></w:tc>",
                side("left", 240)
            ),
        );
        let doc = EditingDoc::new(79);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let row = TableRange {
            anchor: cell(0, 0),
            head: cell(0, 1),
        };
        let set = |margins: &str| {
            let patch = HashMap::from([("margins".to_owned(), Any::from_json(margins).unwrap())]);
            doc.set_cell_text_format(&direct(), &row, &patch).unwrap();
            let rows = table_value(&doc).2;
            [0, 1].map(|column| rows[0]["cells"][column]["tcPr"]["margins"].clone())
        };
        let [plain, own] = set(r#"{"top":200}"#);
        assert_eq!(plain, serde_json::json!({"top": 200}));
        assert_eq!(own, serde_json::json!({"top": 200, "left": 240}));
        let [plain, own] = set(r#"{"top":null}"#);
        assert_eq!(plain, Value::Null);
        assert_eq!(own, serde_json::json!({"left": 240}));
    }

    #[test]
    fn a_cell_margin_equal_to_the_one_of_the_table_stays_beside_a_row_margin() {
        let left = |width: u32| {
            format!(r#"<w:tblCellMar><w:left w:w="{width}" w:type="dxa"/></w:tblCellMar>"#)
        };
        let body = format!(
            r#"<w:tbl><w:tblPr>{}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tblPrEx>{}</w:tblPrEx><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>"#,
            left(108),
            left(240),
        );
        let doc = EditingDoc::new(80);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        for margins in [r#"{"left":108}"#, r#"{"top":80}"#] {
            let patch = HashMap::from([("margins".to_owned(), Any::from_json(margins).unwrap())]);
            doc.set_cell_text_format(&direct(), &TableRange::cell(cell(0, 0)), &patch)
                .unwrap();
        }
        assert_eq!(
            table_value(&doc).2[0]["cells"][0]["tcPr"]["margins"],
            serde_json::json!({"left": 108, "top": 80})
        );
    }

    #[test]
    fn cell_margins_merge_side_by_side_in_every_selected_cell() {
        let doc = seed_table();
        let set = |range: &TableRange, margins: &str| {
            let patch = HashMap::from([("margins".to_owned(), Any::from_json(margins).unwrap())]);
            doc.set_cell_text_format(&direct(), range, &patch).unwrap();
        };
        let margins = |row: usize, column: usize| {
            let txn = doc.yrs_doc().transact();
            let (_, table, _) = table_at(&txn, &cell(row as u32, column as u32).table()).unwrap();
            let data = read_table(&table, &txn).unwrap();
            data.rows[row].cells[column].tc_pr.get("margins").cloned()
        };
        let json = |text: &str| Some(Any::from_json(text).unwrap());
        set(&TableRange::cell(cell(0, 0)), r#"{"left":300}"#);
        let row = TableRange {
            anchor: cell(0, 0),
            head: cell(0, 1),
        };
        set(&row, r#"{"top":200}"#);
        assert_eq!(margins(0, 0), json(r#"{"left":300,"top":200}"#));
        assert_eq!(margins(0, 1), json(r#"{"top":200}"#));
        set(&row, r#"{"top":null}"#);
        assert_eq!(margins(0, 0), json(r#"{"left":300}"#));
        assert_eq!(margins(0, 1), None);
    }

    #[test]
    fn the_same_cell_margins_and_no_wrap_again_write_nothing() {
        let doc = seed_table();
        let range = TableRange {
            anchor: cell(0, 0),
            head: cell(1, 1),
        };
        let writes = |key: &str, value: &str| {
            let before = doc.encode_state_vector_v1();
            let patch = HashMap::from([(key.to_owned(), Any::from_json(value).unwrap())]);
            doc.set_cell_text_format(&direct(), &range, &patch).unwrap();
            before != doc.encode_state_vector_v1()
        };
        assert!(!writes("noWrap", "false"));
        assert!(writes("noWrap", "true"));
        assert!(!writes("noWrap", "true"));
        assert!(writes("noWrap", "false"));
        assert!(!writes("noWrap", "false"));

        assert!(!writes("margins", r#"{"top":null}"#));
        assert!(writes("margins", r#"{"top":100,"left":50}"#));
        assert!(!writes("margins", r#"{"top":100}"#));
        assert!(writes("margins", r#"{"top":null}"#));
        assert!(!writes("margins", r#"{"top":null,"left":50}"#));
    }

    #[test]
    fn the_same_cell_formatting_again_writes_nothing() {
        let doc = seed_table();
        let range = TableRange {
            anchor: cell(0, 0),
            head: cell(1, 1),
        };
        let turn = |value: Any| {
            let before = doc.encode_state_vector_v1();
            let patch = HashMap::from([("textDirection".to_owned(), value)]);
            doc.set_cell_text_format(&direct(), &range, &patch).unwrap();
            before != doc.encode_state_vector_v1()
        };
        assert!(!turn(Any::Null));
        assert!(turn(Any::from("btLr")));
        assert!(!turn(Any::from("btLr")));
        assert!(turn(Any::from("tbRl")));
        assert!(turn(Any::Null));
        assert!(!turn(Any::Null));

        let one = TableRange::cell(cell(1, 0));
        let shade = |range: &TableRange, color: &str| {
            let before = doc.encode_state_vector_v1();
            doc.set_cell_shading(&direct(), range, Some(color)).unwrap();
            before != doc.encode_state_vector_v1()
        };
        assert!(shade(&one, "#AABBCC"));
        assert!(!shade(&one, "AABBCC"));
        assert!(shade(&range, "AABBCC"));
        assert!(!shade(&range, "AABBCC"));
    }

    #[test]
    fn cell_formatting_borders_and_width_are_authored_in_tcpr_and_grid() {
        let doc = seed_table();
        let range = TableRange::cell(cell(0, 0));
        doc.set_cell_shading(&direct(), &range, Some("#AABBCC"))
            .unwrap();
        doc.set_cell_text_format(
            &direct(),
            &range,
            &HashMap::from([
                ("verticalAlign".to_owned(), Any::from("center")),
                ("textDirection".to_owned(), Any::from("tbRl")),
            ]),
        )
        .unwrap();
        doc.set_cell_borders(
            &direct(),
            &range,
            &HashMap::from([
                (
                    "top".to_owned(),
                    Any::from_json(r#"{"style":"single","size":4,"color":{"rgb":"000000"}}"#)
                        .unwrap(),
                ),
                (
                    "right".to_owned(),
                    Any::from_json(r#"{"style":"single","size":4,"color":{"rgb":"000000"}}"#)
                        .unwrap(),
                ),
            ]),
        )
        .unwrap();
        doc.set_column_width(&direct(), &cell(0, 0), 2400.0)
            .unwrap();
        doc.set_table_width(&direct(), &TableLocator::new("body", 0), 5000.0)
            .unwrap();
        let (tbl_pr, grid, rows) = table_value(&doc);
        let tc_pr = &rows[0]["cells"][0]["tcPr"];
        assert_eq!(tc_pr["backgroundColor"], "AABBCC");
        assert_eq!(tc_pr["verticalAlign"], "center");
        assert_eq!(tc_pr["textDirection"], "tbRl");
        assert_eq!(tc_pr["borders"]["top"]["style"], "single");
        assert_eq!(
            rows[0]["cells"][1]["tcPr"]["borders"]["left"]["style"],
            "single"
        );
        assert_eq!(tc_pr["width"], 2400);
        assert_eq!(grid[0], 2400);
        assert_eq!(tbl_pr["width"], 5000);
        assert_eq!(tbl_pr["widthType"], "dxa");
    }

    fn line(color: &str) -> Any {
        Any::from_json(&format!(
            r#"{{"style":"single","size":4,"color":{{"rgb":"{color}"}}}}"#
        ))
        .unwrap()
    }

    fn cleared() -> Any {
        Any::from_json(r#"{"style":"none","size":0,"color":{"rgb":"000000"}}"#).unwrap()
    }

    fn sides(names: &[&str], value: &Any) -> HashMap<String, Any> {
        names
            .iter()
            .map(|name| ((*name).to_owned(), value.clone()))
            .collect()
    }

    /// The six-, four- and two-key payloads the border toolbar actually sends.
    const ALL: &[&str] = &["top", "bottom", "left", "right", "insideH", "insideV"];
    const OUTSIDE: &[&str] = &["top", "bottom", "left", "right"];
    const INSIDE: &[&str] = &["insideH", "insideV"];

    fn whole_table() -> TableRange {
        TableRange::new(cell(0, 0), cell(1, 1))
    }

    fn grid_table() -> EditingDoc {
        let doc = seed_table();
        doc.set_cell_borders(&direct(), &whole_table(), &sides(ALL, &line("000000")))
            .unwrap();
        doc
    }

    /// Every cell's four physical edge styles, `None` where unauthored.
    fn edges(doc: &EditingDoc, row: usize, column: usize) -> [Option<String>; 4] {
        let (_, _, rows) = table_value(doc);
        let borders = &rows[row]["cells"][column]["tcPr"]["borders"];
        ["top", "bottom", "left", "right"].map(|side| {
            borders[side]["style"]
                .as_str()
                .filter(|style| *style != "none")
                .map(str::to_owned)
        })
    }

    fn authored(styles: [&str; 4]) -> [Option<String>; 4] {
        styles.map(|style| Some(style.to_owned()))
    }

    /// Painted table-border rules as `(x1, y1, x2, y2, color)` page pixels.
    fn rules(doc: &EditingDoc) -> Vec<(f64, f64, f64, f64, String)> {
        use docx_layout::display_list::{LineRole, Primitive};
        use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
        use docx_layout::types::{Input, LayoutOptions, MeasuredBlock, PageMargins, Size};

        let mut blocks = yrs_doc_to_layout_blocks(doc, "body", &RenderEnv::default()).unwrap();
        let measures = measure_blocks(&mut blocks, 600.0, &MeasurementConfig::default()).unwrap();
        let mut input = Input {
            measured: blocks
                .into_iter()
                .zip(measures)
                .map(|(block, measure)| MeasuredBlock { block, measure })
                .collect(),
            options: LayoutOptions {
                page_size: Some(Size {
                    w: 816.0,
                    h: 1056.0,
                }),
                margins: Some(PageMargins {
                    top: 96.0,
                    right: 108.0,
                    bottom: 96.0,
                    left: 108.0,
                    header: None,
                    footer: None,
                }),
                ..LayoutOptions::default()
            },
        };
        let layout = docx_layout::compute_layout_input(&mut input).unwrap();
        let display_list = docx_layout::build_display_list(&input, &layout).unwrap();
        let number = |value: &serde_json::Number| value.as_f64().unwrap();
        display_list.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Line(l) if l.role == Some(LineRole::TableBorder) => Some((
                    number(&l.x1),
                    number(&l.y1),
                    number(&l.x2),
                    number(&l.y2),
                    l.color.clone(),
                )),
                _ => None,
            })
            .collect()
    }

    /// `(horizontal, vertical)` painted rule segments.
    fn rule_counts(doc: &EditingDoc) -> (usize, usize) {
        let painted = rules(doc);
        (
            painted.iter().filter(|rule| rule.1 == rule.3).count(),
            painted.iter().filter(|rule| rule.0 == rule.2).count(),
        )
    }

    #[test]
    fn border_all_authors_four_physical_edges_and_no_inside_keys() {
        let doc = grid_table();
        let (_, _, rows) = table_value(&doc);
        for row in 0..2 {
            for column in 0..2 {
                assert_eq!(edges(&doc, row, column), authored(["single"; 4]));
                let borders = &rows[row]["cells"][column]["tcPr"]["borders"];
                assert!(borders["insideH"].is_null(), "insideH reached a cell");
                assert!(borders["insideV"].is_null(), "insideV reached a cell");
            }
        }
        assert_eq!(rule_counts(&doc), (6, 6));
    }

    /// The painted rules that are neither horizontal nor vertical.
    fn slanted(doc: &EditingDoc) -> Vec<(f64, f64, f64, f64, String)> {
        rules(doc)
            .into_iter()
            .filter(|rule| rule.0 != rule.2 && rule.1 != rule.3)
            .collect()
    }

    #[test]
    fn diagonal_borders_stay_in_the_cell_and_paint_corner_to_corner() {
        let doc = grid_table();
        let first = TableRange::cell(cell(0, 0));
        for (side, falls_right) in [("tl2br", true), ("tr2bl", false)] {
            doc.set_cell_borders(&direct(), &first, &sides(&[side], &line("FF0000")))
                .unwrap();
            let (_, _, rows) = table_value(&doc);
            assert_eq!(
                rows[0]["cells"][0]["tcPr"]["borders"][side]["style"],
                "single"
            );
            for (row, column) in [(0, 1), (1, 0), (1, 1)] {
                assert!(rows[row]["cells"][column]["tcPr"]["borders"][side].is_null());
            }
            let painted = slanted(&doc);
            assert_eq!(painted.len(), 1, "{painted:?}");
            assert!(painted[0].1 < painted[0].3);
            assert_eq!(painted[0].0 < painted[0].2, falls_right);
            assert_eq!(rule_counts(&doc), (6, 6));
            doc.set_cell_borders(&direct(), &first, &sides(&[side], &Any::Null))
                .unwrap();
            assert!(slanted(&doc).is_empty());
        }
    }

    #[test]
    fn a_diagonal_survives_other_border_and_shading_changes() {
        let doc = grid_table();
        let first = TableRange::cell(cell(0, 0));
        doc.set_cell_borders(&direct(), &first, &sides(&["tl2br"], &line("FF0000")))
            .unwrap();
        let before = slanted(&doc);
        assert_eq!(before.len(), 1);
        doc.set_cell_borders(&direct(), &whole_table(), &sides(ALL, &line("0000FF")))
            .unwrap();
        doc.set_cell_shading(&direct(), &first, Some("AABBCC"))
            .unwrap();
        assert_eq!(slanted(&doc), before);
    }

    #[test]
    fn a_cell_added_beside_a_diagonal_has_the_other_sides_only() {
        let first = TableRange::cell(cell(0, 0));
        for (edit, added) in [
            ("row below", (1, 0)),
            ("row above", (0, 0)),
            ("column", (0, 1)),
            ("split", (0, 1)),
        ] {
            let doc = grid_table();
            let both = sides(&["tl2br", "tr2bl"], &line("FF0000"));
            doc.set_cell_borders(&direct(), &first, &both).unwrap();
            let receipt = match edit {
                "row below" => doc.insert_row(&direct(), &cell(0, 0), true),
                "row above" => doc.insert_row(&direct(), &cell(0, 0), false),
                "column" => doc.insert_column(&direct(), &cell(0, 0), true),
                _ => doc.split_cell_grid(&direct(), &cell(0, 0), Some(2), Some(2)),
            };
            receipt.unwrap();
            let (_, _, rows) = table_value(&doc);
            let crossed = rows
                .as_array()
                .unwrap()
                .iter()
                .flat_map(|row| row["cells"].as_array().unwrap())
                .map(|cell| &cell["tcPr"]["borders"])
                .filter(|borders| !borders["tl2br"].is_null() || !borders["tr2bl"].is_null())
                .count();
            assert_eq!(crossed, 1, "{edit}");
            assert_eq!(slanted(&doc).len(), 2, "{edit}");
            let others = edges(&doc, added.0, added.1);
            assert_eq!(others, authored(["single"; 4]), "{edit}");
        }
    }

    #[test]
    fn a_row_without_a_height_paints_no_diagonal() {
        let red = |hidden: &str| {
            let side = r#"w:val="single" w:sz="4" w:color="FF0000""#;
            let body = format!(
                "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr>\
                 <w:tcBorders><w:tl2br {side}/><w:tr2bl {side}/></w:tcBorders>{hidden}</w:tcPr>\
                 <w:p/></w:tc></w:tr></w:tbl>"
            );
            let doc = EditingDoc::new(76);
            let bytes = crate::seed::fixture::Package::new(&body).bytes();
            crate::seed_from_docx(&doc, &bytes).unwrap();
            rules(&doc).iter().filter(|r| r.4 == "#FF0000").count()
        };
        assert_eq!(red(""), 2);
        assert_eq!(red("<w:hideMark/>"), 0);
    }

    #[test]
    fn a_single_side_button_keeps_the_cell_s_other_three_sides() {
        let doc = grid_table();
        assert_eq!(rule_counts(&doc), (6, 6));
        doc.set_cell_borders(
            &direct(),
            &TableRange::cell(cell(0, 0)),
            &sides(&["top"], &line("FF0000")),
        )
        .unwrap();
        assert_eq!(edges(&doc, 0, 0), authored(["single"; 4]));
        assert_eq!(rule_counts(&doc), (6, 6));
    }

    #[test]
    fn single_side_buttons_apply_to_the_selection_s_own_edge() {
        for (side, painted, authored_at) in [
            ("top", (2, 0), [(0, 0), (0, 1)]),
            ("bottom", (2, 0), [(1, 0), (1, 1)]),
            ("left", (0, 2), [(0, 0), (1, 0)]),
            ("right", (0, 2), [(0, 1), (1, 1)]),
        ] {
            let doc = seed_table();
            doc.set_cell_borders(&direct(), &whole_table(), &sides(&[side], &line("000000")))
                .unwrap();
            let index = ["top", "bottom", "left", "right"]
                .iter()
                .position(|name| *name == side)
                .unwrap();
            for row in 0..2 {
                for column in 0..2 {
                    let expected = authored_at.contains(&(row, column));
                    assert_eq!(
                        edges(&doc, row, column)[index].is_some(),
                        expected,
                        "{side} on cell ({row},{column})"
                    );
                }
            }
            assert_eq!(rule_counts(&doc), painted, "{side}");
        }
    }

    #[test]
    fn border_outside_leaves_the_selection_s_interior_alone() {
        let doc = seed_table();
        doc.set_cell_borders(&direct(), &whole_table(), &sides(OUTSIDE, &line("000000")))
            .unwrap();
        assert_eq!(
            edges(&doc, 0, 0),
            [
                Some("single".to_owned()),
                None,
                Some("single".to_owned()),
                None
            ]
        );
        assert_eq!(
            edges(&doc, 1, 1),
            [
                None,
                Some("single".to_owned()),
                None,
                Some("single".to_owned())
            ]
        );
        assert_eq!(rule_counts(&doc), (4, 4));

        let grid = grid_table();
        grid.set_cell_borders(&direct(), &whole_table(), &sides(OUTSIDE, &line("FF0000")))
            .unwrap();
        assert_eq!(rule_counts(&grid), (6, 6));
        let painted = rules(&grid);
        let interior = painted.iter().filter(|rule| rule.4 == "#000000").count();
        assert_eq!(interior, 4, "the four interior segments keep their colour");
    }

    #[test]
    fn border_inside_paints_the_interior_rules_and_no_exterior_ones() {
        let doc = seed_table();
        doc.set_cell_borders(&direct(), &whole_table(), &sides(INSIDE, &line("000000")))
            .unwrap();
        let interior = Some("single".to_owned());
        assert_eq!(
            edges(&doc, 0, 0),
            [None, interior.clone(), None, interior.clone()]
        );
        // the same two edges seen from the far side, kept symmetric
        assert_eq!(edges(&doc, 1, 1), [interior.clone(), None, interior, None]);

        let painted = rules(&doc);
        let horizontal: Vec<_> = painted.iter().filter(|rule| rule.1 == rule.3).collect();
        let vertical: Vec<_> = painted.iter().filter(|rule| rule.0 == rule.2).collect();
        assert_eq!((horizontal.len(), vertical.len()), (2, 2));
        let y = horizontal[0].1;
        let x = vertical[0].0;
        assert!(horizontal.iter().all(|rule| rule.1 == y));
        assert!(vertical.iter().all(|rule| rule.0 == x));
        let left = horizontal
            .iter()
            .map(|rule| rule.0)
            .fold(f64::MAX, f64::min);
        let right = horizontal
            .iter()
            .map(|rule| rule.2)
            .fold(f64::MIN, f64::max);
        let top = vertical.iter().map(|rule| rule.1).fold(f64::MAX, f64::min);
        let bottom = vertical.iter().map(|rule| rule.3).fold(f64::MIN, f64::max);
        assert!(left < x && x < right, "the column rule is interior");
        assert!(top < y && y < bottom, "the row rule is interior");
    }

    #[test]
    fn border_none_clears_the_selection_and_the_edges_its_neighbours_own() {
        let doc = grid_table();
        doc.set_cell_borders(&direct(), &whole_table(), &sides(ALL, &cleared()))
            .unwrap();
        assert_eq!(edges(&doc, 0, 0), [const { None }; 4]);
        assert_eq!(rule_counts(&doc), (0, 0));
        let (_, _, rows) = table_value(&doc);
        for row in rows.as_array().unwrap() {
            for cell in row["cells"].as_array().unwrap() {
                for side in ["top", "bottom", "left", "right"] {
                    assert_eq!(
                        cell["tcPr"]["borders"][side],
                        serde_json::json!({"style": "none"})
                    );
                }
            }
        }

        let corner = grid_table();
        corner
            .set_cell_borders(
                &direct(),
                &TableRange::cell(cell(1, 1)),
                &sides(ALL, &cleared()),
            )
            .unwrap();
        assert_eq!(rule_counts(&corner), (4, 4));
    }

    #[test]
    fn one_side_clears_by_style_none_or_by_null_without_touching_the_rest() {
        for value in [cleared(), Any::Null] {
            let doc = grid_table();
            doc.set_cell_borders(
                &direct(),
                &TableRange::cell(cell(0, 0)),
                &sides(&["top"], &value),
            )
            .unwrap();
            assert_eq!(
                edges(&doc, 0, 0),
                [
                    None,
                    Some("single".to_owned()),
                    Some("single".to_owned()),
                    Some("single".to_owned())
                ]
            );
            assert_eq!(rule_counts(&doc), (5, 6));
        }
    }

    fn fragment_doc() -> EditingDoc {
        let doc = EditingDoc::new(77);
        doc.create_story("body", "", "Normal", "left").unwrap();
        doc
    }

    fn fragment_cell(text: &str) -> Value {
        serde_json::json!({
            "tcPr": {},
            "content": [
                {"kind": "text", "text": text, "attributes": {}},
                {"kind": "pilcrow", "properties": {}, "attributes": {}},
            ],
        })
    }

    fn fragment_table(cells: Vec<Value>) -> Value {
        serde_json::json!({
            "tblPr": {},
            "grid": [],
            "rows": [{"trPr": {}, "cells": cells}],
        })
    }

    fn fragment_texts(doc: &EditingDoc, story: &str) -> Vec<String> {
        doc.story_segments(story)
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                crate::SegmentContent::Text(text) => Some(text),
                _ => None,
            })
            .collect()
    }

    fn assert_fragment_refused(doc: &EditingDoc, fragment: &Value) {
        let before = project_story(doc, "body").unwrap();
        let stories = doc.story_ids_for_test();
        let result = doc.insert_table_fragment(&direct(), Position::new("body", 0), fragment);
        assert!(
            matches!(result, Err(OpError::InvalidTable(_))),
            "expected InvalidTable, got {result:?}"
        );
        assert_eq!(project_story(doc, "body").unwrap(), before);
        assert_eq!(doc.story_ids_for_test(), stories);
    }

    #[test]
    fn fragment_filters_text_before_inserting_cell_runs() {
        let doc = fragment_doc();
        let mut undo = doc.undo_manager();
        let fragment = fragment_table(vec![
            fragment_cell("A\u{1}\u{c}😀\u{ffff}"),
            fragment_cell("\u{8}\u{fffe}"),
        ]);
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        let cells = &receipt.created_story_ids;
        assert_eq!(fragment_texts(&doc, &cells[0]), ["A😀"]);
        assert_eq!(doc.story_len(&cells[0]).unwrap(), 4);
        assert!(fragment_texts(&doc, &cells[1]).is_empty());
        assert_eq!(doc.story_len(&cells[1]).unwrap(), 1);
        assert!(undo.undo());
        assert_eq!(doc.story_ids_for_test(), ["body"]);
        assert_fragment_refused(&doc, &fragment_table(vec![fragment_cell("a\u{b}b")]));
    }

    #[test]
    fn fragment_round_trip_preserves_content_and_ids() {
        let doc = fragment_doc();
        let fragment = serde_json::json!({
            "tblPr": {"width": 4000, "widthType": "dxa"},
            "grid": [2000, 2000],
            "rows": [
                {"trPr": {"height": 360}, "cells": [
                    {"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                        {"kind": "text", "text": "A", "attributes": {"bold": true}},
                        {"kind": "pilcrow", "properties": {"alignment": "center"}, "attributes": {}},
                    ]},
                    {"tcPr": {"rowspan": 1, "colspan": 1}, "content": [
                        {"kind": "text", "text": "B", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]},
                ]},
                {"trPr": {"height": 360}, "cells": [
                    {"tcPr": {"rowspan": 1, "colspan": 2}, "content": [
                        {"kind": "text", "text": "C", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]},
                ]},
            ],
        });
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        assert_eq!((receipt.rows, receipt.columns), (2, 2));
        assert_eq!(receipt.created_story_ids.len(), 3);
        assert!(!receipt.deleted_table);
        assert!(receipt.deleted_story_ids.is_empty());
        let mut para_ids = receipt.new_para_ids.clone();
        para_ids.sort();
        para_ids.dedup();
        assert_eq!(para_ids.len(), receipt.new_para_ids.len());
        assert_eq!(
            fragment_texts(&doc, &receipt.created_story_ids[0]),
            vec!["A"]
        );
        let segments = doc.story_segments(&receipt.created_story_ids[0]).unwrap();
        assert_eq!(segments[0].attributes.get("bold"), Some(&Any::Bool(true)));
        let payload = doc.table_payload(&receipt.table).unwrap();
        assert_eq!(
            payload.get("tblPr"),
            Some(&Any::from_json(r#"{"width":4000,"widthType":"dxa"}"#).unwrap())
        );
        assert_eq!(
            payload.get("grid"),
            Some(&Any::from_json("[2000,2000]").unwrap())
        );
        assert_eq!(receipt.after.story, "body");
        assert_eq!(receipt.after.offset, 1);
        let paragraphs = doc.paragraphs("body").unwrap();
        assert_eq!(receipt.after.para_id, paragraphs[0].para_id);
    }

    #[test]
    fn fragment_font_pick_uses_run_font_slot_flags() {
        for (text, complex_script, east_asia) in [
            ("abc", false, "SimSun"),
            ("中文", false, "Georgia"),
            ("é", false, "Georgia"),
            ("中文", true, "SimSun"),
        ] {
            let doc = fragment_doc();
            let fragment = fragment_table(vec![serde_json::json!({
                "tcPr": {},
                "content": [
                    {
                        "kind": "text",
                        "text": text,
                        "attributes": {
                            "complexScript": complex_script,
                            "fontFamily": {
                                "ascii": "Calibri", "hAnsi": "Calibri",
                                "eastAsia": "SimSun", "hint": "eastAsia"
                            }
                        },
                        "format": {"fontFamily": {"ascii": "Georgia"}}
                    },
                    {"kind": "pilcrow", "properties": {}, "attributes": {}}
                ]
            })]);
            let receipt = doc
                .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
                .unwrap();
            let segments = doc.story_segments(&receipt.created_story_ids[0]).unwrap();
            assert_eq!(segments.len(), 2);
            let Some(Any::Map(fonts)) = segments[0].attributes.get("fontFamily") else {
                panic!("fontFamily");
            };
            assert_eq!(fonts["ascii"], Any::from("Georgia"));
            assert_eq!(fonts["hAnsi"], Any::from("Georgia"));
            assert_eq!(fonts["eastAsia"], Any::from(east_asia), "{text}");
        }
    }

    #[test]
    fn fragment_copy_remaps_run_property_changes_independently() {
        let doc = fragment_doc();
        let original = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 0),
                &fragment_table(vec![fragment_cell("Hello")]),
            )
            .unwrap();
        let original_story = &original.created_story_ids[0];
        doc.toggle_format(
            &suggesting(),
            crate::StoryRange::new(original_story, 0, 5),
            crate::SimpleFormat::Bold,
        )
        .unwrap();
        let original_revision = doc
            .list_revisions()
            .unwrap()
            .into_iter()
            .find(|revision| {
                revision.story == *original_story
                    && revision.change.kind == crate::ChangeKind::RunPropertiesChanged
            })
            .unwrap();
        let segments = doc.story_segments(original_story).unwrap();
        assert_eq!(segments[0].attributes.get("bold"), Some(&Any::Bool(true)));
        assert!(segments[0].attributes.contains_key("rPrChange"));
        let mut copied_cell = fragment_cell("Hello");
        copied_cell["content"][0]["attributes"] =
            serde_json::to_value(&segments[0].attributes).unwrap();
        let pasted = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 1),
                &fragment_table(vec![copied_cell]),
            )
            .unwrap();
        let pasted_story = &pasted.created_story_ids[0];
        assert_ne!(pasted_story, original_story);
        let pasted_revision = doc
            .list_revisions()
            .unwrap()
            .into_iter()
            .find(|revision| {
                revision.story == *pasted_story
                    && revision.change.kind == crate::ChangeKind::RunPropertiesChanged
            })
            .unwrap();

        assert_ne!(
            pasted_revision.change.revision_id,
            original_revision.change.revision_id
        );
        doc.reject_change(
            &direct(),
            &crate::ChangeTarget::Revision(pasted_revision.change.revision_id.clone()),
        )
        .unwrap();
        assert_eq!(
            doc.selection_context(&crate::StoryRange::new(original_story, 0, 5))
                .unwrap()
                .bold,
            crate::TriState::On
        );
        assert_eq!(
            doc.selection_context(&crate::StoryRange::new(pasted_story, 0, 5))
                .unwrap()
                .bold,
            crate::TriState::Off
        );
        let revisions = doc.list_revisions().unwrap();
        assert!(revisions.contains(&original_revision));
        assert!(
            revisions
                .iter()
                .all(|revision| revision.change.revision_id != pasted_revision.change.revision_id)
        );
    }

    #[test]
    fn fragment_copy_remaps_paragraph_property_changes_independently() {
        let doc = fragment_doc();
        let original = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 0),
                &fragment_table(vec![fragment_cell("Hello")]),
            )
            .unwrap();
        let original_story = &original.created_story_ids[0];
        doc.set_paragraph_attrs(
            &suggesting(),
            &crate::ParaSelector::One(original.new_para_ids[0].clone()),
            &crate::ParaAttrDelta {
                alignment: crate::Patch::Set("center".to_owned()),
                ..Default::default()
            },
        )
        .unwrap();
        let original_revision = doc
            .list_revisions()
            .unwrap()
            .into_iter()
            .find(|revision| {
                revision.story == *original_story
                    && revision.change.kind == crate::ChangeKind::ParagraphPropertiesChanged
            })
            .unwrap();
        let properties = |story: &str| {
            doc.story_segments(story)
                .unwrap()
                .into_iter()
                .find_map(|segment| match segment.content {
                    crate::SegmentContent::Pilcrow(properties) => Some(properties.values),
                    _ => None,
                })
                .unwrap()
        };
        let original_properties = properties(original_story);
        let mut copied_cell = fragment_cell("Hello");
        copied_cell["content"][1]["properties"] =
            serde_json::to_value(&original_properties).unwrap();
        let pasted = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 1),
                &fragment_table(vec![copied_cell]),
            )
            .unwrap();
        let pasted_story = &pasted.created_story_ids[0];
        let pasted_revision = doc
            .list_revisions()
            .unwrap()
            .into_iter()
            .find(|revision| {
                revision.story == *pasted_story
                    && revision.change.kind == crate::ChangeKind::ParagraphPropertiesChanged
            })
            .unwrap();
        assert_ne!(
            pasted_revision.change.revision_id,
            original_revision.change.revision_id
        );
        assert_eq!(properties(pasted_story)["alignment"], Any::from("center"));
        doc.reject_change(
            &direct(),
            &crate::ChangeTarget::Revision(pasted_revision.change.revision_id.clone()),
        )
        .unwrap();
        assert_eq!(properties(original_story), original_properties);
        assert_ne!(
            properties(pasted_story).get("alignment"),
            Some(&Any::from("center"))
        );
        assert!(!properties(pasted_story).contains_key(crate::PPR_CHANGE));
        let revisions = doc.list_revisions().unwrap();
        assert!(revisions.contains(&original_revision));
        assert!(
            revisions
                .iter()
                .all(|revision| revision.change.revision_id != pasted_revision.change.revision_id)
        );
    }

    #[test]
    fn fragment_insertion_mid_paragraph_splits() {
        let doc = EditingDoc::new(77);
        doc.create_story("body", "Seed", "Normal", "left").unwrap();
        let receipt = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 2),
                &fragment_table(vec![fragment_cell("x")]),
            )
            .unwrap();
        let paragraphs = doc.paragraphs("body").unwrap();
        assert_eq!(
            paragraphs
                .iter()
                .map(|p| p.text.as_str())
                .collect::<Vec<_>>(),
            vec!["Se", "ed"]
        );
        assert_eq!(receipt.after.para_id, paragraphs[1].para_id);
        assert_eq!(receipt.after.offset, 1);
        assert_eq!(receipt.new_para_ids.len(), 2);
    }

    #[test]
    fn fragment_nested_table_creates_stories_under_its_cell() {
        let doc = fragment_doc();
        let nested = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [fragment_cell("deep")]}],
        });
        let fragment = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {}, "content": [
                    {"kind": "table", "table": nested, "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        assert_eq!(receipt.created_story_ids.len(), 2);
        let cell_story = &receipt.created_story_ids[0];
        let nested_story = &receipt.created_story_ids[1];
        assert!(nested_story.starts_with(&format!("{cell_story}:")));
        assert_eq!(fragment_texts(&doc, nested_story), vec!["deep"]);
    }

    #[test]
    fn fragment_suggesting_stamps_and_reject_removes_table() {
        let doc = EditingDoc::new(77);
        doc.create_story("body", "Seed", "Normal", "left").unwrap();
        let before = project_story(&doc, "body").unwrap();
        let receipt = doc
            .insert_table_fragment(
                &suggesting(),
                Position::new("body", 2),
                &fragment_table(vec![fragment_cell("x")]),
            )
            .unwrap();
        assert_eq!(receipt.revision_ids.len(), 1);
        let payload = doc.table_payload(&receipt.table).unwrap();
        let rows = match payload.get("rows") {
            Some(Any::Array(rows)) => rows.clone(),
            other => panic!("expected rows array, got {other:?}"),
        };
        for row in rows.iter() {
            let Any::Map(row) = row else {
                panic!("expected row map")
            };
            let tr_pr = match row.get("trPr") {
                Some(Any::Map(tr_pr)) => tr_pr,
                other => panic!("expected trPr map, got {other:?}"),
            };
            assert!(tr_pr.contains_key("trIns"), "suggesting stamps trIns");
        }
        doc.reject_change(
            &direct(),
            &crate::ChangeTarget::Revision(receipt.revision_ids[0].clone()),
        )
        .unwrap();
        assert_eq!(project_story(&doc, "body").unwrap(), before);
        assert_eq!(doc.story_ids_for_test(), vec!["body".to_owned()]);
    }

    #[test]
    fn fragment_undo_removes_the_whole_insertion() {
        let doc = EditingDoc::new(77);
        doc.create_story("body", "Seed", "Normal", "left").unwrap();
        let before = project_story(&doc, "body").unwrap();
        let mut undo = doc.undo_manager();
        doc.insert_table_fragment(
            &direct(),
            Position::new("body", 2),
            &fragment_table(vec![fragment_cell("x")]),
        )
        .unwrap();
        assert!(undo.undo());
        assert_eq!(project_story(&doc, "body").unwrap(), before);
        assert_eq!(doc.story_ids_for_test(), vec!["body".to_owned()]);
    }

    #[test]
    fn fragment_grid_mismatch_is_recomputed() {
        for grid in [
            serde_json::json!([1]),
            serde_json::json!([2000, -5]),
            serde_json::json!([2000, "wide"]),
        ] {
            let doc = fragment_doc();
            let fragment = serde_json::json!({
                "tblPr": {}, "grid": grid,
                "rows": [{"trPr": {}, "cells": [fragment_cell("a"), fragment_cell("b")]}],
            });
            let receipt = doc
                .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
                .unwrap();
            assert_eq!((receipt.rows, receipt.columns), (1, 2));
            let payload = doc.table_payload(&receipt.table).unwrap();
            assert_eq!(
                payload.get("grid"),
                Some(&Any::from_json("[4680,4680]").unwrap())
            );
        }
    }

    #[test]
    fn fragment_empty_tbl_pr_gets_default_width() {
        let doc = fragment_doc();
        let receipt = doc
            .insert_table_fragment(
                &direct(),
                Position::new("body", 0),
                &fragment_table(vec![fragment_cell("a")]),
            )
            .unwrap();
        let payload = doc.table_payload(&receipt.table).unwrap();
        assert_eq!(
            payload.get("tblPr"),
            Some(&Any::from_json(r#"{"width":9360,"widthType":"dxa"}"#).unwrap())
        );
    }

    #[test]
    fn fragment_sanitizes_revisions_and_identity_keys() {
        let doc = fragment_doc();
        let fragment = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {"trIns": {"id": "r1"}, "height": 100,
                "_extraAttributes": [{"name": "w:rsidR", "value": "00112233"}]}, "cells": [{
                "tcPr": {"gridSpan": 2, "vMerge": "rest", "rowspan": 1, "colspan": 1, "backgroundColor": "old"},
                "shading": "FF0000",
                "content": [
                    {"kind": "text", "text": "gone", "attributes": {"del": {"id": "r2"}}},
                    {"kind": "text", "text": "kept", "attributes": {
                        "ins": {"id": "r3"}, "bold": true,
                        "hyperlink": {"href": "https://example.com", "tooltip": "t", "history": false, "rId": "rId9", "extra": 1}
                    }},
                    {"kind": "pilcrow", "properties": {
                        "paraId": "p", "_kind": "pilcrow", "ooxmlParaId": "1",
                        "sourceParaId": "s", "paraOrigin": "synthetic", "alignment": "right"
                    }, "attributes": {}},
                ]}]}],
        });
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        assert_eq!(
            fragment_texts(&doc, &receipt.created_story_ids[0]),
            vec!["kept"]
        );
        let segments = doc.story_segments(&receipt.created_story_ids[0]).unwrap();
        assert_eq!(segments[0].attributes.get("bold"), Some(&Any::Bool(true)));
        assert!(!segments[0].attributes.contains_key("ins"));
        let expected_link =
            Any::from_json(r#"{"href":"https://example.com","tooltip":"t","history":false}"#)
                .unwrap();
        assert_eq!(
            segments[0].attributes.get("hyperlink"),
            Some(&expected_link)
        );
        let payload = doc.table_payload(&receipt.table).unwrap();
        let rows = match payload.get("rows") {
            Some(Any::Array(rows)) => rows.clone(),
            other => panic!("expected rows array, got {other:?}"),
        };
        let Any::Map(row) = &rows[0] else {
            panic!("expected row map")
        };
        let tr_pr = match row.get("trPr") {
            Some(Any::Map(tr_pr)) => tr_pr.clone(),
            other => panic!("expected trPr map, got {other:?}"),
        };
        assert!(!tr_pr.contains_key("trIns"));
        assert!(!tr_pr.contains_key("_extraAttributes"));
        let cells = match row.get("cells") {
            Some(Any::Array(cells)) => cells.clone(),
            other => panic!("expected cells array, got {other:?}"),
        };
        let Any::Map(cell) = &cells[0] else {
            panic!("expected cell map")
        };
        let tc_pr = match cell.get("tcPr") {
            Some(Any::Map(tc_pr)) => tc_pr.clone(),
            other => panic!("expected tcPr map, got {other:?}"),
        };
        assert!(!tc_pr.contains_key("gridSpan"));
        assert!(!tc_pr.contains_key("vMerge"));
        assert_eq!(tc_pr.get("backgroundColor"), Some(&Any::from("FF0000")));
    }

    #[test]
    fn fragment_fully_covered_row_inserts_and_round_trips() {
        let doc = fragment_doc();
        let fragment = serde_json::json!({
            "tblPr": {}, "grid": [2000],
            "rows": [
                {"trPr": {"height": 10}, "cells": [
                    {"tcPr": {"rowspan": 2, "colspan": 1},
                     "content": [
                        {"kind": "text", "text": "A", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                     ]},
                ]},
                {"trPr": {"height": 20}, "cells": []},
            ],
        });
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        assert_eq!((receipt.rows, receipt.columns), (2, 1));
        assert_eq!(receipt.created_story_ids.len(), 1);
        let payload = doc.table_payload(&receipt.table).unwrap();
        let rows = match payload.get("rows") {
            Some(Any::Array(rows)) => rows.clone(),
            other => panic!("expected rows array, got {other:?}"),
        };
        assert_eq!(rows.len(), 2);
        let Any::Map(second) = &rows[1] else {
            panic!("expected row map")
        };
        assert_eq!(second.get("cells"), Some(&Any::from_json("[]").unwrap()));
        assert_eq!(
            second.get("trPr"),
            Some(&Any::from_json(r#"{"height":20}"#).unwrap())
        );
    }

    #[test]
    fn fragment_uncovered_empty_row_is_rejected() {
        let uncovered = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [
                {"trPr": {}, "cells": [fragment_cell("a")]},
                {"trPr": {}, "cells": []},
            ],
        });
        assert_fragment_refused(&fragment_doc(), &uncovered);
        let empty = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": []}],
        });
        assert_fragment_refused(&fragment_doc(), &empty);
    }

    #[test]
    fn fragment_rowspan_occupancy_inserts() {
        let doc = fragment_doc();
        let fragment = serde_json::json!({
            "tblPr": {}, "grid": [2000, 2000],
            "rows": [
                {"trPr": {}, "cells": [
                    {"tcPr": {"rowspan": 2, "colspan": 1},
                     "content": [
                        {"kind": "text", "text": "A", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                     ]},
                    {"tcPr": {"rowspan": 1, "colspan": 1},
                     "content": [
                        {"kind": "text", "text": "B", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                     ]},
                ]},
                {"trPr": {}, "cells": [
                    {"tcPr": {"rowspan": 1, "colspan": 1},
                     "content": [
                        {"kind": "text", "text": "C", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                     ]},
                ]},
            ],
        });
        let receipt = doc
            .insert_table_fragment(&direct(), Position::new("body", 0), &fragment)
            .unwrap();
        assert_eq!((receipt.rows, receipt.columns), (2, 2));
        assert_eq!(receipt.created_story_ids.len(), 3);
        assert_eq!(
            fragment_texts(&doc, &receipt.created_story_ids[2]),
            vec!["C"]
        );
    }

    #[test]
    fn fragment_huge_span_is_rejected_without_panic() {
        let colspan = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {"colspan": 1_000_000_000},
                "content": [
                    {"kind": "text", "text": "a", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        assert_fragment_refused(&fragment_doc(), &colspan);
        let rowspan = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {"rowspan": 1_000_000_000},
                "content": [
                    {"kind": "text", "text": "a", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        assert_fragment_refused(&fragment_doc(), &rowspan);
    }

    #[test]
    fn fragment_refusals_leave_the_document_unchanged() {
        let overlapping = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [
                {"trPr": {}, "cells": [
                    {"tcPr": {"colspan": 2}, "content": [
                        {"kind": "text", "text": "a", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]},
                    {"tcPr": {"rowspan": 2}, "content": [
                        {"kind": "text", "text": "b", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]},
                ]},
                {"trPr": {}, "cells": [
                    {"tcPr": {"colspan": 3}, "content": [
                        {"kind": "text", "text": "c", "attributes": {}},
                        {"kind": "pilcrow", "properties": {}, "attributes": {}},
                    ]},
                ]},
            ],
        });
        let no_pilcrow = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {}, "content": [{"kind": "text", "text": "a", "attributes": {}}],
            }]}],
        });
        let line_break = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {}, "content": [
                    {"kind": "text", "text": "a\nb", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        let span_beyond = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {"rowspan": 5}, "content": [
                    {"kind": "text", "text": "a", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        let wide = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {"colspan": 1001}, "content": [
                    {"kind": "text", "text": "a", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        let bad_shading = serde_json::json!({
            "tblPr": {}, "grid": [],
            "rows": [{"trPr": {}, "cells": [{
                "tcPr": {}, "shading": "xyz",
                "content": [
                    {"kind": "text", "text": "a", "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ]}]}],
        });
        let cases: Vec<Value> = vec![
            serde_json::json!({"tblPr": {}, "grid": [], "rows": []}),
            serde_json::json!({"tblPr": {}, "grid": [], "rows": [{"trPr": {}, "cells": []}]}),
            serde_json::json!({"tblPr": [], "grid": [], "rows": [{"trPr": {}, "cells": [fragment_cell("a")]}]}),
            overlapping,
            no_pilcrow,
            line_break,
            span_beyond,
            wide,
            bad_shading,
        ];
        for fragment in &cases {
            assert_fragment_refused(&fragment_doc(), fragment);
        }
        let mut many_rows = Vec::new();
        for _ in 0..1001 {
            many_rows.push(serde_json::json!({"trPr": {}, "cells": [fragment_cell("a")]}));
        }
        assert_fragment_refused(
            &fragment_doc(),
            &serde_json::json!({"tblPr": {}, "grid": [], "rows": many_rows}),
        );
        let deep = (0..9).fold(fragment_cell("x"), |content, _| {
            serde_json::json!({
                "tcPr": {}, "content": [
                    {"kind": "table", "table": {
                        "tblPr": {}, "grid": [],
                        "rows": [{"trPr": {}, "cells": [content]}],
                    }, "attributes": {}},
                    {"kind": "pilcrow", "properties": {}, "attributes": {}},
                ],
            })
        });
        assert_fragment_refused(
            &fragment_doc(),
            &serde_json::json!({"tblPr": {}, "grid": [], "rows": [{"trPr": {}, "cells": [deep]}]}),
        );
    }

    #[test]
    fn delete_table_removes_embed_and_cell_story_tree() {
        let doc = seed_table();
        let receipt = doc
            .delete_table(&direct(), &TableLocator::new("body", 0))
            .unwrap();
        assert!(receipt.deleted_table);
        assert_eq!(receipt.deleted_story_ids.len(), 4);
        assert_eq!(doc.story_len("body").unwrap(), 0);
        assert_eq!(doc.story_ids_for_test(), vec!["body".to_owned()]);
    }

    impl EditingDoc {
        fn story_ids_for_test(&self) -> Vec<String> {
            let txn = self.yrs_doc().transact();
            let stories = txn.get_map(STORIES).unwrap();
            let mut ids: Vec<String> = crate::live_stories(&stories, &txn)
                .map(|(id, _)| id.to_string())
                .collect();
            ids.sort();
            ids
        }
    }

    fn named_cell_story(doc: &EditingDoc, column: usize) -> String {
        let payload = doc.table_payload(&TableLocator::new("body", 0)).unwrap();
        let Some(Any::Array(rows)) = payload.get("rows") else {
            panic!("table rows");
        };
        let Any::Map(row) = &rows[0] else {
            panic!("table row");
        };
        let Some(Any::Array(cells)) = row.get("cells") else {
            panic!("row cells");
        };
        let Any::Map(cell) = &cells[column] else {
            panic!("row cell");
        };
        let Some(Any::String(story)) = cell.get("story") else {
            panic!("cell story");
        };
        story.to_string()
    }

    fn drop_cell_story(doc: &EditingDoc, story: &str, removed: bool) {
        let mut txn = doc.yrs_doc().transact_mut();
        if removed {
            crate::mark_story_removed(&mut txn, story);
        } else {
            txn.get_map(STORIES).unwrap().remove(&mut txn, story);
        }
    }

    fn state(doc: &EditingDoc) -> (Vec<u8>, Vec<u8>) {
        (
            doc.encode_state_vector_v1(),
            doc.encode_state_as_update_v1(),
        )
    }

    fn refused<T: std::fmt::Debug>(result: OpResult<T>, story: &str) {
        match result {
            Err(OpError::CellHasNoStory(id)) => assert_eq!(id, story),
            other => panic!("expected a refusal for {story}, got {other:?}"),
        }
    }

    #[test]
    fn a_named_cell_without_its_story_reads_as_one_empty_paragraph_and_refuses_writes() {
        for removed in [false, true] {
            let doc = inserted(&direct(), 1, 3);
            let first = named_cell_story(&doc, 0);
            let story = named_cell_story(&doc, 1);
            let last = named_cell_story(&doc, 2);
            doc.insert_text(
                &direct(),
                Position::new(story.as_str(), 0),
                "old",
                crate::FormatPolicy::Inherit,
            )
            .unwrap();
            drop_cell_story(&doc, &story, removed);
            let key = crate::empty_cells::empty_cell_para_key(&story);
            let before = state(&doc);
            let paragraphs = doc.paragraphs(&story).unwrap();
            assert_eq!(paragraphs.len(), 1, "removed={removed}");
            assert_eq!(
                (paragraphs[0].para_id.as_str(), paragraphs[0].text.as_str()),
                (key.as_str(), "")
            );
            assert_eq!(doc.story_len(&story).unwrap(), 1);
            assert_eq!(
                doc.paragraph_index(&story).unwrap().para_span(&key),
                Some((0, 0))
            );
            let blocks = yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
            assert_eq!(serde_json::to_value(&blocks).unwrap()[0]["kind"], "table");
            assert!(!serde_json::to_string(&blocks).unwrap().contains("old"));
            assert_eq!(state(&doc), before, "reads never write");

            refused(
                doc.insert_text(
                    &direct(),
                    Position::new(story.as_str(), 0),
                    "x",
                    crate::FormatPolicy::Inherit,
                ),
                &story,
            );
            refused(
                doc.merge_cells(&direct(), &TableRange::new(cell(0, 0), cell(0, 1))),
                &story,
            );
            refused(
                doc.merge_cells(&direct(), &TableRange::new(cell(0, 1), cell(0, 2))),
                &story,
            );
            refused(
                doc.split_cell_grid(&direct(), &cell(0, 1), Some(2), Some(1)),
                &story,
            );
            assert_eq!(state(&doc), before, "refused writes change nothing");

            doc.insert_text(
                &direct(),
                Position::new(last.as_str(), 0),
                "kept",
                crate::FormatPolicy::Inherit,
            )
            .unwrap();
            assert_eq!(doc.paragraphs(&last).unwrap()[0].text, "kept");
            doc.delete_column(&direct(), &TableRange::cell(cell(0, 1)))
                .unwrap();
            assert!(matches!(
                doc.story_len(&story),
                Err(crate::EditError::StoryNotFound(_))
            ));
            assert_eq!(doc.paragraphs(&first).unwrap().len(), 1);
            yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap();
        }
    }

    #[test]
    fn a_story_no_live_table_names_stays_unknown() {
        let doc = inserted(&direct(), 1, 2);
        for story in [
            "body:t0:r5c5",
            "body:t3:r0c0",
            "nobody:t0:r0c0",
            "body:sdt0",
        ] {
            assert!(matches!(
                doc.paragraphs(story),
                Err(crate::EditError::StoryNotFound(_))
            ));
            assert!(matches!(
                doc.insert_text(
                    &direct(),
                    Position::new(story, 0),
                    "x",
                    crate::FormatPolicy::Inherit,
                ),
                Err(OpError::UnknownStory(_))
            ));
        }
    }
}
