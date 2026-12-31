//! spreadsheetml -> `xlsx_model::Workbook`. streaming; nothing is sized from a
//! file-supplied `count`/`dimension`, cells and shared strings are capped.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Range;

use quick_xml::Decoder;
use quick_xml::events::{BytesStart, Event};
use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::workbook::ColumnRuns;
use xlsx_model::{
    Cell, CellRange, CellRef, CellValue, ColStyle, Color, ConditionalFormatRule,
    ConditionalFormatting, DateSystem, DefinedName, DifferentialFormat, ErrorValue, FreezePane,
    Hyperlink, Sheet, SheetFormat, SheetId, Stylesheet, Table, Workbook,
};

use crate::file_language::{PROPERTIES_PART, file_language, properties_part_name};
use crate::formula::SharedFormulas;
use crate::merges::normalize_merges;
use crate::ordinary_rows::{self, Attributes};
use crate::styles::{parse_color, parse_stylesheet};
use crate::table_style::TableStyleInfo;
use crate::xml::{
    PartNames, attr, collect_text, find_entry, find_exact, find_part, local_name, next_event,
    reader, resolve_entity, resolve_part_name, resolve_part_path, xml_err,
};
use crate::{
    MAX_CELLS, MAX_COL_STYLES, MAX_DEFINED_NAME_BYTES, MAX_HYPERLINKS, MAX_ROW_STYLES,
    MAX_SHARED_STRINGS, MAX_TABLE_COLUMNS, MAX_TABLES, ParseError,
};

/// excel's row-height ceiling in points.
const MAX_ROW_HEIGHT_PT: f64 = 409.5;
/// excel's column-width ceiling in characters.
const MAX_COL_WIDTH_CHARS: f64 = 255.0;

/// parse a full workbook from opc parts, resolving sheets through the
/// workbook relationships.
pub fn parse_workbook(parts: &[(String, Vec<u8>)]) -> Result<Workbook, ParseError> {
    parse_workbook_indexed(parts).map(|parsed| parsed.workbook)
}

/// Source shared-string indices keyed by `(row, column)`.
#[doc(hidden)]
pub type SharedStringCells = BTreeMap<(u32, u32), usize>;

pub(crate) struct IndexedWorkbook {
    pub(crate) workbook: Workbook,
    pub(crate) active_sheet: SheetId,
    pub(crate) shared_string_cells: Vec<SharedStringCells>,
    pub(crate) cell_facts: Vec<WorksheetCellFacts>,
    pub(crate) table_parts: Vec<String>,
    pub(crate) legacy_dimensions: Vec<LegacySheetDimensions>,
    /// The style table releases that needed an explicit `applyX` flag read,
    /// present only when it differs. A legacy collaboration fingerprint is the
    /// only thing that asks for it.
    pub(crate) legacy_styles: Option<Stylesheet>,
    /// The drawing and chart parts no sheet's charts were built from, which
    /// no save rewrites.
    pub(crate) declined_parts: Vec<String>,
    /// Shared strings authored with formatted runs.
    pub(crate) rich_shared_strings: BTreeSet<usize>,
}

/// One sheet's row heights and column widths as releases before `hidden` was
/// read as a zero dimension stored them: authored `ht`/`width` only.
///
/// A collaboration fingerprint hashes both maps, so a peer that persisted its
/// state under those releases can only be recognised against these.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct LegacySheetDimensions {
    pub col_widths: BTreeMap<u32, f64>,
    pub row_heights: BTreeMap<u32, f64>,
}

pub(crate) fn parse_workbook_indexed(
    parts: &[(String, Vec<u8>)],
) -> Result<IndexedWorkbook, ParseError> {
    parse_workbook_indexed_subset(parts, None, false)
}

pub(crate) fn parse_workbook_indexed_subset(
    parts: &[(String, Vec<u8>)],
    included: Option<&BTreeSet<usize>>,
    implicit_default_style: bool,
) -> Result<IndexedWorkbook, ParseError> {
    let wb_xml = find_part(parts, "xl/workbook.xml")
        .ok_or_else(|| ParseError::MissingPart("xl/workbook.xml".into()))?;
    let meta = parse_workbook_xml(wb_xml)?;

    let wb_rels = find_part(parts, "xl/_rels/workbook.xml.rels");
    let rels = wb_rels.map(parse_rels).transpose()?.unwrap_or_default();

    let [strings, styles_bytes, theme_bytes] =
        workbook_style_and_string_parts(wb_rels)?.map(|part| part.find(parts));
    let (shared_strings, rich_shared_strings) = match strings {
        Some(bytes) => parse_shared_strings(bytes)?,
        None => Default::default(),
    };
    let (mut styles, legacy_styles) = parse_stylesheet(styles_bytes, theme_bytes)?;
    let properties = find_part(parts, PROPERTIES_PART).or_else(|| {
        find_part(
            parts,
            &properties_part_name(find_part(parts, "_rels/.rels"))?,
        )
    });
    if let Some(language) = file_language(properties, || styles_bytes.map(Cow::Borrowed)) {
        styles.set_file_language(language);
    }

    let mut sheets = Vec::with_capacity(meta.sheets.len());
    let mut shared_string_cells = Vec::with_capacity(meta.sheets.len());
    let mut cell_facts = Vec::with_capacity(meta.sheets.len());
    let mut legacy_dimensions = Vec::with_capacity(meta.sheets.len());
    let mut declined_parts = Vec::new();
    let mut sheet_parts = HashMap::new();
    let mut tables = Vec::new();
    for (idx, entry) in meta.sheets.iter().enumerate() {
        xlsx_model::progress::pulse();
        let relationship = entry.rid.as_deref().and_then(|rid| rels.get(rid));
        if included.is_some_and(|included| !included.contains(&idx)) {
            sheets.push(Sheet::new(&entry.name));
            shared_string_cells.push(SharedStringCells::new());
            cell_facts.push(WorksheetCellFacts::default());
            legacy_dimensions.push(LegacySheetDimensions::default());
            continue;
        }
        let path = worksheet_path(relationship, idx);
        let found = if relationship.is_some_and(|relationship| !relationship.external) {
            find_entry(parts, &path)
        } else {
            find_exact(parts, &path)
        };
        if let Some((own, _)) = found {
            let exact = own == path.trim_start_matches('/');
            // sheets that spell one part in two ways would save over each other
            if sheet_parts
                .insert(own, exact)
                .is_some_and(|other_exact| !(exact && other_exact))
            {
                return Err(ParseError::MissingPart(path));
            }
        }
        if relationship.is_some_and(|relationship| !relationship.is_worksheet()) {
            let mut sheet = Sheet::new(&entry.name);
            if let Some(path) = relationship
                .filter(|relationship| !relationship.external)
                .map(|relationship| resolve_part_path("xl", &relationship.target))
            {
                sheet.charts = crate::chart::parse_sheet_charts(parts, &path, &mut declined_parts)?;
            }
            sheets.push(sheet);
            shared_string_cells.push(SharedStringCells::new());
            cell_facts.push(WorksheetCellFacts::default());
            legacy_dimensions.push(LegacySheetDimensions::default());
            continue;
        }
        let (own, bytes) = found.ok_or_else(|| ParseError::MissingPart(path.clone()))?;
        let sheet_rels = find_part(parts, &relationship_part_path(&path))
            .map(parse_rels)
            .transpose()?
            .unwrap_or_default();
        let mut indices = SharedStringCells::new();
        let mut legacy = LegacySheetDimensions::default();
        let mut facts = WorksheetCellFacts::default();
        let mut sheet = parse_worksheet(
            &entry.name,
            bytes,
            &shared_strings,
            &sheet_rels,
            &mut indices,
            &mut legacy,
            &mut facts,
            &styles.dxfs,
            meta.date_system,
        )?;
        facts.part = own.to_owned();
        sheet.charts = crate::chart::parse_sheet_charts(parts, &path, &mut declined_parts)?;
        if included.is_none() {
            collect_tables(parts, &path, &sheet_rels, SheetId(idx as u32), &mut tables)?;
        }
        sheets.push(sheet);
        shared_string_cells.push(indices);
        cell_facts.push(facts);
        legacy_dimensions.push(legacy);
    }

    let (table_parts, tables) = tables.into_iter().unzip();
    let tables = crate::table_style::resolve_tables(tables, styles_bytes, &styles)?;
    if styles.cell_xfs.is_empty() && (implicit_default_style || references_zero_style(&sheets)) {
        styles.cell_xfs.push(xlsx_model::Xf::default());
    }
    Ok(IndexedWorkbook {
        workbook: Workbook {
            sheets,
            date_system: meta.date_system,
            full_precision: meta.full_precision,
            iterate: meta.iterate,
            defined_names: meta.defined_names,
            shared_strings,
            styles,
            tables,
        },
        active_sheet: meta.active_sheet,
        shared_string_cells,
        cell_facts,
        table_parts,
        legacy_dimensions,
        legacy_styles,
        declined_parts,
        rich_shared_strings,
    })
}

pub(crate) fn legacy_style_readings(
    parts: &[(String, Vec<u8>)],
    model: &Workbook,
    legacy: Option<&Stylesheet>,
) -> Result<Vec<Stylesheet>, ParseError> {
    let rels = find_part(parts, "xl/_rels/workbook.xml.rels");
    let styles = typed_part(parts, rels, "styles", "xl/styles.xml")?;
    crate::styles::legacy_style_readings(
        styles,
        &model.styles,
        legacy,
        references_zero_style(&model.sheets),
    )
}

fn references_zero_style(sheets: &[Sheet]) -> bool {
    sheets.iter().any(|sheet| {
        sheet.row_styles.values().any(|&style| style == 0)
            || sheet.col_styles.iter().any(|run| run.xf == 0)
            || sheet.iter_cells().any(|(_, cell)| cell.style == Some(0))
    })
}

/// A part the workbook relates to under `path`, or its usual name when it relates to none.
pub(crate) struct TypedPart {
    pub(crate) path: String,
    related: bool,
}

impl TypedPart {
    pub(crate) fn find<'a>(&self, parts: &'a [(String, Vec<u8>)]) -> Option<&'a [u8]> {
        if self.related {
            find_part(parts, &self.path)
        } else {
            find_exact(parts, &self.path).map(|(_, bytes)| bytes)
        }
    }
}

/// The shared strings, the styles and the theme.
pub(crate) fn workbook_style_and_string_parts(
    wb_rels: Option<&[u8]>,
) -> Result<[TypedPart; 3], ParseError> {
    Ok([
        typed_part_name(wb_rels, "sharedStrings", "xl/sharedStrings.xml")?,
        typed_part_name(wb_rels, "styles", "xl/styles.xml")?,
        typed_part_name(wb_rels, "theme", "xl/theme/theme1.xml")?,
    ])
}

/// resolve an optional part by relationship type suffix, falling back to
/// excel's conventional path when the rels are absent or lack the type.
pub(crate) fn typed_part<'a>(
    parts: &'a [(String, Vec<u8>)],
    wb_rels: Option<&[u8]>,
    type_suffix: &str,
    fallback: &str,
) -> Result<Option<&'a [u8]>, ParseError> {
    Ok(typed_part_name(wb_rels, type_suffix, fallback)?.find(parts))
}

#[doc(hidden)]
pub fn styles_part_name(wb_rels: Option<&[u8]>) -> Result<String, ParseError> {
    Ok(typed_part_name(wb_rels, "styles", "xl/styles.xml")?.path)
}

fn typed_part_name(
    wb_rels: Option<&[u8]>,
    type_suffix: &str,
    fallback: &str,
) -> Result<TypedPart, ParseError> {
    if let Some(rels) = wb_rels
        && let Some(target) = rel_target_by_type(rels, type_suffix)?
    {
        return Ok(TypedPart {
            path: resolve_part_path("xl", &target),
            related: true,
        });
    }
    Ok(TypedPart {
        path: fallback.to_string(),
        related: false,
    })
}

/// find the `Target` of the first `Relationship` whose `Type` ends with
/// `/{type_suffix}`.
fn rel_target_by_type(data: &[u8], type_suffix: &str) -> Result<Option<String>, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let needle = format!("/{type_suffix}");

    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if local_name(&e) == b"Relationship" => {
                if let (Some(ty), Some(target)) = (attr(&e, b"Type")?, attr(&e, b"Target")?)
                    && ty.ends_with(&needle)
                {
                    return Ok(Some(target));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(None)
}

struct SheetEntry {
    name: String,
    rid: Option<String>,
}

/// refuse a main part whose root is not a spreadsheetml `workbook`. a root
/// without a namespace declaration is still read, as hand-written packages omit it.
fn check_workbook_root(e: &quick_xml::events::BytesStart) -> Result<(), ParseError> {
    let name = e.name();
    if name.local_name().as_ref() != b"workbook" {
        return Err(ParseError::Malformed(format!(
            "unexpected root element in xl/workbook.xml: {}",
            String::from_utf8_lossy(name.as_ref())
        )));
    }
    let declaration = match name.prefix() {
        Some(prefix) => [&b"xmlns:"[..], prefix.as_ref()].concat(),
        None => b"xmlns".to_vec(),
    };
    for a in e.attributes() {
        let a = a.map_err(xml_err)?;
        if a.key.as_ref() != declaration.as_slice() {
            continue;
        }
        let namespace = a
            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
            .map_err(xml_err)?;
        if namespace != crate::write::NS_MAIN && namespace != crate::write::NS_STRICT_MAIN {
            return Err(ParseError::Malformed(format!(
                "unsupported main namespace in xl/workbook.xml: {namespace}"
            )));
        }
    }
    Ok(())
}

struct WorkbookMeta {
    full_precision: bool,
    iterate: bool,
    date_system: DateSystem,
    active_sheet: SheetId,
    sheets: Vec<SheetEntry>,
    defined_names: Vec<DefinedName>,
}

/// read sheet order/names, the r:id linking each to a worksheet part, and the
/// 1900/1904 date epoch flag.
/// whether a workbook part calculates at full precision (calcPr fullPrecision)
pub fn workbook_full_precision(data: &[u8]) -> Result<bool, ParseError> {
    parse_workbook_xml(data).map(|meta| meta.full_precision)
}

/// whether the workbook requests iterative calculation.
pub fn workbook_iterate(data: &[u8]) -> Result<bool, ParseError> {
    parse_workbook_xml(data).map(|meta| meta.iterate)
}

/// the workbook's full precision and iterate settings.
pub fn workbook_calculation_settings(data: &[u8]) -> Result<(bool, bool), ParseError> {
    parse_workbook_xml(data).map(|meta| (meta.full_precision, meta.iterate))
}

pub(crate) fn workbook_defined_names(data: &[u8]) -> Result<Vec<DefinedName>, ParseError> {
    parse_workbook_xml(data).map(|meta| meta.defined_names)
}

fn parse_workbook_xml(data: &[u8]) -> Result<WorkbookMeta, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut date_system = DateSystem::V1900;
    let mut full_precision = true;
    let mut iterate = false;
    let mut active_sheet = None;
    let mut sheets_depth = None;
    let mut sheets = Vec::new();
    let mut defined_names = Vec::new();
    let mut defined_name_bytes = 0usize;

    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if depth == 1 => check_workbook_root(&e)?,
            Event::Start(e) => match local_name(&e).as_slice() {
                // the save rewrites the root's `sheets` child, so only it lists sheets
                b"sheets" if depth == 2 => sheets_depth = Some(depth),
                b"calcPr" if depth == 2 => {
                    full_precision = attr(&e, b"fullPrecision")?
                        .is_none_or(|value| !matches!(value.as_str(), "0" | "false"));
                    iterate = attr(&e, b"iterate")?.as_deref().is_some_and(is_truthy);
                }
                b"workbookPr" => {
                    if let Some(v) = attr(&e, b"date1904")?
                        && is_truthy(&v)
                    {
                        date_system = DateSystem::V1904;
                    }
                }
                b"workbookView" if active_sheet.is_none() => {
                    active_sheet = Some(
                        attr(&e, b"activeTab")?
                            .and_then(|value| value.parse::<u32>().ok())
                            .map(SheetId)
                            .unwrap_or(SheetId(0)),
                    );
                }
                b"sheet" if sheets_depth.is_some_and(|sheets| depth == sheets + 1) => {
                    let name = unescape_name(&attr(&e, b"name")?.unwrap_or_default());
                    let rid = attr(&e, b"id")?;
                    sheets.push(SheetEntry { name, rid });
                }
                b"definedName" => {
                    let name = unescape_name(&attr(&e, b"name")?.unwrap_or_default());
                    let local_sheet = attr(&e, b"localSheetId")?
                        .and_then(|value| value.parse::<u32>().ok())
                        .map(SheetId);
                    let hidden = attr(&e, b"hidden")?.is_some_and(|value| is_truthy(&value));
                    let formula = collect_text(&mut reader, &mut depth)?;
                    let defined = DefinedName {
                        name,
                        formula,
                        local_sheet,
                        hidden,
                    };
                    defined_name_bytes =
                        defined_name_bytes.saturating_add(defined.retained_bytes());
                    if defined_name_bytes > MAX_DEFINED_NAME_BYTES {
                        return Err(ParseError::TooManyDefinedNames);
                    }
                    defined_names.push(defined);
                }
                _ => {}
            },
            Event::End(e)
                if e.name().local_name().as_ref() == b"sheets"
                    && sheets_depth.is_some_and(|sheets| depth < sheets) =>
            {
                sheets_depth = None;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(WorkbookMeta {
        full_precision,
        iterate,
        date_system,
        active_sheet: active_sheet.unwrap_or(SheetId(0)),
        sheets,
        defined_names,
    })
}

#[derive(Clone)]
struct Relationship {
    target: String,
    kind: Option<String>,
    external: bool,
}

impl Relationship {
    fn is_table(&self) -> bool {
        self.kind
            .as_deref()
            .and_then(|kind| kind.rsplit('/').next())
            .is_some_and(|kind| kind == "table")
    }

    fn is_worksheet(&self) -> bool {
        self.kind
            .as_deref()
            .and_then(|kind| kind.rsplit('/').next())
            .is_none_or(|kind| kind == "worksheet")
    }
}

/// The table parts the sheet at `sheet_path` relates to, from its relationship part's bytes; `None`
/// when the part cannot be read.
#[doc(hidden)]
pub fn sheet_table_targets(rels: &[u8], sheet_path: &str) -> Option<Vec<String>> {
    let base = sheet_path.rsplit_once('/').map_or("", |(dir, _)| dir);
    let relationships = parse_rels(rels).ok()?;
    let tables = relationships
        .values()
        .filter(|relationship| !relationship.external && relationship.is_table());
    Some(
        tables
            .map(|relationship| resolve_part_name(base, &relationship.target))
            .collect(),
    )
}

/// map relationship id -> relationship metadata from a `.rels` part.
fn parse_rels(data: &[u8]) -> Result<BTreeMap<String, Relationship>, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut map = BTreeMap::new();

    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if local_name(&e) == b"Relationship" => {
                if let (Some(id), Some(target)) = (attr(&e, b"Id")?, attr(&e, b"Target")?) {
                    let kind = attr(&e, b"Type")?;
                    let external = attr(&e, b"TargetMode")?
                        .is_some_and(|mode| mode.eq_ignore_ascii_case("external"));
                    map.insert(
                        id,
                        Relationship {
                            target,
                            kind,
                            external,
                        },
                    );
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(map)
}

type ParsedTable = (Table, Option<TableStyleInfo>);

/// Read every `table` relationship of one worksheet into the model. A part that
/// is absent or lacks a usable `ref`/name is skipped: it stays preserved on the
/// package either way, and a structured reference to it reports `#REF!`.
fn collect_tables(
    parts: &[(String, Vec<u8>)],
    worksheet_path: &str,
    sheet_rels: &BTreeMap<String, Relationship>,
    sheet: SheetId,
    out: &mut Vec<(String, ParsedTable)>,
) -> Result<(), ParseError> {
    let base = worksheet_path.rsplit_once('/').map_or("", |(dir, _)| dir);
    let mut seen = PartNames::default();
    for relationship in sheet_rels.values() {
        if relationship.external || !relationship.is_table() {
            continue;
        }
        let path = resolve_part_name(base, &relationship.target);
        if !seen.push(path.clone()) {
            continue;
        }
        let Some((path, bytes)) = find_entry(parts, &path) else {
            continue;
        };
        if let Some(table) = parse_table(bytes, sheet)? {
            if out.len() >= MAX_TABLES {
                return Err(ParseError::Malformed("table count exceeded cap".into()));
            }
            out.push((path.to_owned(), table));
        }
    }
    Ok(())
}

#[cfg(test)]
thread_local! {
    static TABLE_PARSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Table parts parsed since the last call.
#[cfg(test)]
pub(crate) fn take_table_parses() -> usize {
    TABLE_PARSES.replace(0)
}

struct TableAlternate {
    depth: usize,
    column_count: usize,
    branch: bool,
}

/// One `xl/tables/tableN.xml` part. `headerRowCount` defaults to 1 and
/// `totalsRowCount` to 0, both clamped to the rows the `ref` actually spans.
fn parse_table(data: &[u8], sheet: SheetId) -> Result<Option<ParsedTable>, ParseError> {
    #[cfg(test)]
    TABLE_PARSES.set(TABLE_PARSES.get() + 1);
    let mut reader = reader(data);
    let mut depth = 0;
    let mut table: Option<Table> = None;
    let mut style = None;
    let mut alternates: Vec<TableAlternate> = Vec::new();
    let mut columns = None;
    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if depth == 1 && local_name(&e) == b"table" => {
                let Some(reference) = attr(&e, b"ref")? else {
                    return Ok(None);
                };
                let Ok(range) = CellRange::parse_a1(&reference) else {
                    return Ok(None);
                };
                let Some(name) = attr(&e, b"displayName")?.or(attr(&e, b"name")?) else {
                    return Ok(None);
                };
                let rows = range.end.row - range.start.row + 1;
                let header_rows = row_count_attr(&e, b"headerRowCount", 1)?.min(rows);
                let totals_rows = row_count_attr(&e, b"totalsRowCount", 0)?.min(rows - header_rows);
                table = Some(Table {
                    name: unescape_name(&name),
                    sheet,
                    range,
                    header_rows,
                    totals_rows,
                    columns: Vec::new(),
                    style: Vec::new(),
                    created: None,
                });
            }
            Event::Start(e) if local_name(&e) == b"tableStyleInfo" && table.is_some() => {
                style = TableStyleInfo::parse(&e)?;
            }
            Event::Start(e) => {
                let Some(table) = table.as_mut() else {
                    continue;
                };
                let name = e.local_name();
                if let Some(alternate) = alternates.last_mut() {
                    if depth == alternate.depth + 1 {
                        alternate.branch = table.columns.len() == alternate.column_count
                            && matches!(name.as_ref(), b"Choice" | b"Fallback");
                        continue;
                    }
                    if !alternate.branch {
                        continue;
                    }
                }
                let table_depth = depth - 2 * alternates.len();
                match (table_depth, name.as_ref()) {
                    (2, b"tableColumns") => columns = Some(depth),
                    (2 | 3, b"AlternateContent") if table_depth == 2 || columns.is_some() => {
                        alternates.push(TableAlternate {
                            depth,
                            column_count: table.columns.len(),
                            branch: false,
                        });
                    }
                    (3, b"tableColumn") if columns.is_some() => {
                        if table.columns.len() >= MAX_TABLE_COLUMNS {
                            return Err(ParseError::Malformed(
                                "table column count exceeded cap".into(),
                            ));
                        }
                        let name = attr(&e, b"name")?.unwrap_or_default();
                        table.columns.push(unescape_name(&name));
                    }
                    _ => {}
                }
            }
            Event::End(_) => {
                if columns == Some(depth + 1) {
                    columns = None;
                }
                if alternates
                    .last()
                    .is_some_and(|alternate| alternate.depth == depth + 1)
                {
                    alternates.pop();
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(table.map(|table| (table, style)))
}

fn row_count_attr(
    e: &quick_xml::events::BytesStart,
    name: &[u8],
    default: u32,
) -> Result<u32, ParseError> {
    Ok(attr(e, name)?
        .and_then(|value| value.trim().parse::<u32>().ok())
        .unwrap_or(default))
}

/// Decode the `_xHHHH_` escapes excel writes for characters a name cannot hold
/// literally; `_x005F_` is its own escape for a leading underscore.
pub(crate) fn unescape_name(source: &str) -> String {
    unescape_text(Cow::Borrowed(source)).into_owned()
}

fn unescape_text(source: Cow<'_, str>) -> Cow<'_, str> {
    if !source.contains("_x") && !source.contains("_X") {
        return source;
    }
    let bytes = source.as_bytes();
    let mut out = String::with_capacity(source.len());
    let mut index = 0;
    while index < bytes.len() {
        let escape = bytes.get(index) == Some(&b'_')
            && matches!(bytes.get(index + 1), Some(b'x' | b'X'))
            && bytes.get(index + 6) == Some(&b'_')
            && bytes[index + 2..index + 6]
                .iter()
                .all(u8::is_ascii_hexdigit);
        if escape {
            let code = u32::from_str_radix(&source[index + 2..index + 6], 16).unwrap_or(0);
            if let Some(decoded) = char::from_u32(code) {
                out.push(decoded);
                index += 7;
                continue;
            }
        }
        let rest = &source[index..];
        let c = rest.chars().next().unwrap_or('\u{0}');
        out.push(c);
        index += c.len_utf8();
    }
    Cow::Owned(out)
}

/// pick the worksheet part path: the relationship target, else the
/// conventional positional name.
fn worksheet_path(relationship: Option<&Relationship>, idx: usize) -> String {
    relationship
        .filter(|relationship| !relationship.external)
        .map(|relationship| resolve_part_path("xl", &relationship.target))
        .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", idx + 1))
}

fn relationship_part_path(path: &str) -> String {
    match path.rsplit_once('/') {
        Some((directory, file)) => format!("{directory}/_rels/{file}.rels"),
        None => format!("_rels/{path}.rels"),
    }
}

/// parse shared strings as plain model text while package capture retains runs,
/// noting which entries carried formatted runs.
fn parse_shared_strings(data: &[u8]) -> Result<(Vec<String>, BTreeSet<usize>), ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut strings = Vec::new();
    let mut rich = BTreeSet::new();

    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if local_name(&e) == b"si" => {
                if strings.len() >= MAX_SHARED_STRINGS {
                    return Err(ParseError::TooManyStrings);
                }
                let (text, runs) = collect_string_item(&mut reader, &mut depth)?;
                if runs {
                    rich.insert(strings.len());
                }
                strings.push(text);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((strings, rich))
}

/// [`collect_text`] over a string item (`<si>` or `<is>`) without its `<rPh>` phonetic text,
/// and whether it holds `<r>` runs.
fn collect_string_item(
    reader: &mut quick_xml::Reader<&[u8]>,
    depth: &mut usize,
) -> Result<(String, bool), ParseError> {
    let target = *depth;
    let mut out = String::new();
    let mut runs = false;
    let mut text: Option<(usize, String)> = None;
    let mut phonetic: Option<usize> = None;
    loop {
        match next_event(reader, depth)? {
            Event::Start(e) if phonetic.is_none() => {
                let name = local_name(&e);
                if *depth == target + 1 && name == b"r" {
                    runs = true;
                }
                if name == b"rPh" {
                    phonetic = Some(*depth);
                } else if text.is_none() && name == b"t" {
                    text = Some((*depth, String::new()));
                }
            }
            Event::Text(t) if phonetic.is_some() => {
                t.xml10_content().map_err(xml_err)?;
            }
            Event::Text(t) if phonetic.is_none() => {
                push_item_text(&mut text, &mut out, &t.xml10_content().map_err(xml_err)?)
            }
            Event::CData(t) if phonetic.is_some() => {
                t.xml10_content().map_err(xml_err)?;
            }
            Event::CData(t) if phonetic.is_none() => {
                push_item_text(&mut text, &mut out, &t.xml10_content().map_err(xml_err)?)
            }
            Event::GeneralRef(r) if phonetic.is_some() => {
                resolve_entity(&r.decode().map_err(xml_err)?)?;
            }
            Event::GeneralRef(r) if phonetic.is_none() => {
                let name = r.decode().map_err(xml_err)?;
                push_item_text(&mut text, &mut out, &resolve_entity(&name)?);
            }
            Event::End(_) if *depth < target => break,
            Event::End(_) => {
                if phonetic.is_some_and(|opened| *depth < opened) {
                    phonetic = None;
                }
                if let Some((_, value)) = text.take_if(|(opened, _)| *depth < *opened) {
                    out.push_str(&unescape_name(&value));
                }
            }
            Event::Eof => return Err(ParseError::Malformed("unexpected eof in text".into())),
            _ => {}
        }
    }
    Ok((out, runs))
}

/// Text of the open `<t>`, decoded once the element ends, or item text outside one.
fn push_item_text(text: &mut Option<(usize, String)>, out: &mut String, value: &str) {
    match text {
        Some((_, pending)) => pending.push_str(value),
        None => out.push_str(value),
    }
}

/// What a source worksheet's cells said that the model does not keep.
#[doc(hidden)]
#[derive(Clone, Debug, Default, PartialEq)]
pub struct SourceCellFacts {
    /// Formula cells written without a cached `<v>` result.
    pub uncached_formulas: BTreeSet<(u32, u32)>,
    /// Cells with a formula or `t` type but no `<v>` text and no `t="inlineStr"` `<is>` text.
    pub blank_results: BTreeSet<(u32, u32)>,
    /// Whether an array formula's range was too large or malformed to keep.
    pub dropped_array_ranges: bool,
    /// Whether a formula stands for a what-if data table, whose cells are its attributes.
    pub(crate) data_tables: bool,
    /// Inline strings authored with formatted runs, with the text the model keeps.
    pub rich_inline: BTreeMap<(u32, u32), String>,
    /// A formula read from a wrapped cell whose address can recur in another branch.
    pub alternate_formulas: bool,
    pub alternate_cells: BTreeSet<(u32, u32)>,
    pub alternate_rows: BTreeSet<u32>,
    pub(crate) alternate_spans: Vec<crate::patch::AlternateSpan>,
    pub(crate) non_inert_alternate: bool,
    pub(crate) sheet_data_alternate_formulas: bool,
    pub(crate) alternate_formula_texts: Vec<String>,
}

impl SourceCellFacts {
    pub fn has_sheet_data_alternates(&self) -> bool {
        self.non_inert_alternate || !self.alternate_spans.is_empty()
    }

    /// Whether a formula stands for a what-if data table.
    pub fn has_data_tables(&self) -> bool {
        self.data_tables
    }
}

#[derive(Clone, Debug, Default)]
pub(crate) struct WorksheetCellFacts {
    pub(crate) source: SourceCellFacts,
    pub(crate) saved_scroll_cell: Option<CellRef>,
    pub(crate) alternate_cells: BTreeSet<(u32, u32)>,
    // The XML and model disagree about whether these cells hold a cache.
    cache_presence_overrides: BTreeSet<(u32, u32)>,
    /// The part the cells were read from, and where they stand in it; see [`cells_apart`].
    pub(crate) part: String,
    pub(crate) cells: Option<Range<usize>>,
}

impl WorksheetCellFacts {
    pub(crate) fn has_cached_value(&self, at: CellRef, cell: Option<&Cell>) -> bool {
        cell.is_some_and(|cell| cell.value != CellValue::Empty)
            ^ self.cache_presence_overrides.contains(&(at.row, at.col))
    }
}

/// in-progress cell state accumulated between a `<c>` start and its end.
#[derive(Default)]
struct CellBuild<'a> {
    depth: usize,
    addr: Option<CellRef>,
    ty: Option<Cow<'a, str>>,
    style: Option<u32>,
    value_text: Option<Cow<'a, str>>,
    inline_text: Option<Cow<'a, str>>,
    inline_runs: bool,
    formula: Option<String>,
    /// Depth of an `mc:AlternateContent` directly under the cell.
    alternate: Option<usize>,
    /// Depth of that block's `mc:Fallback`, whose children are read as the cell's own.
    fallback: Option<usize>,
}

struct SheetData<'a> {
    sheet: Sheet,
    rows: SheetRows,
    columns: ColumnRuns,
    col_cursor: u32,
    cell_count: u64,
    row_style_count: usize,
    alternate_depth: usize,
    shared_formulas: SharedFormulas,
    shared: &'a [String],
    shared_string_cells: &'a mut SharedStringCells,
    legacy: &'a mut LegacySheetDimensions,
    facts: &'a mut WorksheetCellFacts,
    date_system: DateSystem,
}

impl SheetData<'_> {
    fn start_row<'a>(
        &mut self,
        attrs: &impl Attributes<'a>,
        depth: usize,
    ) -> Result<(), ParseError> {
        let Some(row) = self.rows.enter(attrs, depth)? else {
            return Ok(());
        };
        self.col_cursor = 0;
        if attrs.value(b"customFormat")?.is_some_and(|v| is_truthy(&v)) {
            let style = attrs
                .value(b"s")?
                .and_then(|value| value.parse::<u32>().ok())
                .unwrap_or(0);
            self.row_style_count += 1;
            if self.row_style_count > MAX_ROW_STYLES {
                return Err(ParseError::TooManyRowStyles);
            }
            self.sheet.row_styles.insert(row, style);
        }
        let height = attrs
            .value(b"ht")?
            .and_then(|v| v.parse::<f64>().ok())
            .map(|h| h.min(MAX_ROW_HEIGHT_PT));
        if let Some(height) = height {
            self.legacy.row_heights.insert(row, height);
        }
        if attrs
            .value(b"hidden")?
            .is_some_and(|value| is_truthy(&value))
        {
            self.sheet.row_heights.insert(row, 0.0);
            if let Some(height) = height.filter(|height| *height > 0.0) {
                self.sheet.hidden_row_heights.insert(row, height);
            }
        } else if let Some(height) = height {
            self.sheet.row_heights.insert(row, height);
        }
        Ok(())
    }

    fn start_cell<'a>(
        &mut self,
        attrs: &impl Attributes<'a>,
        depth: usize,
    ) -> Result<CellBuild<'a>, ParseError> {
        self.cell_count += 1;
        xlsx_model::progress::tick();
        if self.cell_count > MAX_CELLS {
            return Err(ParseError::TooManyCells);
        }
        let addr = match attrs.value(b"r")? {
            Some(v) => CellRef::parse_a1(&v)
                .map_err(|_| ParseError::Malformed(format!("bad cell ref {v:?}")))?,
            None => CellRef::new(self.rows.last.unwrap_or(0), self.col_cursor),
        };
        if self.alternate_depth > 0 {
            self.facts.alternate_cells.insert((addr.row, addr.col));
        }
        self.col_cursor = addr.col;
        let style = attrs.value(b"s")?.and_then(|v| v.parse::<u32>().ok());
        Ok(CellBuild {
            depth,
            addr: Some(addr),
            ty: attrs.value(b"t")?,
            style,
            ..CellBuild::default()
        })
    }

    fn formula(
        &mut self,
        cell: &mut CellBuild<'_>,
        element: &BytesStart<'_>,
        text: String,
    ) -> Result<(), ParseError> {
        if let Some(origin) = cell.addr {
            self.shared_formulas.record(element, origin, &text)?;
            record_array_formula(element, origin, &mut self.sheet, self.facts)?;
        }
        cell.formula = Some(text);
        self.facts.source.alternate_formulas |= self.alternate_depth > 0;
        Ok(())
    }

    fn end_cell(&mut self, cell: Option<CellBuild<'_>>) -> Result<(), ParseError> {
        if let Some(cell) = cell {
            finalize_cell(
                cell,
                self.shared,
                &mut self.sheet,
                &self.columns,
                self.shared_string_cells,
                self.facts,
                self.date_system,
            )?;
        }
        self.col_cursor += 1;
        Ok(())
    }

    fn ordinary_rows(&mut self, input: &[u8]) -> Result<usize, ParseError> {
        ordinary_rows::consume(input, |row| {
            self.start_row(row, 3)?;
            for source in row.drain_cells() {
                let mut cell = self.start_cell(&source, 4)?;
                if let Some((tag, text)) = source.formula {
                    let element = BytesStart::from_content(tag, 1);
                    self.formula(&mut cell, &element, text.into_owned())?;
                }
                cell.value_text = source.value_text;
                cell.inline_text = source.inline_text.map(unescape_text);
                self.end_cell(Some(cell))?;
            }
            self.rows.leave(2);
            Ok(())
        })
    }
}

/// Whether the XML reader takes text for UTF-8. It decodes by the first bytes of a part and by
/// any declaration it passes; every other encoding gives these two bytes another meaning.
fn reads_utf8(decoder: Decoder) -> bool {
    decoder.decode("é".as_bytes()).is_ok_and(|text| text == "é")
}

/// parse one worksheet into a `Sheet`: cells (values, cached formulas, types),
/// merges, and column/row sizing. `shared` resolves `t="s"` indices.
#[allow(clippy::too_many_arguments)]
fn parse_worksheet(
    name: &str,
    data: &[u8],
    shared: &[String],
    relationships: &BTreeMap<String, Relationship>,
    shared_string_cells: &mut SharedStringCells,
    legacy: &mut LegacySheetDimensions,
    facts: &mut WorksheetCellFacts,
    dxfs: &[DifferentialFormat],
    date_system: DateSystem,
) -> Result<Sheet, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut state = SheetData {
        sheet: Sheet::new(name),
        rows: SheetRows::default(),
        columns: ColumnRuns::default(),
        col_cursor: 0,
        cell_count: 0,
        row_style_count: 0,
        alternate_depth: 0,
        shared_formulas: SharedFormulas::default(),
        shared,
        shared_string_cells,
        legacy,
        facts,
        date_system,
    };
    let mut cur: Option<CellBuild<'_>> = None;
    let mut hyperlink_count: usize = 0;
    let mut seen_view = false;
    let mut in_sheet_views = false;
    let mut seen_scroll_view = false;
    let mut has_pane = false;
    let mut cells_from = None;
    let mut cells = None;
    let mut skipped = 0;
    let mut refused = 0;
    let mut pause = 0u32;

    loop {
        let before = reader.buffer_position() as usize + skipped;
        let mut try_rows = false;
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) if cur.is_some() => {
                let Some(c) = cur.as_mut() else {
                    continue;
                };
                let name = local_name(&e);
                if depth == c.depth + 1 {
                    let alternate = name.as_slice() == b"AlternateContent";
                    c.alternate = alternate.then_some(depth);
                    c.fallback = None;
                    if alternate {
                        continue;
                    }
                }
                if c.alternate.is_some_and(|at| depth == at + 1) {
                    c.fallback = (name.as_slice() == b"Fallback").then_some(depth);
                    continue;
                }
                let direct = depth == c.depth + 1;
                if !direct && !c.fallback.is_some_and(|at| depth == at + 1) {
                    continue;
                }
                match name.as_slice() {
                    b"v" => {
                        c.value_text = Some(Cow::Owned(collect_text(&mut reader, &mut depth)?));
                    }
                    b"f" => {
                        let text = collect_text(&mut reader, &mut depth)?;
                        if c.formula.is_some() && !direct {
                            continue;
                        }
                        state.formula(c, &e, text)?;
                    }
                    b"is" => {
                        let (text, runs) = collect_string_item(&mut reader, &mut depth)?;
                        c.inline_text = Some(Cow::Owned(text));
                        c.inline_runs = runs;
                    }
                    _ => {}
                }
            }
            Event::Start(e) => match local_name(&e).as_slice() {
                b"sheetData" => {
                    state.rows.enter_data(depth);
                    if depth == 2 {
                        cells_from = Some(reader.buffer_position() as usize + skipped);
                        let end = data.len() - reader.get_ref().len();
                        try_rows = !data[..end].ends_with(b"/>");
                    }
                }
                b"row" => state.start_row(&e, depth)?,
                b"c" => cur = Some(state.start_cell(&e, depth)?),
                b"AlternateContent" => {
                    state.alternate_depth += 1;
                }
                b"mergeCell" => {
                    if let Some(r) = attr(&e, b"ref")? {
                        let range = CellRange::parse_a1(&r)
                            .map_err(|_| ParseError::Malformed(format!("bad merge ref {r:?}")))?;
                        state.sheet.merges.push(range);
                    }
                }
                b"pane" => {
                    has_pane = true;
                    if state.sheet.freeze_pane.is_none() {
                        state.sheet.freeze_pane = parse_freeze_pane(&e)?;
                    }
                }
                b"hyperlink" => {
                    hyperlink_count += 1;
                    if hyperlink_count > MAX_HYPERLINKS {
                        return Err(ParseError::TooManyHyperlinks);
                    }
                    if let Some(link) = parse_hyperlink(&e, relationships)? {
                        state.sheet.hyperlinks.push(link);
                    }
                }
                b"col" => parse_col(&e, &mut state.sheet, &mut state.columns, state.legacy)?,
                b"sheetFormatPr" => {
                    state.sheet.format = SheetFormat {
                        default_row_height_pt: attr(&e, b"defaultRowHeight")?
                            .and_then(|v| v.parse::<f64>().ok())
                            .filter(|h| h.is_finite() && (0.0..=MAX_ROW_HEIGHT_PT).contains(h)),
                        custom_height: attr(&e, b"customHeight")?
                            .is_some_and(|value| is_truthy(&value)),
                        zero_height: attr(&e, b"zeroHeight")?
                            .is_some_and(|value| is_truthy(&value)),
                        default_col_width: attr(&e, b"defaultColWidth")?
                            .and_then(|v| v.parse::<f64>().ok())
                            .filter(|w| w.is_finite() && (0.0..=MAX_COL_WIDTH_CHARS).contains(w)),
                        base_col_width: attr(&e, b"baseColWidth")?
                            .and_then(|v| v.parse::<u32>().ok())
                            .filter(|w| f64::from(*w) <= MAX_COL_WIDTH_CHARS),
                        ..state.sheet.format
                    };
                }
                b"sheetViews" if depth == 2 => in_sheet_views = true,
                b"sheetView" => {
                    if !seen_view {
                        seen_view = true;
                        state.sheet.format.hide_gridlines = attr(&e, b"showGridLines")?
                            .is_some_and(|value| matches!(value.as_str(), "0" | "false"));
                    }
                    if in_sheet_views && depth == 3 && !seen_scroll_view {
                        seen_scroll_view = true;
                        state.facts.saved_scroll_cell = e
                            .try_get_attribute(b"topLeftCell")
                            .ok()
                            .flatten()
                            .and_then(|attribute| {
                                let value = attribute
                                    .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                                    .ok()?;
                                CellRef::parse_a1(&value).ok()
                            })
                            .filter(|cell| cell.row != 0 || cell.col != 0)
                            .map(|cell| CellRef::new(cell.row, cell.col));
                    }
                }
                _ => {}
            },
            Event::End(_) if cur.as_ref().is_some_and(|cell| depth >= cell.depth) => {}
            Event::End(e) => {
                let name = e.name();
                match name.local_name().as_ref() {
                    b"c" => state.end_cell(cur.take())?,
                    b"sheetData" => {
                        state.rows.leave(depth);
                        if depth == 1
                            && let Some(from) = cells_from.take()
                        {
                            cells.get_or_insert(from..before);
                        }
                    }
                    b"row" => {
                        state.rows.leave(depth);
                        try_rows = depth == 2 && state.rows.data == Some(2);
                    }
                    b"sheetViews" if depth == 1 => in_sheet_views = false,
                    b"AlternateContent" => {
                        state.alternate_depth = state.alternate_depth.saturating_sub(1);
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
        if try_rows && state.alternate_depth == 0 && reads_utf8(reader.decoder()) {
            if pause > 0 {
                pause -= 1;
                continue;
            }
            let input = *reader.get_ref();
            let consumed = state.ordinary_rows(input)?;
            *reader.get_mut() = &input[consumed..];
            skipped += consumed;
            // Each refusal in a row doubles the rows that the XML reader gets before the next try.
            refused = if consumed == 0 {
                (refused + 1).min(6)
            } else {
                0
            };
            pause = (1 << refused) - 1;
        }
    }
    if has_pane {
        state.facts.saved_scroll_cell = None;
    }
    let mut sheet = state.sheet;
    state.shared_formulas.resolve(&mut sheet)?;
    normalize_merges(&mut sheet.merges);
    state.facts.cells = cells_apart(data, cells);
    let names = |name: &[u8]| memchr::memmem::find(data, name).is_some();
    let (rules, filter) = (names(b"conditionalFormatting"), names(b"autoFilter"));
    if rules || filter {
        let rest = without_cells(data, &state.facts.cells);
        if rules {
            sheet.conditional_formats = parse_conditional_formats(&rest, dxfs)?;
        }
        if filter {
            sheet.auto_filter = parse_auto_filter(&rest)?;
        }
    }
    Ok(sheet)
}

/// Where in `data` the cells stand that a reader counted at `cells`, when the rest of the sheet
/// reads the same without them. Cells that declare a namespace or an encoding must stay, for
/// what a reader makes of either.
fn cells_apart(data: &[u8], cells: Option<Range<usize>>) -> Option<Range<usize>> {
    let bom = crate::xml::utf8_bom_len(data);
    let cells = cells.map(|cells| bom + cells.start..bom + cells.end)?;
    let declares = |name: &[u8]| memchr::memmem::find(&data[cells.clone()], name).is_some();
    let apart = !cells.is_empty()
        && data[..cells.start].ends_with(b">")
        && data[cells.end..].starts_with(b"</")
        && !declares(b"xmlns")
        && !declares(b"<?xml");
    apart.then_some(cells)
}

/// `data` with an empty `<sheetData>` where [`cells_apart`] found the cells. Conditional
/// formats, the filter and all else directly under the root is still in it.
pub(crate) fn without_cells<'a>(data: &'a [u8], cells: &Option<Range<usize>>) -> Cow<'a, [u8]> {
    match cells {
        Some(cells) => Cow::Owned([&data[..cells.start], &data[cells.end..]].concat()),
        None => Cow::Borrowed(data),
    }
}

fn parse_auto_filter(data: &[u8]) -> Result<Option<xlsx_model::AutoFilter>, ParseError> {
    let template = crate::package::XmlTemplate::capture(data)?;
    let sources = template.children_named("autoFilter").collect::<Vec<_>>();
    let Some(source) = sources.first() else {
        return Ok(None);
    };
    let mut reader = reader(&source.bytes);
    let mut depth = 0;
    let mut range = None;
    let mut filter_columns = Vec::new();
    let mut has_sort_state = false;
    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(e) | Event::Empty(e) => match local_name(&e).as_slice() {
                b"autoFilter" if range.is_none() => {
                    range = attr(&e, b"ref")?.and_then(|value| CellRange::parse_a1(&value).ok());
                }
                b"filterColumn" => {
                    filter_columns.push(
                        attr(&e, b"colId")?
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(u32::MAX),
                    );
                }
                b"sortState" => has_sort_state = true,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    let Some(range) = range else {
        return Ok(None);
    };
    Ok(Some(xlsx_model::AutoFilter {
        range,
        raw_xml: Some(
            String::from_utf8(source.bytes.clone())
                .map_err(|e| ParseError::Malformed(e.to_string()))?,
        ),
        source_count: sources.len() as u32,
        filter_columns,
        has_sort_state,
    }))
}

fn parse_conditional_formats(
    data: &[u8],
    dxfs: &[DifferentialFormat],
) -> Result<Vec<ConditionalFormatting>, ParseError> {
    let bom = crate::xml::utf8_bom_len(data);
    let mut reader = reader(data);
    let mut depth = 0usize;
    let mut groups: Vec<ConditionalFormatting> = Vec::new();
    let mut group: Option<ConditionalFormatting> = None;
    let mut rule: Option<ConditionalFormatRule> = None;
    let mut rule_start = 0usize;
    let mut formula: Option<String> = None;
    let mut next_id = 1u64;
    loop {
        let before = bom + reader.buffer_position() as usize;
        let event = next_event(&mut reader, &mut depth)?;
        let after = bom + reader.buffer_position() as usize;
        match event {
            Event::Start(e) if local_name(&e) == b"conditionalFormatting" && depth == 2 => {
                group = Some(ConditionalFormatting {
                    sqref: attr(&e, b"sqref")?.unwrap_or_default(),
                    rules: Vec::new(),
                });
            }
            Event::Start(e) if local_name(&e) == b"cfRule" && depth == 3 && group.is_some() => {
                if next_id > 65_536 {
                    return Err(ParseError::Malformed("too many conditional formats".into()));
                }
                rule_start = before;
                let dxf_id = attr(&e, b"dxfId")?.and_then(|value| value.parse::<u32>().ok());
                rule = Some(ConditionalFormatRule {
                    id: format!("cf{next_id}"),
                    rule_type: attr(&e, b"type")?.unwrap_or_default(),
                    operator: attr(&e, b"operator")?,
                    formulas: Vec::new(),
                    priority: attr(&e, b"priority")?
                        .and_then(|value| value.parse::<u32>().ok())
                        .unwrap_or(0),
                    dxf_id,
                    format: dxf_id
                        .and_then(|index| dxfs.get(index as usize))
                        .cloned()
                        .unwrap_or_default(),
                    raw_xml: None,
                });
                next_id += 1;
            }
            Event::Start(e) if local_name(&e) == b"formula" && rule.is_some() => {
                formula = Some(String::new());
                let _ = e;
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"cfvo" && rule.is_some() => {
                if attr(&e, b"type")?.as_deref() == Some("formula")
                    && let Some(value) = attr(&e, b"val")?
                {
                    rule.as_mut().unwrap().formulas.push(value);
                }
            }
            Event::Text(t) if formula.is_some() => {
                formula
                    .as_mut()
                    .unwrap()
                    .push_str(&t.xml10_content().map_err(xml_err)?);
            }
            Event::CData(t) if formula.is_some() => {
                formula
                    .as_mut()
                    .unwrap()
                    .push_str(&t.xml10_content().map_err(xml_err)?);
            }
            Event::GeneralRef(r) if formula.is_some() => {
                let name = r.decode().map_err(xml_err)?;
                formula.as_mut().unwrap().push_str(&resolve_entity(&name)?);
            }
            Event::End(e) if e.name().local_name().as_ref() == b"formula" && formula.is_some() => {
                if let (Some(rule), Some(formula)) = (&mut rule, formula.take()) {
                    rule.formulas.push(formula);
                }
            }
            Event::End(e)
                if e.name().local_name().as_ref() == b"cfRule" && depth == 2 && rule.is_some() =>
            {
                let mut rule = rule.take().unwrap();
                rule.raw_xml = std::str::from_utf8(&data[rule_start.min(after)..after])
                    .ok()
                    .map(str::to_owned);
                if let Some(group) = &mut group {
                    group.rules.push(rule);
                }
            }
            Event::End(e)
                if e.name().local_name().as_ref() == b"conditionalFormatting"
                    && depth == 1
                    && group.is_some() =>
            {
                groups.push(group.take().unwrap());
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(groups)
}

/// The attribute `name` of the `<cfRule>` a rule's `raw_xml` holds.
pub fn cf_rule_attribute(raw_xml: &str, name: &str) -> Option<String> {
    let mut reader = reader(raw_xml.as_bytes());
    let mut depth = 0;
    match next_event(&mut reader, &mut depth).ok()? {
        Event::Start(e) if local_name(&e) == b"cfRule" => attr(&e, name.as_bytes()).ok()?,
        _ => None,
    }
}

/// One `<cfvo>` of a color scale with the color at it.
#[derive(Debug, Clone, PartialEq)]
pub struct ColorScaleStop {
    /// `min`, `max`, `num`, `percent`, `percentile` or `formula`.
    pub kind: String,
    pub value: Option<String>,
    pub color: Color,
}

/// The stops of the `<colorScale>` a rule's `raw_xml` holds, when it has two
/// or three with a color each.
pub fn cf_color_scale(raw_xml: &str) -> Option<Vec<ColorScaleStop>> {
    let mut reader = reader(raw_xml.as_bytes());
    let mut depth = 0;
    let mut values = Vec::new();
    let mut colors = Vec::new();
    let mut inside = false;
    while values.len() <= 3 && colors.len() <= 3 {
        match next_event(&mut reader, &mut depth).ok()? {
            Event::Start(e) if local_name(&e) == b"colorScale" => inside = true,
            Event::End(e) if e.name().local_name().as_ref() == b"colorScale" => break,
            Event::Start(e) | Event::Empty(e) if inside => match local_name(&e).as_slice() {
                b"cfvo" => values.push((attr(&e, b"type").ok()??, attr(&e, b"val").ok()?)),
                b"color" => colors.push(parse_color(&e).ok()??),
                _ => {}
            },
            Event::Eof => return None,
            _ => {}
        }
    }
    (matches!(values.len(), 2 | 3) && values.len() == colors.len()).then(|| {
        values
            .into_iter()
            .zip(colors)
            .map(|((kind, value), color)| ColorScaleStop { kind, value, color })
            .collect()
    })
}

fn record_array_formula(
    element: &quick_xml::events::BytesStart,
    origin: CellRef,
    sheet: &mut Sheet,
    facts: &mut WorksheetCellFacts,
) -> Result<(), ParseError> {
    let kind = attr(element, b"t")?;
    facts.source.data_tables |= kind.as_deref() == Some("dataTable");
    if kind.as_deref() != Some("array") {
        return Ok(());
    }
    let range = attr(element, b"ref")?.and_then(|reference| CellRange::parse_a1(&reference).ok());
    if let Some(range) = range.filter(|range| {
        let rows = u64::from(range.end.row - range.start.row) + 1;
        let cols = u64::from(range.end.col - range.start.col) + 1;
        rows * cols <= xlsx_model::MAX_SPILL_CELLS as u64 && range.contains(origin)
    }) {
        sheet.set_array_formula(origin, range);
    } else {
        facts.source.dropped_array_ranges = true;
    }
    Ok(())
}

fn parse_hyperlink(
    element: &quick_xml::events::BytesStart,
    relationships: &BTreeMap<String, Relationship>,
) -> Result<Option<Hyperlink>, ParseError> {
    let Some(reference) = attr(element, b"ref")? else {
        return Ok(None);
    };
    let range = CellRange::parse_a1(&reference)
        .map_err(|_| ParseError::Malformed(format!("bad hyperlink ref {reference:?}")))?;
    let range = CellRange {
        start: CellRef::new(range.start.row, range.start.col),
        end: CellRef::new(range.end.row, range.end.col),
    };
    let external_target = attr(element, b"id")?
        .and_then(|id| relationships.get(&id))
        .filter(|relationship| {
            relationship.external
                && relationship
                    .kind
                    .as_deref()
                    .is_some_and(|kind| kind.ends_with("/hyperlink"))
        })
        .map(|relationship| relationship.target.clone())
        .filter(|target| !target.is_empty());
    let location = attr(element, b"location")?.filter(|location| !location.is_empty());
    if external_target.is_none() && location.is_none() {
        return Ok(None);
    }
    Ok(Some(Hyperlink {
        range,
        external_target,
        location,
        tooltip: attr(element, b"tooltip")?,
        display: attr(element, b"display")?,
    }))
}

fn parse_freeze_pane(
    element: &quick_xml::events::BytesStart,
) -> Result<Option<FreezePane>, ParseError> {
    let state = attr(element, b"state")?;
    if !matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
        return Ok(None);
    }
    let rows = frozen_count(attr(element, b"ySplit")?, MAX_ROWS);
    let cols = frozen_count(attr(element, b"xSplit")?, MAX_COLS);
    if rows == 0 && cols == 0 {
        return Ok(None);
    }
    let fallback = CellRef::new(
        rows.min(MAX_ROWS.saturating_sub(1)),
        cols.min(MAX_COLS.saturating_sub(1)),
    );
    let top_left = attr(element, b"topLeftCell")?
        .and_then(|value| CellRef::parse_a1(&value).ok())
        .unwrap_or(fallback);
    Ok(Some(FreezePane::new(rows, cols, top_left)))
}

fn frozen_count(value: Option<String>, limit: u32) -> u32 {
    value
        .and_then(|value| value.parse::<f64>().ok())
        .filter(|value| value.is_finite() && *value >= 0.0 && value.fract() == 0.0)
        .map(|value| value.min(f64::from(limit)) as u32)
        .unwrap_or(0)
}

/// apply a `<col>` width and style across its `[min, max]` span (clamped to
/// sheet bounds). widths are stored per-column since the model has no
/// column-range concept; the style keeps its run, which a whole-sheet `<col>`
/// spans 16,384 columns wide. a negative authored width has no extent to
/// render, so it narrows to zero the way a hidden column does, and one past
/// excel's ceiling opens at the ceiling; the authored value stays in `legacy`
/// and the source span is reused verbatim on save.
fn parse_col(
    e: &quick_xml::events::BytesStart,
    sheet: &mut Sheet,
    columns: &mut ColumnRuns,
    legacy: &mut LegacySheetDimensions,
) -> Result<(), ParseError> {
    xlsx_model::open_timing! {
        let _timing = xlsx_model::open_timing::span("parse_columns");
    }
    let hidden = attr(e, b"hidden")?.is_some_and(|value| is_truthy(&value));
    let authored = attr(e, b"width")?.and_then(|v| v.parse::<f64>().ok());
    let style = attr(e, b"style")?.and_then(|v| v.parse::<u32>().ok());
    if authored.is_none() && !hidden && style.is_none() {
        return Ok(());
    }
    let min = attr(e, b"min")?
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(1);
    let max = attr(e, b"max")?
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(min);
    let min = min.clamp(1, MAX_COLS);
    let max = max.clamp(min, MAX_COLS);
    if let Some(xf) = style {
        if sheet.col_styles.len() >= MAX_COL_STYLES {
            return Err(ParseError::TooManyColumnStyles);
        }
        let run = ColStyle {
            first: min - 1,
            last: max - 1,
            xf,
        };
        sheet.col_styles.push(run);
        columns.push(run);
    }
    let width = match authored {
        _ if hidden => 0.0,
        Some(w) => w.clamp(0.0, MAX_COL_WIDTH_CHARS),
        None => return Ok(()),
    };
    xlsx_model::open_timing! {
        xlsx_model::open_timing::count("parse_dimension_cols", u64::from(max - min + 1));
    }
    for col in min..=max {
        sheet.col_widths.insert(col - 1, width);
        if hidden && let Some(authored) = authored.filter(|authored| *authored > 0.0) {
            sheet
                .hidden_col_widths
                .insert(col - 1, authored.min(MAX_COL_WIDTH_CHARS));
        } else {
            sheet.hidden_col_widths.remove(&(col - 1));
        }
        if let Some(authored) = authored {
            legacy.col_widths.insert(col - 1, authored);
        }
    }
    Ok(())
}

/// turn accumulated cell state into a stored `Cell`, decoding the value per its
/// `t` type. an empty non-styled, non-formula cell is dropped.
fn finalize_cell(
    c: CellBuild<'_>,
    shared: &[String],
    sheet: &mut Sheet,
    columns: &ColumnRuns,
    shared_string_cells: &mut SharedStringCells,
    facts: &mut WorksheetCellFacts,
    date_system: DateSystem,
) -> Result<(), ParseError> {
    let addr = match c.addr {
        Some(a) => a,
        None => return Ok(()),
    };
    let key = (addr.row, addr.col);
    if c.formula.is_some() && c.value_text.is_none() && c.inline_text.is_none() {
        facts.source.uncached_formulas.insert(key);
    }
    let has_cache =
        c.value_text.as_ref().is_some_and(|value| !value.is_empty()) || c.inline_text.is_some();
    let cached = c
        .value_text
        .as_deref()
        .is_some_and(|value| !value.trim().is_empty())
        || (c.ty.as_deref() == Some("inlineStr")
            && c.inline_text
                .as_deref()
                .is_some_and(|text| !text.is_empty()));
    if (c.formula.is_some() || c.ty.is_some()) && !cached {
        facts.source.blank_results.insert(key);
    }
    if c.inline_runs
        && c.ty.as_deref() == Some("inlineStr")
        && let Some(text) = &c.inline_text
    {
        facts.source.rich_inline.insert(key, text.to_string());
    }
    let value = match c.ty.as_deref() {
        Some("s") => {
            let idx = c
                .value_text
                .as_deref()
                .and_then(|v| v.trim().parse::<usize>().ok());
            if let Some(idx) = idx.filter(|idx| *idx < shared.len()) {
                shared_string_cells.insert((addr.row, addr.col), idx);
            }
            match idx.and_then(|i| shared.get(i)) {
                Some(s) => CellValue::Text { value: s.clone() },
                None => CellValue::Empty,
            }
        }
        // a cell that declares inline text but carries no `<is>` holds no value
        Some("inlineStr") => match c.inline_text {
            Some(value) => CellValue::Text {
                value: value.into_owned(),
            },
            None => CellValue::Empty,
        },
        Some("str") => CellValue::Text {
            value: unescape_text(c.value_text.unwrap_or_default()).into_owned(),
        },
        Some("b") => CellValue::Bool {
            value: c.value_text.as_deref() == Some("1"),
        },
        Some("e") => match c.value_text.as_deref().and_then(error_from_str) {
            Some(err) => CellValue::Error { value: err },
            None => CellValue::Text {
                value: c.value_text.unwrap_or_default().into_owned(),
            },
        },
        _ => match c.value_text.as_deref() {
            Some(v) if !v.trim().is_empty() => match v.trim().parse::<f64>() {
                Ok(value) => CellValue::Number { value },
                Err(_) if c.ty.as_deref() == Some("d") => {
                    match crate::iso_date::serial(v.trim(), date_system) {
                        Some(value) => CellValue::Number { value },
                        None => CellValue::Text {
                            value: v.to_owned(),
                        },
                    }
                }
                Err(_) => return Err(ParseError::Malformed(format!("bad number {v:?}"))),
            },
            _ => CellValue::Empty,
        },
    };

    let mut cell = Cell {
        value,
        formula: c.formula,
        style: c.style,
    };
    if cell == Cell::default()
        && sheet
            .inherited_style_in(addr, columns)
            .is_some_and(|style| style != 0)
    {
        xlsx_model::open_timing! {
            xlsx_model::open_timing::count("parse_preserved_empty_cells", 1);
        }
        cell.style = Some(0);
    }
    let retained = cell != Cell::default();
    let cache_presence_differs = has_cache != (cell.value != CellValue::Empty);
    if (cache_presence_differs || !facts.cache_presence_overrides.is_empty())
        && (retained || sheet.cell(addr).is_none())
    {
        if cache_presence_differs {
            facts.cache_presence_overrides.insert(key);
        } else {
            facts.cache_presence_overrides.remove(&key);
        }
    }
    if retained {
        sheet.set_cell(addr, cell);
    }
    Ok(())
}

fn error_from_str(s: &str) -> Option<ErrorValue> {
    Some(match s {
        "#DIV/0!" => ErrorValue::Div0,
        "#N/A" => ErrorValue::NA,
        "#NAME?" => ErrorValue::Name,
        "#NULL!" => ErrorValue::Null,
        "#NUM!" => ErrorValue::Num,
        "#REF!" => ErrorValue::Ref,
        "#VALUE!" => ErrorValue::Value,
        "#SPILL!" => ErrorValue::Spill,
        "#CALC!" => ErrorValue::Calc,
        _ => return None,
    })
}

pub(crate) fn is_truthy(v: &str) -> bool {
    matches!(v, "1" | "true" | "on")
}

/// zero-based index of a `<row>`. `r` is optional: a row without it follows the previous one.
pub(crate) fn row_position<'a>(
    row: &impl Attributes<'a>,
    previous: Option<u32>,
) -> Result<u32, ParseError> {
    match (row.value(b"r")?, previous) {
        (Some(value), _) => parse_index(&value, MAX_ROWS),
        (None, None) => Ok(0),
        (None, Some(previous)) if previous + 1 < MAX_ROWS => Ok(previous + 1),
        (None, Some(_)) => Err(ParseError::Malformed("too many rows".into())),
    }
}

/// The rows of a worksheet's `sheetData`. A `row` inside one of them, or in the
/// anchor of a control, is another element and does not count.
#[derive(Default)]
pub(crate) struct SheetRows {
    data: Option<usize>,
    open: Option<usize>,
    pub(crate) last: Option<u32>,
}

impl SheetRows {
    pub(crate) fn enter_data(&mut self, depth: usize) {
        self.data.get_or_insert(depth);
    }

    /// The position of a sheet row that starts at `depth`, `None` for any other `row`.
    pub(crate) fn enter<'a>(
        &mut self,
        row: &impl Attributes<'a>,
        depth: usize,
    ) -> Result<Option<u32>, ParseError> {
        if self.data.is_none() || self.open.is_some() {
            return Ok(None);
        }
        self.last = Some(row_position(row, self.last)?);
        self.open = Some(depth);
        Ok(self.last)
    }

    /// `depth` is the one after the end tag.
    pub(crate) fn leave(&mut self, depth: usize) {
        if self.data == Some(depth + 1) {
            *self = Self::default();
        } else if self.open == Some(depth + 1) {
            self.open = None;
        }
    }
}

/// parse a 1-based xml index (row number) into a 0-based id, bounds-checked.
pub(crate) fn parse_index(v: &str, max: u32) -> Result<u32, ParseError> {
    let n: u32 = v
        .parse()
        .map_err(|_| ParseError::Malformed(format!("bad index {v:?}")))?;
    if n == 0 || n > max {
        return Err(ParseError::Malformed(format!("index out of range {v:?}")));
    }
    Ok(n - 1)
}
