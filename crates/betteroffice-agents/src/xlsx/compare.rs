use std::borrow::Cow;
use std::cell::{Cell as Counter, RefCell};
use std::collections::{BTreeMap, HashMap, HashSet};

use betteroffice_xlsx::{
    CalculationOptions, CalculationRequest, Cell, CellAddress, CellInput, CellRange, CellRef,
    CellValue, EditOperation, EditRequest, EditSource, EditStep, RangeAddress, RangeTarget, Sheet,
    SheetEntry, SheetId, Workbook, WorkbookModel,
};
use xlsx_calc::TokKind;
use xlsx_model::styles::{Color, Stylesheet};
use xlsx_parse::{DefinedFunctionNames, FormulaNames, display_formula};

use super::proposals::clock;
use super::{Anchor, CellEdit, ProposeCellsRequest, SheetCatalog, XlsxAgentWorkbook};
use crate::proposals::validate;
use crate::{CompareOptions, DocumentToolError, Result};

#[cfg(test)]
#[path = "compare_tests.rs"]
mod tests;

pub type Comparison = crate::Comparison<ProposeCellsRequest, Anchor>;

/// As many as can wait at a time: 64 proposals of 32.
const MAX_EDITS: usize = 2_048;
const MAX_TEXT_UNITS: usize = 1_048_576;
const MAX_FULL_CHECKS: usize = 256;
/// The rows of one column that are read at a time, and the rows between two changes in them.
const MAX_READ: u32 = 4_096;
const MAX_GAP: u32 = 16;
const CONTROL: &str = "The new content holds control characters.";
const MISREAD: &str = "Typed in here, the new content would read as something else.";
const MISSING: &str =
    "The new formula names a sheet, a name, a table or a column that is not here.";
const COVERED: &str = "In the other file an array formula fills this cell.";
const RESULT: &str = "Here or in the other file, a data table fills this cell.";
const HEADER: &str =
    "It is the header of a table column. Rename the column first, then compare again.";
const DATE: &str = "The other file counts its dates from another year.";

impl XlsxAgentWorkbook {
    /// Finds what `revised` changed. What was typed into cells comes as requests, tried on a copy
    /// first; what else the model holds comes as differences.
    ///
    /// Results of formulas are not compared, but a formula that gives an error only here is not
    /// requested, and neither is another that gets the error from it. A changed table header is a
    /// difference, because typing one rewrites the formulas that name its column. While a shared
    /// workbook waits for updates of others, the requests are returned all the same.
    ///
    /// Not looked at: the formatting of parts of a cell's text, pictures, shapes, comments, data
    /// validation, page setup, what a protected sheet still allows, the open sheet and its scroll
    /// position, and of a chart all but its place, type, title and series, so no bubble sizes. A
    /// title that reads another cell with the same content is not named. An array formula over
    /// more than 262,144 cells counts as an ordinary formula of its first cell.
    pub fn compare(
        &self,
        revised: &XlsxAgentWorkbook,
        options: &CompareOptions,
    ) -> Result<Comparison> {
        self.compare_with(revised, options, checks_depend_on_results)
    }

    fn compare_with(
        &self,
        revised: &XlsxAgentWorkbook,
        options: &CompareOptions,
        depends: fn(&[u8]) -> Result<bool>,
    ) -> Result<Comparison> {
        validate(&options.author, options.note.as_deref(), 1)?;
        let catalog = self.catalog();
        let (book, other) = (&self.workbook, &revised.workbook);
        let (model, new) = (book.model(), other.model());
        let mut found = Comparison::new(book.version().to_string());
        workbooks(&mut found, model, new);
        let (entries, new_entries) = (self.entries()?, revised.entries()?);
        let (tables, new_tables) = (data_tables(book)?, data_tables(other)?);
        let names = DefinedFunctionNames::new(&model.defined_names);
        let new_names = DefinedFunctionNames::new(&new.defined_names);
        let (known, new_known) = (Names::new(model), Names::new(new));
        let other_dates = model.date_system != new.date_system;
        let mut looks = Looks::new(model, new);
        let mut changes = Vec::new();
        let pairs = pairs(&mut found, &catalog, model, new)?;
        for &(sheet, to) in &pairs {
            let (a, b) = (sheet.0 as usize, to.0 as usize);
            let id = catalog.id(sheet)?;
            let mut differs = |code: &str, range: String, message: &str| {
                let anchor = Anchor {
                    sheet: id.clone(),
                    range,
                };
                found.differs(code, Some(anchor), message);
            };
            for (code, message) in sheets((model, sheet, &entries[a]), (new, to, &new_entries[b])) {
                differs(code, "A1".into(), message);
            }
            if !same_charts((book, sheet), (other, to))? {
                differs("CHARTS", "A1".into(), "The charts differ.");
            }
            let on = |tables: &[DataTable], sheet| -> Vec<_> {
                let tables = tables.iter().filter(|table| table.sheet == sheet);
                tables
                    .cloned()
                    .map(|table| (table.range, table.settings))
                    .collect()
            };
            let (tables, new_tables) = (on(&tables, a), on(&new_tables, b));
            if tables != new_tables {
                differs("DATA_TABLES", "A1".into(), "The data tables differ.");
            }
            let headers: Vec<_> = model
                .tables
                .iter()
                .filter(|table| table.sheet == sheet && table.header_rows != 0)
                .map(|table| (table.range.start, table.range.end))
                .collect();
            let (old, new) = (&model.sheets[a], &new.sheets[b]);
            let (mut fills, mut new_fills) = (filled(old, new), filled(new, old));
            for (sheet, fills, tables) in [
                (old, &mut fills, &tables),
                (new, &mut new_fills, &new_tables),
            ] {
                for (range, _) in tables {
                    let cells = sheet.cells_in_range(*range);
                    fills.extend(cells.map(|(at, _)| (at, range.start)));
                }
            }
            let mut formats: Option<(CellRange, usize)> = None;
            let here = names.visible_from(Some(sheet));
            let there = new_names.visible_from(Some(to));
            let first = changes.len();
            for (at, cell, new_cell) in both(old, new) {
                let wanted = typed(new, there, &new_fills, at, new_cell);
                if typed(old, here, &fills, at, cell) != wanted {
                    let text = match (&wanted.0, wanted.1) {
                        (Some(formula), _) => formula.as_ref(),
                        (None, CellValue::Text { value }) => value.as_str(),
                        _ => "",
                    };
                    let control = |c: char| c < ' ' && !matches!(c, '\t' | '\r' | '\n');
                    let mut data = tables.iter().chain(&new_tables);
                    let header = |(start, end): &(CellRef, CellRef)| {
                        start.row == at.row && (start.col..=end.col).contains(&at.col)
                    };
                    let number = matches!(wanted.1, CellValue::Number { .. });
                    let barred = if text.contains(control) {
                        Some(CONTROL)
                    } else if data.any(|(range, _)| range.contains(at)) {
                        Some(RESULT)
                    } else if headers.iter().any(header) {
                        Some(HEADER)
                    } else if other_dates && (number || wanted.0.is_some()) {
                        Some(DATE)
                    } else if new_cell.and_then(own_formula).is_some_and(|formula| {
                        names_missing(formula, (&known, sheet), (&new_known, to))
                    }) {
                        Some(MISSING)
                    } else {
                        None
                    };
                    changes.push(Change {
                        sheet,
                        at,
                        wanted,
                        result: new_cell.map_or(NOTHING.1, |cell| &cell.value),
                        filled_by: new_fills.get(&at).copied(),
                        input: String::new(),
                        barred,
                    });
                }
                let style = |sheet: &Sheet, cell: Option<&Cell>| match cell {
                    Some(cell) => cell.style,
                    None => sheet.effective_style(at),
                };
                if !looks.same(style(old, cell), style(new, new_cell)) {
                    let (range, count) = formats.get_or_insert((CellRange::new(at, at), 0));
                    let (start, end) = (range.start, range.end);
                    *range = CellRange::new(
                        CellRef::new(start.row.min(at.row), start.col.min(at.col)),
                        CellRef::new(end.row.max(at.row), end.col.max(at.col)),
                    );
                    *count += 1;
                }
            }
            // Every read goes through all defined names once.
            let typed = changes[first..].iter_mut().filter(|change| change.typed());
            let mut typed: Vec<_> = typed.collect();
            typed.sort_by_key(|change| (change.at.col, change.at.row));
            let near = typed.chunk_by_mut(|a, b| {
                let [a, b] = [a.at, b.at];
                (a.col, a.row / MAX_READ) == (b.col, b.row / MAX_READ) && b.row - a.row <= MAX_GAP
            });
            for run in near {
                let start = run[0].at;
                let range = CellRange::new(start, run[run.len() - 1].at);
                let mut cells = other.range_cells(to, range)?;
                for change in run {
                    let cell = &mut cells[(change.at.row - start.row) as usize][0];
                    change.input = std::mem::take(&mut cell.input);
                }
            }
            if let Some((range, count)) = formats {
                let message = format!("{count} cells in this range are formatted differently.");
                differs("CELL_FORMATS", range.to_a1(), &message);
            }
            if !looks.same_lines(old, new) {
                let message = "The formats of whole rows or columns differ.";
                differs("LINE_FORMATS", "A1".into(), message);
            }
        }
        let mut refused = Vec::new();
        let (requests, copy) = rehearse(&mut found, &mut refused, book, &changes, depends)?;
        for request in requests {
            let edits = request.into_iter().map(|change| {
                Ok(CellEdit {
                    sheet: Some(catalog.id(change.sheet)?),
                    cell: change.at.to_a1(),
                    input: change.input.clone(),
                })
            });
            found.requests.push(ProposeCellsRequest {
                author: options.author.clone(),
                note: options.note.clone(),
                edits: edits.collect::<Result<_>>()?,
            });
        }
        report(&mut found, &catalog, refused)?;
        let model = copy.as_ref().unwrap_or(book).model();
        for (sheet, to) in pairs {
            let (old, new) = (&model.sheets[sheet.0 as usize], &new.sheets[to.0 as usize]);
            for (at, range) in new.array_formulas() {
                let formulas =
                    [(old, &names, sheet), (new, &new_names, to)].map(|(cells, names, on)| {
                        let formula = cells.cell(at).and_then(own_formula);
                        formula
                            .map(|formula| display_formula(formula, names.visible_from(Some(on))))
                    });
                let here = old.array_formula(at);
                if formulas[0] == formulas[1] && here.is_some_and(|here| here != range) {
                    let anchor = Anchor {
                        sheet: catalog.id(sheet)?,
                        range: at.to_a1(),
                    };
                    let message = "The array formula fills other cells.";
                    found.differs("ARRAY_RANGE", Some(anchor), message);
                }
            }
        }
        Ok(found)
    }
}

struct Change<'a> {
    sheet: SheetId,
    at: CellRef,
    wanted: Typed<'a>,
    /// What the cell shows in the other workbook.
    result: &'a CellValue,
    /// The first cell of the array formula that fills the cell there.
    filled_by: Option<CellRef>,
    input: String,
    /// Why it is not even tried.
    barred: Option<&'static str>,
}

impl Change<'_> {
    fn typed(&self) -> bool {
        self.barred.is_none() && self.wanted != NOTHING
    }
}

type Request<'a> = Vec<&'a Change<'a>>;
type Refusal<'a> = (&'a Change<'a>, String);

/// The formula of a cell as it is typed, else its value, and whether the formula fills an array.
type Typed<'a> = (Option<Cow<'a, str>>, &'a CellValue, bool);
const NOTHING: Typed<'static> = (None, &CellValue::Empty, false);

fn typed<'a>(
    sheet: &Sheet,
    names: FormulaNames<'_>,
    filled: &HashMap<CellRef, CellRef>,
    at: CellRef,
    cell: Option<&'a Cell>,
) -> Typed<'a> {
    let Some(cell) = cell else { return NOTHING };
    match own_formula(cell) {
        Some(formula) => {
            let formula = display_formula(formula, names);
            (Some(formula), NOTHING.1, sheet.array_formula(at).is_some())
        }
        None if filled.contains_key(&at) => NOTHING,
        None => (None, &cell.value, false),
    }
}

fn own_formula(cell: &Cell) -> Option<&str> {
    let formula = cell.formula.as_deref();
    formula.filter(|formula| !formula.trim().is_empty())
}

/// The cells that array formulas of a sheet fill, each with the first cell of its array, as far as
/// one of the two sheets stores them. Some programs store only the first.
fn filled(sheet: &Sheet, beside: &Sheet) -> HashMap<CellRef, CellRef> {
    let formula = |at| sheet.cell(at).and_then(own_formula);
    let arrays = sheet.array_formulas();
    let arrays = arrays.filter(|(first, _)| formula(*first).is_some());
    let cells = arrays.flat_map(|(first, range)| {
        let cells = sheet.cells_in_range(range);
        let cells = cells.chain(beside.cells_in_range(range));
        cells.map(move |(at, _)| (at, first))
    });
    cells.filter(|(at, _)| formula(*at).is_none()).collect()
}

/// A range that a what-if data table fills. The model holds only its results.
#[derive(Clone)]
struct DataTable {
    sheet: usize,
    range: CellRange,
    settings: BTreeMap<String, String>,
}

fn data_tables(book: &Workbook) -> Result<Vec<DataTable>> {
    let sheets = &book.model().sheets;
    let mut cells = sheets.iter().flat_map(|sheet| sheet.iter_cells());
    if !cells.any(|(_, cell)| cell.formula.is_some() && own_formula(cell).is_none()) {
        return Ok(Vec::new());
    }
    let parts = ooxml_opc::unzip_parts(&book.save()?).map_err(DocumentToolError::engine)?;
    let parsed = xlsx_parse::parse_workbook_with_owned_package(parts.clone());
    let package = parsed.map_err(DocumentToolError::engine)?.package;
    let mut found = Vec::new();
    for sheet in 0..sheets.len() {
        let part = package.source_sheet_part(sheet);
        let Some((_, xml)) = parts.iter().find(|(name, _)| Some(&**name) == part) else {
            continue;
        };
        for tag in String::from_utf8_lossy(xml).split('<') {
            let tag = tag
                .split('>')
                .next()
                .and_then(|tag| tag.split_once(char::is_whitespace));
            let Some((_, tag)) = tag.filter(|(name, _)| name.rsplit(':').next() == Some("f"))
            else {
                continue;
            };
            let pieces: Vec<_> = tag.split(['"', '\'']).collect();
            let settings = pieces.as_chunks().0.iter().map(|[name, value]| {
                let name = name.trim_matches(|c: char| c == '=' || c.is_whitespace());
                (name.to_owned(), (*value).to_owned())
            });
            let settings: BTreeMap<_, _> = settings.collect();
            if settings.get("t").is_some_and(|kind| kind == "dataTable")
                && let Some(range) = settings.get("ref")
                && let Ok(range) = CellRange::parse_a1(range)
            {
                found.push(DataTable {
                    sheet,
                    range,
                    settings,
                });
            }
        }
    }
    Ok(found)
}

/// The cells either sheet stores, in reading order.
fn both<'a>(
    a: &'a Sheet,
    b: &'a Sheet,
) -> impl Iterator<Item = (CellRef, Option<&'a Cell>, Option<&'a Cell>)> {
    let (mut a, mut b) = (a.iter_cells().peekable(), b.iter_cells().peekable());
    std::iter::from_fn(move || {
        let ats = a.peek().into_iter().chain(b.peek()).map(|(at, _)| *at);
        let next = ats.min_by_key(|at| (at.row, at.col))?;
        let cell = a.next_if(|(at, _)| *at == next).map(|(_, cell)| cell);
        let new = b.next_if(|(at, _)| *at == next).map(|(_, cell)| cell);
        Some((next, cell, new))
    })
}

/// Whether two styles look the same, each pair resolved once.
struct Looks<'a> {
    models: [&'a WorkbookModel; 2],
    known: HashMap<[Option<u32>; 2], bool>,
}

impl<'a> Looks<'a> {
    fn new(a: &'a WorkbookModel, b: &'a WorkbookModel) -> Self {
        Self {
            models: [a, b],
            known: HashMap::new(),
        }
    }

    fn same(&mut self, a: Option<u32>, b: Option<u32>) -> bool {
        *self.known.entry([a, b]).or_insert_with(|| {
            let [mut a, mut b] = [(0, a), (1, b)].map(|(model, style)| {
                let styles = &self.models[model].styles;
                styles.resolved_format(Some(style.unwrap_or(0)))
            });
            // Positions in the tables of the two files.
            (a.xf_id, b.xf_id) = (None, None);
            a == b
        })
    }

    fn same_lines(&mut self, a: &Sheet, b: &Sheet) -> bool {
        a.row_styles.len() == b.row_styles.len()
            && a.col_styles.len() == b.col_styles.len()
            && a.row_styles
                .iter()
                .zip(&b.row_styles)
                .all(|(a, b)| a.0 == b.0 && self.same(Some(*a.1), Some(*b.1)))
            && a.col_styles.iter().zip(&b.col_styles).all(|(a, b)| {
                (a.first, a.last) == (b.first, b.last) && self.same(Some(a.xf), Some(b.xf))
            })
    }
}

fn workbooks(found: &mut Comparison, a: &WorkbookModel, b: &WorkbookModel) {
    let names = |model: &WorkbookModel| {
        let mut names: Vec<_> = model
            .defined_names
            .iter()
            .map(|name| {
                let sheet = name.local_sheet.and_then(|sheet| model.sheet(sheet));
                (
                    name.name.to_lowercase(),
                    sheet.map(|sheet| sheet.name.to_lowercase()),
                    name.formula.clone(),
                    name.hidden,
                )
            })
            .collect();
        names.sort();
        names
    };
    let palette = |styles: &Stylesheet| -> Vec<_> {
        let colors = (0..64).map(|index| styles.resolve_color(&Color::Indexed(index)));
        colors.collect()
    };
    let settings = |model: &WorkbookModel| (model.date_system, model.full_precision, model.iterate);
    for (differs, code, message) in [
        (
            names(a) != names(b),
            "DEFINED_NAMES",
            "The defined names differ.",
        ),
        (
            settings(a) != settings(b),
            "CALCULATION",
            "The date system or the calculation settings differ.",
        ),
        (
            a.styles.theme != b.styles.theme,
            "THEME",
            "The colors or fonts of the theme differ.",
        ),
        (
            palette(&a.styles) != palette(&b.styles),
            "PALETTE",
            "The color palette differs.",
        ),
    ] {
        if differs {
            found.differs(code, None, message);
        }
    }
}

/// Pairs sheets by name and reports the others.
fn pairs(
    found: &mut Comparison,
    catalog: &SheetCatalog,
    a: &WorkbookModel,
    b: &WorkbookModel,
) -> Result<Vec<(SheetId, SheetId)>> {
    let mut there: HashMap<_, _> = b
        .sheets
        .iter()
        .enumerate()
        .map(|(i, sheet)| (sheet.name.to_lowercase(), i as u32))
        .collect();
    let mut pairs = Vec::new();
    for (i, sheet) in a.sheets.iter().enumerate() {
        let id = SheetId(i as u32);
        if let Some(to) = there.remove(&sheet.name.to_lowercase()) {
            pairs.push((id, SheetId(to)));
        } else {
            let anchor = Anchor {
                sheet: catalog.id(id)?,
                range: "A1".into(),
            };
            found.differs("SHEET_REMOVED", Some(anchor), "The sheet is gone.");
        }
    }
    let mut added: Vec<_> = there.into_values().collect();
    added.sort_unstable();
    for i in added {
        let name = &b.sheets[i as usize].name;
        found.differs("SHEET_ADDED", None, format!("There is a new sheet {name}."));
    }
    if !pairs.is_sorted_by_key(|(_, to)| to.0) {
        found.differs("SHEET_ORDER", None, "The sheets stand in another order.");
    }
    Ok(pairs)
}

type Side<'a> = (&'a WorkbookModel, SheetId, &'a SheetEntry);

fn sheets(
    (model, id, entry): Side,
    (new, new_id, new_entry): Side,
) -> impl Iterator<Item = (&'static str, &'static str)> {
    let (a, b) = (&model.sheets[id.0 as usize], &new.sheets[new_id.0 as usize]);
    let state = |entry: &SheetEntry| (entry.kind, entry.visibility, entry.editable);
    let merges = |sheet: &Sheet| {
        let corners = |range: &CellRange| {
            let (start, end) = (range.start, range.end);
            (start.row, start.col, end.row, end.col)
        };
        let mut merges: Vec<_> = sheet.merges.iter().map(corners).collect();
        merges.sort_unstable();
        merges
    };
    let layout_differs = a.col_widths != b.col_widths
        || a.row_heights != b.row_heights
        || a.hidden_col_widths != b.hidden_col_widths
        || a.hidden_row_heights != b.hidden_row_heights
        || a.format != b.format
        || entry.frozen != new_entry.frozen;
    [
        (
            a.name != b.name,
            "SHEET_NAME",
            "The name is written differently.",
        ),
        (
            state(entry) != state(new_entry),
            "SHEET_STATE",
            "The type or visibility of the sheet differs, or whether it is protected.",
        ),
        (
            layout_differs,
            "SHEET_LAYOUT",
            "Column widths, row heights, hidden or frozen rows or columns differ.",
        ),
        (
            entry.header_footer != new_entry.header_footer,
            "HEADER_FOOTER",
            "The printed headers or footers differ.",
        ),
        (
            merges(a) != merges(b),
            "MERGED_CELLS",
            "The merged cells differ.",
        ),
        (
            a.hyperlinks != b.hyperlinks,
            "HYPERLINKS",
            "The links differ.",
        ),
        (!same_filters(a, b), "FILTER", "The filter differs."),
        (
            !same_rules(a, b),
            "CONDITIONAL_FORMATS",
            "The conditional formats differ.",
        ),
        (
            !same_tables((model, id), (new, new_id)),
            "TABLES",
            "The tables differ.",
        ),
    ]
    .into_iter()
    .filter(|(differs, ..)| *differs)
    .map(|(_, code, message)| (code, message))
}

type OnSheet<'a> = (&'a WorkbookModel, SheetId);

fn same_tables(a: OnSheet, b: OnSheet) -> bool {
    let tables = |(model, sheet): OnSheet| -> Vec<_> {
        let on_sheet = model.tables.iter().filter(|table| table.sheet == sheet);
        on_sheet
            .map(|table| {
                let mut table = table.clone();
                (table.sheet, table.created) = (SheetId(0), None);
                table
            })
            .collect()
    };
    tables(a) == tables(b)
}

fn same_filters(a: &Sheet, b: &Sheet) -> bool {
    let filter = |sheet: &Sheet| {
        sheet.auto_filter.as_ref().map(|filter| {
            // The range stands in the tag itself, which a filter set since has not got yet.
            let xml = filter
                .raw_xml
                .as_deref()
                .and_then(|xml| xml.split_once('>'));
            let set = !filter.filter_columns.is_empty() || filter.has_sort_state;
            let inner = xml.filter(|_| set).map(|(_, inner)| inner.to_owned());
            (filter.range, inner)
        })
    };
    filter(a) == filter(b)
}

fn same_rules(a: &Sheet, b: &Sheet) -> bool {
    let rules = |sheet: &Sheet| -> Vec<_> {
        let formats = sheet.conditional_formats.iter();
        formats
            .flat_map(|format| format.rules.iter().map(move |rule| (&format.sqref, rule)))
            .map(|(range, rule)| {
                let mut rule = rule.clone();
                // Both name entries of the file they come from.
                rule.id.clear();
                rule.dxf_id = None;
                if rule.editable() {
                    let xml = rule.raw_xml.take();
                    rule.raw_xml = xml
                        .and_then(|xml| xlsx_parse::cf_rule_attribute(&xml, "stopIfTrue"))
                        .filter(|stop| stop == "1" || stop == "true")
                        .map(|_| "stop".into());
                }
                (range.clone(), rule)
            })
            .collect()
    };
    rules(a) == rules(b)
}

type Place<'a> = (&'a Workbook, SheetId);

fn same_charts(a: Place, b: Place) -> Result<bool> {
    let charts = |(book, sheet): Place| -> Result<Vec<_>> {
        let anchors = book.model().sheets[sheet.0 as usize].charts.iter();
        let anchors = anchors.map(|chart| chart.anchor);
        let infos = book.charts(sheet)?.into_iter();
        Ok(anchors
            .zip(infos.map(|info| (info.metadata, info.error)))
            .collect())
    };
    Ok(charts(a)? == charts(b)?)
}

/// A workbook with the scopes of its defined names.
struct Names<'a> {
    model: &'a WorkbookModel,
    scopes: HashMap<String, Vec<Option<SheetId>>>,
}

impl<'a> Names<'a> {
    fn new(model: &'a WorkbookModel) -> Self {
        let mut scopes: HashMap<_, Vec<_>> = HashMap::new();
        for name in &model.defined_names {
            let known = scopes.entry(name.name.to_ascii_lowercase()).or_default();
            known.push(name.local_sheet);
        }
        Self { model, scopes }
    }

    fn has(&self, sheet: SheetId, name: &str) -> bool {
        let scopes = self.scopes.get(&name.to_ascii_lowercase());
        scopes.is_some_and(|scopes| scopes.iter().any(|on| on.is_none_or(|on| on == sheet)))
    }
}

type Seen<'a> = (&'a Names<'a>, SheetId);

/// Whether a formula of the other workbook names what only that one has, or another file.
fn names_missing(formula: &str, here: Seen, there: Seen) -> bool {
    let tokens = xlsx_calc::lex(formula);
    tokens.is_ok_and(|tokens| tokens.iter().any(|token| missing(&token.kind, here, there)))
}

fn missing(token: &TokKind, here: Seen, there: Seen) -> bool {
    let sheet = |name: &str, (names, _): Seen| {
        let found = names.model.sheet_by_name(name);
        found.map(|(id, _)| id)
    };
    let no_sheet = |name: &str| sheet(name, here).is_none();
    let named = |name: &str, (names, sheet): Seen| names.has(sheet, name);
    match token {
        TokKind::Ref { sheet, .. }
        | TokKind::Range { sheet, .. }
        | TokKind::ColumnRange { sheet, .. }
        | TokKind::RowRange { sheet, .. } => sheet.as_deref().is_some_and(no_sheet),
        TokKind::ThreeDRef { first, last, .. } => no_sheet(first) || no_sheet(last),
        TokKind::ExternalRef(_) => true,
        // A function of another file, `[1]!Rate(2)`.
        TokKind::Ident(name) if name.starts_with('[') => true,
        TokKind::Name {
            scope: Some(scope),
            name,
        } => {
            let known = |on: Seen| sheet(scope, on).map(|sheet| named(name, (on.0, sheet)));
            known(here).is_none_or(|here| !here && known(there) == Some(true))
        }
        TokKind::Ident(name) | TokKind::Name { scope: None, name } => {
            let table = |(names, _): Seen| names.model.table(name).is_some();
            match named(name, there) {
                true => !named(name, here),
                false => table(there) && !table(here),
            }
        }
        TokKind::TableRef { table, spec, .. } => there.0.model.table(table).is_some_and(|new| {
            let mut columns = [&spec.first_column, &spec.last_column]
                .into_iter()
                .flatten();
            here.0.model.table(table).is_none_or(|old| {
                columns.any(|column| {
                    new.column_index(column).is_some() && old.column_index(column).is_none()
                })
            })
        }),
        _ => false,
    }
}

/// Finds the changes that, typed into a copy of this workbook, read as in the other one, and the
/// requests that carry them. All together first, to see what the formulas give; then as they are
/// proposed and accepted. Also returns the copy after that.
fn rehearse<'a>(
    found: &mut Comparison,
    refused: &mut Vec<Refusal<'a>>,
    book: &Workbook,
    changes: &'a [Change<'a>],
    depends: fn(&[u8]) -> Result<bool>,
) -> Result<(Vec<Request<'a>>, Option<Workbook>)> {
    let mut fit = Vec::new();
    for change in changes {
        match change.barred {
            Some(why) => refused.push((change, why.into())),
            None => fit.push(change),
        }
    }
    if fit.is_empty() {
        return Ok((Vec::new(), None));
    }
    let saved = book.save()?;
    let standalone = (!book.is_collaborative()).then(|| book.recovery_checkpoint(0, None));
    let mut trial = Trial {
        depends: depends(&saved)?,
        saved,
        state: standalone.and_then(std::result::Result::ok),
        checks: Counter::new(0),
        passed: Counter::new(false),
        skipped: RefCell::default(),
        now: clock().now_serial,
        steps: 127,
        rows: 512,
        judge: true,
    };
    fit.sort_by_key(|change| (change.sheet.0, change.at.col, change.at.row));
    let (_, requests, wrong) = trial.settle(fit)?;
    refused.extend(wrong);
    fit = requests.concat();
    fit.sort_by_key(|change| (change.sheet.0, change.at.row, change.at.col));

    (trial.steps, trial.rows, trial.judge) = (32, 1, false);
    let mut parts = fit.chunks(MAX_EDITS);
    let (mut requests, mut copy, mut late) = (Vec::new(), None, Vec::new());
    while requests.is_empty()
        && let Some(part) = parts.next()
    {
        let (tried, taken, wrong) = trial.settle(part.to_vec())?;
        (requests, copy) = (taken, Some(tried));
        late.extend(wrong);
    }
    if fit.len() <= MAX_EDITS || requests.is_empty() {
        refused.extend(late);
    } else {
        // They may wait for a change of another part.
        found.truncated = true;
    }
    Ok((requests, copy))
}

/// Whether the engine can refuse a change for what formulas give after it.
fn checks_depend_on_results(saved: &[u8]) -> Result<bool> {
    let parts = ooxml_opc::unzip_parts(saved).map_err(DocumentToolError::engine)?;
    let parsed = xlsx_parse::parse_workbook_with_owned_package(parts);
    let package = parsed.map_err(DocumentToolError::engine)?.package;
    let mut sheets = (0..).map_while(|sheet| package.source_cell_facts(sheet));
    Ok(sheets.any(|facts| facts.has_sheet_data_alternates()))
}

/// How changes are typed into a copy.
struct Trial {
    saved: Vec<u8>,
    /// The workbook with the results it has now, which its file may lack. Absent where it is shared
    /// or too large.
    state: Option<Vec<u8>>,
    /// Every request needs a full check, not only one.
    depends: bool,
    checks: Counter<usize>,
    /// Whether a request passed a full check, so that the workbook is not too large for them.
    passed: Counter<bool>,
    /// The cells the engine did not calculate in this copy, and whether it ran out of budget.
    skipped: RefCell<(HashSet<CellAddress>, bool)>,
    now: Option<f64>,
    /// So many at a time, one less than a request can hold, each of so many rows of a column.
    steps: usize,
    rows: usize,
    /// Write all requests at once and refuse formulas that give an error only here.
    judge: bool,
}

impl Trial {
    /// Types the changes into fresh copies until all that were taken read right.
    fn settle<'a>(
        &self,
        mut changes: Vec<&'a Change<'a>>,
    ) -> Result<(Workbook, Vec<Request<'a>>, Vec<Refusal<'a>>)> {
        let mut wrong = Vec::new();
        loop {
            let mut copy = match &self.state {
                Some(state) => Workbook::restore_recovery_checkpoint(state)?.0,
                None => Workbook::open(&self.saved)?,
            };
            self.skipped.take();
            let (taken, refused) = self.enter(&mut copy, &changes)?;
            let misread = self.misread(&copy, &taken.concat())?;
            // One kind can come from another before it, so that goes first.
            let Some(first) = misread.iter().map(|(kind, _)| *kind).min() else {
                wrong.extend(refused);
                return Ok((copy, taken, wrong));
            };
            let misread = misread.into_iter().filter(|(kind, _)| *kind == first);
            let misread: Vec<_> = misread.map(|(_, refusal)| refusal).collect();
            let dropped: HashSet<_> = misread.iter().map(|(c, _)| (c.sheet, c.at)).collect();
            changes.retain(|change| !dropped.contains(&(change.sheet, change.at)));
            wrong.extend(misread);
        }
    }

    /// Tries what was refused again after the rest, which may have made room for it.
    fn enter<'a>(
        &self,
        copy: &mut Workbook,
        changes: &[&'a Change<'a>],
    ) -> Result<(Vec<Request<'a>>, Vec<Refusal<'a>>)> {
        let mut taken = Vec::new();
        let mut left = changes.to_vec();
        loop {
            let (mut fit, mut refused): (Request, _) = (Vec::new(), Vec::new());
            for steps in self.cut(&left) {
                fit.extend(self.admit(copy, &steps, &mut refused)?);
                if !self.judge {
                    taken.push(self.write(copy, &fit, &mut refused));
                    fit.clear();
                }
            }
            taken.push(self.write(copy, &fit, &mut refused));
            taken.retain(|request| !request.is_empty());
            if refused.is_empty() || refused.len() == left.len() {
                return Ok((taken, refused));
            }
            left = refused.iter().map(|(change, _)| *change).collect();
        }
    }

    fn cut<'c, 'a>(&self, changes: &'c [&'a Change<'a>]) -> Vec<Vec<&'c [&'a Change<'a>]>> {
        let mut requests: Vec<Vec<_>> = Vec::new();
        let mut units = 0;
        let runs = changes.chunk_by(|a, b| below(a, b));
        for step in runs.flat_map(|run| run.chunks(self.rows)) {
            let inputs = step.iter().map(|change| &change.input);
            let more: usize = inputs.map(|input| input.encode_utf16().count()).sum();
            units += more;
            match requests.last_mut() {
                Some(steps) if steps.len() < self.steps && units <= MAX_TEXT_UNITS => {
                    steps.push(step);
                }
                _ => {
                    units = more;
                    requests.push(vec![step]);
                }
            }
        }
        requests
    }

    /// One request without what cannot be proposed.
    ///
    /// A full check costs as much as an edit, whatever its size. A last step that cannot be planned
    /// ends the check when all before it are. After that only what depends on results can still be
    /// refused, so that gets a full check.
    fn admit<'a>(
        &self,
        copy: &Workbook,
        mut steps: &[&[&'a Change<'a>]],
        refused: &mut Vec<Refusal<'a>>,
    ) -> Result<Request<'a>> {
        let edit = |sheet_id: &str, range: CellRange, inputs| {
            EditStep::new(EditOperation::SetCellInputs {
                target: RangeTarget {
                    sheet_id: sheet_id.into(),
                    range: RangeAddress::A1 { a1: range.to_a1() },
                },
                inputs,
            })
        };
        let keys = copy.sheet_ids();
        let edits = steps.iter().map(|step| {
            let (first, last) = (step[0], step[step.len() - 1]);
            let inputs = step.iter().map(|c| vec![c.input.clone()]).collect();
            let range = CellRange::new(first.at, last.at);
            edit(&keys[first.sheet.0 as usize], range, inputs)
        });
        let mut request = EditRequest {
            expect_version: copy.version(),
            source: EditSource::Agent,
            history: Default::default(),
            calculation: CalculationRequest {
                now_serial: self.now,
            },
            steps: edits.collect(),
        };
        if !self.depends && self.passed.get() {
            let nowhere = CellRange::new(steps[0][0].at, steps[0][0].at);
            request.steps.push(edit("", nowhere, Vec::new()));
        }
        let mut fit = Vec::new();
        while !steps.is_empty() {
            let refusal = copy.validate_edits(&request)?.err();
            let failure = refusal.map(|refusal| refusal.failure);
            let at = failure.as_ref().and_then(|failure| failure.step_index);
            if at.is_none() {
                self.checks.set(self.checks.get() + 1);
                if self.checks.get() > MAX_FULL_CHECKS {
                    let message = "There are too many changes to try in this workbook.";
                    return Err(DocumentToolError::new("LIMIT_EXCEEDED", message));
                }
            }
            let Some(failure) = failure else {
                self.passed.set(true);
                fit.extend(steps.concat());
                break;
            };
            let at = at.map(|at| at as usize);
            let Some(at) = at.or((steps.len() == 1).then_some(0)) else {
                for half in steps.chunks(steps.len().div_ceil(2)) {
                    fit.extend(self.admit(copy, half, refused)?);
                }
                break;
            };
            fit.extend(steps[..at].concat());
            let Some(step) = steps.get(at) else { break };
            if let [change] = step {
                // Without the cell's name, so that cells below each other share one reason.
                let cell = format!("{} ", change.at.to_a1());
                let why = match failure.message.strip_prefix(&cell) {
                    Some(rest) => format!("It {rest}"),
                    None => failure.message,
                };
                refused.push((*change, why));
            } else {
                let (first, last) = step.split_at(step.len() / 2);
                fit.extend(self.admit(copy, &[first, last], refused)?);
            }
            steps = &steps[at + 1..];
            request.steps.drain(..=at);
        }
        Ok(fit)
    }

    /// Writes changes as accepting them does, without what the workbook refuses.
    fn write<'a>(
        &self,
        copy: &mut Workbook,
        changes: &[&'a Change<'a>],
        refused: &mut Vec<Refusal<'a>>,
    ) -> Request<'a> {
        let mut taken = Vec::new();
        for group in changes.chunk_by(|a, b| a.sheet == b.sheet) {
            let inputs = group.iter().map(|change| CellInput {
                cell: change.at,
                input: change.input.clone(),
            });
            let options = CalculationOptions {
                now_serial: self.now,
            };
            match copy.edit_cells(group[0].sheet, &inputs.collect::<Vec<_>>(), options) {
                Ok(_) => {
                    taken.extend(group);
                    let calculation = copy.last_calculation();
                    let unknown = calculation.unevaluated_cells.iter();
                    let mut skipped = self.skipped.borrow_mut();
                    skipped.0.extend(unknown.map(|cell| cell.address));
                    skipped.0.extend(&calculation.limited_cells);
                    skipped.1 |= calculation.budget_exhausted;
                }
                Err(error) if group.len() == 1 => refused.push((group[0], error.to_string())),
                Err(_) => {
                    for half in group.chunks(group.len().div_ceil(2)) {
                        taken.extend(self.write(copy, half, refused));
                    }
                }
            }
        }
        taken
    }

    /// The changes that the copy does not show as the other workbook does, by kind.
    fn misread<'a>(
        &self,
        copy: &Workbook,
        taken: &[&'a Change<'a>],
    ) -> Result<Vec<(u8, Refusal<'a>)>> {
        let skipped = self.skipped.borrow();
        let judge = self.judge && !skipped.1;
        let names = DefinedFunctionNames::new(&copy.model().defined_names);
        let mut fills = HashMap::new();
        let mut wrong = Vec::new();
        for &change in taken {
            let (sheet, at) = (copy.sheet(change.sheet)?, change.at);
            let fills = fills
                .entry(change.sheet)
                .or_insert_with(|| filled(sheet, sheet));
            let names = names.visible_from(Some(change.sheet));
            let cell = sheet.cell(at);
            let address = CellAddress {
                sheet: change.sheet,
                cell: at,
            };
            let (kind, message) = if change
                .filled_by
                .is_some_and(|by| fills.get(&at) != Some(&by))
            {
                (0, COVERED.into())
            } else if typed(sheet, names, fills, at, cell) != change.wanted {
                (1, MISREAD.into())
            } else if let Some(CellValue::Error { value }) = cell.map(|cell| &cell.value)
                && judge
                && change.wanted.0.is_some()
                && !matches!(change.result, CellValue::Error { .. })
                && !skipped.0.contains(&address)
            {
                let value = value.as_str();
                let there = match change.result {
                    CellValue::Empty => "; the other file holds no result for it",
                    _ => " and not in the other file",
                };
                (2, format!("The new formula gives {value} here{there}."))
            } else {
                continue;
            };
            wrong.push((kind, (change, message)));
        }
        Ok(wrong)
    }
}

fn below(a: &Change, b: &Change) -> bool {
    (a.sheet, a.at.col, a.at.row + 1) == (b.sheet, b.at.col, b.at.row)
}

/// Names what was refused, cells below each other with the same reason as one range.
fn report(found: &mut Comparison, catalog: &SheetCatalog, mut refused: Vec<Refusal>) -> Result<()> {
    refused.sort_by(|(a, why), (b, other)| {
        let [a, b] = [a, b].map(|change| (change.sheet.0, change.at.col, change.at.row));
        (a.0, a.1, why, a.2).cmp(&(b.0, b.1, other, b.2))
    });
    let runs = refused.chunk_by(|(a, why), (b, other)| why == other && below(a, b));
    let mut runs: Vec<_> = runs.collect();
    runs.sort_by_key(|run| (run[0].0.sheet.0, run[0].0.at.row, run[0].0.at.col));
    for run in runs {
        let (first, last) = (run[0].0, run[run.len() - 1].0);
        let anchor = Anchor {
            sheet: catalog.id(first.sheet)?,
            range: CellRange::new(first.at, last.at).to_a1(),
        };
        found.differs("CELL_INPUT", Some(anchor), run[0].1.as_str());
    }
    Ok(())
}
