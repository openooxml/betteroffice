use std::collections::HashMap;
use std::sync::PoisonError;

use ooxml_edit::{
    DocumentVersion, FindQuery, FindResult, Found, Location, Outline, OutlineEntry, OutlineKind,
    OutlineOptions, Piece, ReadFormat, ReadRange, ReadResult, context_around, read_pieces,
};
use serde::{Deserialize, Serialize};
use xlsx_model::addr::col_to_letters;
use xlsx_model::{CellRange, CellRef, MAX_COLS, MAX_ROWS, Sheet, SheetId};
use xlsx_parse::DefinedFunctionNames;
use xlsx_render::display_text;

use super::Workbook;
use super::batch::{EditFailureCode, EditRefusal, failure, refusal};
use super::target::{RangeAddress, RangeTarget, ReadRequest};
use crate::{Result, XlsxSheetVisibility};

type Refused<T> = std::result::Result<T, EditRefusal>;

/// What an outline line counts on a worksheet.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxSheetOutline {
    pub visibility: XlsxSheetVisibility,
    /// The A1 bounds of the stored cells; `None` for an empty sheet.
    pub used_range: Option<String>,
    pub tables: u32,
    /// Defined names scoped to this sheet.
    pub named_ranges: u32,
    pub charts: u32,
    pub formula_count: u32,
}

/// What an outline counts beyond its sheets.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxOutlineSummary {
    /// Every defined name, workbook-scoped ones included.
    pub defined_names: u32,
}

/// One entry per worksheet, anchored by the range of its stored cells.
pub type XlsxOutline = Outline<RangeTarget, XlsxSheetOutline, XlsxOutlineSummary>;

impl Workbook {
    /// The worksheets in sheet order with their used range and counts of tables, scoped names,
    /// charts and formulas. Anchors address the current version; each reads the whole sheet.
    pub fn outline(&self, options: &OutlineOptions) -> Result<Refused<XlsxOutline>> {
        let limit = match options.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message, None))),
        };
        let catalog = match self.read_cells(&ReadRequest::default())? {
            Ok(read) => read.sheets,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let mut entries = Vec::new();
        let mut truncated = false;
        for (index, entry) in catalog.iter().enumerate() {
            let id = SheetId(index as u32);
            if !self.is_worksheet(id) {
                continue;
            }
            if entries.len() == limit {
                truncated = true;
                break;
            }
            let sheet = &self.model.sheets[index];
            let used = self.used_range_of(index);
            let anchor = RangeTarget {
                sheet_id: entry.sheet_id.clone(),
                range: RangeAddress::A1 {
                    a1: used.map_or_else(|| "A1".to_owned(), |used| used.to_a1()),
                },
            };
            entries.push(OutlineEntry {
                kind: OutlineKind::Sheet,
                level: None,
                text: entry.name.clone(),
                anchor,
                page_or_slide: None,
                detail: XlsxSheetOutline {
                    visibility: entry.visibility,
                    used_range: used.map(|used| used.to_a1()),
                    tables: self
                        .model
                        .tables
                        .iter()
                        .filter(|table| table.sheet == id)
                        .count() as u32,
                    named_ranges: self
                        .model
                        .defined_names
                        .iter()
                        .filter(|name| name.local_sheet == Some(id))
                        .count() as u32,
                    charts: sheet.charts.len() as u32,
                    formula_count: sheet
                        .iter_cells()
                        .filter(|(_, cell)| cell.formula.is_some())
                        .count() as u32,
                },
            });
        }
        Ok(Ok(Outline {
            version: self.version(),
            summary: XlsxOutlineSummary {
                defined_names: self.model.defined_names.len() as u32,
            },
            entries,
            truncated,
        }))
    }

    /// Reads worksheets row by row from the row `request.from` names (the first row when absent)
    /// up to, not including, the row `request.to` names, at most `request.budget` unless one row
    /// is larger. A row is one unit: its anchor is the row's range across the sheet's used
    /// columns, and `next` is the next row that holds a stored cell. Anchors address the current
    /// version.
    pub fn read(
        &self,
        request: &ReadRange<RangeTarget>,
    ) -> Result<Refused<ReadResult<RangeTarget>>> {
        let keys = self.sheet_keys();
        let locate = |target: &RangeTarget| -> Refused<(usize, u32)> {
            let resolved = self
                .resolve_target(&keys, target)
                .map_err(|failure| refusal(self.version(), failure))?;
            let id = resolved.sheet;
            if !self.is_worksheet(id) {
                return Err(self.invalid(
                    "only worksheets can be read".to_owned(),
                    Some(target.clone()),
                ));
            }
            Ok((id.0 as usize, resolved.range.start.row))
        };
        let start = match &request.from {
            Some(target) => match locate(target) {
                Ok(position) => position,
                Err(refusal) => return Ok(Err(refusal)),
            },
            None => (0, 0),
        };
        let end = match &request.to {
            Some(target) => match locate(target) {
                Ok(position) => Some(position),
                Err(refusal) => return Ok(Err(refusal)),
            },
            None => None,
        };
        if end.is_some_and(|end| end < start) {
            return Ok(Err(self.invalid(
                "`to` comes before `from` in the workbook".to_owned(),
                request.to.clone(),
            )));
        }
        let defined = DefinedFunctionNames::new(&self.model.defined_names);
        let rows = Rows {
            book: self,
            keys: &keys,
            defined: &defined,
            format: request.format,
            sheet: start.0,
            row: Some(start.1),
            end,
            current: None,
        };
        Ok(Ok(read_pieces(
            self.version(),
            rows,
            request.budget,
            request.format.frame(),
        )))
    }

    /// Finds `query.text` in the display text of stored cells, one match per cell: the sheets,
    /// or the sheet range `query.within` names (visible worksheets when absent). Each match is a
    /// single-cell [`RangeTarget`]; `text` is the first matched text and a `replaceText` step
    /// with it as `query` and `matchCase` set as here replaces it.
    pub fn find(&self, query: &FindQuery<RangeTarget>) -> Result<Refused<FindResult<RangeTarget>>> {
        let limit = match query.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message, None))),
        };
        let matcher = match query.matcher() {
            Ok(matcher) => matcher,
            Err(message) => return Ok(Err(self.invalid(message, None))),
        };
        let keys = self.sheet_keys();
        let scopes: Vec<(SheetId, Option<CellRange>)> = match &query.within {
            Some(target) => match self.resolve_target(&keys, target) {
                Ok(resolved) => vec![(resolved.sheet, Some(resolved.range))],
                Err(failure) => return Ok(Err(refusal(self.version(), failure))),
            },
            None => (0..self.model.sheets.len())
                .filter(|&index| self.searched_by_default(index))
                .map(|index| (SheetId(index as u32), None))
                .collect(),
        };
        let mut matches = Vec::new();
        let mut truncated = false;
        'sheets: for (id, range) in scopes {
            let sheet = &self.model.sheets[id.0 as usize];
            let cells: Box<dyn Iterator<Item = (CellRef, &xlsx_model::Cell)>> = match range {
                Some(range) => Box::new(sheet.cells_in_range(range)),
                None => Box::new(sheet.iter_cells()),
            };
            for (at, cell) in cells {
                let text = display_text(&self.model.styles, self.model.date_system, cell);
                let Some(found) = matcher.ranges(&text).next() else {
                    continue;
                };
                if matches.len() == limit {
                    truncated = true;
                    break 'sheets;
                }
                matches.push(Found {
                    anchor: RangeTarget {
                        sheet_id: keys[id.0 as usize].clone(),
                        range: RangeAddress::A1 { a1: at.to_a1() },
                    },
                    text: text[found.clone()].to_owned(),
                    context: context_around(&text, found),
                    page_or_slide: None,
                });
            }
        }
        Ok(Ok(FindResult {
            version: self.version(),
            matches,
            truncated,
        }))
    }

    /// The anchor of a [`Location::Cell`]: the single-cell [`RangeTarget`] of an A1 cell on the
    /// sheet named by id or name. Other locations are refused as unsupported.
    pub fn anchor_at(&self, location: &Location) -> Result<Refused<RangeTarget>> {
        let Location::Cell { sheet, cell } = location else {
            return Ok(Err(self.refused(
                EditFailureCode::Unsupported,
                "a workbook is located by sheet and cell".to_owned(),
                None,
            )));
        };
        let keys = self.sheet_keys();
        let index = keys
            .iter()
            .position(|key| key == sheet)
            .or_else(|| {
                self.model
                    .sheets
                    .iter()
                    .position(|each| each.name == *sheet)
            })
            .or_else(|| {
                self.model
                    .sheets
                    .iter()
                    .position(|each| each.name.eq_ignore_ascii_case(sheet))
            });
        let Some(index) = index else {
            return Ok(Err(self.refused(
                EditFailureCode::MissingTarget,
                format!("no sheet has the id or name {sheet:?}"),
                None,
            )));
        };
        let parsed = CellRef::parse_a1(&cell.to_ascii_uppercase())
            .ok()
            .filter(|at| at.row < MAX_ROWS && at.col < MAX_COLS);
        let Some(at) = parsed else {
            return Ok(Err(
                self.invalid(format!("{cell:?} is not an A1 cell on a sheet"), None)
            ));
        };
        Ok(Ok(RangeTarget {
            sheet_id: keys[index].clone(),
            range: RangeAddress::A1 {
                a1: CellRef::new(at.row, at.col).to_a1(),
            },
        }))
    }

    fn refused(
        &self,
        code: EditFailureCode,
        message: String,
        target: Option<RangeTarget>,
    ) -> EditRefusal {
        refusal(self.version(), failure(code, message, target))
    }

    fn invalid(&self, message: String, target: Option<RangeTarget>) -> EditRefusal {
        self.refused(EditFailureCode::InvalidStep, message, target)
    }
}

/// Used ranges computed at one version and model epoch.
pub(crate) struct UsedRanges {
    key: (DocumentVersion, u64),
    ranges: HashMap<usize, Option<CellRange>>,
}

impl Workbook {
    fn used_range_of(&self, sheet: usize) -> Option<CellRange> {
        let key = (self.version(), self.model_epoch);
        let mut slot = self
            .used_ranges
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        let cache = match &mut *slot {
            Some(cache) if cache.key == key => cache,
            stale => stale.insert(UsedRanges {
                key,
                ranges: HashMap::new(),
            }),
        };
        *cache
            .ranges
            .entry(sheet)
            .or_insert_with(|| self.model.sheets[sheet].used_range())
    }
}

struct SheetRun {
    name: String,
    key: String,
    used: CellRange,
}

/// The stored rows of the worksheets from one position, as pieces, found by seeking so a sparse
/// sheet costs what it holds.
struct Rows<'a> {
    book: &'a Workbook,
    keys: &'a [String],
    defined: &'a DefinedFunctionNames,
    format: ReadFormat,
    sheet: usize,
    row: Option<u32>,
    end: Option<(usize, u32)>,
    current: Option<SheetRun>,
}

impl Rows<'_> {
    fn next_row(sheet: &Sheet, from: u32) -> Option<u32> {
        if from >= MAX_ROWS {
            return None;
        }
        let range = CellRange::new(
            CellRef::new(from, 0),
            CellRef::new(MAX_ROWS - 1, MAX_COLS - 1),
        );
        sheet.cells_in_range(range).next().map(|(at, _)| at.row)
    }

    fn enter(&mut self) -> bool {
        while self.sheet < self.book.model.sheets.len() {
            let id = SheetId(self.sheet as u32);
            let sheet = &self.book.model.sheets[self.sheet];
            if self.book.is_worksheet(id)
                && let Some(used) = self.book.used_range_of(self.sheet)
            {
                self.current = Some(SheetRun {
                    name: sheet.name.clone(),
                    key: self.keys[self.sheet].clone(),
                    used,
                });
                return true;
            }
            self.sheet += 1;
            self.row = Some(0);
        }
        false
    }

    fn header(&self, run: &SheetRun) -> String {
        let columns: Vec<String> = (run.used.start.col..=run.used.end.col)
            .map(col_to_letters)
            .collect();
        match self.format {
            ReadFormat::Text => format!(
                "## {} ({})\n\t{}\n",
                run.name,
                run.used.to_a1(),
                columns.join("\t")
            ),
            ReadFormat::Markdown => format!(
                "## {}\n\n| | {} |\n|{}\n",
                markdown_cell(&run.name),
                columns.join(" | "),
                "---|".repeat(columns.len() + 1)
            ),
            ReadFormat::Structured => String::new(),
        }
    }
}

fn markdown_cell(text: &str) -> String {
    text.replace('\\', "\\\\")
        .replace('|', "\\|")
        .replace(['\n', '\r'], " ")
}

impl Iterator for Rows<'_> {
    type Item = Piece<RangeTarget>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if self.current.is_none() && !self.enter() {
                return None;
            }
            let run = self.current.as_ref()?;
            let sheet = &self.book.model.sheets[self.sheet];
            let row = self
                .row
                .and_then(|from| Self::next_row(sheet, from.max(run.used.start.row)));
            let Some(row) = row else {
                self.current = None;
                self.sheet += 1;
                self.row = Some(0);
                continue;
            };
            if self.end.is_some_and(|end| (self.sheet, row) >= end) {
                return None;
            }
            let first = Self::next_row(sheet, run.used.start.row) == Some(row);
            let last = Self::next_row(sheet, row + 1).is_none();
            self.row = Some(row + 1);
            let run = self.current.as_ref()?;
            let text = self.row_text(run, sheet, row, first, last);
            let (start, end) = (run.used.start.col, run.used.end.col);
            let anchor = RangeTarget {
                sheet_id: run.key.clone(),
                range: RangeAddress::A1 {
                    a1: format!(
                        "{}:{}",
                        CellRef::new(row, start).to_a1(),
                        CellRef::new(row, end).to_a1()
                    ),
                },
            };
            return Some(Piece { anchor, text });
        }
    }
}

impl Rows<'_> {
    fn row_text(&self, run: &SheetRun, sheet: &Sheet, row: u32, first: bool, last: bool) -> String {
        let (start, end) = (run.used.start.col, run.used.end.col);
        let shown = |col: u32| {
            sheet
                .cell(CellRef::new(row, col))
                .map_or_else(String::new, |cell| {
                    display_text(&self.book.model.styles, self.book.model.date_system, cell)
                })
        };
        let mut text = String::new();
        match self.format {
            ReadFormat::Text => {
                if first {
                    text.push_str(&self.header(run));
                }
                let cells: Vec<String> = (start..=end)
                    .map(|col| shown(col).replace(['\n', '\r', '\t'], " "))
                    .collect();
                text.push_str(&format!("{}\t{}\n", row + 1, cells.join("\t")));
            }
            ReadFormat::Markdown => {
                if first {
                    text.push_str(&self.header(run));
                }
                let cells: Vec<String> = (start..=end)
                    .map(|col| markdown_cell(&shown(col)))
                    .collect();
                text.push_str(&format!("| {} | {} |\n", row + 1, cells.join(" | ")));
                if last {
                    text.push('\n');
                }
            }
            ReadFormat::Structured => {
                let names = self.defined.visible_from(Some(SheetId(self.sheet as u32)));
                let cells: Vec<_> = (start..=end)
                    .filter(|&col| sheet.cell(CellRef::new(row, col)).is_some())
                    .map(|col| self.book.read_cell(sheet, CellRef::new(row, col), names))
                    .collect();
                text = serde_json::json!({
                    "sheet": run.name,
                    "sheetId": run.key,
                    "row": row + 1,
                    "cells": cells,
                })
                .to_string();
            }
        }
        text
    }
}
