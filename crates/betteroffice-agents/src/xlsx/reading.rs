use std::borrow::Cow;

use betteroffice_xlsx::{
    Cell, CellRange, CellRead, CellRef, CellValue, EditFailureCode, MAX_COLS, MAX_ROWS,
    RangeAddress, RangeTarget, ReadRequest, Sheet, SheetEntry, SheetId, XlsxSheetKind,
    XlsxSheetVisibility,
};
use serde::{Deserialize, Serialize};

use super::proposals::HeldCell;
use super::{Anchor, XlsxAgentWorkbook, corners};
use crate::reading::{Search, bounded, invalid, json_length, portion, utf16, window};
use crate::{
    DocumentToolError as Error, GrepOptions, GrepResult, Part, Portion, Result, TextWindow,
};

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct OutlineOptions {
    pub offset: usize,
    pub limit: Option<usize>,
    pub sheet: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Outline {
    pub version: String,
    pub items: Vec<SheetOutline>,
    pub total: usize,
    pub next_offset: Option<usize>,
    pub defined_name_count: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetOutline {
    pub sheet_id: String,
    pub name: String,
    pub index: usize,
    pub kind: XlsxSheetKind,
    pub visibility: XlsxSheetVisibility,
    pub used_range: Option<String>,
    pub anchor: Option<Anchor>,
    pub table_count: usize,
    pub chart_count: usize,
    pub formula_count: usize,
    pub defined_name_count: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GrepMatch {
    #[serde(rename = "ref")]
    pub reference: String,
    /// For an edit of `propose_cells`, until the workbook changes.
    pub cell: String,
    pub sheet: String,
    pub a1: String,
    pub text: String,
    pub length: usize,
    pub anchor: Anchor,
    pub formula: bool,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReadField {
    #[default]
    DisplayText,
    Formula,
    Value,
}

/// A window of one text of a cell, in UTF-16 units.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadOptions {
    pub start: usize,
    /// 4,000 when absent, at most 16,000.
    pub length: Option<usize>,
    pub field: ReadField,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadResult {
    pub version: String,
    #[serde(rename = "ref")]
    pub reference: String,
    /// For an edit of `propose_cells`, until the workbook changes.
    pub cell: String,
    pub sheet: String,
    pub a1: String,
    pub anchor: Anchor,
    pub field: ReadField,
    #[serde(flatten)]
    pub window: TextWindow,
    pub value: CellValue,
    pub formula: Option<String>,
    pub display_text: String,
    pub number_format: String,
    pub computed: CellValue,
    pub truncated: bool,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadFrom {
    pub from: Option<Anchor>,
    pub to: Option<Anchor>,
    pub max_chars: Option<usize>,
}

pub(super) fn worksheet(entry: &SheetEntry) -> Result<()> {
    if entry.kind == Some(XlsxSheetKind::Worksheet) {
        Ok(())
    } else {
        Err(Error::new("UNSUPPORTED", "Only worksheets have cells."))
    }
}

fn single(cell: &str) -> Result<CellRef> {
    if cell.contains(':') {
        return Err(Error::new("INVALID_RANGE", "Use a single A1 cell."));
    }
    let at = corners(cell)?.start;
    Ok(CellRef::new(at.row, at.col))
}

fn preview(text: &str) -> String {
    text.chars()
        .scan(0, |length, c| {
            *length += c.len_utf16();
            (*length <= 400).then_some(c)
        })
        .collect()
}

fn raw(value: &CellValue) -> Cow<'_, str> {
    match value {
        CellValue::Empty => "".into(),
        CellValue::Number { value } if *value == 0.0 => "0".into(),
        CellValue::Number { value } if value.abs() >= 1e21 => {
            format!("{value:e}").replace('e', "e+").into()
        }
        CellValue::Number { value } if value.abs() < 1e-6 => format!("{value:e}").into(),
        CellValue::Number { value } => value.to_string().into(),
        CellValue::Bool { value } => value.to_string().into(),
        CellValue::Error { value } => value.as_str().into(),
        CellValue::Text { value } => value.as_str().into(),
    }
}

impl XlsxAgentWorkbook {
    fn hold(&self, sheet: SheetId, cell: CellRef) -> String {
        self.cells.hold(HeldCell {
            version: self.workbook.version().to_string(),
            sheet,
            cell,
        })
    }

    pub(super) fn entries(&self) -> Result<Vec<SheetEntry>> {
        Ok(self.workbook.read_cells(&ReadRequest::default())??.sheets)
    }

    pub fn outline(&self, options: &OutlineOptions) -> Result<Outline> {
        let limit = bounded(options.limit, 10, 100, "limit")?;
        let catalog = self.catalog();
        let selected = options
            .sheet
            .as_deref()
            .map(|s| catalog.resolve(s))
            .transpose()?;
        let model = self.workbook.model();
        let entries = self.entries()?;
        let total = if selected.is_some() { 1 } else { entries.len() };
        let mut items = Vec::new();
        let mut size = 0;
        for offset in options.offset..total.min(options.offset.saturating_add(limit)) {
            let index = selected.as_ref().map_or(offset, |(id, _)| id.0 as usize);
            let id = SheetId(index as u32);
            let sheet_id = catalog.id(id)?;
            let sheet = &model.sheets[index];
            let kind = entries[index].kind.unwrap_or(XlsxSheetKind::Other);
            let used_range = if kind == XlsxSheetKind::Worksheet {
                sheet.used_range().map(|range| range.to_a1())
            } else {
                None
            };
            let item = SheetOutline {
                anchor: used_range.as_ref().map(|range| Anchor {
                    sheet: sheet_id.clone(),
                    range: range.clone(),
                }),
                sheet_id,
                name: sheet.name.clone(),
                index,
                kind,
                visibility: entries[index].visibility,
                used_range,
                table_count: model.tables.iter().filter(|t| t.sheet == id).count(),
                chart_count: sheet.charts.len(),
                formula_count: sheet
                    .iter_cells()
                    .filter(|(_, c)| c.formula.is_some())
                    .count(),
                defined_name_count: model
                    .defined_names
                    .iter()
                    .filter(|n| n.local_sheet == Some(id))
                    .count(),
            };
            size += json_length(&item)?;
            if size > 12_000 && !items.is_empty() {
                break;
            }
            items.push(item);
        }
        let next = options.offset + items.len();
        Ok(Outline {
            version: self.workbook.version().to_string(),
            items,
            total,
            next_offset: (next < total).then_some(next),
            defined_name_count: model.defined_names.len(),
        })
    }

    pub fn anchor_at(&self, sheet: &str, cell: &str) -> Result<Anchor> {
        let (id, sheet) = self.catalog().resolve(sheet)?;
        worksheet(&self.entries()?[id.0 as usize])?;
        Ok(Anchor {
            sheet,
            range: single(cell)?.to_a1(),
        })
    }

    fn read_cell(&self, entry: &SheetEntry, at: CellRef) -> Result<CellRead> {
        let request = ReadRequest {
            ranges: vec![RangeTarget {
                sheet_id: entry.sheet_id.clone(),
                range: RangeAddress::A1 { a1: at.to_a1() },
            }],
            ..Default::default()
        };
        let read = self.workbook.read_cells(&request)?.map_err(|refusal| {
            if refusal.failure.code == EditFailureCode::LimitExceeded {
                Error::new("LIMIT_EXCEEDED", refusal.failure.message)
            } else {
                refusal.into()
            }
        })?;
        read.ranges
            .into_iter()
            .flat_map(|r| r.cells)
            .flatten()
            .next()
            .ok_or_else(|| Error::new("LIMIT_EXCEEDED", "Cell was omitted from the read."))
    }

    pub fn read(&self, reference: &str, options: &ReadOptions) -> Result<ReadResult> {
        let unknown = || Error::new("UNKNOWN_REF", "Use a cell ref from grep.");
        let (key, address) = reference.split_once('!').ok_or_else(unknown)?;
        let (id, sheet) = self.catalog().resolve(key).map_err(|_| unknown())?;
        let at = single(address).map_err(|_| unknown())?;
        if key != sheet || address != at.to_a1() {
            return Err(unknown());
        }
        let entries = self.entries()?;
        let entry = &entries[id.0 as usize];
        worksheet(entry).map_err(|_| unknown())?;
        let cell = self.read_cell(entry, at)?;
        let field = options.field;
        let text = match field {
            ReadField::DisplayText => cell.display_text.as_str().into(),
            ReadField::Formula => cell.formula.as_deref().unwrap_or_default().into(),
            ReadField::Value => raw(&cell.value),
        };
        let options = crate::ReadOptions {
            start: options.start,
            length: options.length,
        };
        let text = window(&text, &options)?;
        let format = self
            .workbook
            .selection_formatting(id, CellRange::new(at, at))?;
        let number_format = format.number_format_pattern.as_deref().unwrap_or("General");
        let mut truncated = utf16(number_format) > 400
            || utf16(&cell.display_text) > 400
            || cell.formula.as_deref().is_some_and(|s| utf16(s) > 400);
        let value = match cell.value {
            CellValue::Text { value } => {
                truncated |= utf16(&value) > 400;
                CellValue::Text {
                    value: preview(&value),
                }
            }
            value => value,
        };
        Ok(ReadResult {
            version: self.workbook.version().to_string(),
            reference: reference.into(),
            cell: self.hold(id, at),
            anchor: Anchor {
                sheet: sheet.clone(),
                range: cell.a1.clone(),
            },
            sheet,
            a1: cell.a1,
            field,
            window: text,
            computed: value.clone(),
            value,
            formula: cell.formula.as_deref().map(preview),
            display_text: preview(&cell.display_text),
            number_format: preview(number_format),
            truncated,
        })
    }

    fn display<'a>(&self, cell: &'a Cell) -> Cow<'a, str> {
        let model = self.workbook.model();
        let style = model.styles.xf(cell.style.unwrap_or(0));
        match &cell.value {
            CellValue::Text { value } if style.and_then(|xf| xf.num_fmt_id).unwrap_or(0) == 0 => {
                value.as_str().into()
            }
            _ => xlsx_render::display_text(&model.styles, model.date_system, cell).into(),
        }
    }

    /// The stored cells of worksheets in reading order, sought from a sheet, row and column.
    fn cells<'a>(
        &'a self,
        entries: &'a [SheetEntry],
        from: (usize, u32, u32),
    ) -> impl Iterator<Item = (usize, CellRef, &'a Cell)> {
        let sheets = self.workbook.model().sheets.iter().enumerate();
        sheets
            .skip(from.0)
            .filter(|(i, _)| entries[*i].kind == Some(XlsxSheetKind::Worksheet))
            .flat_map(move |(i, sheet)| {
                let (row, col) = if i == from.0 {
                    (from.1, from.2)
                } else {
                    (0, 0)
                };
                stored(sheet, row, col).map(move |(at, cell)| (i, at, cell))
            })
    }

    pub fn grep(&self, options: &GrepOptions) -> Result<GrepResult<GrepMatch>> {
        let search =
            Search::new(options, self.workbook.version().to_string(), true)?.once_per_unit();
        let catalog = self.catalog();
        let entries = self.entries()?;
        let story = options
            .story
            .as_deref()
            .map(|name| -> Result<_> {
                let (id, _) = catalog.resolve(name)?;
                worksheet(&entries[id.0 as usize])?;
                Ok(id.0 as usize)
            })
            .transpose()?;
        let from = place(search.first_unit()).max((story.unwrap_or_default(), 0, 0));
        let units = self
            .cells(&entries, from)
            .take_while(|(i, ..)| story.is_none_or(|s| s == *i))
            .map(|(i, at, cell)| {
                let unit = (i, at, cell.formula.is_some(), self.display(cell));
                Ok((number(i, at), unit))
            });
        search.page(
            units,
            |unit| &unit.3,
            |(i, at, formula, text), _| {
                let sheet = catalog.id(SheetId(*i as u32))?;
                let a1 = at.to_a1();
                Ok(GrepMatch {
                    reference: format!("{sheet}!{a1}"),
                    cell: self.hold(SheetId(*i as u32), *at),
                    anchor: Anchor {
                        sheet: sheet.clone(),
                        range: a1.clone(),
                    },
                    sheet,
                    a1,
                    text: preview(text),
                    length: utf16(text),
                    formula: *formula,
                })
            },
        )
    }

    pub fn read_from(&self, request: &ReadFrom) -> Result<Portion<Anchor>> {
        let catalog = self.catalog();
        let entries = self.entries()?;
        let position = |anchor: &Anchor| -> Result<_> {
            let (id, _) = catalog.resolve(&anchor.sheet)?;
            let i = id.0 as usize;
            worksheet(&entries[i])?;
            let at = corners(&anchor.range)?.start;
            Ok((i, at.row, at.col))
        };
        let from = request
            .from
            .as_ref()
            .map(position)
            .transpose()?
            .unwrap_or_default();
        let to = request
            .to
            .as_ref()
            .map(position)
            .transpose()?
            .unwrap_or((entries.len(), 0, 0));
        if to < from {
            return Err(invalid("to comes before from."));
        }
        let sheets = &self.workbook.model().sheets;
        let mut cells = self
            .cells(&entries, from)
            .take_while(|(i, at, _)| (*i, at.row, at.col) < to)
            .peekable();
        let units = std::iter::from_fn(|| {
            let (i, at, cell) = cells.next()?;
            let same_row = cells
                .peek()
                .is_some_and(|(j, next, _)| *j == i && next.row == at.row);
            let first = sheets[i].iter_cells().next().map(|(first, _)| first);
            let heading = if first == Some(at) {
                format!("[{}]\n", sheets[i].name)
            } else {
                String::new()
            };
            let text = self.display(cell).replace(['\n', '\r', '\t'], " ");
            let end = if same_row { '\t' } else { '\n' };
            Some(Ok((
                (i, at),
                format!("{heading}{}: {text}{end}", at.to_a1()),
            )))
        });
        let page = portion(
            self.workbook.version().to_string(),
            units,
            request.max_chars,
            |(i, a), (j, b)| i == j && a.row == b.row,
        )?;
        let anchor = |i, start, end| -> Result<Anchor> {
            Ok(Anchor {
                sheet: catalog.id(SheetId(i as u32))?,
                range: CellRange::new(start, end).to_a1(),
            })
        };
        let mut parts = Vec::new();
        for row in page.parts.chunk_by(|a, b| {
            let ((i, a), (j, b)) = (a.anchor, b.anchor);
            i == j && a.row == b.row
        }) {
            let (i, start) = row[0].anchor;
            parts.push(Part {
                start: row[0].start,
                anchor: anchor(i, start, row[row.len() - 1].anchor.1)?,
            });
        }
        let next = page
            .next
            .map(|(i, at)| anchor(i, at, row_end(&sheets[i], at)))
            .transpose()?;
        Ok(Portion {
            version: page.version,
            text: page.text,
            parts,
            next,
        })
    }
}

/// A stored cell as one number that rises in reading order, for the cursor.
fn number(sheet: usize, at: CellRef) -> u64 {
    (sheet as u64) << 34 | u64::from(at.row) << 14 | u64::from(at.col)
}

fn place(number: u64) -> (usize, u32, u32) {
    let part = |shift: u32, bits: u32| (number >> shift & ((1 << bits) - 1)) as u32;
    ((number >> 34) as usize, part(14, 20), part(0, 14))
}

fn stored(sheet: &Sheet, row: u32, col: u32) -> impl Iterator<Item = (CellRef, &Cell)> {
    let head = sheet.iter_cells_in_rect(row..row + 1, col..MAX_COLS);
    let mut tail = sheet.cells_in_range(CellRange::new(
        CellRef::new(row, 0),
        CellRef::new(MAX_ROWS - 1, MAX_COLS - 1),
    ));
    tail.skip_row(row);
    head.chain(tail)
}

// Seek the last stored column without walking the rest of a wide row.
fn row_end(sheet: &Sheet, mut at: CellRef) -> CellRef {
    let mut end = MAX_COLS;
    while at.col + 1 < end {
        let mid = u32::midpoint(at.col, end);
        match sheet
            .iter_cells_in_rect(at.row..at.row + 1, mid..end)
            .next()
        {
            Some((cell, _)) => at = cell,
            None => end = mid,
        }
    }
    at
}
