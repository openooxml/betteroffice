use std::collections::HashMap;
use std::sync::{Mutex, MutexGuard, PoisonError};

use betteroffice_xlsx::{CellRange, CellRef, SheetId, Workbook};
use serde_json::json;

use crate::checkpoint::Checkpoints;
use crate::handles::Handles;
use crate::{DocumentToolError, Result};

mod anchor;
mod attribution;
#[cfg(feature = "raster")]
mod check;
mod checkpoint;
mod comments;
mod compare;
mod dry_run;
#[cfg(feature = "raster")]
mod labels;
mod list;
mod proposals;
mod reading;
#[cfg(feature = "raster")]
mod render_around;
#[cfg(feature = "raster")]
mod render_change;

pub use anchor::Anchor;
pub use checkpoint::{Changes, SheetChange};
pub use comments::CommentPlace;
pub use compare::Comparison;
pub use dry_run::*;
#[cfg(feature = "raster")]
pub use labels::*;
pub use list::*;
pub use proposals::*;
pub use reading::*;
#[cfg(feature = "raster")]
pub use render_around::{Margin, RenderAround, RenderedArea};

pub struct XlsxAgentWorkbook {
    catalog: Mutex<SheetCatalog>,
    cells: Handles<proposals::HeldCell>,
    checkpoints: Checkpoints<checkpoint::State>,
    comments: Mutex<Option<comments::Held>>,
    listed: Mutex<proposals::Listed>,
    /// How many IDs of comments were given.
    made: u64,
    notes: Vec<attribution::Note>,
    proposals: proposals::Store,
    /// Names the opened file, and a workbook that was attached by its version, for those IDs.
    source: String,
    workbook: Workbook,
}

pub fn open_xlsx(bytes: &[u8]) -> Result<XlsxAgentWorkbook> {
    // Libraries write formulas without their results, and a reader has to get those too.
    let mut book = attach_xlsx(Workbook::open_recalculated(bytes, proposals::clock())?);
    book.source = attribution::identifier(&[bytes]);
    Ok(book)
}

pub fn attach_xlsx(workbook: Workbook) -> XlsxAgentWorkbook {
    XlsxAgentWorkbook {
        catalog: Mutex::new(SheetCatalog::new(&workbook)),
        cells: Handles::of_one_document("cell"),
        checkpoints: Default::default(),
        comments: Default::default(),
        listed: Default::default(),
        made: 0,
        notes: Vec::new(),
        proposals: Default::default(),
        source: workbook.version().to_string(),
        workbook,
    }
}

#[derive(Clone, Default)]
struct SheetCatalog {
    entries: Vec<(String, String)>,
    next: usize,
}

impl SheetCatalog {
    fn new(workbook: &Workbook) -> Self {
        let mut catalog = Self::default();
        catalog.refresh(workbook);
        catalog
    }

    fn refresh(&mut self, workbook: &Workbook) {
        let sheets = &workbook.model().sheets;
        let names = self.entries.iter().map(|(name, _)| name);
        if names.eq(sheets.iter().map(|sheet| &sheet.name)) {
            return;
        }
        let mut previous: HashMap<_, _> = self.entries.drain(..).collect();
        for sheet in sheets {
            let id = previous.remove(&sheet.name).unwrap_or_else(|| {
                let id = format!("sheet:{}", self.next);
                self.next += 1;
                id
            });
            self.entries.push((sheet.name.clone(), id));
        }
    }

    fn id(&self, sheet: SheetId) -> Result<String> {
        self.entries
            .get(sheet.0 as usize)
            .map(|(_, id)| id.clone())
            .ok_or_else(|| betteroffice_xlsx::Error::SheetOutOfRange(sheet).into())
    }

    fn resolve(&self, sheet: &str) -> Result<(SheetId, String)> {
        let entries = &self.entries;
        let index = entries
            .iter()
            .position(|(_, id)| id == sheet)
            .or_else(|| entries.iter().position(|(name, _)| name == sheet));
        if let Some(index) = index {
            return Ok((SheetId(index as u32), entries[index].1.clone()));
        }
        let mut catalog = Vec::new();
        let mut names = Vec::new();
        for (name, id) in entries.iter().take(30) {
            catalog.push(json!({ "sheetId": id, "name": name }));
            names.push(format!("{id} ({name})"));
        }
        Err(DocumentToolError {
            code: "UNKNOWN_SHEET".into(),
            message: format!(
                "Unknown sheet {}. Use a sheetId or exact name from xlsx_outline. \
                 Valid sheets: {}.",
                json!(sheet),
                names.join(", ")
            ),
            details: Some(json!({ "sheets": catalog, "total": entries.len() })),
        })
    }
}

fn cell_syntax(address: &str) -> bool {
    let address = address.strip_prefix('$').unwrap_or(address);
    let rest = address.trim_start_matches(|c: char| c.is_ascii_alphabetic());
    let row = rest.strip_prefix('$').unwrap_or(rest);
    (1..=3).contains(&(address.len() - rest.len()))
        && !row.is_empty()
        && !row.starts_with('0')
        && row.bytes().all(|b| b.is_ascii_digit())
}

fn corners(range: &str) -> Result<CellRange> {
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    if !cell_syntax(first) || !cell_syntax(last) {
        return Err(DocumentToolError::new(
            "INVALID_RANGE",
            "Use one A1 cell or a rectangular A1:B2 range, without a sheet prefix.",
        ));
    }
    let invalid = || {
        DocumentToolError::new(
            "INVALID_RANGE",
            "Range must be ordered and inside the Excel grid.",
        )
    };
    let parse = |s: &str| CellRef::parse_a1(&s.to_ascii_uppercase()).map_err(|_| invalid());
    let start = parse(first)?;
    let end = parse(last)?;
    if start.row > end.row || start.col > end.col {
        return Err(invalid());
    }
    Ok(CellRange { start, end })
}

impl XlsxAgentWorkbook {
    fn catalog(&self) -> MutexGuard<'_, SheetCatalog> {
        let mut catalog = self.catalog.lock().unwrap_or_else(PoisonError::into_inner);
        catalog.refresh(&self.workbook);
        catalog
    }

    pub fn workbook(&self) -> &Workbook {
        &self.workbook
    }

    pub fn workbook_mut(&mut self) -> &mut Workbook {
        self.listed = Default::default();
        self.comments = Default::default();
        &mut self.workbook
    }

    pub fn into_workbook(self) -> Workbook {
        self.workbook
    }
}
