use std::collections::HashMap;
use std::sync::PoisonError;

use betteroffice_xlsx::{
    CellAddress, CellValue, EditReceipt, EditRequest, EditSource, EditStep, ProposedCellChange,
    SheetId,
};
use serde::{Deserialize, Serialize};

use super::{SheetCatalog, XlsxAgentWorkbook};
use crate::{DocumentToolError as Error, Result};

/// A cell that is written or, by an edit batch, formatted. A format alone leaves input and value the
/// same.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WrittenCell {
    #[serde(rename = "ref")]
    pub reference: String,
    pub sheet: String,
    pub a1: String,
    pub input_before: String,
    pub input_after: String,
    pub value_before: CellValue,
    pub value_after: CellValue,
}

/// A cell whose value moves because of the cells it reads.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RecalculatedCell {
    #[serde(rename = "ref")]
    pub reference: String,
    pub sheet: String,
    pub a1: String,
    pub value_before: CellValue,
    pub value_after: CellValue,
}

/// What applying an edit batch would do. An edit of whole sheets, rows or columns lists no cells.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DryRun {
    pub base_version: String,
    /// False when no step changes anything.
    pub would_apply: bool,
    pub changes: Vec<WrittenCell>,
    pub recalculated: Vec<RecalculatedCell>,
    /// Refs of formulas that would read themselves.
    pub circular: Vec<String>,
    /// One per step, with the engine's sheet ids as in the steps.
    pub receipts: Vec<EditReceipt>,
}

impl WrittenCell {
    pub(super) fn new(catalog: &SheetCatalog, cell: ProposedCellChange) -> Result<Self> {
        let (reference, sheet) = place(catalog, cell.address, &cell.a1)?;
        Ok(Self {
            reference,
            sheet,
            a1: cell.a1,
            input_before: cell.input_before,
            input_after: cell.input_after,
            value_before: cell.value_before,
            value_after: cell.value_after,
        })
    }
}

impl RecalculatedCell {
    pub(super) fn new(
        catalog: &SheetCatalog,
        cell: betteroffice_xlsx::RecalculatedCell,
    ) -> Result<Self> {
        let (reference, sheet) = place(catalog, cell.address, &cell.a1)?;
        Ok(Self {
            reference,
            sheet,
            a1: cell.a1,
            value_before: cell.value_before,
            value_after: cell.value_after,
        })
    }
}

fn place(catalog: &SheetCatalog, at: CellAddress, a1: &str) -> Result<(String, String)> {
    let sheet = catalog.id(at.sheet)?;
    Ok((format!("{sheet}!{a1}"), sheet))
}

impl XlsxAgentWorkbook {
    /// Applies `edits` to a copy, recalculates it and says what changed, leaving the workbook as
    /// it is. Edits that applying refuses are refused here with the same error.
    /// Without a random seed, `RAND` can give different values when applied. `TODAY` and `NOW` are
    /// calculated as in a request without a clock. The ID of a sheet that was added or
    /// renamed since the last reading is not final: by the next one it can name another sheet.
    pub fn dry_run(&self, edits: Vec<EditStep>) -> Result<DryRun> {
        let book = &self.workbook;
        let preview = book.preview_edits(&EditRequest {
            expect_version: book.version(),
            source: EditSource::Agent,
            history: Default::default(),
            calculation: Default::default(),
            steps: edits,
        })?;
        let preview = preview.map_err(|refusal| Error::from(refusal).placed())?;
        let mut catalog = self
            .catalog
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .clone();
        catalog.refresh(book);
        let cells = preview.cells.into_iter();
        let changes = cells.map(|cell| WrittenCell::new(&catalog, cell));
        let recalculated = preview.recalculated.into_iter();
        let recalculated = recalculated.map(|cell| RecalculatedCell::new(&catalog, cell));
        let keys: HashMap<_, _> = book.sheet_ids().into_iter().zip(0..).collect();
        let circular = preview.application.calculation.cycle_cells.iter();
        let circular = circular.map(|cell| {
            let sheet = keys.get(&cell.sheet_id).copied().unwrap_or(keys.len());
            let sheet = catalog.id(SheetId(sheet as u32))?;
            Ok(format!("{sheet}!{}", cell.a1))
        });
        Ok(DryRun {
            base_version: preview.application.base_version.to_string(),
            would_apply: preview.application.applied,
            changes: changes.collect::<Result<_>>()?,
            recalculated: recalculated.collect::<Result<_>>()?,
            circular: circular.collect::<Result<_>>()?,
            receipts: preview.application.receipts,
        })
    }
}
