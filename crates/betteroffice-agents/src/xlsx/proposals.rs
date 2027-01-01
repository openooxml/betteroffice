use std::collections::{BTreeSet, HashMap};
use std::hash::{BuildHasher, RandomState};
use std::sync::PoisonError;
use std::time::{SystemTime, UNIX_EPOCH};

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRead, CellRef, CellValue, EditOperation, EditRequest, EditSource,
    EditStep, Error as EngineError, MutationResult, Proposal as EngineProposal, ProposalEditInput,
    ProposalPreview, ProposalRequest, ProposedEdit, RangeAddress, RangeTarget, ReadRequest,
    SheetId, Workbook,
};
use serde::{Deserialize, Serialize};

use super::attribution::commented;
use super::{SheetCatalog, XlsxAgentWorkbook, corners};
use crate::handles::Handles;
use crate::proposals::{closed, validate};
use crate::{DocumentToolError as Error, Result};

pub use crate::proposals::{ProposalStatus, ProposalSummary, RejectResult};

/// The lists of an edit in the npm package end there.
const MAX_COUNTED: usize = 10_000;

pub type Proposal = crate::proposals::Proposal<CellChange>;
pub type AcceptResult = crate::proposals::AcceptResult<Receipt>;
pub(super) type Store = crate::proposals::Store<CellChange, Pending>;

/// What listing found for one version of the workbook, by proposal.
#[derive(Default)]
pub(super) struct Listed {
    version: String,
    found: HashMap<String, ProposalSummary>,
}

/// The engine's proposal and the clock it was calculated with: under another one it would look
/// stale in a workbook that shows the time.
#[derive(Clone, Default)]
pub(super) struct Pending {
    pub engine: String,
    pub options: CalculationOptions,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ProposeCellsRequest {
    pub author: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
    pub edits: Vec<CellEdit>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CellEdit {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sheet: Option<String>,
    /// Beside a `sheet` an A1 address, without one what `grep` or `read` gave as `cell`.
    pub cell: String,
    pub input: String,
}

/// A cell that reading named, in the version of the workbook it was read in.
#[derive(Clone)]
pub(super) struct HeldCell {
    pub version: String,
    pub sheet: SheetId,
    pub cell: CellRef,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellChange {
    #[serde(rename = "ref")]
    pub reference: String,
    pub sheet: String,
    pub a1: String,
    pub before: CellRead,
    pub input: String,
    pub value_after: CellValue,
}

/// What accepting a proposal changed.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Receipt {
    /// False when the cells already held the inputs.
    pub applied: bool,
    /// Of the workbook since.
    pub version: String,
    /// Those with a cell that changed, also by recalculation or by another name of a column.
    pub changed_sheets: usize,
    pub calculation: Calculation,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Calculation {
    /// The cells beside those of the proposal whose value changed.
    pub changed_cells: usize,
    pub cycle_cells: usize,
    pub limited_cells: usize,
    /// Whether one of these numbers stopped at 10,000.
    pub truncated: bool,
}

impl Calculation {
    fn of(result: &MutationResult) -> Self {
        let counts = [&result.changed, &result.cycle_cells, &result.limited_cells].map(Vec::len);
        let [changed_cells, cycle_cells, limited_cells] = counts.map(|n| n.min(MAX_COUNTED));
        Self {
            changed_cells,
            cycle_cells,
            limited_cells,
            truncated: counts.iter().any(|n| *n > MAX_COUNTED),
        }
    }
}

/// The cell of an edit. A refusal comes with the field that is wrong.
fn place(
    (catalog, cells, version): (&SheetCatalog, &Handles<HeldCell>, &str),
    edit: &CellEdit,
) -> std::result::Result<(SheetId, CellRef), (&'static str, Error)> {
    let Some(sheet) = &edit.sheet else {
        let held = cells.get(&edit.cell).ok_or_else(|| {
            let message = "No such cell, or it is too long ago. Copy `cell` from grep or read, or \
                           name the sheet beside an A1 address.";
            ("cell", Error::new("UNKNOWN_CELL", message))
        })?;
        if held.version != version {
            let message = "The workbook changed. Read the cell again.";
            return Err(("cell", Error::new("STALE_TARGET", message)));
        }
        return Ok((held.sheet, held.cell));
    };
    let (sheet, _) = catalog.resolve(sheet).map_err(|error| ("sheet", error))?;
    if edit.cell.contains(':') {
        let error = Error::new("INVALID_RANGE", "Use a single A1 cell.");
        return Err(("cell", error));
    }
    let start = corners(&edit.cell).map_err(|error| ("cell", error))?.start;
    Ok((sheet, CellRef::new(start.row, start.col)))
}

fn inputs(
    held: (&SheetCatalog, &Handles<HeldCell>, &str),
    edits: Vec<CellEdit>,
) -> Result<Vec<ProposalEditInput>> {
    let mut inputs = Vec::new();
    for (index, edit) in edits.into_iter().enumerate() {
        let at = |field: &str| format!("/edits/{index}/{field}");
        let (sheet, cell) = place(held, &edit).map_err(|(field, error)| error.at(at(field)))?;
        if edit
            .input
            .chars()
            .any(|c| c < ' ' && !matches!(c, '\t' | '\r' | '\n'))
        {
            return Err(Error::new("INVALID_ARGUMENT", "Invalid XML character.").at(at("input")));
        }
        inputs.push(ProposalEditInput {
            sheet,
            cell,
            input: edit.input,
            number_format: None,
        });
    }
    Ok(inputs)
}

pub(super) fn target(keys: &[String], sheet: SheetId, cell: CellRef) -> RangeTarget {
    RangeTarget {
        sheet_id: keys[sheet.0 as usize].clone(),
        range: RangeAddress::A1 { a1: cell.to_a1() },
    }
}

/// Refuses what the engine refuses in an edit batch, such as a covered cell of a merged range.
fn check(book: &Workbook, edits: &[ProposalEditInput]) -> Result<()> {
    let keys = book.sheet_ids();
    let steps = edits.iter().map(|edit| {
        EditStep::new(EditOperation::SetCellInputs {
            target: target(&keys, edit.sheet, edit.cell),
            inputs: vec![vec![edit.input.clone()]],
        })
    });
    let checked = book.validate_edits(&EditRequest {
        expect_version: book.version(),
        source: EditSource::Agent,
        history: Default::default(),
        calculation: Default::default(),
        steps: steps.collect(),
    })?;
    checked.map_err(|refusal| Error::from(refusal).placed())?;
    Ok(())
}

fn changes(
    book: &Workbook,
    catalog: &SheetCatalog,
    preview: ProposalPreview,
) -> Result<Vec<CellChange>> {
    let keys = book.sheet_ids();
    let cells = preview.cells.iter().map(|cell| cell.address);
    let read = book.read_cells(&ReadRequest {
        ranges: cells.map(|at| target(&keys, at.sheet, at.cell)).collect(),
        include: Vec::new(),
    })??;
    let before = read
        .ranges
        .into_iter()
        .flat_map(|range| range.cells)
        .flatten();
    let edits = preview.cells.into_iter().zip(preview.proposal.edits);
    edits
        .zip(before)
        .map(|((cell, edit), before)| {
            let sheet = catalog.id(cell.address.sheet)?;
            Ok(CellChange {
                reference: format!("{sheet}!{}", cell.a1),
                sheet,
                a1: cell.a1,
                before,
                input: edit.input,
                value_after: cell.value_after,
            })
        })
        .collect()
}

/// `TODAY` and `NOW` read the time in UTC. Without a clock the engine stores `#VALUE!` for them.
pub(super) fn clock() -> CalculationOptions {
    let now = SystemTime::now().duration_since(UNIX_EPOCH);
    CalculationOptions {
        now_serial: now.ok().map(|now| now.as_secs_f64() / 86_400.0 + 25_569.0),
    }
}

/// Moves the changes to where their cells are now and names the stale ones.
fn mark_stale(
    value: &mut Proposal,
    catalog: &SheetCatalog,
    live: &EngineProposal,
    is_stale: impl Fn(&ProposedEdit) -> bool,
) {
    for (edit, change) in live.edits.iter().zip(&mut value.changes) {
        // A dropped edit of a removed sheet keeps an index that now belongs to another sheet.
        if let Ok(sheet) = catalog.id(SheetId(edit.sheet))
            && (edit.stale != Some(true) || sheet == change.sheet)
        {
            change.reference = format!("{sheet}!{}", edit.a1);
            change.sheet = sheet;
            change.a1.clone_from(&edit.a1);
        }
        change.input.clone_from(&edit.input);
        if is_stale(edit) && !value.stale_refs.contains(&change.reference) {
            value.stale_refs.push(change.reference.clone());
        }
    }
    value.stale = !value.stale_refs.is_empty();
}

type Held = Vec<((SheetId, CellRef), Option<Cell>)>;

fn held(book: &Workbook, (sheet, cell): (SheetId, CellRef)) -> Option<Cell> {
    book.sheet(sheet).ok()?.cell(cell).cloned()
}

/// The formulas that name a column of a table, where one of `cells` holds such a name: the engine
/// writes the new name into them.
fn formulas_of_tables(book: &Workbook, cells: &Held) -> Held {
    let model = book.model();
    let names_a_column = |sheet: SheetId, cell: CellRef| {
        model.tables.iter().any(|table| {
            let columns = table.range.start.col..=table.range.end.col;
            let rows = table.header_range();
            table.sheet == sheet
                && columns.contains(&cell.col)
                && rows.is_some_and(|(first, last)| (first..=last).contains(&cell.row))
        })
    };
    if !cells
        .iter()
        .any(|((sheet, cell), _)| names_a_column(*sheet, *cell))
    {
        return Held::new();
    }
    let sheets = model.sheets.iter().enumerate();
    let formulas = sheets.flat_map(|(index, sheet)| {
        let cells = sheet.iter_cells().filter(|(_, held)| {
            let formula = held.formula.as_deref();
            formula.is_some_and(|formula| formula.contains('['))
        });
        cells.map(move |(cell, held)| ((SheetId(index as u32), cell), Some(held.clone())))
    });
    formulas.collect()
}

impl XlsxAgentWorkbook {
    /// Proposes new inputs for cells. A workbook without a random seed gets one that stays, so
    /// `RAND` draws the same numbers from then on; once no proposal is pending,
    /// `workbook_mut().set_rand_seed(None)` takes it away.
    pub fn propose_cells(&mut self, request: ProposeCellsRequest) -> Result<Proposal> {
        let ProposeCellsRequest {
            author,
            note,
            edits,
        } = request;
        validate(&author, note.as_deref(), edits.len())?;
        let book = &mut self.workbook;
        let version = book.version().to_string();
        let slot = self
            .proposals
            .slot(|held| book.proposals().iter().any(|p| p.id == held.engine))?;
        let catalog = self
            .catalog
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner);
        catalog.refresh(book);
        let request = ProposalRequest {
            agent_id: author.clone(),
            note: note.clone(),
            edits: inputs((catalog, &self.cells, &version), edits)?,
        };
        check(book, &request.edits)?;
        if book.rand_seed().is_none() {
            // Later checks recalculate, and `RAND` has to draw the same numbers then.
            book.set_rand_seed(Some(RandomState::new().hash_one(0_u8) as u32));
        }
        let options = clock();
        let engine = book.propose(request, options)?.id;
        let changes = book
            .preview_proposal(&engine, options)
            .map_err(Error::from)
            .and_then(|preview| changes(book, catalog, preview))
            .inspect_err(|_| {
                book.reject_proposal(&engine);
            })?;
        self.proposals.forget(|older| older.engine == engine);
        let pending = Pending { engine, options };
        Ok(self
            .proposals
            .insert(slot, author, note, version, changes, pending))
    }

    /// The proposals as [`Self::review`] finds them. Those made for an earlier version are
    /// calculated again, because their results may have moved: once for each version.
    pub fn list_proposals(&self) -> Result<Vec<ProposalSummary>> {
        // A sheet keeps its ID through the names it is seen under, so each call looks at them.
        drop(self.catalog());
        let version = self.workbook.version().to_string();
        let mut listed = self.listed.lock().unwrap_or_else(PoisonError::into_inner);
        if listed.version != version {
            *listed = Listed {
                version,
                found: HashMap::new(),
            };
        }
        let Listed { version, found } = &mut *listed;
        let mut all = Vec::new();
        for held in &self.proposals.held {
            let value = &held.value;
            let pending = value.status == ProposalStatus::Pending;
            if pending && self.live(&held.data.engine).is_none() {
                continue;
            }
            all.push(if pending && value.version != *version {
                let found = found.entry(value.id.clone());
                found.or_insert_with(|| self.found(value)).clone()
            } else {
                value.summary()
            });
        }
        Ok(all)
    }

    fn found(&self, value: &Proposal) -> ProposalSummary {
        #[cfg(test)]
        tests::CALCULATED.set(tests::CALCULATED.get() + 1);
        self.review(&value.id).map_or_else(
            |_| {
                // What cannot be reviewed cannot be accepted.
                let refs = value.changes.iter().map(|change| change.reference.clone());
                ProposalSummary {
                    stale: true,
                    stale_refs: refs.collect(),
                    ..value.summary()
                }
            },
            |value| value.summary(),
        )
    }

    pub fn review(&self, id: &str) -> Result<Proposal> {
        let held = self.proposals.get(id)?;
        let mut value = held.value.clone();
        if value.status != ProposalStatus::Pending {
            return Ok(value);
        }
        let live = self.live(&held.data.engine).ok_or_else(closed)?;
        let catalog = self.catalog();
        match self
            .workbook
            .preview_proposal(&held.data.engine, held.data.options)
        {
            Ok(preview) => value.changes = changes(&self.workbook, &catalog, preview)?,
            Err(EngineError::StaleProposal(_)) => {
                let changed = |edit: &ProposedEdit| self.workbook.proposal_edit_is_stale(edit);
                // With no cell changed, results moved, and the engine calls every edit stale.
                let moved = !live.edits.iter().any(changed);
                mark_stale(&mut value, &catalog, live, |edit| moved || changed(edit));
            }
            Err(error) => return Err(error.into()),
        }
        Ok(value)
    }

    fn live(&self, id: &str) -> Option<&EngineProposal> {
        self.workbook.proposals().iter().find(|p| p.id == id)
    }

    pub fn accept(&mut self, id: &str) -> Result<AcceptResult> {
        let value = self.review(id)?.fresh()?;
        let mut before = Held::new();
        for change in &value.changes {
            let (sheet, _) = self.catalog().resolve(&change.sheet)?;
            let at = (sheet, CellRef::parse_a1(&change.a1).map_err(Error::engine)?);
            before.push((at, held(&self.workbook, at)));
        }
        before.extend(formulas_of_tables(&self.workbook, &before));
        let outcome = |change: &CellChange| (change.input.clone(), change.value_after.clone());
        let book = &mut self.workbook;
        self.proposals.accept(value, outcome, |pending| {
            let result = book
                .accept_proposal(&pending.engine, false, pending.options)?
                .mutation;
            let written = before.iter().filter(|(at, was)| held(book, *at) != *was);
            let sheets: BTreeSet<_> = written
                .map(|((sheet, _), _)| sheet.0)
                .chain(result.changed.iter().map(|cell| cell.sheet.0))
                .collect();
            Ok(Receipt {
                applied: result.applied,
                version: book.version().to_string(),
                changed_sheets: sheets.len(),
                calculation: Calculation::of(&result),
            })
        })
    }

    pub fn reject(&mut self, id: &str) -> Result<RejectResult> {
        self.proposals
            .reject(id, |held| self.workbook.reject_proposal(&held.engine))
    }

    pub fn discard(&mut self, id: &str) -> Result<()> {
        self.proposals.discard(id, |held| {
            self.workbook.reject_proposal(&held.engine);
        })
    }

    pub fn export(&self, proposal: Option<&str>) -> Result<Vec<u8>> {
        let Some(id) = proposal else {
            return commented(&self.workbook, &self.notes);
        };
        self.review(id)?.fresh()?;
        let held = &self.proposals.get(id)?.data;
        let bytes = self.workbook.recovery_checkpoint(0, None)?;
        let (mut copy, ..) = Workbook::restore_recovery_checkpoint(&bytes)?;
        copy.accept_proposal(&held.engine, false, held.options)?;
        commented(&copy, &self.notes)
    }
}

#[cfg(test)]
mod tests {
    use betteroffice_xlsx::{Sheet, WorkbookModel};

    use super::*;

    thread_local! {
        pub static CALCULATED: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    #[test]
    fn listing_calculates_once_for_each_version() {
        let model = WorkbookModel {
            sheets: vec![Sheet::new("Data")],
            ..Default::default()
        };
        let mut book = crate::attach_xlsx(Workbook::from_model(model).unwrap());
        let edit = |book: &mut XlsxAgentWorkbook, input: &str| {
            let at = CellRef::new(0, 0);
            let sheet = SheetId(0);
            let options = Default::default();
            book.workbook_mut()
                .edit_cell(sheet, at, input, options)
                .unwrap();
        };
        edit(&mut book, "1");
        let request = ProposeCellsRequest {
            author: "Agent".into(),
            note: None,
            edits: vec![CellEdit {
                sheet: Some("sheet:0".into()),
                cell: "C1".into(),
                input: "=A1*2".into(),
            }],
        };
        book.propose_cells(request).unwrap();
        for (input, calculated) in [("3", 1), ("4", 2)] {
            edit(&mut book, input);
            for _ in 0..10 {
                assert!(book.list_proposals().unwrap()[0].stale);
            }
            assert_eq!(CALCULATED.get(), calculated);
        }
    }
}
