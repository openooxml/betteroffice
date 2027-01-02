//! Sheet-catalog targets, versioned cell reads and exact text search for edit batches.

use serde::{Deserialize, Deserializer, Serialize, Serializer};
use xlsx_model::workbook::ColumnDefaults;
use xlsx_model::{CellRange, CellRef, CellValue, MAX_COLS, MAX_ROWS, Sheet, SheetId};
use xlsx_ops::Op;
use xlsx_parse::{DefinedFunctionNames, FormulaNames, SourceSheetKind, display_formula};
use xlsx_render::display_text;

use super::batch::{
    DocumentVersion, EditFailure, EditFailureCode, EditOperation, EditRefusal,
    MAX_DIAGNOSTIC_CELLS, ReplaceLookIn, ReplaceWithin, failure, refusal, text_matches,
};
use super::reads::sheet_auto_filter;
use super::{Workbook, entered_text, freeze_pane_counts, shown_input};
use crate::{CellAddress, Error, Result, XlsxSheetKind, XlsxSheetVisibility};

/// Most cells one read may return.
pub(super) const MAX_READ_CELLS: u64 = 100_000;
/// Most UTF-8 bytes of cell text one read or search may return.
const MAX_OUTPUT_TEXT_BYTES: usize = 32 * 1024 * 1024;
const DEFAULT_FIND_LIMIT: u32 = 100;
const MAX_FIND_LIMIT: u32 = 10_000;

/// A zero-based cell coordinate.
#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(deny_unknown_fields)]
pub struct CellPosition {
    pub row: u32,
    pub col: u32,
}

/// An inclusive rectangle of explicit cells on the target's sheet: an A1 cell or `A1:B2` range
/// (optionally with `$`), or zero-based corners.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum RangeAddress {
    A1 {
        a1: String,
    },
    RowCol {
        start: CellPosition,
        end: CellPosition,
    },
}

/// A range on the sheet the current catalog names `sheet_id`. Standalone ids are positional
/// (`sheet:{index}`), so each is valid only for the version it was read at; collaborative ids
/// are the replica's sheet keys. Neither survives save/reopen as an identity.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RangeTarget {
    pub sheet_id: String,
    pub range: RangeAddress,
}

/// One cell in canonical form.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellTarget {
    pub sheet_id: String,
    pub row: u32,
    pub col: u32,
    pub a1: String,
}

#[derive(Clone, Debug, Default, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadRequest {
    /// Empty reads only the sheet catalog.
    #[serde(default)]
    pub ranges: Vec<RangeTarget>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub include: Vec<String>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetEntry {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_footer: Option<Option<xlsx_parse::SheetHeaderFooter>>,
    #[serde(
        default,
        serialize_with = "FrozenPanes::serialize_counts",
        deserialize_with = "FrozenPanes::deserialize_counts"
    )]
    pub frozen: (u32, u32),
    pub auto_filter: Option<String>,
    pub visibility: XlsxSheetVisibility,
    /// The source part's sheet type; `worksheet` for sheets without a source.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kind: Option<XlsxSheetKind>,
    pub sheet_id: String,
    pub name: String,
    /// False for non-worksheets, which batches refuse to write, and protected worksheets, which
    /// take content only in unlocked cells and formats only when they allow formatting cells.
    pub editable: bool,
}

#[derive(Deserialize, Serialize)]
struct FrozenPanes {
    rows: u32,
    columns: u32,
}

impl FrozenPanes {
    fn serialize_counts<S: Serializer>(
        &(rows, columns): &(u32, u32),
        serializer: S,
    ) -> std::result::Result<S::Ok, S::Error> {
        Self { rows, columns }.serialize(serializer)
    }

    fn deserialize_counts<'de, D: Deserializer<'de>>(
        deserializer: D,
    ) -> std::result::Result<(u32, u32), D::Error> {
        let Self { rows, columns } = Self::deserialize(deserializer)?;
        Ok((rows, columns))
    }
}

/// One cell: its tagged value (a formula's current result), its formula source without the
/// leading `=`, and the text the engine formats it as.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellRead {
    pub a1: String,
    pub value: CellValue,
    pub formula: Option<String>,
    pub display_text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub input: Option<String>,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RangeRead {
    pub target: RangeTarget,
    /// Row-major.
    pub cells: Vec<Vec<CellRead>>,
}

/// Cells the last calculation settled by cycle, left at an evaluation limit,
/// or could not compute.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadCalculation {
    pub cycle_cells: Vec<CellTarget>,
    pub limited_cells: Vec<CellTarget>,
    /// Formula cells the engine could not compute: they keep Excel's saved
    /// value, or stay blank when the file saved none, unless only an engine
    /// gap was involved, which shows its error.
    #[serde(default)]
    pub unevaluated_cells: Vec<UnevaluatedTarget>,
    /// Whether a list stopped at 10,000 cells.
    pub truncated: bool,
}

/// A formula cell the engine could not compute.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct UnevaluatedTarget {
    #[serde(flatten)]
    pub cell: CellTarget,
    /// The uncomputable and unknown functions involved, sorted; empty when
    /// only gaps of the engine were.
    pub functions: Vec<String>,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellsRead {
    pub version: DocumentVersion,
    pub sheets: Vec<SheetEntry>,
    pub ranges: Vec<RangeRead>,
    pub calculation: ReadCalculation,
}

pub type ReadOutcome = std::result::Result<CellsRead, EditRefusal>;

/// A literal search over cell text, optionally case-sensitive, scoped and formula-aware.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct FindRequest {
    pub text: String,
    /// Defaults to every sheet.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sheet_ids: Option<Vec<String>>,
    /// Restricts the search to one rectangle. Takes precedence over `sheet_ids`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub range: Option<RangeTarget>,
    /// Omit or pass `values` to search the formatted text of every stored cell; `formulas`
    /// searches the entered text the formula bar shows, `=` and formula source included.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub look_in: Option<ReplaceLookIn>,
    /// Match only cells whose whole searched text equals `text`.
    #[serde(default)]
    pub entire_cell: bool,
    /// Match letter case exactly.
    #[serde(default)]
    pub match_case: bool,
    /// Defaults to 100; at most 10,000.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub limit: Option<u32>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FindMatch {
    pub cell: CellTarget,
    /// The cell's whole formatted text.
    pub text: String,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextFound {
    pub version: DocumentVersion,
    /// One per cell, in sheet then row-major order.
    pub matches: Vec<FindMatch>,
    /// Whether more cells matched than `limit`.
    pub truncated: bool,
}

pub type FindOutcome = std::result::Result<TextFound, EditRefusal>;

/// Refusal of a `protectedSheets` value other than `refuse` or `allow`.
pub(super) const PROTECTED_SHEETS_VALUES: &str = "protectedSheets must be refuse or allow";
/// Refusal of `protectedSheets: allow` on a workbook that is not standalone.
pub(super) const PROTECTED_SHEETS_STANDALONE: &str =
    "protectedSheets allow requires a standalone agent workbook";

/// Whether a direct write may change locked cells, formats and objects of protected sheets,
/// as edit batches' `protectedSheets` opt-in does. The protection itself is kept either way.
#[derive(Clone, Copy, Debug, Default, Eq, Hash, PartialEq)]
pub enum ProtectedSheets {
    /// Refuse writes protection forbids, as Excel does.
    #[default]
    Refuse,
    /// Write through protection; refused on a collaborative workbook.
    Allow,
}

impl ProtectedSheets {
    /// Reads `refuse` or `allow`; any other value is an invalid request.
    pub fn parse(value: &str) -> Result<Self> {
        match value {
            "refuse" => Ok(Self::Refuse),
            "allow" => Ok(Self::Allow),
            _ => Err(Error::InvalidRequest(PROTECTED_SHEETS_VALUES.to_owned())),
        }
    }
}

/// How a source sheet limits batch writes.
enum SheetLock {
    NotWorksheet,
    Protected { format_cells: bool },
}

/// A target resolved against the current catalog.
#[derive(Clone, Copy, Debug)]
pub(super) struct Resolved {
    pub(super) sheet: SheetId,
    pub(super) range: CellRange,
}

impl Resolved {
    pub(super) fn cells(self) -> u64 {
        u64::from(self.range.end.row - self.range.start.row + 1)
            * u64::from(self.range.end.col - self.range.start.col + 1)
    }

    pub(super) fn rows(self) -> usize {
        (self.range.end.row - self.range.start.row + 1) as usize
    }

    pub(super) fn cols(self) -> usize {
        (self.range.end.col - self.range.start.col + 1) as usize
    }

    pub(super) fn target(self, keys: &[String]) -> RangeTarget {
        RangeTarget {
            sheet_id: keys[self.sheet.0 as usize].clone(),
            range: RangeAddress::A1 {
                a1: self.range.to_a1(),
            },
        }
    }

    /// Row-major cells of the range.
    pub(super) fn iter(self) -> impl Iterator<Item = CellRef> {
        let range = self.range;
        (range.start.row..=range.end.row).flat_map(move |row| {
            (range.start.col..=range.end.col).map(move |col| CellRef::new(row, col))
        })
    }
}

pub(super) fn cell_target(keys: &[String], sheet: SheetId, cell: CellRef) -> CellTarget {
    CellTarget {
        sheet_id: keys[sheet.0 as usize].clone(),
        row: cell.row,
        col: cell.col,
        a1: CellRef::new(cell.row, cell.col).to_a1(),
    }
}

/// At most [`MAX_DIAGNOSTIC_CELLS`] targets, and whether `cells` held more.
fn capped_cell_targets(keys: &[String], cells: &[CellAddress]) -> (Vec<CellTarget>, bool) {
    let targets = cells
        .iter()
        .filter(|address| (address.sheet.0 as usize) < keys.len())
        .take(MAX_DIAGNOSTIC_CELLS)
        .map(|address| cell_target(keys, address.sheet, address.cell))
        .collect();
    (targets, cells.len() > MAX_DIAGNOSTIC_CELLS)
}

pub(super) fn parse_cell(text: &str) -> Option<CellRef> {
    CellRef::parse_a1(&text.to_ascii_uppercase())
        .ok()
        .map(|cell| CellRef::new(cell.row, cell.col))
}

pub(crate) fn parse_range(address: &RangeAddress) -> std::result::Result<CellRange, String> {
    let (start, end) = match address {
        RangeAddress::A1 { a1 } => {
            let (start, end) = a1.split_once(':').unwrap_or((a1, a1));
            match (parse_cell(start), parse_cell(end)) {
                (Some(start), Some(end)) => (start, end),
                _ => {
                    return Err(format!(
                        "{a1:?} is not a cell or rectangular range; sheet-qualified, union, \
                         whole-row, whole-column and named references are not accepted"
                    ));
                }
            }
        }
        RangeAddress::RowCol { start, end } => {
            for position in [start, end] {
                if position.row >= MAX_ROWS || position.col >= MAX_COLS {
                    return Err(format!(
                        "row {} column {} is outside the sheet",
                        position.row, position.col
                    ));
                }
            }
            (
                CellRef::new(start.row, start.col),
                CellRef::new(end.row, end.col),
            )
        }
    };
    if start.row > end.row || start.col > end.col {
        return Err("a range must run from its top-left to its bottom-right corner".to_owned());
    }
    Ok(CellRange { start, end })
}

fn sheet_header_footer(
    origin: Option<usize>,
    facts: Option<&xlsx_parse::PackageFactsView<'_>>,
    created: bool,
) -> Option<Option<xlsx_parse::SheetHeaderFooter>> {
    if created {
        return Some(None);
    }
    let (origin, facts) = origin.zip(facts)?;
    match facts.source_sheet_header_footer(origin) {
        None => None,
        Some(None) => Some(None),
        Some(Some(bytes)) => Some(xlsx_parse::parse_header_footer(bytes)),
    }
}

/// What one search looks for and how many matches it may return.
#[derive(Clone, Copy)]
struct FindOptions<'a> {
    request: &'a FindRequest,
    limit: u32,
}

fn sheet_kind(
    origin: Option<usize>,
    facts: Option<&xlsx_parse::PackageFactsView<'_>>,
) -> XlsxSheetKind {
    match origin
        .zip(facts)
        .and_then(|(origin, facts)| facts.source_sheet_kind(origin))
    {
        None | Some(SourceSheetKind::Worksheet) => XlsxSheetKind::Worksheet,
        Some(SourceSheetKind::Chartsheet) => XlsxSheetKind::Chartsheet,
        Some(SourceSheetKind::Dialogsheet) => XlsxSheetKind::Dialogsheet,
        Some(SourceSheetKind::Macrosheet) => XlsxSheetKind::Macrosheet,
        Some(SourceSheetKind::Other) => XlsxSheetKind::Other,
    }
}

impl Workbook {
    /// Sheet ids in sheet order: the collaborative sheet keys, or `sheet:{index}` standalone.
    pub(super) fn sheet_keys(&self) -> Vec<String> {
        match &self.mode {
            super::WorkbookMode::Collaborative { structure } => structure.sheet_keys.clone(),
            super::WorkbookMode::Standalone => (0..self.model.sheets.len())
                .map(|index| format!("sheet:{index}"))
                .collect(),
        }
    }

    pub(super) fn resolve_target(
        &self,
        keys: &[String],
        target: &RangeTarget,
    ) -> std::result::Result<Resolved, EditFailure> {
        let sheet = self.resolve_target_sheet(keys, target)?;
        let range = parse_range(&target.range).map_err(|message| {
            failure(EditFailureCode::InvalidStep, message, Some(target.clone()))
        })?;
        Ok(Resolved { sheet, range })
    }

    pub(super) fn resolve_target_sheet(
        &self,
        keys: &[String],
        target: &RangeTarget,
    ) -> std::result::Result<SheetId, EditFailure> {
        let refused = |code, message: String| failure(code, message, Some(target.clone()));
        let Some(index) = keys.iter().position(|key| *key == target.sheet_id) else {
            return Err(refused(
                EditFailureCode::MissingTarget,
                format!("no sheet has the id {:?}", target.sheet_id),
            ));
        };
        if index >= self.model.sheets.len() {
            return Err(refused(
                EditFailureCode::MissingTarget,
                format!("no sheet has the id {:?}", target.sheet_id),
            ));
        }
        Ok(SheetId(index as u32))
    }

    fn sheet_lock(&self, sheet: SheetId) -> Option<SheetLock> {
        let origin = self
            .preserved
            .origins
            .get(sheet.0 as usize)
            .copied()
            .flatten()?;
        let package = self.source_package.as_ref()?.facts();
        if !package.source_sheet_is_worksheet(origin) {
            return Some(SheetLock::NotWorksheet);
        }
        package
            .source_sheet_is_protected(origin)
            .then(|| SheetLock::Protected {
                format_cells: package.source_sheet_allows_format_cells(origin),
            })
    }

    /// Why batches refuse some or all writes to `sheet`, if they do.
    pub(super) fn sheet_write_refusal(&self, sheet: SheetId) -> Option<(EditFailureCode, String)> {
        let lock = self.sheet_lock(sheet)?;
        let name = self
            .model
            .sheet(sheet)
            .map_or("", |sheet| sheet.name.as_str());
        Some(match lock {
            SheetLock::NotWorksheet => (
                EditFailureCode::Unsupported,
                format!("sheet {name:?} is not a worksheet"),
            ),
            SheetLock::Protected { .. } => (
                EditFailureCode::LockedTarget,
                format!("sheet {name:?} is protected"),
            ),
        })
    }

    pub(super) fn is_worksheet(&self, sheet: SheetId) -> bool {
        !matches!(self.sheet_lock(sheet), Some(SheetLock::NotWorksheet))
    }

    /// Whether a search over every sheet covers `sheet`: a worksheet that is not hidden.
    pub(super) fn searched_by_default(&self, index: usize) -> bool {
        self.is_worksheet(SheetId(index as u32)) && self.sheet_is_visible(index)
    }

    pub(super) fn sheet_is_visible(&self, index: usize) -> bool {
        let facts = self.source_package.as_ref().map(|slot| slot.facts());
        !matches!(
            crate::structured::sheet_visibility(
                self.preserved.origins.get(index).copied().flatten(),
                facts
                    .as_ref()
                    .map(|facts| move |origin| facts.source_sheet_visibility(origin)),
                self.preserved.created.get(index).copied().unwrap_or(false),
            ),
            XlsxSheetVisibility::Hidden | XlsxSheetVisibility::VeryHidden
        )
    }

    pub(super) fn visible_sheet_neighbor(&self, index: usize) -> Option<usize> {
        self.visible_sheet_candidates(index).next()
    }

    pub(super) fn visible_sheet_candidates(
        &self,
        index: usize,
    ) -> impl Iterator<Item = usize> + '_ {
        (index + 1..self.model.sheets.len())
            .chain((0..index).rev())
            .filter(|&neighbor| self.sheet_is_visible(neighbor))
    }

    /// `at` when a protected sheet's cell style leaves it locked. `None` on an unprotected
    /// sheet or an unlocked cell.
    pub(super) fn content_locked_cell(&self, sheet: SheetId, at: CellRef) -> Option<CellRef> {
        match self.sheet_lock(sheet) {
            Some(SheetLock::Protected { .. }) => {}
            _ => return None,
        }
        let sheet_ref = self.model.sheet(sheet)?;
        let mut defaults = ColumnDefaults::new(sheet_ref);
        self.model
            .styles
            .xf(defaults.effective_style(at).unwrap_or(0))
            .and_then(|xf| xf.protection)
            .is_none_or(|protection| protection.locked)
            .then_some(at)
    }

    /// Why batches refuse `operation` on `target`, if they do: a protected sheet takes content
    /// only in unlocked cells and formats only when it allows formatting cells.
    pub(super) fn step_write_refusal(
        &self,
        operation: &EditOperation,
        target: Resolved,
        allow_protected: bool,
        fill_source: Option<CellRange>,
    ) -> Option<(EditFailureCode, String)> {
        let workbook_wide = matches!(
            operation,
            EditOperation::ReplaceText { within, .. } if *within == ReplaceWithin::Workbook
        );
        let format_cells = match self.sheet_lock(target.sheet)? {
            SheetLock::NotWorksheet if workbook_wide => return None,
            SheetLock::NotWorksheet => return self.sheet_write_refusal(target.sheet),
            // A replace checks the cells it rewrites.
            _ if matches!(operation, EditOperation::ReplaceText { .. }) => return None,
            SheetLock::Protected { .. } if allow_protected => return None,
            SheetLock::Protected { format_cells } => format_cells,
        };
        match operation {
            EditOperation::ReplaceText { .. } => None,
            EditOperation::FillRange { .. } => self
                .locked_cell(
                    target.sheet,
                    target
                        .iter()
                        .filter(|at| fill_source.is_none_or(|source| !source.contains(*at))),
                )
                .map(|message| (EditFailureCode::LockedTarget, message)),
            EditOperation::SetCellInputs { .. }
            | EditOperation::CopyRange { .. }
            | EditOperation::SetCopiedCellInputs { .. }
            | EditOperation::SetCellValues { .. }
            | EditOperation::SetFormulas { .. }
            | EditOperation::SetCopiedFormulas { .. } => self
                .locked_cell(target.sheet, target.iter())
                .map(|message| (EditFailureCode::LockedTarget, message)),
            EditOperation::SetNumberFormat { .. }
            | EditOperation::PatchStyle { .. }
            | EditOperation::ApplyFormat { .. } => {
                if format_cells {
                    None
                } else {
                    self.sheet_write_refusal(target.sheet)
                }
            }
            EditOperation::SetColumnWidth { .. } | EditOperation::SetColumnsHidden { .. } => {
                self.layout_protection_refusal(target.sheet, "formatColumns")
            }
            EditOperation::SetRowHeight { .. } | EditOperation::SetRowsHidden { .. } => {
                self.layout_protection_refusal(target.sheet, "formatRows")
            }
            EditOperation::MergeCells { .. }
            | EditOperation::UnmergeCells { .. }
            | EditOperation::AddTable { .. } => self.sheet_write_refusal(target.sheet),
            EditOperation::SetAutoFilter { .. } => {
                self.layout_protection_refusal(target.sheet, "autoFilter")
            }
            EditOperation::SetFreezePanes { .. }
            | EditOperation::SetDefinedName { .. }
            | EditOperation::DeleteDefinedName { .. } => None,
            EditOperation::AddConditionalFormat { .. }
            | EditOperation::RemoveConditionalFormat { .. }
            | EditOperation::AddDataValidation { .. }
            | EditOperation::RemoveDataValidation { .. } => self.sheet_write_refusal(target.sheet),
            _ => unreachable!("structure steps use their own planner"),
        }
    }

    fn layout_protection_refusal(
        &self,
        sheet: SheetId,
        action: &str,
    ) -> Option<(EditFailureCode, String)> {
        let origin = self
            .preserved
            .origins
            .get(sheet.0 as usize)
            .copied()
            .flatten()?;
        let slot = self.source_package.as_ref()?;
        if slot
            .materialize()
            .is_ok_and(|package| package.source_sheet_protection_allows(origin, action))
        {
            return None;
        }
        self.sheet_write_refusal(sheet)
    }

    /// The first of `cells` that is locked on `sheet`, named as a refusal.
    fn locked_cell(
        &self,
        sheet: SheetId,
        cells: impl IntoIterator<Item = CellRef>,
    ) -> Option<String> {
        let sheet = self.model.sheet(sheet)?;
        let mut defaults = ColumnDefaults::new(sheet);
        let locked = cells.into_iter().find(|&at| {
            self.model
                .styles
                .xf(defaults.effective_style(at).unwrap_or(0))
                .and_then(|xf| xf.protection)
                .is_none_or(|protection| protection.locked)
        })?;
        Some(format!(
            "{} is locked on protected sheet {:?}",
            locked.to_a1(),
            sheet.name
        ))
    }

    /// Refuses `protectedSheets: allow` on a collaborative workbook, as edit batches do.
    pub(super) fn admit_protected_sheets(&self, protection: ProtectedSheets) -> Result<()> {
        if protection == ProtectedSheets::Allow && self.is_collaborative() {
            return Err(Error::InvalidRequest(
                PROTECTED_SHEETS_STANDALONE.to_owned(),
            ));
        }
        Ok(())
    }

    /// Refuses user input into `cells` of `sheet` when one of them is locked on a protected
    /// sheet, the check edit batches make without the protected-sheet opt-in.
    pub(super) fn ensure_cells_writable(
        &self,
        sheet: SheetId,
        cells: impl IntoIterator<Item = CellRef>,
        protection: ProtectedSheets,
    ) -> Result<()> {
        self.admit_protected_sheets(protection)?;
        if protection == ProtectedSheets::Refuse
            && matches!(self.sheet_lock(sheet), Some(SheetLock::Protected { .. }))
            && let Some(message) = self.locked_cell(sheet, cells)
        {
            return Err(Error::LockedTarget(message));
        }
        Ok(())
    }

    /// Refuses formatting cells of a protected sheet that does not allow it.
    pub(super) fn ensure_cells_formattable(
        &self,
        sheet: SheetId,
        protection: ProtectedSheets,
    ) -> Result<()> {
        self.admit_protected_sheets(protection)?;
        match self.sheet_lock(sheet) {
            Some(SheetLock::Protected {
                format_cells: false,
            }) if protection == ProtectedSheets::Refuse => Err(self.protected_sheet(sheet)),
            _ => Ok(()),
        }
    }

    /// Refuses moving objects on a protected sheet.
    pub(super) fn ensure_objects_movable(
        &self,
        sheet: SheetId,
        protection: ProtectedSheets,
    ) -> Result<()> {
        self.admit_protected_sheets(protection)?;
        match self.sheet_lock(sheet) {
            Some(SheetLock::Protected { .. }) if protection == ProtectedSheets::Refuse => {
                Err(self.protected_sheet(sheet))
            }
            _ => Ok(()),
        }
    }

    /// Refuses inserting or deleting rows or columns of a protected sheet whose protection does
    /// not allow it, and adding, removing, moving or renaming sheets of a workbook whose structure
    /// is protected, as Excel does. `staged` and `origins` are the workbook as the ops before this
    /// one in the batch leave it.
    pub(super) fn ensure_structure_allowed(
        &self,
        staged: &xlsx_model::Workbook,
        origins: &[Option<usize>],
        op: &Op,
    ) -> Result<()> {
        let (sheet, allowed_by, action) = match *op {
            Op::AddPicture { sheet, .. }
            | Op::SetPictureAnchor { sheet, .. }
            | Op::RemovePicture { sheet, .. } => {
                if let Some(Some(origin)) = origins.get(sheet.0 as usize)
                    && self
                        .source_package
                        .as_ref()
                        .is_some_and(|slot| slot.facts().source_sheet_is_protected(*origin))
                {
                    let name = staged.sheet(sheet).map_or("", |sheet| sheet.name.as_str());
                    return Err(Error::LockedTarget(format!("sheet {name:?} is protected")));
                }
                return Ok(());
            }
            Op::InsertRows { sheet, .. } => (sheet, "insertRows", "inserting rows"),
            Op::DeleteRows { sheet, .. } => (sheet, "deleteRows", "deleting rows"),
            Op::InsertCols { sheet, .. } => (sheet, "insertColumns", "inserting columns"),
            Op::DeleteCols { sheet, .. } => (sheet, "deleteColumns", "deleting columns"),
            Op::AddTable { sheet, .. } => (sheet, "", "adding tables"),
            Op::AddSheet { .. } => return self.ensure_sheets_editable("adding sheets"),
            Op::RemoveSheet { .. } => return self.ensure_sheets_editable("deleting sheets"),
            Op::MoveSheet { from, to } if from != to => {
                return self.ensure_sheets_editable("moving sheets");
            }
            Op::RenameSheet { sheet, ref name }
                if staged.sheet(sheet).is_none_or(|sheet| sheet.name != *name) =>
            {
                return self.ensure_sheets_editable("renaming sheets");
            }
            _ => return Ok(()),
        };
        let (Some(origin), Some(slot)) = (
            origins.get(sheet.0 as usize).copied().flatten(),
            self.source_package.as_ref(),
        ) else {
            return Ok(());
        };
        if !slot.facts().source_sheet_is_protected(origin)
            || slot
                .materialize()?
                .source_sheet_protection_allows(origin, allowed_by)
        {
            return Ok(());
        }
        let name = staged.sheet(sheet).map_or("", |sheet| sheet.name.as_str());
        Err(Error::LockedTarget(format!(
            "sheet {name:?} is protected against {action}"
        )))
    }

    fn ensure_sheets_editable(&self, action: &str) -> Result<()> {
        let Some(slot) = &self.source_package else {
            return Ok(());
        };
        if slot.structure_is_locked()? {
            return Err(Error::LockedTarget(format!(
                "the workbook's structure is protected against {action}"
            )));
        }
        Ok(())
    }

    fn protected_sheet(&self, sheet: SheetId) -> Error {
        let name = self
            .model
            .sheet(sheet)
            .map_or("", |sheet| sheet.name.as_str());
        Error::LockedTarget(format!("sheet {name:?} is protected"))
    }

    /// Reads cells with the version they were read at. `Err` is an internal failure.
    pub fn read_cells(&self, request: &ReadRequest) -> Result<ReadOutcome> {
        let version = self.version();
        if request.include.iter().any(|field| field != "input") {
            return Ok(Err(refusal(
                version,
                failure(
                    EditFailureCode::InvalidStep,
                    "include accepts only `input`".to_owned(),
                    None,
                ),
            )));
        }
        let include_input = !request.include.is_empty();
        let keys = self.sheet_keys();
        let mut resolved = Vec::with_capacity(request.ranges.len());
        let mut cells = 0_u64;
        for target in &request.ranges {
            let range = match self.resolve_target(&keys, target) {
                Ok(range) => range,
                Err(failure) => return Ok(Err(refusal(version, failure))),
            };
            cells += range.cells();
            if cells > MAX_READ_CELLS {
                return Ok(Err(refusal(
                    version,
                    failure(
                        EditFailureCode::LimitExceeded,
                        format!("a read returns at most {MAX_READ_CELLS} cells"),
                        Some(target.clone()),
                    ),
                )));
            }
            resolved.push(range);
        }
        let mut text_bytes = 0_usize;
        let mut ranges = Vec::with_capacity(resolved.len());
        let defined = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        for range in resolved {
            let id = range.sheet;
            let sheet = &self.model.sheets[id.0 as usize];
            let names = defined.visible_from(Some(id));
            let mut rows = Vec::with_capacity(range.rows());
            for row in range.range.start.row..=range.range.end.row {
                let mut read_row = Vec::with_capacity(range.cols());
                for col in range.range.start.col..=range.range.end.col {
                    let at = CellRef::new(row, col);
                    let input = include_input.then(|| shown_input(&self.model, id, at, names).0);
                    let read = self.read_cell(sheet, at, names, input);
                    text_bytes += read.display_text.len()
                        + read.input.as_ref().map_or(0, String::len)
                        + read.formula.as_ref().map_or(0, String::len)
                        + match &read.value {
                            CellValue::Text { value } => value.len(),
                            _ => 0,
                        };
                    if text_bytes > MAX_OUTPUT_TEXT_BYTES {
                        return Ok(Err(refusal(
                            version,
                            failure(
                                EditFailureCode::LimitExceeded,
                                format!(
                                    "a read returns at most {MAX_OUTPUT_TEXT_BYTES} bytes of text"
                                ),
                                None,
                            ),
                        )));
                    }
                    read_row.push(read);
                }
                rows.push(read_row);
            }
            ranges.push(RangeRead {
                target: range.target(&keys),
                cells: rows,
            });
        }
        let facts = self.source_package.as_ref().map(|slot| slot.facts());
        let sheets = self
            .model
            .sheets
            .iter()
            .enumerate()
            .map(|(index, sheet)| SheetEntry {
                header_footer: sheet_header_footer(
                    self.preserved.origins.get(index).copied().flatten(),
                    facts.as_ref(),
                    self.preserved.created.get(index).copied().unwrap_or(false),
                ),
                frozen: freeze_pane_counts(sheet.freeze_pane),
                auto_filter: sheet_auto_filter(sheet),
                sheet_id: keys[index].clone(),
                name: sheet.name.clone(),
                visibility: crate::structured::sheet_visibility(
                    self.preserved.origins.get(index).copied().flatten(),
                    facts
                        .as_ref()
                        .map(|facts| move |origin| facts.source_sheet_visibility(origin)),
                    self.preserved.created.get(index).copied().unwrap_or(false),
                ),
                kind: Some(sheet_kind(
                    self.preserved.origins.get(index).copied().flatten(),
                    facts.as_ref(),
                )),
                editable: self.sheet_write_refusal(SheetId(index as u32)).is_none(),
            })
            .collect();
        let (cycle_cells, cycles_cut) =
            capped_cell_targets(&keys, &self.last_calculation.cycle_cells);
        let (limited_cells, limited_cut) =
            capped_cell_targets(&keys, &self.last_calculation.limited_cells);
        let unevaluated = &self.last_calculation.unevaluated_cells;
        let unevaluated_cells = unevaluated
            .iter()
            .filter(|cell| (cell.address.sheet.0 as usize) < keys.len())
            .take(MAX_DIAGNOSTIC_CELLS)
            .map(|cell| UnevaluatedTarget {
                cell: cell_target(&keys, cell.address.sheet, cell.address.cell),
                functions: cell.functions.clone(),
            })
            .collect();
        let calculation = ReadCalculation {
            cycle_cells,
            limited_cells,
            unevaluated_cells,
            truncated: cycles_cut || limited_cut || unevaluated.len() > MAX_DIAGNOSTIC_CELLS,
        };
        Ok(Ok(CellsRead {
            version,
            sheets,
            ranges,
            calculation,
        }))
    }

    fn read_cell(
        &self,
        sheet: &Sheet,
        at: CellRef,
        names: FormulaNames<'_>,
        input: Option<String>,
    ) -> CellRead {
        match sheet.cell(at) {
            Some(cell) => CellRead {
                a1: at.to_a1(),
                value: cell.value.clone(),
                formula: cell
                    .formula
                    .as_deref()
                    .map(|formula| display_formula(formula, names).into_owned()),
                display_text: display_text(&self.model.styles, self.model.date_system, cell),
                input,
            },
            None => CellRead {
                a1: at.to_a1(),
                value: CellValue::Empty,
                formula: None,
                display_text: String::new(),
                input,
            },
        }
    }

    /// Finds cells whose formatted text contains `request.text`, ignoring case unless
    /// `match_case`, with the version they were read at. `Err` is an internal failure.
    pub fn find_text(&self, request: &FindRequest) -> Result<FindOutcome> {
        let version = self.version();
        let refused =
            |code, message: String| Ok(Err(refusal(version.clone(), failure(code, message, None))));
        if request.text.is_empty() {
            return refused(
                EditFailureCode::InvalidStep,
                "search text is empty".to_owned(),
            );
        }
        let limit = request.limit.unwrap_or(DEFAULT_FIND_LIMIT);
        if limit == 0 {
            return refused(
                EditFailureCode::InvalidStep,
                "limit must be positive".to_owned(),
            );
        }
        if limit > MAX_FIND_LIMIT {
            return refused(
                EditFailureCode::LimitExceeded,
                format!("a search returns at most {MAX_FIND_LIMIT} matches"),
            );
        }
        let keys = self.sheet_keys();
        let scopes: Vec<(SheetId, Option<CellRange>)> = if let Some(target) = &request.range {
            let resolved = match self.resolve_target(&keys, target) {
                Ok(resolved) => resolved,
                Err(failure) => return Ok(Err(refusal(version, failure))),
            };
            vec![(resolved.sheet, Some(resolved.range))]
        } else {
            let sheets = match &request.sheet_ids {
                None => (0..self.model.sheets.len())
                    .filter(|&index| self.searched_by_default(index))
                    .collect::<Vec<_>>(),
                Some(ids) => {
                    let mut sheets = Vec::with_capacity(ids.len());
                    for id in ids {
                        match keys.iter().position(|key| key == id) {
                            Some(index) if index < self.model.sheets.len() => sheets.push(index),
                            _ => {
                                return refused(
                                    EditFailureCode::MissingTarget,
                                    format!("no sheet has the id {id:?}"),
                                );
                            }
                        }
                    }
                    sheets.sort_unstable();
                    sheets.dedup();
                    sheets
                }
            };
            sheets
                .into_iter()
                .map(|index| (SheetId(index as u32), None))
                .collect()
        };
        let options = FindOptions { request, limit };
        let mut matches = Vec::new();
        let mut text_bytes = 0_usize;
        for (sheet, range) in scopes {
            let cells = &self.model.sheets[sheet.0 as usize];
            let truncated = match range {
                Some(range) => self.find_in_cells(
                    &keys,
                    sheet,
                    cells.cells_in_range(range),
                    &options,
                    &mut matches,
                    &mut text_bytes,
                ),
                None => self.find_in_cells(
                    &keys,
                    sheet,
                    cells.iter_cells(),
                    &options,
                    &mut matches,
                    &mut text_bytes,
                ),
            };
            match truncated {
                Ok(true) => {
                    return Ok(Ok(TextFound {
                        version,
                        matches,
                        truncated: true,
                    }));
                }
                Ok(false) => {}
                Err((code, message)) => return refused(code, message),
            }
        }
        Ok(Ok(TextFound {
            version,
            matches,
            truncated: false,
        }))
    }

    /// Appends matches from one sheet in iteration order; `true` when `limit` stopped the scan.
    fn find_in_cells<'a>(
        &self,
        keys: &[String],
        sheet: SheetId,
        cells: impl Iterator<Item = (CellRef, &'a xlsx_model::Cell)>,
        options: &FindOptions<'_>,
        matches: &mut Vec<FindMatch>,
        text_bytes: &mut usize,
    ) -> std::result::Result<bool, (EditFailureCode, String)> {
        let FindOptions { request, limit } = *options;
        let defined = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        let names = defined.visible_from(Some(sheet));
        for (at, cell) in cells {
            let display = display_text(&self.model.styles, self.model.date_system, cell);
            let entered;
            let searched = match request.look_in {
                None | Some(ReplaceLookIn::Values) => display.as_str(),
                Some(ReplaceLookIn::Formulas) => {
                    entered = entered_text(&self.model, sheet, at, cell, names).1;
                    entered.as_str()
                }
            };
            if !text_matches(
                searched,
                &request.text,
                request.entire_cell,
                request.match_case,
            ) {
                continue;
            }
            if matches.len() == limit as usize {
                return Ok(true);
            }
            *text_bytes += display.len();
            if *text_bytes > MAX_OUTPUT_TEXT_BYTES {
                return Err((
                    EditFailureCode::LimitExceeded,
                    format!("a search returns at most {MAX_OUTPUT_TEXT_BYTES} bytes of text"),
                ));
            }
            matches.push(FindMatch {
                cell: cell_target(keys, sheet, at),
                text: display,
            });
        }
        Ok(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::format_facets_tests::package;
    use crate::{CalculationOptions, FreezePane, WorkbookModel};
    use serde_json::{Value, json};

    #[test]
    fn read_cells_includes_editable_input_only_on_request() {
        let source = package(
            r#"<xf/><xf numFmtId="9"/><xf><alignment horizontal="center"/></xf>"#,
            r#"<c r="A1"><f>1+2</f><v>3</v></c>
               <c r="B1"><f t="array" ref="B1:C1">SEQUENCE(1,2)</f><v>1</v></c>
               <c r="C1"><v>2</v></c>
               <c r="D1" s="1"><v>0.25</v></c>
               <c r="E1" t="inlineStr"><is><t>001</t></is></c>
               <c r="F1" s="2" t="inlineStr"><is><t>styled</t></is></c>
               <c r="G1" s="2"/>"#,
            false,
        );
        let workbook = Workbook::open(&source).unwrap();
        let mut request = json!({
            "ranges": [{"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:H1"}}]
        });
        let read = |request: &Value| workbook.read_cells_json(&request.to_string()).unwrap();
        let omitted = read(&request);
        request["include"] = json!([]);
        assert_eq!(read(&request), omitted);
        let plain: Value = serde_json::from_str(&omitted).unwrap();
        request["include"] = json!(["input"]);
        let mut included: Value = serde_json::from_str(&read(&request)).unwrap();
        let row = &mut included["ranges"][0]["cells"][0];
        assert_eq!(row[3]["displayText"], "25%");
        let expected = [
            "=1+2",
            "=SEQUENCE(1,2)",
            "2",
            "0.25",
            "'001",
            "styled",
            "",
            "",
        ];
        for (col, input) in expected.into_iter().enumerate() {
            let at = CellRef::new(0, col as u32);
            assert_eq!(workbook.cell(SheetId(0), at).unwrap().input, input);
            let actual = row[col].as_object_mut().unwrap().remove("input");
            assert_eq!(actual, Some(json!(input)));
        }
        assert_eq!(included, plain);
    }

    #[test]
    fn read_cells_refuses_unknown_includes() {
        let source = package(r#"<xf/><xf numFmtId="2"/>"#, "", false);
        let workbook = Workbook::open(&source).unwrap();
        let wire = workbook
            .read_cells_json(r#"{"ranges":[],"include":["input","unknown"]}"#)
            .unwrap();
        let read: Value = serde_json::from_str(&wire).unwrap();
        assert_eq!(read["ok"], false);
        assert_eq!(read["failure"]["code"], "invalid-step");
    }

    #[test]
    fn read_cells_counts_input_bytes_toward_the_text_limit() {
        let text = "é".repeat(8192);
        let cells = format!(r#"<c r="A1" t="inlineStr"><is><t>{text}</t></is></c>"#);
        let source = package(r#"<xf/><xf numFmtId="2"/>"#, &cells, false);
        let workbook = Workbook::open(&source).unwrap();
        let target = RangeTarget {
            sheet_id: "sheet:0".into(),
            range: RangeAddress::A1 { a1: "A1".into() },
        };
        let mut request = ReadRequest {
            ranges: vec![target; MAX_OUTPUT_TEXT_BYTES / (3 * text.len()) + 1],
            ..Default::default()
        };
        assert!(workbook.read_cells(&request).unwrap().is_ok());
        request.include.push("input".into());
        let refused = workbook.read_cells(&request).unwrap().unwrap_err();
        assert_eq!(refused.failure.code, EditFailureCode::LimitExceeded);
    }

    #[test]
    fn read_cells_reports_frozen_panes_and_auto_filter() {
        let mut workbook = Workbook::from_model(WorkbookModel {
            sheets: vec![Sheet::new("Edited"), Sheet::new("Unedited")],
            ..Default::default()
        })
        .unwrap();
        let sheet = SheetId(0);
        let filter = CellRange::parse_a1("A1:B3").unwrap();
        for (rows, columns, enabled) in [(2, 0, true), (0, 3, true), (2, 3, true), (0, 0, false)] {
            let pane = (rows != 0 || columns != 0)
                .then(|| FreezePane::new(rows, columns, CellRef::new(rows, columns)));
            let result = workbook
                .apply_ops(
                    vec![
                        Op::SetFreezePane { sheet, pane },
                        Op::SetAutoFilter {
                            sheet,
                            range: enabled.then_some(filter),
                        },
                    ],
                    CalculationOptions::default(),
                )
                .unwrap();
            assert!(result.applied);
            let wire = workbook.read_cells_json(r#"{"ranges":[]}"#).unwrap();
            let read: Value = serde_json::from_str(&wire).unwrap();
            assert_eq!(read["ok"], true);
            let edited = &read["sheets"][0];
            let unedited = &read["sheets"][1];
            assert_eq!(
                edited["frozen"],
                json!({ "rows": rows, "columns": columns })
            );
            assert_eq!(
                edited.get("autoFilter"),
                Some(&json!(enabled.then_some("A1:B3"))),
            );
            assert_eq!(unedited["frozen"], json!({ "rows": 0, "columns": 0 }));
            assert_eq!(unedited.get("autoFilter"), Some(&Value::Null));
        }
    }

    #[test]
    fn read_cells_matches_sheet_info_for_scrolled_freeze_pane() {
        let mut workbook = Workbook::from_model(WorkbookModel {
            sheets: vec![Sheet::new("Sheet1")],
            ..Default::default()
        })
        .unwrap();
        let sheet = SheetId(0);
        let pane = FreezePane::new(1, 1, CellRef::parse_a1("D6").unwrap());
        let result = workbook
            .apply_ops(
                vec![Op::SetFreezePane {
                    sheet,
                    pane: Some(pane),
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        assert!(result.applied);

        let wire = workbook.read_cells_json(r#"{"ranges":[]}"#).unwrap();
        let read: Value = serde_json::from_str(&wire).unwrap();
        let wire = workbook.sheet_info_for_json(sheet).unwrap();
        let info: Value = serde_json::from_str(&wire).unwrap();
        assert_eq!(
            read["sheets"][0]["frozen"],
            json!({ "rows": info["frozenRows"], "columns": info["frozenCols"] }),
        );
    }
}
