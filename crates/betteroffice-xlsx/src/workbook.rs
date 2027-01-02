pub(crate) mod batch;
#[cfg(test)]
mod chart_cache_tests;
pub mod charts;
#[cfg(test)]
mod deferred_authority_tests;
#[cfg(test)]
mod edit_tests;
#[cfg(test)]
mod format_calculation_tests;
#[cfg(test)]
mod format_facets_tests;
mod formula_entry;
mod geometry;
#[cfg(test)]
mod graph_reuse_tests;
pub(crate) mod hidden_sizes;
mod merge_overlap;
mod own_values;
mod pictures;
mod preserved_fragments;
#[cfg(feature = "pdf")]
#[path = "print.rs"]
pub(crate) mod print;
mod proposal_preview;
mod proposals;
pub(crate) mod reads;
pub(crate) mod recovery;
mod rich_text;
#[cfg(test)]
mod save_oracle_tests;
pub mod selection;
#[path = "snapshot/assembly.rs"]
pub(crate) mod snapshot_assembly;
mod staging;
pub(crate) mod state;
pub(crate) mod target;
#[cfg(test)]
mod update_tests;

use self::hidden_sizes::{
    AuthoredDimensions, HiddenSizes, LocalDimensions, adopt_authored_sizes,
    derive_replica_hidden_sizes, derive_source_hidden_sizes, dimension_changes, with_shared_model,
};
use self::proposals::{StagedProposal, proposal_edit_is_stale, proposal_targets};
pub(crate) use self::rich_text::ExportText;
use self::staging::PreparedCommit;

use std::borrow::Cow;
use std::cmp::Ordering;
use std::collections::hash_map::Entry;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::{Range, RangeInclusive};
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::sync::{Arc, Mutex, OnceLock, Weak};

use ooxml_drawingml::chart::ChartSpace;
use serde::{Deserialize, Serialize};
use xlsx_calc::FormulaLocale;
use xlsx_calc::graph::DepGraph;
use xlsx_calc::{
    RecalcResult, rebuild_and_recalc_all_after, rebuild_and_recalc_all_with_seed,
    recalc_after_with_recomputed, recalc_after_with_seed,
};
use xlsx_model::numfmt::{FormatConventions, format_value};
use xlsx_model::{
    Border, BorderEdge, BorderStyle, BoxPlot, CellFormat, CellRange, CellRef, CellValue,
    ChartAnchor, DefinedName, ErrorValue, Fill, FreezePane, HAlign, Hyperlink, MAX_COLS, MAX_ROWS,
    NumberFormat, PictureContent, Sheet, SheetChart, SheetId, SheetPicture, Stylesheet, VAlign,
    Workbook as WorkbookModel,
};
#[cfg(test)]
use xlsx_ops::cell_state_for_input_no_eval;
use xlsx_ops::{
    BorderLineStyle, BorderPreset, CapturedFormat, CellState, HorizontalAlignment,
    NumberFormatMutation, Op, OpError, Proposal, ProposalGhost, ProposalSet, ProposedEdit,
    Provenance, StylePatch, TextWrapping, Transaction, UndoStack, VerticalAlignment,
    insertion_keeps_chart_anchor_on_grid, refused_row_edits,
};
use xlsx_parse::{
    ChartRefresh, ChartRefreshPlan, DefinedFunctionNames, FormulaNames, display_formula,
    formula_from_locale, formula_to_locale, formula_with_own_names, saves_as,
};
use xlsx_render::chart::chart_regions_with_geometry;
use xlsx_render::region::{
    viewport_for_range_with_geometry, viewport_for_used_range_with_geometry,
};
use xlsx_render::scaled;
use xlsx_render::{
    CellFormats, ChartRegion, ChartResize, DisplayList, GhostEdit, GridGeometry, PrintMetrics,
    RenderError, Viewport, build_display_list_with_geometry_and_formats, chart_at_point,
    display_text, display_viewport_with_geometry, moved_chart_anchor, resized_chart_anchor,
    resolve_chart_anchor, visible_merged_ranges_with_geometry,
};

#[cfg(feature = "raster")]
use crate::RenderedPng;
use crate::authority::{
    AuthorityError, FILTER_DATABASE_NAME, HistoryUpdate, LocalHistory, MAX_STATE_VECTOR_ENTRIES,
    SnapshotAdoption, StagedLocalUpdate, StagedUpdate, SyncOrigin, WaitingUpdate,
    WorkbookAuthority, WorkbookStructure, is_collaborative_local_layout_op, is_structural_op,
    validate_hyperlink_edit_baseline,
};
use crate::conditional::Budget;
use crate::data_validation::FileRules;
use crate::move_range::{
    MoveBudget, MoveError, MovedAnswer, move_range_ops, preserved_move_unsupported_part,
};
use crate::sheet_json::{
    MAX_CHART_ANCHORS_PER_DRAWING, MAX_CHART_FIELD_BYTES, MAX_CHART_REFS_PER_CHART,
    MAX_CHARTS_PER_SHEET, MAX_HYPERLINK_FIELD_BYTES, MAX_HYPERLINKS_PER_SHEET,
};
use crate::snapshot::package::{PackageSlot, same_part};
use crate::structured::ExportSource;
use crate::{
    CalculationOptions, CalculationResult, CellAddress, CellEdit, CellInput, EditProfile,
    EditStage, Error, HistoryState, MutationResult, NumberFormatKind, ProposalAcceptance,
    ProposalRequest, ProtectedSheets, RenderOptions, Result, SelectionFormatting, SheetInfo,
    TextSearchMatch, UnevaluatedCell, UpdateEvent, UpdateOrigin,
};
use batch::DocumentVersion;
use staging::CommitHistory;

pub(crate) const MAX_RANGE_CELLS: u64 = 100_000;
pub const DEFAULT_TEXT_SEARCH_LIMIT: usize = 1_000;
const MAX_COL_WIDTH: f64 = 255.0;
const MAX_ROW_HEIGHT: f64 = 409.5;
/// Maximum accepted encoded update or state-vector size: 64 MiB.
pub const MAX_COLLABORATION_BYTES: usize = 64 * 1024 * 1024;
/// Largest browser-safe collaboration client identifier.
pub const MAX_COLLABORATION_CLIENT_ID: u64 = (1_u64 << 53) - 1;
/// Maximum client entries accepted in a collaboration state vector.
pub const MAX_COLLABORATION_STATE_VECTOR_ENTRIES: u32 = MAX_STATE_VECTOR_ENTRIES;
const MAX_PENDING_COLLABORATION_UPDATES: usize = 4_096;
/// Waiting updates tried together. So few bytes hold no more than any one update may.
const MAX_JOINED_UPDATE_BYTES: usize = 1024 * 1024;
pub const MAX_DISPLAY_CELLS: u64 = 250_000;
pub const MAX_PIXMAP_DIM: u32 = 16_384;
pub const MAX_PIXMAP_PIXELS: u64 = 16_777_216;

fn source_part(source: &[u8], path: &str) -> Option<Vec<u8>> {
    let mut parts =
        ooxml_opc::unzip_parts_where(source, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |name| {
            same_part(name, path)
        })
        .ok()?;
    (!parts.is_empty()).then(|| parts.swap_remove(0).1)
}

fn source_styles(source: &[u8]) -> Option<Vec<u8>> {
    let relationships = source_part(source, "xl/_rels/workbook.xml.rels");
    source_part(
        source,
        &xlsx_parse::styles_part_name(relationships.as_deref()).ok()?,
    )
}

/// The language of the program that saved `source`, as opening it reads it.
fn source_language(source: &[u8]) -> Option<&'static str> {
    let properties = source_part(source, xlsx_parse::PROPERTIES_PART).or_else(|| {
        let relationships = source_part(source, "_rels/.rels");
        source_part(
            source,
            &xlsx_parse::properties_part_name(relationships.as_deref())?,
        )
    });
    xlsx_parse::file_language(properties.as_deref(), || {
        source_styles(source).map(Into::into)
    })
}

fn source_style_xml_markers(source: &[u8]) -> Option<Stylesheet> {
    let markers = xlsx_parse::source_style_xml_markers(&source_styles(source)?).ok()?;
    let mut styles = Stylesheet::default();
    for index in markers {
        styles.mark_xf_extra_xml(index);
    }
    styles.inherit_xf_xml_markers(&Stylesheet::default());
    Some(styles)
}

#[must_use = "dropping the subscription stops update delivery"]
pub struct UpdateSubscription {
    observers: Weak<Mutex<UpdateObservers>>,
    id: u64,
}

impl Drop for UpdateSubscription {
    fn drop(&mut self) {
        if let Some(observers) = self.observers.upgrade() {
            observers
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner())
                .listeners
                .remove(&self.id);
        }
    }
}

type UpdateListener = dyn Fn(UpdateEvent) + Send + Sync + 'static;

#[derive(Default)]
struct UpdateObservers {
    listeners: BTreeMap<u64, Arc<UpdateListener>>,
    next_id: u64,
}

enum WorkbookMode {
    Standalone,
    Collaborative { structure: Box<WorkbookStructure> },
}

/// Package identity the model does not carry: per current sheet, the source
/// sheet it came from and the shared-string entry each of its cells was
/// authored against.
#[derive(Default)]
pub(crate) struct PreservedSheetState {
    pub(crate) origins: Vec<Option<usize>>,
    pub(crate) shared_string_cells: Arc<Vec<xlsx_parse::SharedStringCells>>,
    /// Where each sheet's source rows and columns sit after the row and column
    /// edits made since the package was read. `None` for a sheet with no source,
    /// or once a replay changed the structure and replaced the model wholesale,
    /// which reserializes edited sheets.
    pub(crate) axes: Vec<Option<xlsx_parse::SheetAxes>>,
    /// Whether each sheet was added in this session, so its properties are the
    /// defaults of a new sheet rather than unknown ones.
    pub(crate) created: Vec<bool>,
}

impl Clone for PreservedSheetState {
    fn clone(&self) -> Self {
        #[cfg(test)]
        let shared_string_cells = if crate::authority::force_full_materialization() {
            Arc::new(self.shared_string_cells.as_ref().clone())
        } else {
            self.shared_string_cells.clone()
        };
        #[cfg(not(test))]
        let shared_string_cells = self.shared_string_cells.clone();
        Self {
            origins: self.origins.clone(),
            shared_string_cells,
            axes: self.axes.clone(),
            created: self.created.clone(),
        }
    }
}

impl PreservedSheetState {
    /// Reorders the per-sheet state from the sheets `before` named to the ones
    /// `after` names, so a sheet keeps its own wherever it now sits. A sheet
    /// that only `after` holds was added in this session.
    fn rekey(&mut self, before: &[String], after: &[String]) {
        if before == after {
            return;
        }
        let source = after
            .iter()
            .map(|key| before.iter().position(|known| known == key))
            .collect::<Vec<_>>();
        let take = |sheet: &Option<usize>| sheet.and_then(|index| self.origins.get(index).copied());
        self.origins = source.iter().map(|sheet| take(sheet).flatten()).collect();
        let cells = &self.shared_string_cells;
        self.shared_string_cells = Arc::new(
            source
                .iter()
                .map(|sheet| {
                    sheet
                        .and_then(|index| cells.get(index).cloned())
                        .unwrap_or_default()
                })
                .collect(),
        );
        self.axes = source
            .iter()
            .map(|sheet| sheet.and_then(|index| self.axes.get(index).cloned().flatten()))
            .collect();
        self.created = source
            .iter()
            .map(|sheet| {
                sheet.is_none_or(|index| self.created.get(index).copied().unwrap_or(false))
            })
            .collect();
    }

    /// Sheets a restored state added carry no package identity.
    fn resize(&mut self, sheets: usize) {
        self.origins.resize(sheets, None);
        Arc::make_mut(&mut self.shared_string_cells).resize_with(sheets, Default::default);
        self.axes.resize(sheets, None);
        self.created.resize(sheets, false);
    }

    /// Drops shared-string provenance after identity-less replay.
    fn forget_shared_strings(&mut self) {
        for cells in Arc::make_mut(&mut self.shared_string_cells) {
            cells.clear();
        }
    }

    /// Drops source-address tracking after identity-less replay.
    fn forget_axes(&mut self) {
        self.axes.fill(None);
    }

    fn forget_after_replay(&mut self, previous_generation: Option<i64>, generation: i64) {
        if previous_generation != Some(generation) {
            self.forget_shared_strings();
            self.forget_axes();
        }
    }

    fn insert(&mut self, index: usize) {
        let index = index.min(self.origins.len());
        self.origins.insert(index, None);
        Arc::make_mut(&mut self.shared_string_cells)
            .insert(index, xlsx_parse::SharedStringCells::new());
        self.axes.insert(index, None);
        self.created.insert(index.min(self.created.len()), true);
    }

    fn move_sheet(&mut self, from: usize, to: usize) {
        let origin = self.origins.remove(from);
        self.origins.insert(to, origin);
        let cells = Arc::make_mut(&mut self.shared_string_cells).remove(from);
        Arc::make_mut(&mut self.shared_string_cells).insert(to, cells);
        let axes = self.axes.remove(from);
        self.axes.insert(to, axes);
        let created = self.created.remove(from);
        self.created.insert(to, created);
    }

    fn remove(&mut self, index: usize) {
        if index < self.origins.len() {
            self.origins.remove(index);
            Arc::make_mut(&mut self.shared_string_cells).remove(index);
        }
        if index < self.axes.len() {
            self.axes.remove(index);
        }
        if index < self.created.len() {
            self.created.remove(index);
        }
    }

    /// Carries each cell's shared-string provenance to the address the op moves
    /// it to; a cell inside a deleted span loses it with the cell.
    fn shift(&mut self, sheet: SheetId, op: &Op) {
        if sheet.0 as usize >= self.shared_string_cells.len() {
            return;
        }
        let cells = &mut Arc::make_mut(&mut self.shared_string_cells)[sheet.0 as usize];
        *cells = cells
            .iter()
            .filter_map(|(&(row, col), &index)| {
                let moved = xlsx_ops::remap_ref(CellRef::new(row, col), op)?;
                Some(((moved.row, moved.col), index))
            })
            .collect();
        if let Some(axes) = self
            .axes
            .get_mut(sheet.0 as usize)
            .and_then(|axes| axes.as_mut())
        {
            match *op {
                Op::InsertRows { at, count, .. } => axes.rows.insert(at, count),
                Op::DeleteRows { at, count, .. } => axes.rows.delete(at, count),
                Op::InsertCols { at, count, .. } => axes.cols.insert(at, count),
                Op::DeleteCols { at, count, .. } => axes.cols.delete(at, count),
                // a move permutes tracks instead of shifting them; the map
                // carries that permutation so the save still reads each source
                // row and column (and every attribute it holds) back once
                Op::MoveRows {
                    row, count, before, ..
                } => axes.rows.move_block(row, count, before),
                Op::MoveCols {
                    col, count, before, ..
                } => axes.cols.move_block(col, count, before),
                _ => {}
            }
        }
    }
}

/// Why cells that hold a picture are not moved.
const PICTURES_STAY: &str = "Cells with pictures stay where they are.";

/// A cell of the opened file: its sheet, row and column there.
type SourceCell = (usize, u32, u32);

/// Undo-issued identity token: the preserved sheet state on both sides of one
/// committed transaction. Only replaying history restores a sheet's package
/// identity; a fresh add never inherits one.
#[derive(Clone)]
struct PreservedStateHistory {
    before: PreservedSheetState,
    after: PreservedSheetState,
    proposals_before: Option<Vec<Proposal>>,
    proposals_after: Option<Vec<Proposal>>,
    active_sheet: Option<ActiveSheetHistory>,
    /// Whether the step can no longer be undone or redone, see [`Workbook::close_shifting_steps`].
    closed: bool,
    /// The step has a row or column edit that this workbook used to refuse.
    refused_before: bool,
    own_values: Option<own_values::OwnValues>,
    /// The source cells this step was the first to write.
    written: Vec<SourceCell>,
}

#[derive(Clone, Copy)]
struct ActiveSheetHistory {
    before: SheetId,
    after: SheetId,
    recorded: Option<(SheetId, SheetId)>,
}

struct SheetInfoCache {
    info: SheetInfo,
    bounds: Option<CellRange>,
    geometry_generation: Option<u64>,
}

impl SheetInfoCache {
    fn extend_bounds(&mut self, at: CellRef) {
        if self.bounds.is_some_and(|bounds| bounds.contains(at)) {
            return;
        }
        let bounds = self.bounds.get_or_insert(CellRange::new(at, at));
        *bounds = CellRange::new(
            CellRef::new(bounds.start.row.min(at.row), bounds.start.col.min(at.col)),
            CellRef::new(bounds.end.row.max(at.row), bounds.end.col.max(at.col)),
        );
        self.geometry_generation = None;
    }

    fn refresh_content(
        &mut self,
        freeze_pane: Option<FreezePane>,
        saved_scroll_cell: Option<CellRef>,
        geometry: &GridGeometry,
    ) {
        let content = sheet_content(self.bounds, freeze_pane, saved_scroll_cell, geometry);
        self.info.content_width = content.width;
        self.info.content_height = content.height;
        self.info.frozen_rows = content.frozen_rows;
        self.info.frozen_cols = content.frozen_cols;
        self.info.initial_scroll_x = content.initial_scroll_x;
        self.info.initial_scroll_y = content.initial_scroll_y;
    }
}

/// Geometry-derived fields of `SheetInfo`, also refreshed when used bounds grow.
struct SheetContent {
    width: f32,
    height: f32,
    frozen_rows: u32,
    frozen_cols: u32,
    initial_scroll_x: f32,
    initial_scroll_y: f32,
}

fn freeze_pane_counts(pane: Option<FreezePane>) -> (u32, u32) {
    pane.map_or((0, 0), |pane| (pane.rows, pane.cols))
}

fn sheet_content(
    bounds: Option<CellRange>,
    freeze_pane: Option<FreezePane>,
    saved_scroll_cell: Option<CellRef>,
    geometry: &GridGeometry,
) -> SheetContent {
    let mut content_col = bounds
        .map_or(26, |range| range.end.col.saturating_add(2))
        .min(MAX_COLS);
    let mut content_row = bounds
        .map_or(50, |range| range.end.row.saturating_add(2))
        .min(MAX_ROWS);
    let (frozen_rows, frozen_cols) = freeze_pane_counts(freeze_pane);
    let (initial_scroll_x, initial_scroll_y) = match freeze_pane {
        Some(pane) => {
            content_col = content_col
                .max(frozen_cols.saturating_add(1))
                .max(pane.top_left.col.saturating_add(2))
                .min(MAX_COLS);
            content_row = content_row
                .max(frozen_rows.saturating_add(1))
                .max(pane.top_left.row.saturating_add(2))
                .min(MAX_ROWS);
            (
                (geometry.col_x(pane.top_left.col) - geometry.col_x(frozen_cols)).max(0.0),
                (geometry.row_y(pane.top_left.row) - geometry.row_y(frozen_rows)).max(0.0),
            )
        }
        None => {
            let mut x = 0.0;
            let mut y = 0.0;
            if let Some(cell) = saved_scroll_cell {
                if let Some(last) = geometry
                    .last_col_with_width()
                    .filter(|&last| cell.col <= last)
                {
                    x = geometry.col_x(cell.col);
                    content_col = content_col.max(geometry.col_at_x(x).min(last) + 1);
                }
                if let Some(last) = geometry
                    .last_row_with_height()
                    .filter(|&last| cell.row <= last)
                {
                    y = geometry.row_y(cell.row);
                    content_row = content_row.max(geometry.row_at_y(y).min(last) + 1);
                }
            }
            (x, y)
        }
    };
    SheetContent {
        width: geometry.col_x(content_col),
        height: geometry.row_y(content_row),
        frozen_rows,
        frozen_cols,
        initial_scroll_x,
        initial_scroll_y,
    }
}

/// A reported cell by sheet, row and column, with the functions it names.
type ReportedCell = (u32, u32, u32, Vec<String>);

/// The cycle, limited and unevaluated cells of a calculation, order aside.
fn calculation_status(result: &CalculationResult) -> [BTreeSet<ReportedCell>; 3] {
    let cells = |cells: &[CellAddress]| {
        cells
            .iter()
            .map(|address| {
                (
                    address.sheet.0,
                    address.cell.row,
                    address.cell.col,
                    Vec::new(),
                )
            })
            .collect()
    };
    let unevaluated = result
        .unevaluated_cells
        .iter()
        .map(|cell| {
            let CellAddress { sheet, cell: at } = cell.address;
            (sheet.0, at.row, at.col, cell.functions.clone())
        })
        .collect();
    [
        cells(&result.cycle_cells),
        cells(&result.limited_cells),
        unevaluated,
    ]
}

/// On the used range's edge — the only place removing a cell can shrink it.
fn on_used_edge(bounds: Option<CellRange>, at: CellRef) -> bool {
    bounds.is_some_and(|bounds| {
        bounds.contains(at)
            && (at.row == bounds.start.row
                || at.row == bounds.end.row
                || at.col == bounds.start.col
                || at.col == bounds.end.col)
    })
}

/// How full recalculations came by their dependency graph.
#[derive(Default)]
struct GraphReuse {
    /// The model epoch at which the graph last matched a build over the model.
    current_at: Option<u64>,
    #[cfg(any(test, feature = "test-counters"))]
    keeps: u64,
    #[cfg(any(test, feature = "test-counters"))]
    rebuilds: u64,
}

/// A full recalculation of a copy of the model over a graph built afresh.
#[cfg(test)]
struct FreshRecalculation {
    model: WorkbookModel,
    graph: DepGraph,
    result: RecalcResult,
}

pub struct Workbook {
    #[cfg(feature = "fonts")]
    pub(crate) font_manager: betteroffice_fonts::FontManager,
    #[cfg(all(feature = "fonts", feature = "raster"))]
    pub(crate) fonts: Mutex<crate::font::FontRegistry>,
    authority: AuthoritySlot,
    mode: WorkbookMode,
    pending_remote_updates: Vec<WaitingUpdate>,
    model: WorkbookModel,
    source_package: Option<PackageSlot>,
    snapshot_package_lineage: Option<snapshot_assembly::Lineage>,
    /// Source bytes for verbatim member passthrough on save.
    source_container: Option<ooxml_opc::SourceContainer>,
    preserved: PreservedSheetState,
    invalidated_text_sources: Option<BTreeSet<SourceCell>>,
    preserved_undo: Vec<PreservedStateHistory>,
    preserved_redo: Vec<PreservedStateHistory>,
    edited_since_open: bool,
    recalculated_since_open: bool,
    calculations_since_open: u64,
    moved_references_since_open: bool,
    active_sheet: SheetId,
    undo: UndoStack,
    graph: Option<DepGraph>,
    graph_reuse: GraphReuse,
    rand_seed: Option<u32>,
    /// The clock the last recalculation gave TODAY and NOW, which conditional
    /// rules reading them are decided with; `None` until a recalculation with one.
    calculated_now: Option<f64>,
    proposals: ProposalSet,
    last_calculation: CalculationResult,
    update_observers: Arc<Mutex<UpdateObservers>>,
    /// Anchor of each chart frame in the source package, by `frame_id`.
    opened_anchors: BTreeMap<String, ChartAnchor>,
    /// `sheet_info` walks the whole model; memoized between edits because the
    /// ops a commit applies almost always prove it unchanged.
    sheet_info_cache: Mutex<Option<SheetInfoCache>>,
    /// Mutation counter; chart resolutions cache against it.
    model_epoch: u64,
    geometry_cache: Mutex<HashMap<SheetId, geometry::GeometryState>>,
    /// Rotated whenever the authority is replaced; half of [`Workbook::version`].
    version_nonce: String,
    /// Changes committed since the nonce was minted; the other half.
    committed_changes: u64,
    /// Chart plans by part path and resolutions by part path and owner sheet.
    chart_cache: Mutex<ChartCache>,
    /// the names the file gives its source sheets, read when a drawn object names a cell.
    source_sheet_names: OnceLock<Vec<String>>,
    conditional_cache: Mutex<crate::conditional::Cache>,
    print_cache: Mutex<Option<Box<PrintCache>>>,
    /// SHA-256 of retained source parts that exports have cited.
    source_part_hashes: Mutex<BTreeMap<String, String>>,
}

/// A standalone workbook opened from a package builds its authority the first time something
/// needs it, from the model that package parsed and the readings an open would have used.
struct AuthoritySlot {
    built: OnceLock<WorkbookAuthority>,
    deferred: Option<Box<DeferredAuthority>>,
}

enum AuthorityBuild {
    Eager,
    Deferred,
    RecoverySource,
}

struct DeferredAuthority {
    legacy_dimensions: Vec<xlsx_parse::LegacySheetDimensions>,
    legacy_styles: Option<Stylesheet>,
    /// Committed changes the authority has not seen, replayed in order when it is built.
    changes: Vec<DeferredChange>,
    styles: Option<Arc<Stylesheet>>,
}

/// A change committed while the authority was deferred, with what staging it would have taken.
enum DeferredChange {
    Commit {
        ops: Vec<Op>,
        origin: SyncOrigin,
        styles: Arc<Stylesheet>,
        history: LocalHistory,
    },
    Apply {
        ops: Vec<Op>,
        origin: SyncOrigin,
        styles: Arc<Stylesheet>,
    },
}

impl DeferredAuthority {
    fn shared_styles(&mut self, styles: &Stylesheet) -> Arc<Stylesheet> {
        match &self.styles {
            Some(last) if last.same_state(styles) => Arc::clone(last),
            _ => {
                let styles = Arc::new(styles.clone());
                self.styles = Some(Arc::clone(&styles));
                styles
            }
        }
    }

    /// Stages each change exactly as the commit that made it would have.
    fn replay(&self, authority: &mut WorkbookAuthority) -> Result<()> {
        for change in &self.changes {
            match change {
                DeferredChange::Commit {
                    ops,
                    origin,
                    styles,
                    history,
                } => {
                    if let Some(sync) = authority.prepare_range_format_sync(ops, *origin) {
                        authority
                            .commit_range_format_sync(sync, *history)
                            .map_err(authority_error)?;
                    } else {
                        let staged = authority
                            .stage_standalone_ops_v1(ops, *origin, styles, None)
                            .map_err(authority_error)?;
                        authority
                            .adopt_local_update(staged, *history)
                            .map_err(authority_error)?;
                    }
                }
                DeferredChange::Apply {
                    ops,
                    origin,
                    styles,
                } => {
                    authority
                        .apply_ops_with_update(ops, *origin, styles, false)
                        .map_err(authority_error)?;
                }
            }
        }
        Ok(())
    }
}

impl AuthoritySlot {
    fn built(authority: WorkbookAuthority) -> Self {
        Self {
            built: OnceLock::from(authority),
            deferred: None,
        }
    }

    fn get(&self) -> Result<&WorkbookAuthority> {
        self.built.get().ok_or_else(missing_authority)
    }

    fn get_mut(&mut self) -> Result<&mut WorkbookAuthority> {
        self.built.get_mut().ok_or_else(missing_authority)
    }

    fn has_pending_updates(&self) -> bool {
        self.built
            .get()
            .is_some_and(WorkbookAuthority::has_pending_updates)
    }
}

#[cfg(test)]
thread_local! {
    pub(crate) static EAGER_AUTHORITY: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

#[cfg(test)]
fn eager_authority() -> bool {
    EAGER_AUTHORITY.get()
}

#[cfg(not(test))]
fn eager_authority() -> bool {
    false
}

#[cfg(test)]
thread_local! {
    /// Removes one edge from a kept graph before it recalculates.
    pub(crate) static CORRUPT_KEPT_EDGE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// Data validation edits are read one release before they are written in shared workbooks, so none
/// may come in with the state of one.
fn ensure_rules_can_be_shared(model: &WorkbookModel) -> Result<()> {
    let edited = |sheet: &Sheet| !sheet.data_validation_edits.is_empty();
    match model.sheets.iter().any(edited) {
        true => Err(rules_cannot_be_shared()),
        false => Ok(()),
    }
}

fn rules_cannot_be_shared() -> Error {
    Error::InvalidOperation(
        "this workbook cannot be shared: data validation rules were added or removed in it; save \
         the file and share the saved file instead"
            .to_string(),
    )
}

fn missing_authority() -> Error {
    Error::CollaborativeState("the workbook's authority was not built".into())
}

struct PrintSheet {
    geometry: GridGeometry,
    fallback: Option<OnceLock<GridGeometry>>,
    pictures: Arc<Vec<SheetPicture>>,
}

#[derive(Default)]
struct PrintCache {
    conditional: crate::conditional::Cache,
    suppress_formats: HashMap<usize, bool>,
}

#[derive(Default)]
struct ChartCache {
    plans: HashMap<String, Arc<ChartRefreshPlan>>,
    spaces: HashMap<(String, String), CachedChartSpace>,
    edited_epoch: u64,
    edited: HashMap<(String, String), Option<Arc<ChartSpace>>>,
    /// the pictures each source sheet draws, as authored.
    pictures: HashMap<usize, Arc<Vec<SheetPicture>>>,
    /// the pictures each sheet shows now.
    shown: HashMap<usize, ShownPictures>,
    /// whether the drawing of a source sheet can be edited, after whether the whole file was read
    /// to say so.
    edits_drawing: HashMap<usize, (bool, bool)>,
}

struct ShownPictures {
    epoch: u64,
    editable: bool,
    pictures: Arc<Vec<SheetPicture>>,
    /// where in `pictures` the box plots are whose cells are not read yet.
    unread: Vec<usize>,
}

struct CachedChartSpace {
    plan: Arc<ChartRefreshPlan>,
    refresh: ChartRefresh,
    theme: xlsx_model::styles::Theme,
    epoch: u64,
    space: Arc<ChartSpace>,
}

type PeerHydrationCell = (CellRef, CellValue, Option<String>, Option<u32>);

#[derive(Serialize, Deserialize)]
#[doc(hidden)]
pub struct PeerHydration {
    cells: Vec<Vec<PeerHydrationCell>>,
    delta: bool,
    deleted_cells: Vec<Vec<CellRef>>,
    arrays: Vec<Vec<(CellRef, CellRange)>>,
    last_calculation: CalculationResult,
    recalculated_since_open: bool,
    calculations_since_open: u64,
    rand_seed: Option<u32>,
    active_sheet: SheetId,
    version_nonce: String,
    committed_changes: u64,
    client_id: Option<u64>,
    #[serde(default)]
    proposal_id_counter: u64,
}

impl Workbook {
    #[doc(hidden)]
    pub fn peer_hydration_json(&self) -> Result<String> {
        serde_json::to_string(&self.peer_hydration()?)
            .map_err(|error| Error::InvalidRequest(error.to_string()))
    }

    #[doc(hidden)]
    pub fn peer_hydration(&self) -> Result<PeerHydration> {
        if self.edited_since_open || !self.proposals.list().is_empty() {
            return Err(Error::InvalidOperation(
                "Peer hydration requires an unedited workbook without proposals".into(),
            ));
        }
        if self.model.styles.application_language().is_some() {
            return Err(Error::InvalidOperation(
                "Peer hydration leaves out the language of an application".into(),
            ));
        }
        let delta = self.calculations_since_open == 1;
        let mut cells = vec![Vec::new(); self.model.sheets.len()];
        let mut deleted_cells = vec![Vec::new(); self.model.sheets.len()];
        if delta {
            for address in &self.last_calculation.changed {
                let index = address.sheet.0 as usize;
                let at = address.cell;
                if let Some(cell) = self.model.sheets[index].cell(at) {
                    cells[index].push((at, cell.value.clone(), cell.formula.clone(), cell.style));
                } else {
                    deleted_cells[index].push(at);
                }
            }
        } else {
            for (index, sheet) in self.model.sheets.iter().enumerate() {
                cells[index] = sheet
                    .iter_cells()
                    .map(|(at, cell)| (at, cell.value.clone(), cell.formula.clone(), cell.style))
                    .collect();
            }
        }
        Ok(PeerHydration {
            cells,
            delta,
            deleted_cells,
            arrays: self
                .model
                .sheets
                .iter()
                .map(|sheet| sheet.array_formulas().collect())
                .collect(),
            last_calculation: self.last_calculation.clone(),
            recalculated_since_open: self.recalculated_since_open,
            calculations_since_open: self.calculations_since_open,
            rand_seed: self.rand_seed,
            active_sheet: self.active_sheet,
            version_nonce: self.version_nonce.clone(),
            committed_changes: self.committed_changes,
            client_id: self.is_collaborative().then(|| self.client_id()),
            proposal_id_counter: self.proposals.id_counter(),
        })
    }

    #[doc(hidden)]
    pub fn open_with_peer_hydration_json(bytes: &[u8], hydration: &str) -> Result<Self> {
        let hydration: PeerHydration = serde_json::from_str(hydration)
            .map_err(|error| Error::InvalidRequest(error.to_string()))?;
        Self::open_with_peer_hydration(bytes, hydration)
    }

    #[doc(hidden)]
    pub fn open_with_peer_hydration(bytes: &[u8], hydration: PeerHydration) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, hydration.client_id)?;
        if hydration.cells.len() != workbook.model.sheets.len()
            || hydration.arrays.len() != workbook.model.sheets.len()
            || hydration.deleted_cells.len() != workbook.model.sheets.len()
        {
            return Err(Error::InvalidRequest(
                "Peer hydration sheet count differs".into(),
            ));
        }
        for (((sheet, cells), arrays), deleted_cells) in workbook
            .model
            .sheets
            .iter_mut()
            .zip(hydration.cells)
            .zip(hydration.arrays)
            .zip(hydration.deleted_cells)
        {
            let cells = cells.into_iter().map(|(at, value, formula, style)| {
                (
                    at,
                    xlsx_model::Cell {
                        value,
                        formula,
                        style,
                    },
                )
            });
            if hydration.delta {
                for (at, cell) in cells {
                    sheet.set_cell(at, cell);
                }
                for at in deleted_cells {
                    sheet.set_cell(at, xlsx_model::Cell::default());
                }
            } else {
                sheet.adopt_cells(cells.map(|(at, cell)| ((at.row, at.col), cell)).collect());
            }
            let previous: Vec<_> = sheet.array_formulas().map(|(at, _)| at).collect();
            for at in previous {
                sheet.clear_array_formula(at);
            }
            for (at, range) in arrays {
                sheet.set_array_formula(at, range);
            }
        }
        validate_model(&workbook.model)?;
        workbook.last_calculation = hydration.last_calculation;
        workbook.recalculated_since_open = hydration.recalculated_since_open;
        workbook.calculations_since_open = hydration.calculations_since_open;
        workbook.rand_seed = hydration.rand_seed;
        workbook.set_active_sheet(hydration.active_sheet)?;
        workbook.version_nonce = hydration.version_nonce;
        workbook.committed_changes = hydration.committed_changes;
        workbook.proposals = ProposalSet::with_id_counter(hydration.proposal_id_counter);
        Ok(workbook)
    }

    pub fn open(bytes: &[u8]) -> Result<Self> {
        Self::open_internal(bytes, true, None)
    }

    #[cfg(feature = "fonts")]
    pub fn open_with_options(bytes: &[u8], options: &crate::OpenOptions) -> Result<Self> {
        let font_manager =
            betteroffice_fonts::FontManager::new(&options.font_source, options.font_loading)?;
        let mut workbook = Self::open(bytes)?;
        workbook.font_manager = font_manager;
        #[cfg(feature = "raster")]
        for font in &options.fonts {
            workbook.register_font(&font.family, font.bold, font.italic, &font.data)?;
        }
        Ok(workbook)
    }

    pub fn open_for_read(bytes: &[u8]) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, None)?;
        workbook.derive_unevaluated(None);
        Ok(workbook)
    }

    /// Opens a replica. `client_id` must be unique among connected peers.
    ///
    /// The source package is local state and base compatibility covers only the
    /// modeled workbook, so peers whose cells and charts agree but whose macros
    /// or custom XML differ are accepted as the same base and save different
    /// documents. Distributing whole-package identity needs a further authority
    /// schema version.
    pub fn open_collaborative(bytes: &[u8], client_id: u64) -> Result<Self> {
        Self::open_internal(bytes, true, Some(client_id))
    }

    fn open_internal(bytes: &[u8], build_graph: bool, client_id: Option<u64>) -> Result<Self> {
        Self::open_source(bytes, build_graph, client_id, AuthorityBuild::Deferred)
    }

    fn open_source(
        bytes: &[u8],
        build_graph: bool,
        client_id: Option<u64>,
        authority_build: AuthorityBuild,
    ) -> Result<Self> {
        xlsx_model::open_timing! {
            let timing_parse = xlsx_model::open_timing::span("package_parse");
        }
        let parts = ooxml_opc::unzip_parts(bytes).map_err(Error::Package)?;
        let mut names = HashSet::with_capacity(parts.len());
        for (name, _) in &parts {
            if !names.insert(name) {
                return Err(Error::DuplicatePart(name.clone()));
            }
        }
        let parsed = xlsx_parse::parse_workbook_with_owned_package(parts)?;
        xlsx_model::open_timing! { drop(timing_parse); }
        let mut workbook = Self::from_source_deferring(
            parsed.workbook,
            Some(parsed.package),
            parsed.active_sheet,
            build_graph,
            client_id,
            &parsed.legacy_dimensions,
            (parsed.legacy_styles.as_ref(), &[]),
            if client_id.is_some() || eager_authority() {
                AuthorityBuild::Eager
            } else {
                authority_build
            },
        )?;
        workbook.source_container = Some(ooxml_opc::SourceContainer::new(bytes.to_vec()));
        Ok(workbook)
    }

    pub fn open_recalculated(bytes: &[u8], options: CalculationOptions) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, None)?;
        xlsx_model::open_timing! {
            let _timing = xlsx_model::open_timing::span("recalculate");
        }
        workbook.recalculate(options);
        Ok(workbook)
    }

    pub fn open_recalculated_with_seed(
        bytes: &[u8],
        options: CalculationOptions,
        rand_seed: Option<u32>,
    ) -> Result<Self> {
        Self::open_recalculated_in(bytes, options, rand_seed, None)
    }

    /// [`Workbook::open_recalculated_with_seed`] for an application that shows
    /// formulas in `formula_locale`.
    #[doc(hidden)]
    pub fn open_recalculated_in(
        bytes: &[u8],
        options: CalculationOptions,
        rand_seed: Option<u32>,
        formula_locale: Option<&str>,
    ) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, None)?;
        workbook.set_rand_seed(rand_seed);
        if let Some(locale) = formula_locale {
            workbook.read_criteria_in(locale);
        }
        workbook.recalculate(options);
        Ok(workbook)
    }

    /// Opens keeping the results the file cached. Recalculates every formula, as
    /// [`Workbook::open_recalculated_with_seed`] does, only when a formula has no cached
    /// result or `calcPr` asks for a full calculation on load.
    /// A blank formula result, or a blank or missing array follower, counts as uncached.
    pub fn open_recalculating_stale(
        bytes: &[u8],
        options: CalculationOptions,
        rand_seed: Option<u32>,
    ) -> Result<Self> {
        Self::open_recalculating_stale_in(bytes, options, rand_seed, None)
    }

    /// [`Workbook::open_recalculating_stale`] for an application that shows
    /// formulas in `formula_locale`, where a criterion may read otherwise than
    /// in the cached results.
    #[doc(hidden)]
    pub fn open_recalculating_stale_in(
        bytes: &[u8],
        options: CalculationOptions,
        rand_seed: Option<u32>,
        formula_locale: Option<&str>,
    ) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, None)?;
        workbook.set_rand_seed(rand_seed);
        let read_otherwise = formula_locale.is_some_and(|locale| workbook.read_criteria_in(locale));
        let full_calculation = match &workbook.source_package {
            Some(package) => package.materialize()?.requests_full_calculation(),
            None => false,
        };
        if full_calculation
            || read_otherwise
            || workbook.has_uncached_source_formulas()
            || workbook.has_blank_formula_results()?
        {
            workbook.recalculate(options);
        } else {
            workbook.derive_unevaluated(Some(options));
        }
        Ok(workbook)
    }

    pub fn set_rand_seed(&mut self, seed: Option<u32>) {
        if self.rand_seed != seed {
            self.snapshot_package_lineage = None;
        }
        self.rand_seed = seed;
    }

    pub fn rand_seed(&self) -> Option<u32> {
        self.rand_seed
    }

    /// Opens and recalculates a replica with a peer-unique client ID.
    pub fn open_collaborative_recalculated(
        bytes: &[u8],
        client_id: u64,
        options: CalculationOptions,
    ) -> Result<Self> {
        let mut workbook = Self::open_internal(bytes, false, Some(client_id))?;
        workbook.recalculate(options);
        Ok(workbook)
    }

    pub fn from_model(mut model: WorkbookModel) -> Result<Self> {
        model.styles.detach_text_languages();
        Self::from_parts(model, None, SheetId(0), true, None)
    }

    /// Creates a replica from a model with a peer-unique client ID.
    pub fn from_model_collaborative(mut model: WorkbookModel, client_id: u64) -> Result<Self> {
        ensure_rules_can_be_shared(&model)?;
        model.styles.detach_text_languages();
        Self::from_parts(model, None, SheetId(0), true, Some(client_id))
    }

    fn from_parts(
        model: WorkbookModel,
        source_package: Option<xlsx_parse::PreservedPackage>,
        active_sheet: SheetId,
        build_graph: bool,
        client_id: Option<u64>,
    ) -> Result<Self> {
        Self::from_source(
            model,
            source_package,
            active_sheet,
            build_graph,
            client_id,
            &[],
            (None, &[]),
        )
    }

    fn from_source(
        model: WorkbookModel,
        source_package: Option<xlsx_parse::PreservedPackage>,
        active_sheet: SheetId,
        build_graph: bool,
        client_id: Option<u64>,
        legacy_dimensions: &[xlsx_parse::LegacySheetDimensions],
        legacy_styles: (Option<&Stylesheet>, &[Stylesheet]),
    ) -> Result<Self> {
        Self::from_source_deferring(
            model,
            source_package,
            active_sheet,
            build_graph,
            client_id,
            legacy_dimensions,
            legacy_styles,
            AuthorityBuild::Eager,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn from_source_deferring(
        mut model: WorkbookModel,
        source_package: Option<xlsx_parse::PreservedPackage>,
        active_sheet: SheetId,
        build_graph: bool,
        client_id: Option<u64>,
        legacy_dimensions: &[xlsx_parse::LegacySheetDimensions],
        legacy_styles: (Option<&Stylesheet>, &[Stylesheet]),
        authority_build: AuthorityBuild,
    ) -> Result<Self> {
        model.styles.read_declared_number_formats();
        validate_model(&model)?;
        validate_chart_source(&model, source_package.is_some())?;
        if client_id.is_some() && model.sheets.iter().any(|sheet| !sheet.pictures.is_empty()) {
            return Err(Error::CollaborativeStructureOperation);
        }
        let active_sheet = if (active_sheet.0 as usize) < model.sheets.len() {
            active_sheet
        } else {
            SheetId(0)
        };
        if let Some(client_id) = client_id {
            validate_collaboration_client_id(client_id)?;
        }
        let deferred_source = source_package.as_ref().filter(|_| {
            !matches!(authority_build, AuthorityBuild::Eager)
                && client_id.is_none()
                && legacy_styles.1.is_empty()
        });
        let (authority, model, structure) = if let Some(package) = deferred_source {
            if matches!(authority_build, AuthorityBuild::Deferred) {
                WorkbookAuthority::check_source_admission(package.original_workbook())
                    .map_err(Error::CollaborativeState)?;
            }
            let slot = AuthoritySlot {
                built: OnceLock::new(),
                deferred: Some(Box::new(DeferredAuthority {
                    legacy_dimensions: legacy_dimensions.to_vec(),
                    legacy_styles: legacy_styles.0.cloned(),
                    changes: Vec::new(),
                    styles: None,
                })),
            };
            (slot, model, None)
        } else {
            let (authority, mut projected, structure) =
                WorkbookAuthority::from_source_with_projection(
                    &model,
                    client_id,
                    legacy_dimensions,
                    legacy_styles.0,
                    legacy_styles.1,
                )
                .map_err(authority_error)?;
            if client_id.is_some() {
                validate_collaboration_size(&authority.encode_state_as_update_v1())?;
                validate_collaboration_state_entries(authority.state_vector_entries())?;
                xlsx_model::progress::pulse();
            }
            retain_array_formulas(&model, &mut projected);
            if client_id.is_none() {
                projected.picture_media = model.picture_media;
                for (source, target) in model.sheets.into_iter().zip(&mut projected.sheets) {
                    target.pictures = source.pictures;
                    target.hidden_col_widths = source.hidden_col_widths;
                    target.hidden_row_heights = source.hidden_row_heights;
                }
            } else {
                derive_source_hidden_sizes(&mut projected, &structure.sheet_keys, Some(&model));
            }
            validate_model(&projected)?;
            (AuthoritySlot::built(authority), projected, Some(structure))
        };
        let opened_anchors = model.sheets.iter().flat_map(|sheet| &sheet.charts).fold(
            BTreeMap::new(),
            |mut anchors, chart| {
                anchors.insert(chart.frame_id(), chart.anchor);
                anchors
            },
        );
        let graph = build_graph.then(|| DepGraph::build(&model));
        let mode = match (client_id, structure) {
            (Some(_), Some(structure)) => WorkbookMode::Collaborative {
                structure: Box::new(structure),
            },
            _ => WorkbookMode::Standalone,
        };
        let preserved = match &source_package {
            Some(package) => PreservedSheetState {
                origins: (0..model.sheets.len())
                    .map(|index| (index < package.source_sheet_count()).then_some(index))
                    .collect(),
                shared_string_cells: Arc::new(
                    (0..model.sheets.len())
                        .map(|index| package.source_shared_string_cells(index))
                        .collect(),
                ),
                axes: vec![Some(xlsx_parse::SheetAxes::default()); model.sheets.len()],
                created: vec![false; model.sheets.len()],
            },
            None => PreservedSheetState {
                origins: vec![None; model.sheets.len()],
                shared_string_cells: Arc::new(vec![Default::default(); model.sheets.len()]),
                axes: vec![None; model.sheets.len()],
                created: vec![false; model.sheets.len()],
            },
        };
        let version_nonce = batch::mint_nonce();
        let mut workbook = Self {
            authority,
            mode,
            pending_remote_updates: Vec::new(),
            model,
            source_package: source_package.map(PackageSlot::Present),
            snapshot_package_lineage: None,
            source_container: None,
            preserved,
            invalidated_text_sources: Some(BTreeSet::new()),
            preserved_undo: Vec::new(),
            preserved_redo: Vec::new(),
            edited_since_open: false,
            recalculated_since_open: false,
            calculations_since_open: 0,
            moved_references_since_open: false,
            active_sheet,
            undo: UndoStack::new(),
            graph,
            graph_reuse: GraphReuse::default(),
            rand_seed: None,
            calculated_now: None,
            proposals: ProposalSet::new(),
            last_calculation: CalculationResult::default(),
            update_observers: Arc::new(Mutex::new(UpdateObservers::default())),
            opened_anchors,
            sheet_info_cache: Mutex::new(None),
            model_epoch: 0,
            geometry_cache: Mutex::new(HashMap::new()),
            version_nonce,
            committed_changes: 0,
            chart_cache: Mutex::new(ChartCache::default()),
            source_sheet_names: OnceLock::new(),
            conditional_cache: Mutex::new(crate::conditional::Cache::default()),
            print_cache: Mutex::default(),
            source_part_hashes: Mutex::new(BTreeMap::new()),
            #[cfg(feature = "fonts")]
            font_manager: betteroffice_fonts::FontManager::new(
                &crate::OpenOptions::default().font_source,
                crate::OpenOptions::default().font_loading,
            )?,
            #[cfg(all(feature = "fonts", feature = "raster"))]
            fonts: Mutex::new(crate::font::FontRegistry::default()),
        };
        if build_graph {
            workbook.mark_graph_current();
            workbook.derive_unevaluated(None);
        }
        Ok(workbook)
    }

    fn require_snapshot_standalone(&self) -> crate::snapshot::SnapshotResult<()> {
        if matches!(self.mode, WorkbookMode::Standalone) {
            Ok(())
        } else {
            Err(crate::snapshot::SnapshotError::new(
                "collaborative workbooks cannot be snapshotted",
            ))
        }
    }

    /// # Panics
    ///
    /// When a standalone workbook's deferred authority cannot be built; see
    /// [`Workbook::try_client_id`].
    pub fn client_id(&self) -> u64 {
        self.built_authority().client_id()
    }

    pub fn try_client_id(&self) -> Result<u64> {
        Ok(self.authority()?.client_id())
    }

    /// The authority, built from the opened package the first time anything needs it.
    fn authority(&self) -> Result<&WorkbookAuthority> {
        if let Some(authority) = self.authority.built.get() {
            return Ok(authority);
        }
        let (Some(deferred), Some(package)) = (&self.authority.deferred, &self.source_package)
        else {
            return Err(missing_authority());
        };
        let (mut authority, _, _) = WorkbookAuthority::from_source_with_projection(
            package.materialize()?.original_workbook(),
            None,
            &deferred.legacy_dimensions,
            deferred.legacy_styles.as_ref(),
            &[],
        )
        .map_err(authority_error)?;
        deferred.replay(&mut authority)?;
        Ok(self.authority.built.get_or_init(|| authority))
    }

    /// Whether a standalone commit leaves the authority unbuilt and logs the change instead:
    /// only while nothing observes the updates the authority would encode.
    fn defers_staging(&self) -> bool {
        self.authority.built.get().is_none()
            && self.authority.deferred.is_some()
            && !self.has_update_consumers()
    }

    fn defer_apply(&mut self, ops: &[Op], origin: SyncOrigin) -> Result<()> {
        let deferred = self
            .authority
            .deferred
            .as_deref_mut()
            .ok_or_else(missing_authority)?;
        let styles = deferred.shared_styles(&self.model.styles);
        deferred.changes.push(DeferredChange::Apply {
            ops: ops.to_vec(),
            origin,
            styles,
        });
        Ok(())
    }

    fn ensure_authority(&mut self) -> Result<()> {
        self.authority()?;
        self.authority.deferred = None;
        Ok(())
    }

    fn built_authority(&self) -> &WorkbookAuthority {
        match self.authority() {
            Ok(authority) => authority,
            Err(error) => panic!("{error}"),
        }
    }

    /// The session-scoped token of the committed document state. Every committed change,
    /// remote update, undo, redo and value-changing recalculation moves it; selection, the
    /// active sheet and proposals do not.
    pub fn version(&self) -> DocumentVersion {
        DocumentVersion::new(&self.version_nonce, self.committed_changes)
    }

    #[doc(hidden)]
    pub fn adopt_peer_version(&mut self, version: &str) -> Result<()> {
        if self.edited_since_open {
            return Err(Error::InvalidOperation(
                "Peer version adoption requires an unedited workbook".into(),
            ));
        }
        let (nonce, changes) = version
            .rsplit_once('-')
            .ok_or_else(|| Error::InvalidRequest("Invalid peer version".into()))?;
        let changes = changes
            .parse::<u64>()
            .map_err(|error| Error::InvalidRequest(error.to_string()))?;
        if nonce.is_empty() {
            return Err(Error::InvalidRequest("Invalid peer nonce".into()));
        }
        self.version_nonce = nonce.to_owned();
        self.committed_changes = changes;
        Ok(())
    }

    pub fn is_collaborative(&self) -> bool {
        matches!(self.mode, WorkbookMode::Collaborative { .. })
    }

    #[cfg(test)]
    pub(crate) fn has_pending_updates_for_test(&self) -> bool {
        !self.pending_remote_updates.is_empty() || self.authority.has_pending_updates()
    }

    /// # Panics
    ///
    /// As [`Workbook::client_id`]; see [`Workbook::try_encode_state_vector_v1`].
    pub fn encode_state_vector_v1(&self) -> Vec<u8> {
        self.built_authority().encode_state_vector_v1()
    }

    pub fn try_encode_state_vector_v1(&self) -> Result<Vec<u8>> {
        Ok(self.authority()?.encode_state_vector_v1())
    }

    /// # Panics
    ///
    /// As [`Workbook::client_id`], and where [`Workbook::try_encode_state_as_update_v1`] refuses.
    pub fn encode_state_as_update_v1(&self) -> Vec<u8> {
        self.try_encode_state_as_update_v1()
            .unwrap_or_else(|error| panic!("{error}"))
    }

    /// Refuses once inserted or deleted rows or columns have moved a table that a cell calculates
    /// with.
    pub fn try_encode_state_as_update_v1(&self) -> Result<Vec<u8>> {
        self.ensure_can_be_shared()?;
        Ok(self.authority()?.encode_state_as_update_v1())
    }

    /// The data validations of `sheet` in `model` that no edit has touched, by their number in the
    /// file.
    fn file_data_validations(
        &self,
        model: &WorkbookModel,
        sheet: SheetId,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
    ) -> Result<Vec<(u32, xlsx_parse::SheetDataValidation)>> {
        let Some(package) = &self.source_package else {
            return Ok(Vec::new());
        };
        let package = package.materialize()?;
        Ok(package.file_data_validations(model, sheet.0 as usize, origins, axes)?)
    }

    fn ensure_can_be_shared(&self) -> Result<()> {
        if !self.is_collaborative() && self.authority()?.has_data_validation_edits() {
            return Err(rules_cannot_be_shared());
        }
        self.ensure_tables_can_be_shared()
    }

    /// Whoever takes over this state has the tables where the opened file has them, so a cell that
    /// calculates with a moved one would read other rows there.
    fn ensure_tables_can_be_shared(&self) -> Result<()> {
        let Some(package) = &self.source_package else {
            return Ok(());
        };
        let tables = &self.model.tables;
        if self.is_collaborative() || tables.is_empty() {
            return Ok(());
        }
        // a package that is not unpacked yet is unpacked only for a formula that may name a table
        if package.materialized().is_none() {
            let names = self.model.defined_names.iter().map(|name| &name.formula);
            let formulas = calculating_formulas(&self.model).map(|(_, formula)| formula);
            if !names.chain(formulas).any(|formula| formula.contains('[')) {
                return Ok(());
            }
        }
        let opened = &package.materialize()?.original_workbook().tables;
        let moved = tables.iter().filter(|table| {
            let of_name = opened.iter().filter(|source| source.name == table.name);
            let mut source = of_name.map(|source| source.range).peekable();
            table.created.is_none()
                && source.peek().is_some()
                && source.all(|range| range != table.range)
        });
        let moved: Vec<_> = moved.map(|table| table.name.to_lowercase()).collect();
        if !moved.is_empty() && calculates_with_a_table(&self.model, &moved) {
            return Err(Error::InvalidOperation(
                "this workbook cannot be shared: a formula names a table that inserted or deleted \
                 rows or columns have moved; save the file and share the saved file instead"
                    .to_string(),
            ));
        }
        Ok(())
    }

    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>> {
        validate_collaboration_size(remote_state_vector)?;
        self.ensure_can_be_shared()?;
        let update = self
            .authority()?
            .encode_diff_v1(remote_state_vector)
            .map_err(authority_error)?;
        validate_collaboration_size(&update)?;
        Ok(update)
    }

    pub fn apply_update_v1(
        &mut self,
        update: &[u8],
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        let structure = match &self.mode {
            WorkbookMode::Collaborative { structure } => structure.clone(),
            WorkbookMode::Standalone => return Err(Error::NotCollaborative),
        };
        validate_collaboration_size(update)?;
        let already_pending = self
            .pending_remote_updates
            .iter()
            .position(|pending| pending.bytes == update);
        let before = self.with_staged_model(WorkbookModel::clone);
        if self.restore_snapshot(update, options)? {
            return Ok(self.remote_mutation_result(&before, true));
        }
        if self.authority()?.seeds_another_bootstrap(update) {
            return Err(Error::CollaborativeStructureChanged);
        }
        let staged = self.stage_remote_updates(&[update], None, &structure)?;
        if staged.pending {
            let unshown = staged.unshown;
            let mut waiting = self.waiting_update(update, unshown)?;
            if already_pending.is_none() {
                self.validate_pending_remote_update(&waiting)?;
            }
            let mut applied = false;
            if staged.effective {
                applied = self.apply_staged_remote_update(staged, options)?.applied;
                waiting = self.waiting_update(update, unshown)?;
            }
            match already_pending {
                Some(index) => self.pending_remote_updates[index] = waiting,
                None => self.pending_remote_updates.push(waiting),
            }
            applied |= self.resolve_pending_remote_updates(&structure, options)?;
            return Ok(self.remote_mutation_result(&before, applied));
        }
        let mut applied = self.apply_staged_remote_update(staged, options)?.applied;
        if let Some(index) = already_pending {
            self.pending_remote_updates.remove(index);
        }
        applied |= self.resolve_pending_remote_updates(&structure, options)?;
        Ok(self.remote_mutation_result(&before, applied))
    }

    /// Adopts a persisted snapshot, refreezing the shared structure around it.
    /// The replica's own bootstrap is superseded, so the identities in the
    /// structure captured at open no longer describe this document — but what
    /// that structure describes still has to hold, or the snapshot is not this
    /// workbook's and adopting it would smuggle a structural edit past the
    /// freeze.
    ///
    /// The upgraded state, not the snapshot, is what peers are told about: the
    /// upgrade writes new structs under this client, and an incremental update
    /// that later builds on them would stay pending forever on a peer that
    /// never received them.
    fn restore_snapshot(&mut self, update: &[u8], options: CalculationOptions) -> Result<bool> {
        let WorkbookMode::Collaborative { structure: frozen } = &self.mode else {
            return Ok(false);
        };
        let previous_generation = frozen.generation();
        let frozen = frozen.clone();
        let candidate =
            match self
                .authority()?
                .snapshot_replacement_with_legacy_styles(update, || {
                    self.source_package
                        .as_ref()?
                        .materialize()
                        .ok()?
                        .legacy_style_readings()
                        .ok()
                }) {
                SnapshotAdoption::NotApplicable => return Ok(false),
                SnapshotAdoption::Incompatible(error) => {
                    return Err(Error::CollaborativeState(error));
                }
                SnapshotAdoption::Replacement(candidate) => *candidate,
            };
        let structure = candidate.structure().map_err(authority_error)?;
        if !structure.describes_same_workbook(&frozen)
            && !frozen.allows_snapshot_transition(&structure)
        {
            return Err(Error::CollaborativeStructureChanged);
        }
        let mut model = candidate.materialize().map_err(authority_error)?;
        retain_array_formulas(&self.model, &mut model);
        self.ensure_shared_table_headers_unchanged(&model)?;
        let dormant = candidate
            .dormant_defined_names(&structure.sheet_keys)
            .map_err(authority_error)?;
        self.gate_incoming(&model, &dormant)
            .map_err(|error| Error::CollaborativeState(error.to_string()))?;
        let migrated = candidate.encode_state_as_update_v1();
        validate_collaboration_state(migrated.len(), candidate.state_vector_entries())?;
        let (graph, recalc) = rebuild_and_recalc_all_after(
            &mut model,
            self.graph.as_ref(),
            options.now_serial,
            self.rand_seed,
        );
        let derived_hidden_sizes =
            self.prepare_alternate_replay(&mut model, &frozen.sheet_keys, &structure)?;
        let mut calculation = calculation_result(&recalc);
        calculation.changed = changed_cells_between(&self.model, &model);
        self.authority = AuthoritySlot::built(candidate);
        self.preserved.resize(frozen.sheet_keys.len());
        if !derived_hidden_sizes {
            self.derive_replica_hidden_sizes(&mut model, &structure, None);
        }
        self.install_model(model)?;
        self.rebase_sheet_positions(&frozen.sheet_keys, &structure.sheet_keys);
        self.preserved
            .forget_after_replay(Some(previous_generation), structure.generation());
        self.invalidate_sheet_info();
        self.graph = Some(graph);
        self.mark_graph_current();
        self.last_calculation = calculation;
        self.calculated_now = options.now_serial;
        self.mode = WorkbookMode::Collaborative {
            structure: Box::new(structure),
        };
        self.pending_remote_updates.clear();
        self.undo.clear();
        self.preserved_undo.clear();
        self.preserved_redo.clear();
        self.authority.get_mut()?.clear_history();
        self.proposals.clear();
        self.edited_since_open = true;
        self.version_nonce = batch::mint_nonce();
        self.emit_update(UpdateEvent {
            update: migrated,
            origin: UpdateOrigin::Local,
        });
        Ok(true)
    }

    /// An update the structure refuses is refused for that, whatever else it
    /// holds: a peer's shifted filter says nothing against tables it also moved.
    fn stage_remote_updates(
        &self,
        updates: &[&[u8]],
        baseline: Option<&[u8]>,
        frozen: &WorkbookStructure,
    ) -> Result<StagedUpdate> {
        let staged = self
            .authority()?
            .stage_updates_v1(updates, baseline)
            .map_err(authority_error)?;
        validate_collaboration_state(staged.state_bytes, staged.state_vector_entries)?;
        if !frozen.allows_transition(&staged.structure) {
            return Err(Error::CollaborativeStructureChanged);
        }
        self.ensure_shared_table_headers_unchanged(&staged.model)?;
        self.gate_incoming(&staged.model, &staged.dormant_names)
            .map_err(|error| Error::CollaborativeState(error.to_string()))?;
        Ok(staged)
    }

    fn ensure_shared_table_headers_unchanged(&self, staged: &WorkbookModel) -> Result<()> {
        if !self
            .authority()?
            .keeps_table_headers(staged)
            .map_err(Error::CollaborativeState)?
        {
            return Err(shared_table_header_edit());
        }
        Ok(())
    }

    /// Everything a model arriving from outside must satisfy before this
    /// replica takes it on, whichever door it came through: a staged update and
    /// an adopted snapshot are the same foreign bytes and get the same answer.
    /// `dormant` are stored names nothing shows yet. A redo or a later sheet shows
    /// them with no check on this replica, so they are checked here, as if shown.
    ///
    /// The name table's size is left out: each replica's own table was within
    /// the bound, so refusing their union would strand them apart for good.
    fn gate_incoming(&self, model: &WorkbookModel, dormant: &[DefinedName]) -> Result<()> {
        validate_model_sheets(model)?;
        self.validate_incoming_names(model, dormant)?;
        self.validate_incoming_filters(model)?;
        validate_chart_source(
            model,
            self.source_package
                .as_ref()
                .is_some_and(|package| package.facts().source_present()),
        )?;
        self.validate_incoming_anchors(model)
    }

    /// A name that differs from the opened table came from a peer, which ran
    /// these checks only if it was an honest one. What the op left unchecked
    /// stays unchecked here, so a source formula nobody touched is not judged.
    fn validate_incoming_names(
        &self,
        staged: &WorkbookModel,
        dormant: &[DefinedName],
    ) -> Result<()> {
        let source = self.authority()?.source_defined_names();
        if staged.defined_names == source && dormant.is_empty() {
            return Ok(());
        }
        let mut opened = HashMap::<_, Vec<_>>::with_capacity(source.len());
        for name in source {
            opened
                .entry((name.local_sheet, name.name.to_ascii_lowercase()))
                .or_default()
                .push(name);
        }
        for name in staged.defined_names.iter().chain(dormant) {
            let originals = opened
                .get(&(name.local_sheet, name.name.to_ascii_lowercase()))
                .map_or(&[][..], Vec::as_slice);
            if originals.contains(&name) {
                continue;
            }
            xlsx_ops::validate_defined_name(
                staged,
                &name.name,
                name.local_sheet,
                originals.is_empty(),
            )?;
            if originals
                .iter()
                .all(|original| original.formula != name.formula)
            {
                xlsx_ops::validate_defined_name_formula_in(
                    staged,
                    name.local_sheet,
                    &name.formula,
                )?;
            }
        }
        if let Some(package) = &self.source_package {
            let names_only;
            let table = if dormant.is_empty() {
                staged
            } else {
                names_only = WorkbookModel {
                    defined_names: [&staged.defined_names[..], dormant].concat(),
                    ..WorkbookModel::default()
                };
                &names_only
            };
            xlsx_parse::validate_defined_name_edits(
                table,
                package.materialize()?,
                &self.preserved.origins,
            )?;
        }
        Ok(())
    }

    /// A filter a peer set may not sit on a table, whose own filter owns those
    /// cells. Sheets nothing shows hold no table. What the source held is exempt,
    /// as for an anchor.
    fn validate_incoming_filters(&self, staged: &WorkbookModel) -> Result<()> {
        for (index, sheet) in staged.sheets.iter().enumerate() {
            let Some(filter) = &sheet.auto_filter else {
                continue;
            };
            if self.authority()?.source_auto_filter(index) == Some(filter) {
                continue;
            }
            if staged
                .tables
                .iter()
                .any(|table| table.sheet.0 as usize == index && filter.range.overlaps(&table.range))
            {
                return Err(Error::InvalidOperation(
                    "remote update sets an auto filter over a table".to_owned(),
                ));
            }
        }
        Ok(())
    }

    /// A merge verdict may only rest on what is true of the anchor itself.
    /// Whether it resolves to a drawable rectangle is a question about the
    /// anchor *and* the column widths it spans, and widths are replicated
    /// independently — so one replica can hold a combination the other does
    /// not, and each would reject what the other accepted. Where a chart ends
    /// up drawing is settled at the point of use instead.
    ///
    /// What the source package already held is exempt however odd, because
    /// refusing it would reject the workbook every replica opened, and an undo
    /// may legitimately put it back. The exemption is the opened baseline, not
    /// the current projection: every replica agrees on the former.
    fn validate_incoming_anchors(&self, staged: &WorkbookModel) -> Result<()> {
        for sheet in &staged.sheets {
            for chart in &sheet.charts {
                if self.opened_anchors.get(&chart.frame_id()) == Some(&chart.anchor) {
                    continue;
                }
                validate_intrinsic_anchor(chart.anchor).map_err(|error| {
                    Error::InvalidOperation(format!("remote update repins {}: {error}", chart.part))
                })?;
            }
        }
        Ok(())
    }

    fn waiting_update(&self, update: &[u8], unshown: bool) -> Result<WaitingUpdate> {
        Ok(WaitingUpdate {
            bytes: update.to_vec(),
            awaited: self.authority()?.awaited(update, unshown),
            tried_at: self.committed_changes,
        })
    }

    /// Takes in the waiting updates that have become complete, together where the workbook lets
    /// them in so, and what it can of the others.
    fn resolve_pending_remote_updates(
        &mut self,
        structure: &WorkbookStructure,
        options: CalculationOptions,
    ) -> Result<bool> {
        let mut applied = false;
        // Halved where one that is refused is among them, and doubled as they go in.
        let mut most = usize::MAX;
        // Kept between tries that change nothing, for each would write the whole state anew.
        let mut baseline = None;
        loop {
            let waiting = &self.pending_remote_updates;
            let mut tries = self.authority()?.next_tries(
                waiting,
                self.committed_changes,
                MAX_JOINED_UPDATE_BYTES,
            );
            tries.truncate(most);
            let Some(&first) = tries.first() else {
                return Ok(applied);
            };
            let is_alone = tries.len() == 1;
            let updates: Vec<&[u8]> = tries
                .iter()
                .map(|&index| waiting[index].bytes.as_slice())
                .collect();
            let baseline_bytes: &Vec<u8> =
                baseline.get_or_insert_with(|| self.built_authority().encode_state_as_update_v1());
            let staged = self.stage_remote_updates(&updates, Some(baseline_bytes), structure);
            let (pending, unshown, result) = match staged {
                Ok(staged) if is_alone || !staged.pending => {
                    let (pending, unshown) = (staged.pending, staged.unshown);
                    let result = self.apply_staged_remote_update(staged, options);
                    (pending, unshown, Some(result))
                }
                _ => (false, false, None),
            };
            match result {
                Some(Ok(result)) => {
                    if result.applied {
                        applied = true;
                        baseline = None;
                    }
                }
                None
                | Some(Err(Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(_)))) => {
                    if is_alone {
                        self.pending_remote_updates.remove(first);
                        most = 1;
                    } else {
                        most = tries.len() / 2;
                    }
                    continue;
                }
                Some(Err(error)) => return Err(error),
            }
            if pending {
                let update = std::mem::take(&mut self.pending_remote_updates[first].bytes);
                self.pending_remote_updates[first] = self.waiting_update(&update, unshown)?;
                continue;
            }
            tries.sort_unstable();
            for index in tries.into_iter().rev() {
                self.pending_remote_updates.remove(index);
            }
            most = most.saturating_mul(2);
        }
    }

    fn validate_pending_remote_update(&self, update: &WaitingUpdate) -> Result<()> {
        let updates = self.pending_remote_updates.len() + 1;
        if updates > MAX_PENDING_COLLABORATION_UPDATES {
            return Err(Error::CollaborationPendingUpdatesTooMany {
                updates,
                max: MAX_PENDING_COLLABORATION_UPDATES,
            });
        }
        let size = |update: &WaitingUpdate| update.bytes.len() + update.awaited.size();
        let bytes = self
            .pending_remote_updates
            .iter()
            .fold(size(update), |total, pending| {
                total.saturating_add(size(pending))
            });
        if bytes > MAX_COLLABORATION_BYTES {
            return Err(Error::CollaborationDataTooLarge {
                bytes,
                max: MAX_COLLABORATION_BYTES,
            });
        }
        Ok(())
    }

    fn apply_staged_remote_update(
        &mut self,
        staged: StagedUpdate,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        if !staged.effective {
            return Ok(MutationResult::default());
        }

        let previous_generation = match &self.mode {
            WorkbookMode::Collaborative { structure } => Some(structure.generation()),
            WorkbookMode::Standalone => None,
        };
        let previous_keys = self.sheet_keys();
        let new_structure = staged.structure;
        let commit_update = staged.commit_update;
        let mut model = staged.model;
        retain_array_formulas(&self.model, &mut model);
        let update = staged.update;
        let (graph, recalc) = rebuild_and_recalc_all_after(
            &mut model,
            self.graph.as_ref(),
            options.now_serial,
            self.rand_seed,
        );
        let derived_hidden_sizes =
            self.prepare_alternate_replay(&mut model, &previous_keys, &new_structure)?;
        let mut calculation = calculation_result(&recalc);
        calculation.changed = changed_cells_between(&self.model, &model);
        self.authority
            .get_mut()?
            .apply_staged_update_v1(&commit_update)
            .map_err(authority_error)?;
        if !derived_hidden_sizes {
            self.derive_replica_hidden_sizes(&mut model, &new_structure, None);
        }
        self.install_model(model)?;
        self.rebase_sheet_positions(&previous_keys, &new_structure.sheet_keys);
        self.preserved
            .forget_after_replay(previous_generation, new_structure.generation());
        self.mode = WorkbookMode::Collaborative {
            structure: Box::new(new_structure),
        };
        self.invalidate_sheet_info();
        self.graph = Some(graph);
        self.mark_graph_current();
        self.last_calculation = calculation.clone();
        self.calculated_now = options.now_serial;
        self.undo.clear();
        self.preserved_undo.clear();
        self.preserved_redo.clear();
        self.authority.get_mut()?.clear_history();
        self.edited_since_open = true;
        self.committed_changes += 1;
        self.emit_update(UpdateEvent {
            update,
            origin: UpdateOrigin::Remote,
        });
        Ok(MutationResult {
            applied: true,
            changed: calculation.changed,
            cycle_cells: calculation.cycle_cells,
            limited_cells: calculation.limited_cells,
        })
    }

    fn remote_mutation_result(&self, before: &WorkbookModel, applied: bool) -> MutationResult {
        if !applied {
            return MutationResult::default();
        }
        MutationResult {
            applied: true,
            changed: changed_cells_between(before, &self.model),
            cycle_cells: self.last_calculation.cycle_cells.clone(),
            limited_cells: self.last_calculation.limited_cells.clone(),
        }
    }

    pub fn observe_update_v1<F>(&self, callback: F) -> Result<UpdateSubscription>
    where
        F: Fn(UpdateEvent) + Send + Sync + 'static,
    {
        let mut observers = self
            .update_observers
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let id = observers.next_id;
        observers.next_id = observers
            .next_id
            .checked_add(1)
            .ok_or_else(|| Error::CollaborativeState("update observer ID overflow".to_string()))?;
        observers.listeners.insert(id, Arc::new(callback));
        Ok(UpdateSubscription {
            observers: Arc::downgrade(&self.update_observers),
            id,
        })
    }

    /// Rezips saved parts, copying the opened container's compressed member
    /// verbatim for any part whose bytes are unchanged.
    fn rezip<S: AsRef<[u8]>>(&self, parts: &[(String, S)]) -> Result<Vec<u8>> {
        match &self.source_container {
            Some(source) => ooxml_opc::rezip_parts_preserving(parts, source.as_bytes()),
            None => ooxml_opc::rezip_parts_borrowed(parts),
        }
        .map_err(Error::Package)
    }

    /// A name table over the size bound still saves: the bound is on what this
    /// engine holds in memory, not on the file. `DefinedNamesResult::over_limit`
    /// reports it.
    /// [`Workbook::save`], with a warning for every part the save wrote
    /// differently from what the workbook holds. Only a chart reference xml
    /// cannot carry, that the part does not already hold, does that: no
    /// `c:f` can be written with it, so the save keeps the chart part as the
    /// file wrote it. Opened content and accepted edits never cause one.
    pub fn save_with_warnings(&self) -> Result<(Vec<u8>, Vec<crate::SaveWarning>)> {
        let bytes = self.save()?;
        Ok((bytes, self.save_warnings()))
    }

    /// The warnings [`Workbook::save_with_warnings`] would return for the
    /// workbook as it is now, without saving. Cheap: empty unless the workbook
    /// holds a chart reference with a character xml cannot carry.
    pub fn save_warnings(&self) -> Vec<crate::SaveWarning> {
        let mut warnings = self.chart_save_warnings();
        warnings.extend(self.fragment_save_warnings());
        warnings
    }

    pub fn save(&self) -> Result<Vec<u8>> {
        validate_model_sheets(&self.model)?;
        validate_chart_source(&self.model, self.source_package.is_some())?;
        let fitted = self.with_fitted_rows();
        let model = fitted.as_ref().unwrap_or(&self.model);
        match &self.source_package {
            Some(package) => {
                let package = package.materialize()?;
                let parts = xlsx_parse::serialize_workbook_with_package_and_axes(
                    model,
                    package,
                    &self.preserved.origins,
                    &self.preserved.shared_string_cells,
                    &self.preserved.axes,
                    xlsx_parse::SaveEdits {
                        changed: self.edited_since_open,
                        moved_references: self.moved_references_since_open,
                    },
                    self.invalidated_text_sources
                        .as_ref()
                        .filter(|_| !self.is_collaborative()),
                    self.active_sheet,
                    false,
                    &self.picture_plan(&self.model),
                )?;
                if parts
                    .iter()
                    .all(|(_, bytes)| matches!(bytes, Cow::Borrowed(_)))
                    && let Some(source) = &self.source_container
                    && source.holds_exactly(parts.iter().map(|(name, _)| name.as_str()))
                {
                    return Ok(source.as_bytes().to_vec());
                }
                self.rezip(&parts)
            }
            None => self.rezip(&xlsx_parse::serialize_workbook_with_active_sheet(
                model,
                self.active_sheet,
                &self.picture_plan(&self.model),
            )?),
        }
    }

    /// The model with each sheet's `fitted_row_heights` set, when a row auto-fits taller than
    /// its sheet's default: Excel shows a row without `ht` at the default height.
    fn with_fitted_rows(&self) -> Option<WorkbookModel> {
        let fitted: Vec<_> = self
            .model
            .sheets
            .iter()
            .map(|sheet| xlsx_render::autofit_row_heights(sheet, &self.model.styles))
            .collect();
        if fitted.iter().all(std::collections::BTreeMap::is_empty) {
            return None;
        }
        let mut model = self.model.clone();
        for (sheet, rows) in model.sheets.iter_mut().zip(fitted) {
            sheet.fitted_row_heights = rows;
        }
        Some(model)
    }

    pub fn model(&self) -> &WorkbookModel {
        &self.model
    }

    fn has_uncached_source_formulas(&self) -> bool {
        self.source_package
            .as_ref()
            .is_some_and(|package| package.facts().has_uncached_source_formulas())
    }

    fn has_blank_formula_results(&self) -> Result<bool> {
        if self.model().sheets.iter().any(|sheet| {
            sheet
                .iter_cells()
                .any(|(_, cell)| cell.formula.is_some() && cell.value == CellValue::Empty)
                || sheet.array_formulas().any(|(anchor, range)| {
                    (range.start.row..=range.end.row).any(|row| {
                        (range.start.col..=range.end.col).any(|col| {
                            let at = CellRef::new(row, col);
                            at != anchor
                                && sheet
                                    .cell(at)
                                    .is_none_or(|cell| cell.value == CellValue::Empty)
                        })
                    })
                })
        }) {
            return Ok(true);
        }
        let Some(package) = self.source_package.as_ref() else {
            return Ok(false);
        };
        let package = package.materialize()?;
        Ok(self
            .model()
            .sheets
            .iter()
            .enumerate()
            .any(|(index, sheet)| {
                let Some(facts) = package.source_cell_facts(index) else {
                    return false;
                };
                facts.alternate_formulas
                    || facts.dropped_array_ranges
                    || facts.blank_results.iter().any(|&(row, col)| {
                        sheet
                            .cell(CellRef::new(row, col))
                            .is_some_and(|cell| cell.formula.is_some())
                    })
                    || sheet.array_formulas().any(|(anchor, range)| {
                        (range.start.row..=range.end.row).any(|row| {
                            facts
                                .blank_results
                                .range((row, range.start.col)..=(row, range.end.col))
                                .any(|&(row, col)| CellRef::new(row, col) != anchor)
                        })
                    })
            }))
    }

    /// The committed state a structured export reads.
    pub(crate) fn try_export_source(&self) -> Result<ExportSource<'_>> {
        Ok(ExportSource {
            model: &self.model,
            package: self
                .source_package
                .as_ref()
                .map(PackageSlot::materialize)
                .transpose()?,
            text: self.export_text(),
            origins: &self.preserved.origins,
            shared_string_cells: &self.preserved.shared_string_cells,
            axes: &self.preserved.axes,
            calculation: &self.last_calculation,
            created: &self.preserved.created,
            edited: self.edited_since_open || self.recalculated_since_open,
            part_hashes: &self.source_part_hashes,
            sheet_ids: self.sheet_keys(),
        })
    }

    #[cfg(test)]
    pub(crate) fn export_source(&self) -> ExportSource<'_> {
        self.try_export_source().unwrap()
    }

    pub fn into_model(self) -> WorkbookModel {
        self.model
    }

    #[cfg(test)]
    pub(crate) fn defer_source_package_for_test(&mut self) -> Result<()> {
        self.ensure_authority()?;
        let source = self
            .source_container
            .as_ref()
            .ok_or_else(|| Error::Package("source container is unavailable".to_owned()))?;
        let package = self
            .source_package
            .as_ref()
            .ok_or_else(|| Error::Package("source package is unavailable".to_owned()))?;
        let package = package.materialize()?;
        let facts = xlsx_parse::PackageFacts::from_package(package);
        let mut deferred =
            PackageSlot::deferred(source.clone(), facts, &package.original_workbook().styles);
        deferred
            .record_unchecked_calculation(&self.preserved.origins, &self.last_calculation.changed);
        self.source_package = Some(deferred);
        Ok(())
    }

    #[cfg(test)]
    pub(crate) fn source_package_is_unmaterialized_for_test(&self) -> bool {
        matches!(
            &self.source_package,
            Some(PackageSlot::Deferred { rebuilt, .. }) if rebuilt.get().is_none()
        )
    }

    pub fn sheet(&self, sheet: SheetId) -> Result<&Sheet> {
        self.model.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))
    }

    pub fn sheet_count(&self) -> usize {
        self.model.sheets.len()
    }

    /// The `sheet_ids` of [`Workbook::sheet_info`], without computing the rest of it.
    pub fn sheet_ids(&self) -> Vec<String> {
        self.sheet_keys()
    }

    pub fn sheet_id(&self, name: &str) -> Option<SheetId> {
        self.model.sheet_by_name(name).map(|(id, _)| id)
    }

    pub fn active_sheet(&self) -> SheetId {
        self.active_sheet
    }

    pub fn set_active_sheet(&mut self, sheet: SheetId) -> Result<()> {
        self.sheet(sheet)?;
        if self.active_sheet != sheet {
            self.snapshot_package_lineage = None;
        }
        self.active_sheet = sheet;
        self.invalidate_sheet_info();
        Ok(())
    }

    pub fn sheet_info(&self) -> Result<SheetInfo> {
        let sheet = self.sheet(self.active_sheet)?;
        let (geometry, generation) = self.sheet_geometry_with_generation(self.active_sheet)?;
        {
            let mut slot = self
                .sheet_info_cache
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner());
            if let Some(cached) = &mut *slot {
                if cached.geometry_generation != Some(generation) {
                    cached.refresh_content(
                        sheet.freeze_pane,
                        self.saved_scroll_cell(self.active_sheet),
                        &geometry,
                    );
                    cached.geometry_generation = Some(generation);
                }
                return Ok(cached.info.clone());
            }
        }
        let bounds = sheet.used_range();
        let content = sheet_content(
            bounds,
            sheet.freeze_pane,
            self.saved_scroll_cell(self.active_sheet),
            &geometry,
        );
        let info = SheetInfo {
            sheet_ids: self.sheet_keys(),
            sheet_names: self
                .model
                .sheets
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect(),
            active_sheet: self.active_sheet,
            content_width: content.width,
            content_height: content.height,
            frozen_rows: content.frozen_rows,
            frozen_cols: content.frozen_cols,
            initial_scroll_x: content.initial_scroll_x,
            initial_scroll_y: content.initial_scroll_y,
        };
        *self
            .sheet_info_cache
            .lock()
            .unwrap_or_else(|p| p.into_inner()) = Some(SheetInfoCache {
            info: info.clone(),
            bounds,
            geometry_generation: Some(generation),
        });
        Ok(info)
    }

    fn saved_scroll_cell(&self, sheet: SheetId) -> Option<CellRef> {
        let origin = self
            .preserved
            .origins
            .get(sheet.0 as usize)
            .copied()
            .flatten()?;
        self.source_package
            .as_ref()?
            .facts()
            .source_sheet_saved_scroll_cell(origin)
    }

    pub fn cell_scroll_position(&self, sheet: SheetId, cell: CellRef) -> Result<(f32, f32)> {
        validate_cell_ref(cell)?;
        let geometry = self.sheet_geometry(sheet)?;
        let sheet = self.sheet(sheet)?;
        let (frozen_rows, frozen_cols) = freeze_pane_counts(sheet.freeze_pane);
        Ok((
            (geometry.col_x(cell.col) - geometry.col_x(frozen_cols)).max(0.0),
            (geometry.row_y(cell.row) - geometry.row_y(frozen_rows)).max(0.0),
        ))
    }

    pub fn sheet_info_for(&self, sheet: SheetId) -> Result<SheetInfo> {
        if sheet == self.active_sheet {
            return self.sheet_info();
        }
        let sheet_ref = self.sheet(sheet)?;
        let geometry = self.sheet_geometry(sheet)?;
        let content = sheet_content(
            sheet_ref.used_range(),
            sheet_ref.freeze_pane,
            self.saved_scroll_cell(sheet),
            &geometry,
        );
        Ok(SheetInfo {
            sheet_ids: self.sheet_keys(),
            sheet_names: self
                .model
                .sheets
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect(),
            active_sheet: sheet,
            content_width: content.width,
            content_height: content.height,
            frozen_rows: content.frozen_rows,
            frozen_cols: content.frozen_cols,
            initial_scroll_x: content.initial_scroll_x,
            initial_scroll_y: content.initial_scroll_y,
        })
    }

    pub fn cell_rect(&self, sheet: SheetId, cell: CellRef) -> Result<xlsx_render::Rect> {
        validate_cell_ref(cell)?;
        let geometry = self.sheet_geometry(sheet)?;
        let x = geometry.col_x(cell.col);
        let y = geometry.row_y(cell.row);
        Ok(xlsx_render::Rect {
            x,
            y,
            w: geometry.col_x(cell.col + 1) - x,
            h: geometry.row_y(cell.row + 1) - y,
        })
    }

    pub fn cell(&self, sheet: SheetId, cell: CellRef) -> Result<CellEdit> {
        let names = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        self.cell_shown(sheet, cell, names.visible_from(Some(sheet)), None)
    }

    fn cell_shown(
        &self,
        sheet: SheetId,
        cell: CellRef,
        names: FormulaNames<'_>,
        conventions: Option<&FormatConventions>,
    ) -> Result<CellEdit> {
        self.validate_cell(cell)?;
        self.sheet(sheet)?;
        let (input, is_formula) =
            shown_input_with_separators(&self.model, sheet, cell, names, conventions);
        Ok(CellEdit {
            cell,
            input,
            is_formula,
        })
    }

    /// Searches formatted cell text in sheet and row order.
    /// Defaults to [`DEFAULT_TEXT_SEARCH_LIMIT`] matches.
    pub fn search_text(
        &self,
        query: &str,
        case_sensitive: bool,
        limit: Option<usize>,
    ) -> Vec<TextSearchMatch> {
        if query.is_empty() || limit == Some(0) {
            return Vec::new();
        }
        let limit = limit.unwrap_or(DEFAULT_TEXT_SEARCH_LIMIT);
        let folded_query: Option<String> =
            (!case_sensitive).then(|| query.chars().flat_map(caseless).collect());
        let mut matches = Vec::new();
        for (sheet_index, sheet) in self.model.sheets.iter().enumerate() {
            for (cell_ref, cell) in sheet.iter_cells() {
                let text = display_text(&self.model.styles, self.model.date_system, cell);
                let found = match &folded_query {
                    Some(needle) => contains_caseless(&text, needle),
                    None => text.contains(query),
                };
                if !found {
                    continue;
                }
                matches.push(TextSearchMatch {
                    address: CellAddress {
                        sheet: SheetId(sheet_index as u32),
                        cell: cell_ref,
                    },
                    text,
                });
                if matches.len() == limit {
                    return matches;
                }
            }
        }
        matches
    }

    pub fn range_cells(&self, sheet: SheetId, range: CellRange) -> Result<Vec<Vec<CellEdit>>> {
        self.range_cells_with_separators(sheet, range, None)
    }

    fn range_cells_with_separators(
        &self,
        sheet: SheetId,
        range: CellRange,
        conventions: Option<&FormatConventions>,
    ) -> Result<Vec<Vec<CellEdit>>> {
        self.sheet(sheet)?;
        let (rows, cols) = self.validate_read_range(range)?;
        let names = DefinedFunctionNames::for_locale(
            &self.model.defined_names,
            conventions.and_then(formula_locale),
        );
        let names = names.visible_from(Some(sheet));
        let mut cells = Vec::with_capacity(rows as usize);
        for row in range.start.row..=range.end.row {
            let mut row_cells = Vec::with_capacity(cols as usize);
            for col in range.start.col..=range.end.col {
                row_cells.push(self.cell_shown(
                    sheet,
                    CellRef::new(row, col),
                    names,
                    conventions,
                )?);
            }
            cells.push(row_cells);
        }
        Ok(cells)
    }

    pub fn patch_range_style(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        patch: StylePatch,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.patch_range_style_with_protection(
            sheet,
            range,
            patch,
            options,
            ProtectedSheets::Refuse,
        )
    }

    /// [`Workbook::patch_range_style`] under a [`ProtectedSheets`] policy.
    pub fn patch_range_style_with_protection(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        patch: StylePatch,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.validate_bounded_range(sheet, range)?;
        self.ensure_cells_formattable(sheet, protection)?;
        self.apply_carried_ops(
            vec![Op::PatchRangeStyle {
                sheet,
                range,
                patch,
            }],
            options,
        )
    }

    pub fn set_range_number_format(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        format: NumberFormatMutation,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.set_range_number_format_with_protection(
            sheet,
            range,
            format,
            options,
            ProtectedSheets::Refuse,
        )
    }

    /// [`Workbook::set_range_number_format`] under a [`ProtectedSheets`] policy.
    pub fn set_range_number_format_with_protection(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        format: NumberFormatMutation,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.validate_bounded_range(sheet, range)?;
        self.ensure_cells_formattable(sheet, protection)?;
        self.apply_carried_ops(
            vec![Op::SetRangeNumberFormat {
                sheet,
                range,
                format,
            }],
            options,
        )
    }

    pub fn selection_formatting(
        &self,
        sheet: SheetId,
        range: CellRange,
    ) -> Result<SelectionFormatting> {
        self.validate_bounded_range(sheet, range)?;
        let formats = self.range_formats(sheet, range)?;
        let styles = &self.model.styles;
        let mut defaults = xlsx_model::workbook::ColumnDefaults::new(self.sheet(sheet)?);
        let number_formats = formats
            .iter()
            .map(|(at, format)| {
                let (kind, pattern) = number_format_kind(&format.number_format);
                let style = defaults.effective_style(*at).unwrap_or(0);
                let id = styles.xf(style).and_then(|xf| xf.num_fmt_id);
                let kind = match (id, &format.number_format) {
                    (Some(id @ 1..=163), NumberFormat::Custom { .. }) => {
                        number_format_kind(&NumberFormat::Builtin { id }).0
                    }
                    _ => kind,
                };
                (kind, pattern)
            })
            .collect::<Vec<_>>();
        let number_format = uniform(number_formats.iter().map(|(kind, _)| *kind));
        let number_format_pattern =
            uniform(number_formats.iter().map(|(_, pattern)| pattern.clone())).flatten();
        Ok(SelectionFormatting {
            number_format,
            number_format_pattern,
            font_family: uniform(
                formats.iter().map(|(_, format)| {
                    format.font.name.clone().unwrap_or_else(|| "Calibri".into())
                }),
            ),
            font_size: uniform(
                formats
                    .iter()
                    .map(|(_, format)| format.font.size_pt.unwrap_or(11.0)),
            ),
            bold: uniform(formats.iter().map(|(_, format)| format.font.bold)),
            italic: uniform(formats.iter().map(|(_, format)| format.font.italic)),
            strikethrough: uniform(formats.iter().map(|(_, format)| format.font.strike)),
            text_color: uniform(formats.iter().map(|(_, format)| {
                format
                    .font
                    .color
                    .as_ref()
                    .and_then(|color| styles.resolve_color(color))
                    .unwrap_or_else(|| "#000000".into())
                    .to_ascii_lowercase()
            })),
            fill_color: uniform(formats.iter().map(|(_, format)| {
                match &format.fill {
                    Fill::Solid(color)
                    | Fill::Pattern {
                        fg: Some(color), ..
                    } => styles
                        .resolve_color(color)
                        .unwrap_or_else(|| "#ffffff".into())
                        .to_ascii_lowercase(),
                    Fill::None | Fill::Pattern { fg: None, .. } => "#ffffff".into(),
                }
            })),
            border_preset: detect_border_preset(&formats, range),
            border_style: uniform_border_value(&formats, |edge| border_line_style(edge.style)),
            border_color: uniform_border_value(&formats, |edge| {
                edge.color
                    .as_ref()
                    .and_then(|color| styles.resolve_color(color))
                    .unwrap_or_else(|| "#000000".into())
                    .to_ascii_lowercase()
            }),
            horizontal_alignment: uniform(formats.iter().map(
                |(_, format)| match format.alignment.h {
                    Some(HAlign::Center | HAlign::CenterContinuous | HAlign::Distributed) => {
                        HorizontalAlignment::Center
                    }
                    Some(HAlign::Right) => HorizontalAlignment::Right,
                    _ => HorizontalAlignment::Left,
                },
            )),
            vertical_alignment: uniform(formats.iter().map(
                |(_, format)| match format.alignment.v {
                    Some(VAlign::Top) => VerticalAlignment::Top,
                    Some(VAlign::Center | VAlign::Distributed | VAlign::Justify) => {
                        VerticalAlignment::Middle
                    }
                    _ => VerticalAlignment::Bottom,
                },
            )),
            text_wrapping: uniform(formats.iter().map(|(_, format)| {
                if format.alignment.wrap_text {
                    TextWrapping::Wrap
                } else if format.alignment.shrink_to_fit {
                    TextWrapping::Clip
                } else {
                    TextWrapping::Overflow
                }
            })),
        })
    }

    pub fn capture_format(&self, sheet: SheetId, range: CellRange) -> Result<CapturedFormat> {
        let (rows, columns) = self.validate_bounded_range(sheet, range)?;
        let formats = self.range_formats(sheet, range)?;
        let mut defaults =
            xlsx_model::workbook::ColumnDefaults::new(&self.model.sheets[sheet.0 as usize]);
        let source_styles: Vec<_> = formats
            .iter()
            .map(|(at, _)| defaults.effective_style(*at))
            .collect();
        Ok(CapturedFormat {
            rows: rows as u32,
            columns: columns as u32,
            source_formats: source_styles
                .iter()
                .map(|style| xlsx_ops::PreservedCellFormat::from_style(&self.model.styles, *style))
                .collect(),
            source_styles,
            formats: formats.into_iter().map(|(_, format)| format).collect(),
            kept: Vec::new(),
        })
    }

    pub fn apply_format(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        format: CapturedFormat,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.apply_format_with_protection(sheet, range, format, options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::apply_format`] under a [`ProtectedSheets`] policy.
    pub fn apply_format_with_protection(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        format: CapturedFormat,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.validate_bounded_range(sheet, range)?;
        self.ensure_cells_formattable(sheet, protection)?;
        self.apply_carried_ops(
            vec![Op::ApplyRangeFormat {
                sheet,
                range,
                format,
            }],
            options,
        )
    }

    pub fn merged_ranges(&self, sheet: SheetId, range: CellRange) -> Result<Vec<CellRange>> {
        validate_range(range)?;
        Ok(self
            .sheet(sheet)?
            .merges
            .iter()
            .copied()
            .filter(|merged| ranges_intersect(*merged, range))
            .collect())
    }

    pub fn visible_merged_ranges(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
    ) -> Result<Vec<CellRange>> {
        let sheet_ref = self.sheet(sheet)?;
        validate_viewport(viewport)?;
        let geometry = self.sheet_geometry(sheet)?;
        Ok(visible_merged_ranges_with_geometry(
            sheet_ref,
            viewport,
            &geometry,
            Some(MAX_DISPLAY_CELLS),
        ))
    }

    pub fn set_hyperlink(
        &mut self,
        sheet: SheetId,
        hyperlink: Hyperlink,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.apply_carried_ops(vec![Op::SetHyperlink { sheet, hyperlink }], options)
    }

    pub fn remove_hyperlink(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.apply_carried_ops(vec![Op::RemoveHyperlink { sheet, range }], options)
    }

    pub fn edit_cell(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
        input: &str,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.edit_cell_with_protection(sheet, cell, input, options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::edit_cell`] under a [`ProtectedSheets`] policy.
    pub fn edit_cell_with_protection(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
        input: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.edit_cell_with_separators(
            sheet,
            cell,
            input,
            options,
            protection,
            &FormatConventions::default(),
        )
    }

    #[doc(hidden)]
    pub fn edit_cell_with_separators(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
        input: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
        conventions: &FormatConventions,
    ) -> Result<MutationResult> {
        self.edit_cell_marked(
            CellAddress { sheet, cell },
            input,
            options,
            protection,
            conventions,
            &mut |_| {},
        )
    }

    /// [`Workbook::edit_cell`] with its stages timed by `now`, a millisecond
    /// clock the caller supplies so native builds keep no browser dependency.
    pub fn edit_cell_profiled(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
        input: &str,
        options: CalculationOptions,
        now: &mut impl FnMut() -> f64,
    ) -> Result<(MutationResult, EditProfile)> {
        self.edit_cell_profiled_with_protection(
            sheet,
            cell,
            input,
            options,
            ProtectedSheets::Refuse,
            now,
        )
    }

    /// [`Workbook::edit_cell_profiled`] under a [`ProtectedSheets`] policy.
    pub fn edit_cell_profiled_with_protection(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
        input: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
        now: &mut impl FnMut() -> f64,
    ) -> Result<(MutationResult, EditProfile)> {
        profiled(now, |mark| {
            self.edit_cell_marked(
                CellAddress { sheet, cell },
                input,
                options,
                protection,
                &FormatConventions::default(),
                mark,
            )
        })
    }

    /// The language of `conventions` goes behind the edit: a refused one leaves
    /// the workbook as it was.
    fn edit_cell_marked(
        &mut self,
        address: CellAddress,
        input: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
        conventions: &FormatConventions,
        mark: &mut dyn FnMut(EditStage),
    ) -> Result<MutationResult> {
        let mut result =
            self.edit_cell_alone(address, input, options, protection, conventions, mark)?;
        if let (true, Some(locale)) = (result.applied, &conventions.formula_locale) {
            let reread = self.show_formulas_in(locale, options);
            also_changed(&mut result, reread, address);
        }
        Ok(result)
    }

    fn edit_cell_alone(
        &mut self,
        CellAddress { sheet, cell }: CellAddress,
        input: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
        conventions: &FormatConventions,
        mark: &mut dyn FnMut(EditStage),
    ) -> Result<MutationResult> {
        self.validate_target(sheet, cell)?;
        self.ensure_cells_writable(sheet, [cell], protection)?;
        let names = DefinedFunctionNames::for_locale(
            &self.model.defined_names,
            formula_locale(conventions),
        );
        let (mut state, format) = edit_cell_state_with_separators(
            &self.model,
            &names,
            sheet,
            cell,
            input,
            options.now_serial,
            conventions,
        );
        state.formula = entered_formula(&self.model, sheet, cell, state.formula)?;
        let header = xlsx_ops::table_header_at(&self.model.tables, sheet, cell).is_some();
        validate_cell_input_state(&state, header)?;
        if format.is_none() && cell_write_is_unchanged(&self.model, sheet, cell, &state)? {
            return Ok(MutationResult::default());
        }
        mark(EditStage::Validated);
        let formula = state.formula.clone();
        let mut ops = vec![Op::SetCell {
            sheet,
            at: cell,
            cell: state,
        }];
        let styles_may_change = format.is_some();
        ops.extend(format);
        if header {
            self.ensure_table_header_write(&self.model, &self.preserved.origins, &ops[0])?;
        }
        let seeds = [(sheet, cell)];
        let touched = [(sheet, cell, formula)];
        if self.needs_cell_alternate_preview(std::iter::once(sheet), styles_may_change)? {
            let mut preview = self.with_staged_model(WorkbookModel::clone);
            let inverse = xlsx_ops::apply_ops(&mut preview, &ops)?;
            let (mutation, update) = if header
                || self.is_collaborative()
                || self
                    .source_package
                    .as_ref()
                    .and_then(PackageSlot::materialized)
                    .is_some()
            {
                let prepared = self.prepare_commit(
                    ops,
                    StagedApply::new(preview, inverse),
                    SyncOrigin::User,
                    CommitHistory::Separate,
                    None,
                )?;
                self.commit_precalculated_cells(prepared, &touched, options, true)?
            } else {
                let (graph, recalc) = self.calculate_standalone_cell_preview(
                    &mut preview,
                    &touched,
                    &seeds,
                    options,
                    self.graph.as_ref(),
                );
                self.validate_alternate_preview(&preview, &self.preserved)?;
                let keeps_graph = self.edits_only_values(&touched);
                let update = self.commit_user(&ops)?;
                self.model = preview;
                let mutation =
                    self.adopt_cell_calculation(graph, recalc, &seeds, options, keeps_graph);
                (mutation, update)
            };
            mark(EditStage::Applied);
            mark(EditStage::Recalculated);
            self.publish(update);
            return Ok(mutation);
        }
        self.ensure_graph();
        let keeps_graph = self.keeps_graph_current(&touched);
        let (update, tables_changed) = if header {
            let mut preview = self.with_staged_model(WorkbookModel::clone);
            let inverse = xlsx_ops::apply_in_place(&mut preview, &ops[0])?.0;
            let prepared = self.prepare_commit(
                ops,
                StagedApply::new(preview, inverse),
                SyncOrigin::User,
                CommitHistory::Separate,
                None,
            )?;
            let tables_changed = self.model.tables != prepared.model.tables;
            let update = self.commit_prepared_cell_inputs(prepared)?;
            (update, tables_changed)
        } else {
            (self.commit_user(&ops)?, false)
        };
        mark(EditStage::Applied);
        let result = self.recalculate_cell_inputs(&touched, &seeds, tables_changed, options);
        mark(EditStage::Recalculated);
        let result = self.mutation_result(true, result, &seeds);
        self.calculated_now = options.now_serial;
        self.publish(update);
        if keeps_graph {
            self.mark_graph_current();
        }
        Ok(result)
    }

    pub fn edit_cells(
        &mut self,
        sheet: SheetId,
        edits: &[CellInput],
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.edit_cells_from(sheet, edits, &[], options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::edit_cells`] under a [`ProtectedSheets`] policy.
    pub fn edit_cells_with_protection(
        &mut self,
        sheet: SheetId,
        edits: &[CellInput],
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.edit_cells_from(sheet, edits, &[], options, protection)
    }

    /// [`Workbook::edit_cells`] for a paste: `copied[i]` marks `edits[i]` as a
    /// formula copied from a cell of this workbook and translated to its new
    /// cell, so its text is carried as the source held it instead of entered
    /// as typed text. Missing flags count as typed.
    pub fn edit_pasted_cells(
        &mut self,
        sheet: SheetId,
        edits: &[CellInput],
        copied: &[bool],
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.edit_cells_from(sheet, edits, copied, options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::edit_pasted_cells`] under a [`ProtectedSheets`] policy.
    pub fn edit_pasted_cells_with_protection(
        &mut self,
        sheet: SheetId,
        edits: &[CellInput],
        copied: &[bool],
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.edit_cells_from(sheet, edits, copied, options, protection)
    }

    fn edit_cells_from(
        &mut self,
        sheet: SheetId,
        edits: &[CellInput],
        copied: &[bool],
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.admit_protected_sheets(protection)?;
        if edits.is_empty() {
            return Ok(MutationResult::default());
        }
        self.ensure_worksheet_sheet(sheet)?;
        for edit in edits {
            self.validate_cell(edit.cell)?;
        }
        self.ensure_cells_writable(sheet, edits.iter().map(|edit| edit.cell), protection)?;
        let mut touched = Vec::with_capacity(edits.len());
        let mut rewritten = Vec::new();
        let mut ops = Vec::with_capacity(edits.len());
        let mut preview = self.with_staged_model(WorkbookModel::clone);
        let names = DefinedFunctionNames::for_locale(&preview.defined_names, None);
        let mut per_op = Vec::with_capacity(edits.len());
        for (index, edit) in edits.iter().enumerate() {
            let (mut state, format) = edit_cell_state(
                &preview,
                &names,
                sheet,
                edit.cell,
                &edit.input,
                options.now_serial,
            );
            if !copied.get(index).copied().unwrap_or(false) {
                state.formula = entered_formula(&preview, sheet, edit.cell, state.formula)?;
            }
            let header = xlsx_ops::table_header_at(&preview.tables, sheet, edit.cell).is_some();
            validate_cell_input_state(&state, header)?;
            if format.is_none() && cell_write_is_unchanged(&preview, sheet, edit.cell, &state)? {
                rewritten.push(CellRange::new(edit.cell, edit.cell));
                continue;
            }
            touched.push((sheet, edit.cell, state.formula.clone()));
            let op = Op::SetCell {
                sheet,
                at: edit.cell,
                cell: state,
            };
            self.ensure_table_header_write(&preview, &self.preserved.origins, &op)?;
            let inverse = xlsx_ops::apply_in_place(&mut preview, &op)?.0;
            per_op.push(inverse);
            ops.push(op);
            if let Some(format) = format {
                per_op.push(xlsx_ops::apply_in_place(&mut preview, &format)?.0);
                ops.push(format);
            }
        }
        if ops.is_empty()
            || self.with_staged_model(|model| models_semantically_equal(&preview, model))
        {
            return Ok(MutationResult::default());
        }
        let mut inverse = Vec::new();
        for chunk in per_op.into_iter().rev() {
            inverse.extend(chunk);
        }
        let prepared = self.prepare_commit(
            ops,
            StagedApply::new(preview, inverse),
            SyncOrigin::User,
            CommitHistory::Separate,
            None,
        )?;
        let styles_changed = prepared.model.styles != self.model.styles;
        if self.needs_cell_alternate_preview(
            touched.iter().map(|(sheet, ..)| *sheet),
            styles_changed,
        )? {
            let (mutation, update) =
                self.commit_precalculated_cells(prepared, &touched, options, true)?;
            for cell in rewritten {
                self.end_overwritten_pictures(sheet, cell, None, true);
            }
            self.publish(update);
            return Ok(mutation);
        }
        self.ensure_graph();
        let keeps_graph = self.keeps_graph_current(&touched);
        let tables_changed =
            prepared.table_references_rewritten() || self.model.tables != prepared.model.tables;
        let update = self.commit_prepared_cell_inputs(prepared)?;
        for cell in rewritten {
            self.end_overwritten_pictures(sheet, cell, None, true);
        }
        let seeds: Vec<_> = touched
            .iter()
            .map(|(sheet, cell, _)| (*sheet, *cell))
            .collect();
        let result = self.recalculate_cell_inputs(&touched, &seeds, tables_changed, options);
        let result = self.mutation_result(true, result, &seeds);
        self.calculated_now = options.now_serial;
        self.publish(update);
        if keeps_graph {
            self.mark_graph_current();
        }
        Ok(result)
    }

    /// Fill copies the block `source` over `destination` as one undoable
    /// transaction: values and style indices are copied, formulas are
    /// translated by their relative offset with `$` references kept, and the
    /// source block tiles from the destination's top-left corner.
    ///
    /// `destination` is the complete filled rectangle and must start at
    /// `source.start` and contain `source`; the source cells themselves are
    /// left alone. This is copy tiling only — there is no series detection —
    /// and an array formula, a partially covered merged range, an Excel table,
    /// or a chart anchored in either rectangle is refused before anything
    /// mutates. On a protected sheet a locked destination refuses the whole
    /// fill, and so does a copied style unless the sheet allows formatting.
    pub fn fill_range(
        &mut self,
        sheet: SheetId,
        source: CellRange,
        destination: CellRange,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        let ops = self.plan_fill_range(sheet, source, destination, ProtectedSheets::Refuse)?;
        let result = self.apply_carried_ops(ops, options)?;
        if result.applied {
            self.end_overwritten_pictures(sheet, destination, Some(source), true);
        }
        Ok(result)
    }

    fn plan_fill_range(
        &self,
        sheet: SheetId,
        source: CellRange,
        destination: CellRange,
        protection: ProtectedSheets,
    ) -> std::result::Result<Vec<Op>, crate::fill::FillError> {
        self.validate_bounded_range(sheet, source)?;
        self.validate_bounded_range(sheet, destination)?;
        self.ensure_cells_writable(
            sheet,
            cells_in(destination).filter(|at| !source.contains(*at)),
            protection,
        )?;
        let mut ops = crate::fill::fill_range_ops(&self.model, sheet, source, destination)?;
        if let Some(package) = self.source_package.as_ref()
            && let Some(error) =
                crate::fill::preserved_fill_refusal(package.materialize()?, &self.preserved, sheet)
        {
            return Err(error);
        }
        let target = self.sheet(sheet)?;
        let restyled = ops.iter().any(|op| match op {
            Op::SetCell { at, cell, .. } => {
                cell.style.unwrap_or(0) != target.effective_style(*at).unwrap_or(0)
            }
            _ => true,
        });
        if restyled {
            self.ensure_cells_formattable(sheet, protection)?;
        }
        // Over a picture a fill is an edit also where it leaves the value the cell has.
        let covered = self.known_pictures(sheet).into_iter();
        for at in covered.filter(|&at| destination.contains(at) && !source.contains(at)) {
            let writes = |op: &Op| matches!(op, Op::SetCell { at: cell, .. } if *cell == at);
            if !ops.iter().any(writes) {
                let cell = current_cell_state(&self.model, sheet, at);
                ops.push(Op::SetCell { sheet, at, cell });
            }
        }
        Ok(ops)
    }

    /// Moves a bounded range within one worksheet in one undoable transaction.
    /// Formulas that refer to the moved cells follow them; partially moved
    /// ranges and package features that cannot be rewritten are refused.
    pub fn move_range(
        &mut self,
        sheet: SheetId,
        source: CellRange,
        destination: CellRef,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        let target = self.move_range_target(sheet, source, destination)?;
        let ops = self
            .plan_move_range(sheet, source, target, ProtectedSheets::Refuse, None)
            .map_err(|error| match error {
                MoveError::Unsupported(error) | MoveError::Workbook(error) => error,
                MoveError::TextLimit | MoveError::CellLimit => {
                    Error::InvalidOperation("range move exceeds the edit budget".to_owned())
                }
            })?;
        if ops.is_empty() {
            return Ok(MutationResult::default());
        }
        let moved_answers = self.moved_answers(sheet, source, target, &ops);
        let result = self.apply_ops_marked(
            ops,
            options,
            FormulaEntry::Carried,
            &moved_answers,
            false,
            &mut |_| {},
        )?;
        if result.applied {
            self.end_overwritten_pictures(sheet, target, None, true);
        }
        Ok(result)
    }

    fn move_range_target(
        &self,
        sheet: SheetId,
        source: CellRange,
        destination: CellRef,
    ) -> Result<CellRange> {
        let (rows, cols) = self.validate_bounded_range(sheet, source)?;
        self.validate_target(sheet, destination)?;
        let end_row = destination
            .row
            .checked_add(rows as u32 - 1)
            .ok_or(Error::CellOutOfRange(destination))?;
        let end_col = destination
            .col
            .checked_add(cols as u32 - 1)
            .ok_or(Error::CellOutOfRange(destination))?;
        let target = CellRange::new(destination, CellRef::new(end_row, end_col));
        self.validate_bounded_range(sheet, target)?;
        Ok(target)
    }

    fn plan_move_range(
        &self,
        sheet: SheetId,
        source: CellRange,
        target: CellRange,
        protection: ProtectedSheets,
        budget: Option<MoveBudget>,
    ) -> std::result::Result<Vec<Op>, MoveError> {
        self.ensure_cells_writable(sheet, cells_in(source).chain(cells_in(target)), protection)?;
        if source.start.row == target.start.row && source.start.col == target.start.col {
            return Ok(Vec::new());
        }
        let pictures = self.picture_cells(sheet);
        if pictures.iter().any(|at| source.contains(*at)) {
            let stay = Error::InvalidOperation(PICTURES_STAY.to_owned());
            return Err(MoveError::Unsupported(stay));
        }
        xlsx_ops::ensure_conditional_formats_allow_move(&self.model, sheet, source, target)
            .map_err(|error| {
                if matches!(
                    error,
                    OpError::InvalidConditionalFormat(_) | OpError::InvalidDataValidation(_)
                ) {
                    MoveError::Unsupported(error.into())
                } else {
                    MoveError::Workbook(error.into())
                }
            })?;
        if let Some(package) = self.source_package.as_ref() {
            let package = package.materialize()?;
            if let Some(part) = preserved_move_unsupported_part(
                package,
                &self.model,
                &self.preserved,
                sheet,
                source,
                target,
            ) {
                return Err(MoveError::Unsupported(Error::InvalidOperation(format!(
                    "{part} contains worksheet features a cell move cannot safely preserve"
                ))));
            }
            let name = &self.sheet(sheet)?.name;
            let stranded = package
                .reference_moved_by_rows(name, source.start.row)
                .or_else(|| package.reference_moved_by_cols(name, source.start.col));
            if let Some(part) = stranded {
                return Err(MoveError::Unsupported(Error::InvalidOperation(format!(
                    "{part} references cells this move would relocate, and it cannot be rewritten"
                ))));
            }
        }
        move_range_ops(&self.model, sheet, source, target, budget)
    }

    /// a move writes the cells it changes as plain values and formulas, and
    /// none where a moved cell equals what it lands on, so what the graph holds
    /// as answers has to be told where every formula in `source` went.
    fn moved_answers(
        &self,
        moved: SheetId,
        source: CellRange,
        target: CellRange,
        ops: &[Op],
    ) -> Vec<MovedAnswer> {
        if self.graph.is_none() {
            return Vec::new();
        }
        let written: HashMap<_, _> = ops
            .iter()
            .filter_map(|op| match op {
                Op::SetCell { sheet, at, cell } => Some(((*sheet, *at), cell.formula.as_deref()?)),
                _ => None,
            })
            .collect();
        let mut moves: Vec<_> = written
            .iter()
            .filter(|((sheet, at), _)| *sheet != moved || !target.contains(*at))
            .map(|(&(sheet, at), formula)| (sheet, at, at, (*formula).to_owned()))
            .collect();
        let cells = self.model.sheet(moved).into_iter();
        moves.extend(
            cells
                .flat_map(|cells| cells.cells_in_range(source))
                .filter_map(|(from, cell)| {
                    let stored = cell.formula.as_deref()?;
                    let to = CellRef::new(
                        from.row - source.start.row + target.start.row,
                        from.col - source.start.col + target.start.col,
                    );
                    let formula = written.get(&(moved, to)).copied().unwrap_or(stored);
                    Some((moved, from, to, formula.to_owned()))
                }),
        );
        moves
    }

    fn graph_with_moved_answers(&self, moved_answers: &[MovedAnswer]) -> Option<DepGraph> {
        self.graph.as_ref().map(|previous| {
            let graph = DepGraph::build(&self.model);
            graph.adopt_unevaluated(previous);
            graph.carry_answers(moved_answers);
            graph
        })
    }

    /// Applies `ops` as one undoable edit. A `SetCell` whose formula text is
    /// new for its cell, compared with the cell as the earlier ops leave it,
    /// is entered as typed text is ([`entered_formula`]): a control character
    /// in a text literal is written as `CHAR(n)`. [`Workbook::move_range`] and a
    /// paste with `copyFrom` carry opened formulas as they are.
    pub fn apply_ops(
        &mut self,
        ops: Vec<Op>,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.apply_ops_marked(
            ops,
            options,
            FormulaEntry::Introduced,
            &[],
            false,
            &mut |_| {},
        )
    }

    /// [`Workbook::apply_ops`] with its stages timed by `now`.
    pub fn apply_ops_profiled(
        &mut self,
        ops: Vec<Op>,
        options: CalculationOptions,
        now: &mut impl FnMut() -> f64,
    ) -> Result<(MutationResult, EditProfile)> {
        profiled(now, |mark| {
            self.apply_ops_marked(ops, options, FormulaEntry::Introduced, &[], false, mark)
        })
    }

    /// [`Workbook::apply_ops`] for ops the workbook builds itself to move or
    /// restyle what it already holds, whose formula text is carried unchecked.
    fn apply_carried_ops(
        &mut self,
        ops: Vec<Op>,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.apply_ops_marked(ops, options, FormulaEntry::Carried, &[], false, &mut |_| {})
    }

    fn apply_ops_marked(
        &mut self,
        mut ops: Vec<Op>,
        options: CalculationOptions,
        entry: FormulaEntry,
        moved_answers: &[MovedAnswer],
        allow_protected: bool,
        mark: &mut dyn FnMut(EditStage),
    ) -> Result<MutationResult> {
        if ops.is_empty() {
            return Ok(MutationResult::default());
        }
        self.check_ops_available(&ops)?;
        let preview = self.with_staged_model(WorkbookModel::clone);
        let StagedOps {
            apply,
            origins,
            axes,
            auxiliary_changed,
        } = self.stage_ops(&mut ops, entry, preview, allow_protected)?;
        let mut staged = apply;
        let model = &mut staged.model;
        if !auxiliary_changed
            && self.with_staged_model(|baseline| *baseline == *model)
            && !(entry == FormulaEntry::Carried && self.writes_pictures(&ops))
        {
            if axes != self.preserved.axes || origins != self.preserved.origins {
                self.validate_alternate_projection(&self.model, &origins, &axes)?;
            }
            if self.is_collaborative() {
                let dimensions = dimension_changes(&ops);
                if !dimensions.is_empty() {
                    for &index in dimensions.keys() {
                        let prior = &self.model.sheets[index];
                        let sheet = &mut model.sheets[index];
                        sheet
                            .hidden_row_heights
                            .clone_from(&prior.hidden_row_heights);
                        sheet.hidden_col_widths.clone_from(&prior.hidden_col_widths);
                    }
                    let mut batch = xlsx_ops::InPlaceBatch::without_inverse(model);
                    for op in &ops {
                        batch.apply(op)?;
                    }
                    let mut candidate = self
                        .needs_alternate_preview_in(&origins)
                        .then(|| self.model.clone());
                    let target = candidate.as_mut().unwrap_or(&mut self.model);
                    for (index, changes) in dimensions {
                        adopt_authored_sizes(
                            &mut target.sheets[index],
                            AuthoredDimensions {
                                sizes: HiddenSizes::take(&mut model.sheets[index]),
                                changes,
                            },
                        );
                    }
                    if let Some(candidate) = candidate {
                        self.validate_alternate_projection(&candidate, &origins, &axes)?;
                        self.model = candidate;
                    }
                }
            }
            return Ok(MutationResult::default());
        }
        mark(EditStage::Validated);
        let prepared = self.prepare_ops(ops, staged, options, moved_answers)?;
        self.commit_ops(prepared, options, moved_answers, false, mark)
    }

    fn check_ops_available(&self, ops: &[Op]) -> Result<()> {
        for op in ops {
            xlsx_ops::ensure_op_available(op)?;
        }
        if self.is_collaborative() {
            refuse_collaborative_structure(ops, self.model.sheets.len())?;
        }
        Ok(())
    }

    fn stage_ops(
        &self,
        ops: &mut Vec<Op>,
        entry: FormulaEntry,
        mut preview: WorkbookModel,
        allow_protected: bool,
    ) -> Result<StagedOps> {
        let mut origins = self.preserved.origins.clone();
        let mut axes = self.preserved.axes.clone();
        let mut drawings_move = false;
        let alone = ops.len() == 1;
        let mut taken = false;
        let mut refused_before = false;
        let mut rewrote_table_names = false;
        let mut names = self.sheet_names();
        let mut file_rules = FileRules::default();
        let defined = DefinedFunctionNames::for_locale(&preview.defined_names, None);
        let mut filled = Vec::new();
        let mut batch = xlsx_ops::InPlaceBatch::new(&mut preview);
        for (index, op) in ops.iter_mut().enumerate() {
            keep_stored_formula(&mut batch, &defined, op);
            pictures::stand_photo(op);
            if entry == FormulaEntry::Introduced
                && let Op::SetCell { sheet, at, cell } = op
                && cell.formula.as_deref() != stored_formula(batch.workbook(), *sheet, *at)
            {
                cell.formula = entered_formula(batch.workbook(), *sheet, *at, cell.formula.take())?;
            }
            let staged = batch.workbook();
            if let Some(sheet) = worksheet_edit_target(op) {
                self.ensure_worksheet_sheet_in(staged, &origins, sheet)?;
            }
            if !allow_protected {
                self.ensure_structure_allowed(staged, &origins, op)?;
            }
            self.ensure_references_stay_valid(&names, op)?;
            refuse_created_table_shift(staged, op)?;
            self.ensure_table_formulas_stay(staged, op)?;
            self.ensure_data_tables_stay(staged, op)?;
            drawings_move |= self.ensure_drawings_follow(staged, &origins, &axes, op)?;

            self.ensure_move_keeps_inline_text(&origins, op)?;
            self.ensure_table_header_write(staged, &origins, op)?;
            validate_op(staged, op)?;
            self.validate_picture_target(staged, &origins, &axes, op)?;
            validate_insert_capacity(staged, op)?;
            // a row or column edit writes no formula, so the answer to the one before it still holds
            let tracks = edited_tracks_sheet(op).filter(|_| !taken);
            let refused = tracks.and_then(|_| refused_row_edits(staged));
            taken = edited_tracks_sheet(op).is_some() && refused.is_none();
            if refused.is_some() && !alone {
                return Err(Error::InvalidOperation(STEP_OF_ITS_OWN.to_owned()));
            }
            if refused.is_some()
                && let Some((sheet, cell)) =
                    array_cut_by(staged, op).or_else(|| blocked_array(staged, op))
            {
                return Err(OpError::FormulaNotRewritable { sheet, cell }.into());
            }
            refused_before |= refused.is_some();
            let read = |sheet| self.file_data_validations(staged, sheet, &origins, &axes);
            if let Some(taken) = file_rules.taken_over(staged, op, read)? {
                *op = taken;
            }
            batch.apply_with_inverse(op, |inverse| {
                rewrote_table_names |= matches!(op, Op::SetCell { .. })
                    && inverse.iter().any(|op| {
                        matches!(
                            op,
                            Op::RestoreTableColumn { defined_names, .. }
                                if !defined_names.is_empty()
                        )
                    });
            })?;
            match *op {
                Op::AddSheet { index, .. } => {
                    origins.insert(index, None);
                    axes.insert(index.min(axes.len()), None);
                }
                Op::RemoveSheet { index } => {
                    origins.remove(index);
                    if index < axes.len() {
                        axes.remove(index);
                    }
                }
                Op::MoveSheet { from, to } => {
                    let origin = origins.remove(from);
                    origins.insert(to, origin);
                    if from < axes.len() {
                        let moved = axes.remove(from);
                        axes.insert(to.min(axes.len()), moved);
                    }
                }
                Op::InsertRows { sheet, at, count }
                | Op::DeleteRows { sheet, at, count }
                | Op::InsertCols { sheet, at, count }
                | Op::DeleteCols { sheet, at, count } => {
                    if let Some(Some(sheet_axes)) = axes.get_mut(sheet.0 as usize) {
                        let map = if matches!(op, Op::InsertRows { .. } | Op::DeleteRows { .. }) {
                            &mut sheet_axes.rows
                        } else {
                            &mut sheet_axes.cols
                        };
                        if matches!(op, Op::InsertRows { .. } | Op::InsertCols { .. }) {
                            map.insert(at, count);
                        } else {
                            map.delete(at, count);
                        }
                    }
                }
                Op::MoveRows {
                    sheet,
                    row,
                    count,
                    before,
                } => {
                    if let Some(Some(axes)) = axes.get_mut(sheet.0 as usize) {
                        axes.rows.move_block(row, count, before);
                    }
                }
                Op::MoveCols {
                    sheet,
                    col,
                    count,
                    before,
                } => {
                    if let Some(Some(axes)) = axes.get_mut(sheet.0 as usize) {
                        axes.cols.move_block(col, count, before);
                    }
                }
                _ => {}
            }
            rename_sheet_view(&mut names, op);
            if entry == FormulaEntry::Introduced {
                let cells = crate::table_rows::column_formulas(batch.workbook(), op);
                for cell in &cells {
                    batch.apply(cell)?;
                }
                if !cells.is_empty() {
                    filled.push((index + 1, cells));
                }
            }
        }
        let inverse = batch.finish();
        for (index, cells) in filled.into_iter().rev() {
            ops.splice(index..index, cells);
        }
        self.settle_pictures(&mut preview, &origins, &axes);
        validate_model_sheets(&preview)?;
        validate_shared_drawings(&preview)?;
        self.ensure_charts_follow(&preview, &inverse)?;
        self.ensure_preserved_fragments_follow(&preview, &origins)?;
        let annotations_move = self.ensure_annotations_follow(&preview, &origins, &axes)?;
        let scales_move =
            crate::conditional::color_scales_move(&preview, &self.preserved.axes, &axes);
        if self.is_collaborative() {
            refuse_rule_growth(&self.model, &preview)?;
        }
        if preview.defined_names != self.model.defined_names
            && let Some(package) = &self.source_package
            && let Err(error) = package.validate_defined_name_edits(&preview, &origins)
        {
            return Err(if rewrote_table_names {
                xlsx_ops::OpError::TableHeaderUnsupported(error.to_string()).into()
            } else {
                error
            });
        }
        let proposals_changed = self
            .rebased_proposals(ops)
            .is_some_and(|proposals| proposals != self.proposals.list());
        Ok(StagedOps {
            apply: StagedApply {
                refused_before,
                ..StagedApply::new(preview, inverse)
            },
            origins,
            axes,
            auxiliary_changed: proposals_changed
                || drawings_move
                || annotations_move
                || scales_move,
        })
    }

    fn prepare_ops(
        &self,
        ops: Vec<Op>,
        staged: StagedApply,
        options: CalculationOptions,
        moved_answers: &[MovedAnswer],
    ) -> Result<PreparedOps> {
        // replicas holding stale results converge only through the full
        // recalculation every one of them runs on each exchange
        let scope = if self.is_collaborative() {
            CalculationScope::Full
        } else {
            CalculationScope::of(&self.model, &ops)
        };
        let reached = reached_sheets(&ops);
        let active_sheet = self.active_sheet_after_ops(&ops, self.active_sheet);
        let surviving_neighbor = if active_sheet.is_none() {
            self.visible_sheet_candidates(self.active_sheet.0 as usize)
                .find_map(|candidate| self.active_sheet_after_ops(&ops, SheetId(candidate as u32)))
        } else {
            None
        };
        let rewritten = rewritten_formulas(&staged.inverse);
        let mut prepared =
            self.prepare_commit(ops, staged, SyncOrigin::User, CommitHistory::Separate, None)?;
        let inputs = CalculationInputs::of(&self.model, &reached);
        let scope = scope.confirmed(&inputs, &prepared.model);
        let staged_calculation =
            if scope != CalculationScope::Kept && self.needs_alternate_preview() {
                let previous = self.graph_with_moved_answers(moved_answers);
                if let Some(graph) = &previous {
                    Self::rebase_graph_answers(graph, &self.sheet_names(), &prepared.ops);
                }
                match (scope, previous) {
                    (CalculationScope::Renamed, Some(mut graph)) => {
                        let seeds = graph.rename_sheets(&prepared.model, &rewritten);
                        let (recalc, recomputed) = recalc_after_with_recomputed(
                            &mut prepared.model,
                            &mut graph,
                            &seeds,
                            options.now_serial,
                            self.rand_seed,
                        );
                        let result = self.renamed_calculation_result(&recalc, recomputed);
                        Some((graph, recalc, Some(result)))
                    }
                    (_, previous) => {
                        let (graph, recalc) = rebuild_and_recalc_all_after(
                            &mut prepared.model,
                            previous.as_ref(),
                            options.now_serial,
                            self.rand_seed,
                        );
                        Some((graph, recalc, None))
                    }
                }
            } else {
                None
            };
        Ok(PreparedOps {
            commit: prepared,
            active_sheet: active_sheet.or(surviving_neighbor),
            active_sheet_history: active_sheet.is_none().then_some(self.active_sheet),
            scope,
            rewritten,
            staged_calculation,
        })
    }

    fn commit_ops(
        &mut self,
        prepared: PreparedOps,
        options: CalculationOptions,
        moved_answers: &[MovedAnswer],
        record_pair: bool,
        mark: &mut dyn FnMut(EditStage),
    ) -> Result<MutationResult> {
        let PreparedOps {
            commit,
            active_sheet,
            active_sheet_history,
            scope,
            rewritten,
            staged_calculation,
        } = prepared;
        let update = self.commit_prepared(commit)?;
        self.restore_active_sheet(active_sheet);
        if let Some(before) = active_sheet_history
            && let Some(history) = self.preserved_undo.last_mut()
        {
            history.active_sheet = Some(ActiveSheetHistory {
                before,
                after: self.active_sheet,
                recorded: record_pair.then_some((before, self.active_sheet)),
            });
        }
        mark(EditStage::Applied);
        let result = match staged_calculation {
            Some((graph, recalc, Some(result))) => {
                self.bump_model_epoch_keeping_results();
                self.dirty_geometry_cells(&recalc.changed);
                self.graph = Some(graph);
                self.mark_graph_current();
                self.last_calculation = result.clone();
                self.calculated_now = options.now_serial;
                result
            }
            Some((graph, recalc, None)) => self.adopt_calculated_preview(graph, &recalc, options),
            None => {
                if !moved_answers.is_empty()
                    && let Some(graph) = &self.graph
                {
                    graph.carry_answers(moved_answers);
                }
                self.recalculate_scope(scope, &rewritten, options)
            }
        };
        mark(EditStage::Recalculated);
        self.publish(update);
        Ok(MutationResult {
            applied: true,
            changed: result.changed,
            cycle_cells: result.cycle_cells,
            limited_cells: result.limited_cells,
        })
    }

    /// A recalculation that moves any value moves [`Workbook::version`] too, since values
    /// and display text can be guarded, as does one that changes what reads and structured
    /// exports report about results: the cells left in a cycle, at a limit or unevaluated,
    /// or, on the first calculation, formulas the file stored no `<v>` for. One that moves
    /// none of these leaves it. Such a recalculation also notifies observers with an empty
    /// [`UpdateOrigin::Recalculation`] event. It counts as an edit, so the next save writes
    /// the recalculated values. The recalculation at open does not: a save with no edit
    /// since open, while the active sheet is the one the file stores, returns the source
    /// file unchanged when its archive can be reused as read.
    pub fn recalculate_all(&mut self, options: CalculationOptions) -> CalculationResult {
        let result = self.recalculate(options);
        self.edited_since_open = true;
        result
    }

    fn recalculate(&mut self, options: CalculationOptions) -> CalculationResult {
        let first = !(self.edited_since_open || self.recalculated_since_open)
            && self.has_uncached_source_formulas();
        let before = calculation_status(&self.last_calculation);
        let result = self.rebuild_and_recalculate(options);
        if let Some(package) = &mut self.source_package {
            package.record_unchecked_calculation(&self.preserved.origins, &result.changed);
        }
        if !result.changed.is_empty() || first || calculation_status(&result) != before {
            self.committed_changes += 1;
            self.emit_update(UpdateEvent {
                update: Vec::new(),
                origin: UpdateOrigin::Recalculation,
            });
        }
        result
    }

    /// Reads criteria in the language an application shows formulas in, besides
    /// English, and recalculates where a formula may hold one. Answers the
    /// cells that changed.
    #[doc(hidden)]
    pub fn show_formulas_in(
        &mut self,
        locale: &str,
        options: CalculationOptions,
    ) -> Vec<CellAddress> {
        if self.read_criteria_in(locale) {
            return self.recalculate(options).changed;
        }
        if let Some(graph) = &self.graph {
            graph.computed_with_currency_of(&self.model);
        }
        Vec::new()
    }

    /// Asks every sheet of the file: an undo can bring a deleted one back.
    fn holds_alternate_cells(&self) -> bool {
        self.source_package.as_ref().is_some_and(|package| {
            (0..package.facts().source_sheet_count())
                .any(|sheet| package.sheet_has_alternate_content(sheet).unwrap_or(true))
        })
    }

    /// Whether a formula may hold a criterion that reads otherwise from now on.
    /// A workbook whose file holds cells in two versions keeps its language:
    /// other results would fit neither.
    fn read_criteria_in(&mut self, locale: &str) -> bool {
        let language = FormulaLocale::find(locale).map(FormulaLocale::language);
        if self.model.styles.application_language() != language && self.holds_alternate_cells() {
            return false;
        }
        let before = self.model.styles.text_language();
        show_formulas_in(&self.model.styles, Some(locale));
        let cells = self
            .model
            .sheets
            .iter()
            .flat_map(|sheet| sheet.iter_cells());
        let names = self.model.defined_names.iter();
        self.model.styles.text_language() != before
            && cells
                .filter_map(|(_, cell)| cell.formula.as_deref())
                .chain(names.map(|name| name.formula.as_str()))
                .any(xlsx_calc::functions::may_read_criteria)
    }

    pub fn can_undo(&self) -> bool {
        if self.is_collaborative() {
            self.built_authority().can_undo()
        } else {
            self.undo.can_undo()
        }
    }

    pub fn can_redo(&self) -> bool {
        if self.is_collaborative() {
            self.built_authority().can_redo()
        } else {
            self.undo.can_redo()
        }
    }

    pub fn history_state(&self) -> HistoryState {
        if self.is_collaborative() {
            let authority = self.built_authority();
            return HistoryState {
                can_undo: authority.can_undo(),
                can_redo: authority.can_redo(),
                undo_depth: authority.undo_depth(),
                redo_depth: authority.redo_depth(),
            };
        }
        HistoryState {
            can_undo: self.undo.can_undo(),
            can_redo: self.undo.can_redo(),
            undo_depth: self.undo.undo_depth(),
            redo_depth: self.undo.redo_depth(),
        }
    }

    pub fn undo(&mut self, options: CalculationOptions) -> Result<MutationResult> {
        if self.is_collaborative() {
            return self.collaborative_history_step(options, false);
        }
        let names_before = self.sheet_names();
        let Some(ops) = self.undo.next_undo().map(<[Op]>::to_vec) else {
            return Ok(MutationResult::default());
        };
        ensure_open(self.preserved_undo.last())?;
        let step = self.preserved_undo.last();
        let refused_before = step.is_some_and(|step| step.refused_before);
        self.ensure_shifts_history(&ops, refused_before)?;
        self.ensure_table_header_history(
            &ops,
            self.preserved_undo.last().map(|entry| &entry.before),
        )?;
        let mut active_sheet = self.active_sheet_after_ops(&ops, self.active_sheet);
        let scope = CalculationScope::of(&self.model, &ops);
        let (arrays, calculated) = self.make_room(&ops, self.preserved_undo.last(), options);
        let reached = reached_sheets(&ops);
        let before = (scope != CalculationScope::Full)
            .then(|| CalculationInputs::of(&self.model, &reached).into_owned());
        let preserved = self
            .preserved_undo
            .last()
            .map_or(&self.preserved, |history| &history.before);
        let alternate = self.needs_alternate_preview_in(&preserved.origins);
        let staged_calculation = if let Some(calculated) = calculated {
            if alternate {
                self.validate_alternate_preview(&calculated.0, preserved)?;
            }
            Some(calculated)
        } else if alternate {
            let mut preview = self.model.clone();
            let mut batch =
                xlsx_ops::InPlaceBatch::without_inverse(&mut preview).with_cell_restoration(true);
            for op in &ops {
                batch.apply(op)?;
            }
            let scope = before
                .as_ref()
                .map_or(scope, |inputs| scope.confirmed(inputs, &preview));
            let calculation = (scope != CalculationScope::Kept).then(|| {
                let previous = self.graph.as_ref().map(|previous| {
                    let graph = DepGraph::build(&self.model);
                    graph.adopt_unevaluated(previous);
                    Self::rebase_graph_answers(&graph, &names_before, &ops);
                    graph
                });
                rebuild_and_recalc_all_after(
                    &mut preview,
                    previous.as_ref(),
                    options.now_serial,
                    self.rand_seed,
                )
            });
            self.validate_alternate_preview(&preview, preserved)?;
            calculation.map(|(graph, recalc)| (preview, graph, recalc))
        } else {
            None
        };
        let deferred = self.defers_staging();
        let update = if deferred {
            self.defer_apply(&ops, SyncOrigin::Undo)?;
            None
        } else {
            let consumers = self.has_update_consumers();
            self.ensure_authority()?;
            self.authority
                .get_mut()?
                .apply_ops_with_update(&ops, SyncOrigin::Undo, &self.model.styles, consumers)
                .map_err(authority_error)?
        };
        let prior_styles = self.pre_edit_cell_styles(&ops);
        let delta = self.geometry_delta(&ops);
        let own_values = self.note_replayed(&ops, self.preserved_undo.last(), &delta);
        let rebased = self.rebased_proposals(&ops);
        own_values::clear(&arrays, &mut self.model);
        self.apply_model_history(deferred, |undo, model| undo.undo(model))
            .inspect_err(|_| own_values::put_back(&arrays, &mut self.model))?;
        self.rebase_answers(&names_before, &ops);
        self.bump_model_epoch();
        self.queue_geometry_delta(delta);
        self.edited_since_open = true;
        self.update_sheet_info_cache(&ops, &prior_styles);
        if let Some(mut history) = self.preserved_undo.pop() {
            history.own_values = own_values;
            self.restore_rebased_proposals(
                rebased,
                &history.proposals_before,
                &mut history.proposals_after,
            );
            if history.proposals_after.is_some() {
                history.proposals_before = Some(self.proposals.list().to_vec());
            }
            self.preserved = history.before.clone();
            self.forget_written(&history.written);
            if let Some(active) = &mut history.active_sheet {
                active.after = self.active_sheet;
                let fallback = active.recorded.map(|pair| pair.0).or(active_sheet);
                active_sheet = self.history_sheet(active.before, fallback);
            }
            self.preserved_redo.push(history);
        } else {
            self.adopt_rebased_proposals(rebased);
            self.apply_preserved_state_ops(&names_before, &ops);
        }
        self.restore_active_sheet(active_sheet);
        let scope = match before {
            Some(before) => scope.confirmed(&before, &self.model),
            None => CalculationScope::Full,
        };
        let rewritten = rewritten_formulas(self.undo.next_redo().unwrap_or_default());
        let result = match staged_calculation {
            Some((model, graph, recalc)) => {
                self.model = model;
                self.adopt_calculated_preview(graph, &recalc, options)
            }
            None => self.recalculate_scope(scope, &rewritten, options),
        };
        self.settle_restored_pictures();
        self.publish(update);
        Ok(MutationResult {
            applied: true,
            changed: result.changed,
            cycle_cells: result.cycle_cells,
            limited_cells: result.limited_cells,
        })
    }

    pub fn redo(&mut self, options: CalculationOptions) -> Result<MutationResult> {
        if self.is_collaborative() {
            return self.collaborative_history_step(options, true);
        }
        let names_before = self.sheet_names();
        let Some(ops) = self.undo.next_redo().map(<[Op]>::to_vec) else {
            return Ok(MutationResult::default());
        };
        ensure_open(self.preserved_redo.last())?;
        let step = self.preserved_redo.last();
        let refused_before = step.is_some_and(|step| step.refused_before);
        self.ensure_shifts_history(&ops, refused_before)?;
        self.ensure_table_header_history(
            &ops,
            self.preserved_redo.last().map(|entry| &entry.after),
        )?;
        let mut active_sheet = self.active_sheet_after_ops(&ops, self.active_sheet);
        let scope = CalculationScope::of(&self.model, &ops);
        let (arrays, calculated) = self.make_room(&ops, self.preserved_redo.last(), options);
        let reached = reached_sheets(&ops);
        let before = (scope != CalculationScope::Full)
            .then(|| CalculationInputs::of(&self.model, &reached).into_owned());
        let preserved = self
            .preserved_redo
            .last()
            .map_or(&self.preserved, |history| &history.after);
        let alternate = self.needs_alternate_preview_in(&preserved.origins);
        let staged_calculation = if let Some(calculated) = calculated {
            if alternate {
                self.validate_alternate_preview(&calculated.0, preserved)?;
            }
            Some(calculated)
        } else if alternate {
            let mut preview = self.model.clone();
            let mut batch =
                xlsx_ops::InPlaceBatch::without_inverse(&mut preview).with_cell_restoration(true);
            for op in &ops {
                batch.apply(op)?;
            }
            let scope = before
                .as_ref()
                .map_or(scope, |inputs| scope.confirmed(inputs, &preview));
            let calculation = (scope != CalculationScope::Kept).then(|| {
                let previous = self.graph.as_ref().map(|previous| {
                    let graph = DepGraph::build(&self.model);
                    graph.adopt_unevaluated(previous);
                    Self::rebase_graph_answers(&graph, &names_before, &ops);
                    graph
                });
                rebuild_and_recalc_all_after(
                    &mut preview,
                    previous.as_ref(),
                    options.now_serial,
                    self.rand_seed,
                )
            });
            self.validate_alternate_preview(&preview, preserved)?;
            calculation.map(|(graph, recalc)| (preview, graph, recalc))
        } else {
            None
        };
        let deferred = self.defers_staging();
        let update = if deferred {
            self.defer_apply(&ops, SyncOrigin::Redo)?;
            None
        } else {
            let consumers = self.has_update_consumers();
            self.ensure_authority()?;
            self.authority
                .get_mut()?
                .apply_ops_with_update(&ops, SyncOrigin::Redo, &self.model.styles, consumers)
                .map_err(authority_error)?
        };
        let prior_styles = self.pre_edit_cell_styles(&ops);
        let delta = self.geometry_delta(&ops);
        let own_values = self.note_replayed(&ops, self.preserved_redo.last(), &delta);
        let rebased = self.rebased_proposals(&ops);
        own_values::clear(&arrays, &mut self.model);
        self.apply_model_history(deferred, |undo, model| undo.redo(model))
            .inspect_err(|_| own_values::put_back(&arrays, &mut self.model))?;
        self.rebase_answers(&names_before, &ops);
        self.bump_model_epoch();
        self.queue_geometry_delta(delta);
        self.edited_since_open = true;
        self.update_sheet_info_cache(&ops, &prior_styles);
        if let Some(mut history) = self.preserved_redo.pop() {
            history.own_values = own_values;
            self.restore_rebased_proposals(
                rebased,
                &history.proposals_after,
                &mut history.proposals_before,
            );
            if history.proposals_before.is_some() {
                history.proposals_after = Some(self.proposals.list().to_vec());
            }
            self.preserved = history.after.clone();
            self.remember_written(&mut history.written);
            if let Some(active) = &mut history.active_sheet {
                active.before = self.active_sheet;
                let choice = active_sheet.unwrap_or(active.after);
                let fallback = active.recorded.map(|pair| pair.1).or(active_sheet);
                active_sheet = self.history_sheet(choice, fallback);
            }
            self.preserved_undo.push(history);
        } else {
            self.adopt_rebased_proposals(rebased);
            self.apply_preserved_state_ops(&names_before, &ops);
        }
        self.restore_active_sheet(active_sheet);
        let scope = match before {
            Some(before) => scope.confirmed(&before, &self.model),
            None => CalculationScope::Full,
        };
        let rewritten = rewritten_formulas(self.undo.next_undo().unwrap_or_default());
        let result = match staged_calculation {
            Some((model, graph, recalc)) => {
                self.model = model;
                self.adopt_calculated_preview(graph, &recalc, options)
            }
            None => self.recalculate_scope(scope, &rewritten, options),
        };
        self.settle_restored_pictures();
        self.publish(update);
        Ok(MutationResult {
            applied: true,
            changed: result.changed,
            cycle_cells: result.cycle_cells,
            limited_cells: result.limited_cells,
        })
    }

    /// A history step moves the shared document before anyone can see what it
    /// produced, so a rejected result has to put that document back. Leaving it
    /// advanced would publish a step the workbook itself refused: peers would
    /// stage later updates onto state this replica does not hold.
    fn collaborative_history_step(
        &mut self,
        options: CalculationOptions,
        redo: bool,
    ) -> Result<MutationResult> {
        if self.needs_alternate_preview() {
            let mut candidate = self.authority()?.fork_history().map_err(authority_error)?;
            let history = match if redo {
                candidate.redo()
            } else {
                candidate.undo()
            } {
                Ok(history) => history,
                Err(AuthorityError::UndoRefused) => {
                    self.authority = AuthoritySlot::built(candidate);
                    return Err(Error::CollaborativeUndoRefused);
                }
                Err(error) => return Err(authority_error(error)),
            };
            return self.apply_collaborative_history(history, options, Some(candidate));
        }
        let authority = self.authority.get_mut()?;
        let checkpoint = authority.checkpoint();
        let stepped = if redo {
            authority.redo()
        } else {
            authority.undo()
        };
        let outcome = match stepped {
            Ok(history) => self.apply_collaborative_history(history, options, None),
            Err(AuthorityError::UndoRefused) => return Err(Error::CollaborativeUndoRefused),
            Err(error) => Err(authority_error(error)),
        };
        match outcome {
            Ok(result) => Ok(result),
            Err(error) => {
                self.authority
                    .get_mut()?
                    .restore(checkpoint)
                    .map_err(authority_error)?;
                Err(error)
            }
        }
    }

    fn apply_collaborative_history(
        &mut self,
        history: Option<HistoryUpdate>,
        options: CalculationOptions,
        candidate: Option<WorkbookAuthority>,
    ) -> Result<MutationResult> {
        let Some(history) = history else {
            if let Some(candidate) = candidate {
                self.authority = AuthoritySlot::built(candidate);
            }
            return Ok(MutationResult::default());
        };
        let structure = match &self.mode {
            WorkbookMode::Collaborative { structure } => structure,
            WorkbookMode::Standalone => return Err(Error::NotCollaborative),
        };
        if !structure.allows_transition(&history.structure) {
            return Err(Error::CollaborativeStructureChanged);
        }
        let previous_generation = structure.generation();
        let new_structure = history.structure;
        let previous_keys = structure.sheet_keys.clone();
        let before = self.with_staged_model(WorkbookModel::clone);
        let mut restored = history.model;
        retain_array_formulas(&self.model, &mut restored);
        let mut derived_hidden_sizes = false;
        let staged_calculation = if let Some(candidate) = candidate {
            let (graph, recalc) = rebuild_and_recalc_all_after(
                &mut restored,
                self.graph.as_ref(),
                options.now_serial,
                self.rand_seed,
            );
            derived_hidden_sizes =
                self.prepare_alternate_replay(&mut restored, &previous_keys, &new_structure)?;
            self.authority = AuthoritySlot::built(candidate);
            Some((graph, recalc))
        } else {
            None
        };
        if !derived_hidden_sizes {
            self.derive_replica_hidden_sizes(&mut restored, &new_structure, None);
        }
        self.install_model(restored)?;
        self.rebase_sheet_positions(&previous_keys, &new_structure.sheet_keys);
        self.preserved
            .forget_after_replay(Some(previous_generation), new_structure.generation());
        self.mode = WorkbookMode::Collaborative {
            structure: Box::new(new_structure),
        };
        self.invalidate_sheet_info();
        self.edited_since_open = true;
        let result = match staged_calculation {
            Some((graph, recalc)) => self.adopt_calculated_preview(graph, &recalc, options),
            None => self.rebuild_and_recalculate(options),
        };
        let changed = changed_cells_between(&before, &self.model);
        self.publish(Some(history.update));
        Ok(MutationResult {
            applied: true,
            changed,
            cycle_cells: result.cycle_cells,
            limited_cells: result.limited_cells,
        })
    }

    pub fn propose(
        &mut self,
        request: ProposalRequest,
        options: CalculationOptions,
    ) -> Result<Proposal> {
        let mut preview = self.model.clone();
        let names = DefinedFunctionNames::for_locale(&preview.defined_names, None);
        for edit in &request.edits {
            self.validate_target(edit.sheet, edit.cell)?;
            self.ensure_cells_writable(edit.sheet, [edit.cell], ProtectedSheets::Refuse)?;
            if edit.number_format.is_some() {
                self.ensure_cells_formattable(edit.sheet, ProtectedSheets::Refuse)?;
            }
            let (mut state, format) = edit_cell_state(
                &preview,
                &names,
                edit.sheet,
                edit.cell,
                &edit.input,
                options.now_serial,
            );
            state.formula = entered_formula(&preview, edit.sheet, edit.cell, state.formula)?;
            let header =
                xlsx_ops::table_header_at(&preview.tables, edit.sheet, edit.cell).is_some();
            validate_cell_input_state(&state, header)?;
            if format.is_some()
                || !cell_write_is_unchanged(&preview, edit.sheet, edit.cell, &state)?
            {
                let op = Op::SetCell {
                    sheet: edit.sheet,
                    at: edit.cell,
                    cell: state,
                };
                self.ensure_table_header_write(&preview, &self.preserved.origins, &op)?;
                xlsx_ops::apply_in_place(&mut preview, &op)?;
            }
            if let Some(format) = format {
                xlsx_ops::apply_in_place(&mut preview, &format)?;
            }
            if let Some(format) = &edit.number_format {
                apply_proposed_number_format(&mut preview, edit.sheet, edit.cell, format)?;
            }
        }
        rebuild_and_recalc_all_with_seed(&mut preview, options.now_serial, self.rand_seed);
        self.validate_alternate_preview(&preview, &self.preserved)?;

        let mut edits = Vec::with_capacity(request.edits.len());
        for edit in request.edits {
            edits.push(ProposedEdit {
                sheet: edit.sheet.0,
                row: edit.cell.row,
                col: edit.cell.col,
                input: edit.input,
                old_state: current_cell_state(&self.model, edit.sheet, edit.cell),
                number_format: edit.number_format,
                a1: edit.cell.to_a1(),
                old_text: display_text_at(&self.model, edit.sheet, edit.cell)?,
                new_text: display_text_at(&preview, edit.sheet, edit.cell)?,
                stale: None,
            });
        }
        let ghosts = proposal_ghosts(&self.model, &preview, &edits)?;
        let proposal = Proposal {
            id: self.proposals.next_id(),
            agent_id: request.agent_id,
            note: request.note,
            edits,
            ghosts,
        };
        self.proposals.add(proposal.clone());
        Ok(proposal)
    }

    pub fn proposals(&self) -> &[Proposal] {
        self.proposals.list()
    }

    /// Whether this pending edit's target moved, so a plain accept refuses it. A changed
    /// dependency of the target is only found at accept.
    pub fn proposal_edit_is_stale(&self, edit: &ProposedEdit) -> bool {
        proposal_edit_is_stale(&self.model, edit)
    }

    pub fn accept_proposal(
        &mut self,
        id: &str,
        force: bool,
        options: CalculationOptions,
    ) -> Result<ProposalAcceptance> {
        let proposal = self.pending_proposal(id)?;
        if proposal.edits.is_empty() {
            self.proposals.remove(id);
            return Ok(ProposalAcceptance {
                proposal_id: id.to_string(),
                mutation: MutationResult::default(),
            });
        }
        self.refuse_stale_proposal(&proposal, force)?;
        let mut preview = self.with_staged_model(WorkbookModel::clone);
        let StagedProposal {
            touched,
            ops,
            inverses: per_op,
            rewritten,
        } = self.stage_proposal(&proposal, &mut preview, options)?;
        if ops.is_empty()
            || self.with_staged_model(|model| models_semantically_equal(&preview, model))
        {
            self.proposals.remove(id);
            return Ok(ProposalAcceptance {
                proposal_id: id.to_string(),
                mutation: MutationResult::default(),
            });
        }
        if !force && let Some(refreshed) = self.moved_results(&proposal, &preview, options)? {
            let targets = proposal_targets(&refreshed);
            *self.proposals.get_mut(id).expect("proposal exists") = refreshed;
            return Err(Error::StaleProposal(targets));
        }
        let prepared = self.prepare_proposal_commit(preview, ops, per_op)?;
        let styles_changed = prepared.model.styles != self.model.styles;
        if self.needs_cell_alternate_preview(
            touched.iter().map(|(sheet, ..)| *sheet),
            styles_changed,
        )? {
            let (mutation, update) =
                self.commit_precalculated_cells(prepared, &touched, options, false)?;
            for (sheet, cell) in rewritten {
                self.end_overwritten_pictures(sheet, cell, None, true);
            }
            self.proposals.remove(id);
            self.publish(update);
            return Ok(ProposalAcceptance {
                proposal_id: id.to_string(),
                mutation,
            });
        }
        self.ensure_graph();
        let keeps_graph = self.keeps_graph_current(&touched);
        let tables_changed =
            prepared.table_references_rewritten() || self.model.tables != prepared.model.tables;
        let update = self.commit_prepared(prepared)?;
        for (sheet, cell) in rewritten {
            self.end_overwritten_pictures(sheet, cell, None, true);
        }
        let seeds: Vec<_> = touched
            .iter()
            .map(|(sheet, cell, _)| (*sheet, *cell))
            .collect();
        let result = self.recalculate_cell_inputs(&touched, &seeds, tables_changed, options);
        let mutation = self.mutation_result(true, result, &seeds);
        self.calculated_now = options.now_serial;
        self.proposals.remove(id);
        self.publish(update);
        if keeps_graph {
            self.mark_graph_current();
        }
        Ok(ProposalAcceptance {
            proposal_id: id.to_string(),
            mutation,
        })
    }

    fn prepare_proposal_commit(
        &self,
        model: WorkbookModel,
        ops: Vec<Op>,
        inverses: Vec<Vec<Op>>,
    ) -> Result<PreparedCommit> {
        self.prepare_commit(
            ops,
            StagedApply::new(model, inverses.into_iter().rev().flatten().collect()),
            SyncOrigin::Agent,
            CommitHistory::Separate,
            None,
        )
    }

    pub fn reject_proposal(&mut self, id: &str) -> bool {
        self.proposals.remove(id)
    }

    fn prepare_print_sheet(
        &self,
        sheet: SheetId,
        sheet_ref: &Sheet,
        metrics: &PrintMetrics,
        pictures: Arc<Vec<SheetPicture>>,
    ) -> PrintSheet {
        let index = sheet.0 as usize;
        let source_row_rules = match (
            self.source_package.as_ref(),
            self.preserved.origins.get(index).copied().flatten(),
            self.preserved.axes.get(index).and_then(Option::as_ref),
        ) {
            (Some(PackageSlot::Present(package)), Some(origin), Some(axes)) => package
                .source_print_custom_rows(origin)
                .map(|(family, rows)| {
                    let custom = move |row| {
                        axes.rows
                            .source(row)
                            .is_some_and(|source| rows.contains(&source))
                    };
                    (family, custom)
                }),
            _ => None,
        };
        let fallback = source_row_rules.is_some().then(OnceLock::new);
        let geometry = GridGeometry::for_print_with_custom_rows(
            sheet_ref,
            &self.model.styles,
            metrics,
            source_row_rules,
        );
        PrintSheet {
            geometry,
            fallback,
            pictures,
        }
    }

    /// Prints one range without changing workbook data or viewport state.
    pub fn print_display_list(
        &self,
        sheet: SheetId,
        range: CellRange,
        metrics: &PrintMetrics,
        gridlines: bool,
    ) -> Result<DisplayList> {
        self.print_range(
            sheet,
            range,
            metrics,
            gridlines,
            None,
            &mut Default::default(),
        )
    }

    fn print_range(
        &self,
        sheet: SheetId,
        range: CellRange,
        metrics: &PrintMetrics,
        gridlines: bool,
        plan: Option<(&PrintSheet, &xlsx_parse::SheetPageSetup)>,
        band: &mut xlsx_render::print_spill::Band<'_>,
    ) -> Result<DisplayList> {
        validate_cell_ref(range.start)?;
        validate_cell_ref(range.end)?;
        if range.start.row > range.end.row || range.start.col > range.end.col || !metrics.is_valid()
        {
            return Err(Error::InvalidViewport);
        }
        let sheet_ref = self.sheet(sheet)?;
        let standalone;
        let prepared = match plan {
            Some((prepared, _)) => prepared,
            None => {
                standalone =
                    self.prepare_print_sheet(sheet, sheet_ref, metrics, self.sheet_pictures(sheet));
                &standalone
            }
        };
        let print_viewport = |geometry: &GridGeometry| -> Result<Viewport> {
            let x = geometry.col_x(range.start.col);
            let y = geometry.row_y(range.start.row);
            let viewport = Viewport {
                x,
                y,
                width: geometry.col_x(range.end.col + 1) - x,
                height: geometry.row_y(range.end.row + 1) - y,
            };
            validate_viewport(&viewport)?;
            let (rows, columns) = geometry.viewport_range(&viewport);
            validate_display_cells(
                visible_count(rows, |rows| sheet_ref.hidden_row_spans(rows)),
                visible_count(columns, |columns| sheet_ref.hidden_col_spans(columns)),
            )?;
            Ok(viewport)
        };
        let (geometry, viewport) = match (print_viewport(&prepared.geometry), &prepared.fallback) {
            (Err(_), Some(fallback)) => {
                let geometry = fallback.get_or_init(|| {
                    GridGeometry::for_print(sheet_ref, &self.model.styles, metrics)
                });
                (geometry, print_viewport(geometry)?)
            }
            (result, _) => (&prepared.geometry, result?),
        };
        let include_hidden_spans = plan.is_none();
        let mut frame = xlsx_render::print_spill::build_range(
            &self.model,
            sheet,
            &viewport,
            geometry,
            metrics,
            gridlines,
            include_hidden_spans,
            plan.map(|(_, setup)| setup),
            &prepared.pictures,
            self.text_runs_lookup(&|at: CellRef| self.painted_text_runs(sheet, at)),
            band,
            |chart| self.resolve_chart_space(&sheet_ref.name, chart),
            |rows, cols| {
                self.print_formats(
                    sheet,
                    sheet_ref,
                    rows,
                    cols,
                    &sheet_ref.merges,
                    plan.is_some(),
                )
            },
        )
        .map_err(Error::from)?;
        if gridlines {
            frame.width += 96.0 / metrics.dpi;
            frame.height += 96.0 / metrics.dpi;
        }
        Ok(frame)
    }

    fn print_formats(
        &self,
        sheet: SheetId,
        sheet_ref: &Sheet,
        rows: &[Range<u32>],
        cols: &[Range<u32>],
        merges: &[CellRange],
        pdf: bool,
    ) -> CellFormats {
        if sheet_ref.conditional_formats.is_empty() {
            return CellFormats::new();
        }
        let mut slot = self.print_cache.lock().unwrap_or_else(|e| e.into_inner());
        let cache = slot.get_or_insert_default();
        if !pdf
            && let Some(package) = &self.source_package
            && let Some(&Some(origin)) = self.preserved.origins.get(sheet.0 as usize)
            && *cache.suppress_formats.entry(origin).or_insert_with(|| {
                let setup = match package.materialized() {
                    Some(source) => source.source_sheet_page_setup(origin),
                    None => package
                        .facts()
                        .source_sheet_part(origin)
                        .and_then(|path| package.part_bytes(path))
                        .and_then(|bytes| xlsx_parse::parse_page_setup(&bytes)),
                };
                setup.is_none_or(|setup| setup.black_and_white || setup.draft)
            })
        {
            return CellFormats::new();
        }
        let mut effects = |rows: &[Range<u32>], cols: &[Range<u32>]| {
            self.conditional_effects_in(&mut cache.conditional, sheet, rows, cols, Budget::Complete)
                .0
        };
        let mut formats = effects(rows, cols);
        let first_visible = |runs: &[Range<u32>], start: u32, end: u32| {
            let i = runs.partition_point(|run| run.end <= start);
            runs.get(i)
                .map(|run| run.start.max(start))
                .filter(|&first| first <= end)
        };
        for merge in merges {
            let at = merge.start;
            if let Some(row) = first_visible(rows, at.row, merge.end.row)
                && let Some(col) = first_visible(cols, at.col, merge.end.col)
                && (row != at.row || col != at.col)
            {
                formats.extend(effects(
                    std::slice::from_ref(&(at.row..at.row + 1)),
                    std::slice::from_ref(&(at.col..at.col + 1)),
                ));
            }
        }
        formats
    }

    pub fn display_list(&self, viewport: &Viewport) -> Result<DisplayList> {
        self.display_list_for(self.active_sheet, viewport)
    }

    /// display list for `sheet` with ghost pairs for pending proposals; a
    /// proposal cell whose base drifted paints its committed text instead.
    pub fn display_list_for(&self, sheet: SheetId, viewport: &Viewport) -> Result<DisplayList> {
        self.display_list_within(
            sheet,
            viewport,
            Budget::Complete,
            &FormatConventions::default(),
        )
        .map(|(display_list, _)| display_list)
    }

    /// [`Self::display_list_for`] for a frame on screen, and how many visible
    /// cells its conditional formats left undecided: a frame spends one
    /// frame's budget and later frames decide the rest. Until then an
    /// undecided cell paints its result from before the last direct edit of
    /// one cell or recalculation when it has one, and no conditional format
    /// otherwise.
    pub fn display_list_frame_for(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
    ) -> Result<(DisplayList, u32)> {
        self.display_list_frame_with_separators(
            sheet,
            viewport,
            None,
            &FormatConventions::default(),
        )
    }

    /// [`Self::display_list_frame_for`] with the frame's conditional formats
    /// also stopped once `clock` passes [`crate::CONDITIONAL_FRAME_MS`].
    pub fn display_list_frame_timed(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
        clock: &dyn crate::FrameClock,
    ) -> Result<(DisplayList, u32)> {
        self.display_list_frame_with_separators(
            sheet,
            viewport,
            Some(clock),
            &FormatConventions::default(),
        )
    }

    #[doc(hidden)]
    pub fn display_list_frame_with_separators(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
        clock: Option<&dyn crate::FrameClock>,
        conventions: &FormatConventions,
    ) -> Result<(DisplayList, u32)> {
        self.display_list_within(sheet, viewport, Budget::Frame(clock), conventions)
    }

    fn display_list_within(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
        budget: Budget<'_>,
        conventions: &FormatConventions,
    ) -> Result<(DisplayList, u32)> {
        let sheet_ref = self.sheet(sheet)?;
        validate_viewport(viewport)?;
        let geometry = self.sheet_geometry(sheet)?;
        let mut ghosts: BTreeMap<(u32, u32), GhostEdit> = BTreeMap::new();
        for proposal in self.proposals.list() {
            let drifted: BTreeSet<_> = proposal
                .edits
                .iter()
                .filter_map(|edit| {
                    proposal_edit_is_stale(&self.model, edit)
                        .then_some((edit.sheet, edit.row, edit.col))
                })
                .collect();
            let direct: BTreeSet<_> = proposal
                .edits
                .iter()
                .map(|edit| (edit.sheet, edit.row, edit.col))
                .collect();
            for ghost in &proposal.ghosts {
                let address = (ghost.sheet, ghost.row, ghost.col);
                let is_direct = direct.contains(&address);
                if ghost.sheet != sheet.0
                    || drifted.contains(&address)
                    || (!is_direct && !drifted.is_empty())
                {
                    continue;
                }
                ghosts.insert(
                    (ghost.row, ghost.col),
                    GhostEdit {
                        row: ghost.row,
                        col: ghost.col,
                        old_text: ghost.old_text.clone(),
                        new_text: ghost.new_text.clone(),
                        alignment_value: ghost.alignment_value.clone(),
                    },
                );
            }
        }
        let ghosts: Vec<GhostEdit> = ghosts.into_values().collect();
        let owner = sheet_ref.name.clone();
        let mut pending = 0;
        let display_list = xlsx_render::build_frame_with_geometry(
            &self.model,
            sheet,
            viewport,
            &ghosts,
            &self.pictures_in_view(sheet, Some((&geometry, viewport))),
            |chart| self.resolve_chart_space(&owner, chart),
            None,
            Some(&geometry),
            Some(MAX_DISPLAY_CELLS),
            self.text_runs_lookup(&|at: CellRef| self.painted_text_runs(sheet, at)),
            conventions,
            |rows, cols| {
                let (formats, undecided) = self.conditional_effects(sheet, rows, cols, budget);
                pending = undecided;
                formats
            },
        )?;
        Ok((display_list, pending))
    }

    /// The chart under a viewport-local point on the active sheet, resolved
    /// from the same anchor geometry the display list is built from — no chart
    /// part is read.
    pub fn chart_at_point(
        &self,
        viewport: &Viewport,
        x: f32,
        y: f32,
    ) -> Result<Option<ChartRegion>> {
        self.chart_at_point_on(self.active_sheet, viewport, x, y)
    }

    pub fn chart_at_point_on(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
        x: f32,
        y: f32,
    ) -> Result<Option<ChartRegion>> {
        let geometry = self.sheet_geometry(sheet)?;
        let sheet_ref = self.sheet(sheet)?;
        validate_viewport(viewport)?;
        let viewport =
            display_viewport_with_geometry(sheet_ref, viewport, &geometry, MAX_DISPLAY_CELLS);
        let regions = chart_regions_with_geometry(sheet_ref, &geometry, &viewport)?;
        Ok(chart_at_point(&regions, x, y).cloned())
    }

    /// Slide the chart frame `frame` names — a `ChartRegion` id — by `dx`/`dy`
    /// content pixels, clamped to the grid. One undo step; the new anchor is
    /// written back on save.
    ///
    /// A frame is one element in one drawing part, and two sheets may both
    /// anchor it. Every sheet holding it is repinned together, or the save
    /// would refuse a drawing its sheets no longer agree on. The move is
    /// refused if any sheet holding the frame is protected.
    pub fn move_chart(
        &mut self,
        sheet: SheetId,
        frame: &str,
        dx: f32,
        dy: f32,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.move_chart_with_protection(sheet, frame, dx, dy, options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::move_chart`] under a [`ProtectedSheets`] policy.
    pub fn move_chart_with_protection(
        &mut self,
        sheet: SheetId,
        frame: &str,
        dx: f32,
        dy: f32,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        let sheet_ref = self.sheet(sheet)?;
        self.ensure_objects_movable(sheet, protection)?;
        let chart = sheet_ref
            .charts
            .iter()
            .find(|chart| chart.frame_id() == frame)
            .ok_or_else(|| chart_frame_not_found(frame))?;
        let geometry = self.sheet_geometry(sheet)?;
        let to = moved_chart_anchor(chart.anchor, &geometry, f64::from(dx), f64::from(dy))
            .ok_or_else(|| {
                Error::InvalidOperation(format!(
                    "chart {frame} is pinned to the sheet and cannot be moved"
                ))
            })?;
        let ops = self.repinned_frame_ops(frame, to, protection)?;
        self.apply_carried_ops(ops, options)
    }

    /// The anchor writes that repin `frame` to `to` on every sheet holding it,
    /// refused when any of those sheets is protected.
    fn repinned_frame_ops(
        &self,
        frame: &str,
        to: ChartAnchor,
        protection: ProtectedSheets,
    ) -> Result<Vec<Op>> {
        let owners: Vec<SheetId> = self
            .model
            .sheets
            .iter()
            .enumerate()
            .filter(|(_, sheet)| sheet.charts.iter().any(|held| held.frame_id() == frame))
            .map(|(index, _)| SheetId(index as u32))
            .collect();
        for &owner in &owners {
            self.ensure_objects_movable(owner, protection)?;
        }
        Ok(owners
            .into_iter()
            .flat_map(|owner| {
                self.model.sheets[owner.0 as usize]
                    .charts
                    .iter()
                    .filter(|held| held.frame_id() == frame)
                    .map(move |held| Op::SetChartAnchor {
                        sheet: owner,
                        frame: frame.to_owned(),
                        part: held.part.clone(),
                        from: held.anchor,
                        to,
                    })
            })
            .collect())
    }

    /// Resize the chart frame `frame` names — a `ChartRegion` id — by moving
    /// its edges `edges` content pixels, clamped to the grid and to a 1x1px
    /// minimum. One undo step; the new anchor is written back on save.
    ///
    /// Only a two-cell anchor can resize: its corners are written whole, so a
    /// resize is expressible. A one-cell anchor keeps its size in `xdr:ext`,
    /// which a save never rewrites, and an absolute anchor is pinned to the
    /// sheet. Either is refused rather than saved with half the change lost.
    ///
    /// A frame is one element in one drawing part, and two sheets may both
    /// anchor it. Every sheet holding it is repinned together, or the save
    /// would refuse a drawing its sheets no longer agree on. The resize is
    /// refused if any sheet holding the frame is protected.
    pub fn resize_chart(
        &mut self,
        sheet: SheetId,
        frame: &str,
        edges: ChartResize,
        options: CalculationOptions,
    ) -> Result<MutationResult> {
        self.resize_chart_with_protection(sheet, frame, edges, options, ProtectedSheets::Refuse)
    }

    /// [`Workbook::resize_chart`] under a [`ProtectedSheets`] policy.
    pub fn resize_chart_with_protection(
        &mut self,
        sheet: SheetId,
        frame: &str,
        edges: ChartResize,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        let sheet_ref = self.sheet(sheet)?;
        self.ensure_objects_movable(sheet, protection)?;
        let chart = sheet_ref
            .charts
            .iter()
            .find(|chart| chart.frame_id() == frame)
            .ok_or_else(|| chart_frame_not_found(frame))?;
        let geometry = self.sheet_geometry(sheet)?;
        let to = resized_chart_anchor(chart.anchor, &geometry, edges).ok_or_else(|| {
            let message = match chart.anchor {
                ChartAnchor::Absolute { .. } => {
                    format!("chart {frame} is pinned to the sheet and cannot be resized")
                }
                ChartAnchor::OneCell { .. } => format!(
                    "chart {frame} cannot be resized: a one-cell extent is not written back"
                ),
                ChartAnchor::TwoCell { .. } => {
                    format!("chart {frame} cannot be resized to that size")
                }
            };
            Error::InvalidOperation(message)
        })?;
        let ops = self.repinned_frame_ops(frame, to, protection)?;
        self.apply_carried_ops(ops, options)
    }

    #[cfg(feature = "raster")]
    pub fn render_png(
        &self,
        target: crate::PngTarget,
        options: &RenderOptions,
    ) -> Result<RenderedPng> {
        self.render_png_with_faces(target, options, None)
    }

    /// [`Self::render_png`]. `Some` paints with those faces alone, for this export only; `None` resolves bundled faces.
    #[cfg(feature = "raster")]
    pub fn render_png_with_faces(
        &self,
        target: crate::PngTarget,
        options: &RenderOptions,
        faces: Option<&[crate::PngFontFace<'_>]>,
    ) -> Result<RenderedPng> {
        if !(options.scale.is_finite() && options.scale > 0.0) {
            return Err(Error::InvalidScale(options.scale));
        }
        match target {
            crate::PngTarget::Viewport {
                sheet,
                mut viewport,
            } => {
                validate_viewport(&viewport)?;
                viewport.width = capped_extent(viewport.width, options.max_width, options.scale);
                viewport.height = capped_extent(viewport.height, options.max_height, options.scale);
                validate_viewport(&viewport)?;
                let width = (viewport.width * options.scale).ceil().max(1.0) as u32;
                let height = (viewport.height * options.scale).ceil().max(1.0) as u32;
                validate_render_size(width, height)?;
                let geometry = self.sheet_geometry(sheet)?;
                validate_display_region(self.sheet(sheet)?, &geometry, &viewport)?;
                let display_list = self.display_list_for(sheet, &viewport)?;
                let display_list = if options.scale == 1.0 {
                    display_list
                } else {
                    scaled(display_list, options.scale)
                };
                self.rasterize_display_list(&display_list, width, height, faces, options.fonts)
            }
            crate::PngTarget::Range { sheet, range } => self.render_sheet_with_faces(
                sheet,
                &RenderOptions {
                    range: Some(range),
                    ..options.clone()
                },
                faces,
            ),
            crate::PngTarget::UsedRange { sheet } => self.render_sheet_with_faces(
                sheet,
                &RenderOptions {
                    range: None,
                    ..options.clone()
                },
                faces,
            ),
        }
    }

    #[cfg(feature = "raster")]
    fn rasterize_display_list(
        &self,
        display_list: &DisplayList,
        width: u32,
        height: u32,
        faces: Option<&[crate::PngFontFace<'_>]>,
        policy: betteroffice_fonts::FontPolicy,
    ) -> Result<RenderedPng> {
        let media: Vec<(&str, Vec<u8>)> = display_list
            .commands
            .iter()
            .filter_map(|command| match command {
                xlsx_render::DrawCmd::Image { asset_id, .. } => Some(&**asset_id),
                _ => None,
            })
            .collect::<BTreeSet<_>>()
            .into_iter()
            .filter_map(|asset_id| Some((asset_id, self.media_bytes(asset_id).ok()?)))
            .collect();
        let images: xlsx_raster::ImageMap<'_> = media
            .iter()
            .map(|(asset_id, bytes)| (*asset_id, bytes.as_slice()))
            .collect();
        #[cfg(feature = "fonts")]
        let (rendered, substitutions) = match faces {
            Some(faces) => {
                let report = crate::font::supplied_report(display_list, faces, policy)?;
                (
                    xlsx_raster::render_png_report(
                        display_list,
                        &crate::font::supplied_fonts(display_list, faces)?,
                        &images,
                    ),
                    report,
                )
            }
            None => {
                let fonts = self.raster_fonts_with(display_list, policy)?;
                (
                    xlsx_raster::render_png_report(display_list, fonts.fonts(), &images),
                    fonts.substitutions(),
                )
            }
        };
        #[cfg(feature = "fonts")]
        let rendered = rendered.map_err(Error::Raster)?;
        #[cfg(not(feature = "fonts"))]
        let substitutions =
            crate::embedded_report::embedded_report(display_list, policy, |_, _, _, _| false)?;
        #[cfg(not(feature = "fonts"))]
        let rendered = {
            if let Some(face) = faces.and_then(<[_]>::first) {
                return Err(Error::FontUnavailable {
                    family: face.family.to_owned(),
                });
            }
            xlsx_raster::render_png_report(display_list, &images).map_err(Error::Raster)?
        };
        Ok(RenderedPng {
            bytes: rendered.bytes,
            width,
            height,
            substitutions,
            skipped_images: rendered.skipped_pictures.len(),
            skipped_pictures: rendered
                .skipped_pictures
                .into_iter()
                .map(|picture| (picture.id, picture.reason.as_str()))
                .collect(),
        })
    }

    #[doc(hidden)]
    pub fn png_display_list_for(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
    ) -> Result<(DisplayList, u32, u32)> {
        validate_viewport(viewport)?;
        let width = viewport.width.ceil().max(1.0) as u32;
        let height = viewport.height.ceil().max(1.0) as u32;
        validate_render_size(width, height)?;
        let geometry = self.sheet_geometry(sheet)?;
        validate_display_region(self.sheet(sheet)?, &geometry, viewport)?;
        let display_list = self.display_list_for(sheet, viewport)?;
        Ok((display_list, width, height))
    }

    #[cfg(feature = "raster")]
    pub fn render_sheet(&self, sheet: SheetId, options: &RenderOptions) -> Result<RenderedPng> {
        self.render_sheet_with_faces(sheet, options, None)
    }

    /// Paints the region and scale that `plan` picks from the sheet's geometry, without pending
    /// proposals.
    ///
    /// For betteroffice-agents, no promise.
    #[cfg(feature = "raster")]
    #[doc(hidden)]
    pub fn render_committed_viewport<E: From<Error>>(
        &self,
        sheet: SheetId,
        plan: impl FnOnce(&GridGeometry) -> std::result::Result<(Viewport, f32), E>,
    ) -> std::result::Result<RenderedPng, E> {
        let geometry = self.sheet_geometry(sheet)?;
        let (viewport, scale) = plan(&geometry)?;
        self.paint_committed_viewport(sheet, &viewport, &geometry, scale)
            .map_err(E::from)
    }

    #[cfg(feature = "raster")]
    fn paint_committed_viewport(
        &self,
        sheet: SheetId,
        viewport: &Viewport,
        geometry: &GridGeometry,
        scale: f32,
    ) -> Result<RenderedPng> {
        let sheet_ref = self.sheet(sheet)?;
        if !scale.is_finite() || scale <= 0.0 {
            return Err(Error::InvalidScale(scale));
        }
        validate_viewport(viewport)?;
        let width = ((viewport.width * scale).ceil() as u32).max(1);
        let height = ((viewport.height * scale).ceil() as u32).max(1);
        validate_render_size(width, height)?;
        let display_list = self.committed_display_list(sheet_ref, sheet, viewport, geometry)?;
        let display_list = if scale == 1.0 {
            display_list
        } else {
            scaled(display_list, scale)
        };
        self.rasterize_display_list(&display_list, width, height, None, Default::default())
    }

    #[cfg(feature = "raster")]
    fn committed_display_list(
        &self,
        sheet_ref: &Sheet,
        sheet: SheetId,
        viewport: &Viewport,
        geometry: &GridGeometry,
    ) -> Result<DisplayList> {
        validate_display_region(sheet_ref, geometry, viewport)?;
        Ok(build_display_list_with_geometry_and_formats(
            &self.model,
            sheet,
            viewport,
            &[],
            geometry,
            Some(MAX_DISPLAY_CELLS),
            &self.pictures_in_view(sheet, Some((geometry, viewport))),
            self.text_runs_lookup(&|at: CellRef| self.painted_text_runs(sheet, at)),
            |chart| self.resolve_chart_space(&sheet_ref.name, chart),
            |rows, cols| {
                self.conditional_effects(sheet, rows, cols, Budget::Complete)
                    .0
            },
        )?)
    }

    /// Lends the display list of the viewport that `plan` picks from the sheet's geometry, without
    /// pending proposals, with the width the painter draws a text at and the stand-in faces.
    /// `None` from `plan` reads nothing.
    ///
    /// For betteroffice-agents, no promise.
    #[cfg(feature = "raster")]
    #[doc(hidden)]
    pub fn with_committed_display<T>(
        &self,
        sheet: SheetId,
        plan: impl FnOnce(&GridGeometry) -> Option<Viewport>,
        read: impl FnOnce(
            &DisplayList,
            &dyn Fn(&str, bool, bool, &str, f32) -> f32,
            Vec<betteroffice_fonts::FontSubstitution>,
        ) -> T,
    ) -> Result<Option<T>> {
        let geometry = self.sheet_geometry(sheet)?;
        let Some(viewport) = plan(&geometry) else {
            return Ok(None);
        };
        validate_viewport(&viewport)?;
        let list = self.committed_display_list(self.sheet(sheet)?, sheet, &viewport, &geometry)?;
        #[cfg(feature = "fonts")]
        let read = {
            let fonts = self.raster_fonts_with(&list, Default::default())?;
            let measure = |family: &str, bold: bool, italic: bool, text: &str, size: f32| {
                fonts.fonts().measure(family, bold, italic, text, size)
            };
            read(&list, &measure, fonts.substitutions())
        };
        #[cfg(not(feature = "fonts"))]
        let read = {
            let report = crate::embedded_report::embedded_report(
                &list,
                Default::default(),
                |_, _, _, _| false,
            )?;
            let measure = |_: &str, _: bool, _: bool, text: &str, size: f32| {
                xlsx_raster::measure_text(text, size)
            };
            read(&list, &measure, report)
        };
        Ok(Some(read))
    }

    /// [`Self::render_sheet`], with `faces` as in [`Self::render_png_with_faces`].
    #[cfg(feature = "raster")]
    pub fn render_sheet_with_faces(
        &self,
        sheet: SheetId,
        options: &RenderOptions,
        faces: Option<&[crate::PngFontFace<'_>]>,
    ) -> Result<RenderedPng> {
        let (display_list, width, height) = self.range_png_display_list_for(sheet, options)?;
        self.rasterize_display_list(&display_list, width, height, faces, options.fonts)
    }

    #[doc(hidden)]
    pub fn range_png_display_list_for(
        &self,
        sheet: SheetId,
        options: &RenderOptions,
    ) -> Result<(DisplayList, u32, u32)> {
        if !(options.scale.is_finite() && options.scale > 0.0) {
            return Err(Error::InvalidScale(options.scale));
        }
        let sheet_ref = self.sheet(sheet)?;
        if let Some(range) = options.range {
            validate_range(range)?;
        }
        let geometry = self.sheet_geometry(sheet)?;
        let pictures = self.sheet_pictures(sheet);
        let (viewport, width, height) = png_viewport(sheet_ref, &geometry, options, &pictures)?;
        let owner = sheet_ref.name.clone();
        let display_list = build_display_list_with_geometry_and_formats(
            &self.model,
            sheet,
            &viewport,
            &[],
            &geometry,
            None,
            &pictures,
            self.text_runs_lookup(&|at: CellRef| self.painted_text_runs(sheet, at)),
            |chart| self.resolve_chart_space(&owner, chart),
            |rows, cols| {
                self.conditional_effects(sheet, rows, cols, Budget::Complete)
                    .0
            },
        )?;
        let display_list = if options.scale == 1.0 {
            display_list
        } else {
            scaled(display_list, options.scale)
        };
        Ok((display_list, width, height))
    }

    pub fn format_address(&self, address: CellAddress) -> String {
        if address.sheet == self.active_sheet {
            address.cell.to_a1()
        } else {
            let name = self
                .model
                .sheet(address.sheet)
                .map(|sheet| sheet.name.as_str())
                .unwrap_or_default();
            format!("{name}!{}", address.cell.to_a1())
        }
    }

    fn validate_target(&self, sheet: SheetId, cell: CellRef) -> Result<()> {
        self.ensure_worksheet_sheet(sheet)?;
        self.validate_cell(cell)
    }

    fn validate_bounded_range(&self, sheet: SheetId, range: CellRange) -> Result<(u64, u64)> {
        self.ensure_worksheet_sheet(sheet)?;
        self.validate_read_range(range)
    }

    /// Checks a range that is only read, which any kind of sheet allows.
    fn validate_read_range(&self, range: CellRange) -> Result<(u64, u64)> {
        validate_range(range)?;
        let rows = u64::from(range.end.row - range.start.row + 1);
        let columns = u64::from(range.end.col - range.start.col + 1);
        if rows * columns > MAX_RANGE_CELLS {
            return Err(Error::RangeTooLarge {
                rows,
                cols: columns,
                max: MAX_RANGE_CELLS,
            });
        }
        Ok((rows, columns))
    }

    fn range_formats(
        &self,
        sheet: SheetId,
        range: CellRange,
    ) -> Result<Vec<(CellRef, CellFormat)>> {
        let sheet_ref = self.sheet(sheet)?;
        let mut defaults = xlsx_model::workbook::ColumnDefaults::new(sheet_ref);
        let mut formats = Vec::new();
        for row in range.start.row..=range.end.row {
            for col in range.start.col..=range.end.col {
                let at = CellRef::new(row, col);
                let style = defaults.effective_style(at);
                formats.push((at, self.model.styles.cell_format(Some(style.unwrap_or(0)))));
            }
        }
        Ok(formats)
    }

    fn validate_cell(&self, cell: CellRef) -> Result<()> {
        validate_cell_ref(cell)
    }

    /// Pivot caches, pivot tables and the charts the model does not cover name
    /// sheets and cells by address, and neither this crate nor the model can
    /// rewrite them. Refuse the ops that would move what one of them names,
    /// rather than write a workbook whose parts disagree. An op that leaves
    /// every named cell where it was goes through, whatever sheet it lands on.
    ///
    /// `names` are the sheet names as this op sees them, which in a batch is
    /// what the ops before it left behind rather than what the workbook opened
    /// with.
    fn ensure_references_stay_valid(&self, names: &[String], op: &Op) -> Result<()> {
        let Some(package) = self.source_package.as_ref().map(PackageSlot::facts) else {
            return Ok(());
        };
        let at = |sheet: SheetId| {
            names
                .get(sheet.0 as usize)
                .ok_or(Error::SheetOutOfRange(sheet))
        };
        let stranded = match op {
            Op::RenameSheet { sheet, name } => {
                let current = at(*sheet)?;
                (current != name)
                    .then(|| package.reference_naming_sheet(current))
                    .flatten()
            }
            Op::RemoveSheet { index } => {
                package.reference_naming_sheet(at(SheetId(*index as u32))?)
            }
            Op::MoveSheet { from, to } => names
                .get((*from).min(*to)..=(*from).max(*to))
                .ok_or_else(|| Error::InvalidOperation("sheet move index out of range".into()))?
                .iter()
                .find_map(|name| package.reference_naming_sheet(name)),
            Op::InsertRows { sheet, at: row, .. } | Op::DeleteRows { sheet, at: row, .. } => {
                package.reference_moved_by_rows(at(*sheet)?, *row)
            }
            Op::InsertCols { sheet, at: col, .. } | Op::DeleteCols { sheet, at: col, .. } => {
                package.reference_moved_by_cols(at(*sheet)?, *col)
            }
            // a move relocates every track from the run or its destination,
            // whichever comes first, so a preserved part naming a cell there
            // is stranded just as an insert would strand it. A move whose
            // destination falls inside the run keeps every track in place.
            Op::MoveRows {
                sheet,
                row,
                count,
                before,
            } => {
                if move_is_noop(*row, *count, *before) {
                    None
                } else {
                    package.reference_moved_by_rows(at(*sheet)?, (*row).min(*before))
                }
            }
            Op::MoveCols {
                sheet,
                col,
                count,
                before,
            } => {
                if move_is_noop(*col, *count, *before) {
                    None
                } else {
                    package.reference_moved_by_cols(at(*sheet)?, (*col).min(*before))
                }
            }
            _ => return Ok(()),
        };
        match stranded {
            Some(part) => Err(Error::InvalidOperation(format!(
                "{part} references cells this edit would move, and it cannot be rewritten"
            ))),
            None => Ok(()),
        }
    }

    /// Refuses a row or column edit that would leave a picture or shape of the sheet's source
    /// drawing where a save cannot place it, with the sheet's rows and columns where `axes` puts
    /// them at this op of the batch, and says whether one moves. A drawing two current sheets
    /// share, through a copied sheet, cannot move for one of them alone.
    fn ensure_drawings_follow(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
        op: &Op,
    ) -> Result<bool> {
        let (sheet, rows, at, count, inserting) = match *op {
            Op::InsertRows { sheet, at, count } => (sheet, true, at, count, true),
            Op::DeleteRows { sheet, at, count } => (sheet, true, at, count, false),
            Op::InsertCols { sheet, at, count } => (sheet, false, at, count, true),
            Op::DeleteCols { sheet, at, count } => (sheet, false, at, count, false),
            _ => return Ok(false),
        };
        let (Some(Some(origin)), Some(slot)) =
            (origins.get(sheet.0 as usize), self.source_package.as_ref())
        else {
            return Ok(false);
        };
        let shift = xlsx_parse::GridShift {
            rows,
            at,
            count,
            inserting,
        };
        if !slot.sheet_may_hold_drawing(*origin) {
            return Ok(false);
        }
        let package = slot.materialize()?;
        let sheet_axes = axes.get(sheet.0 as usize).and_then(Option::as_ref);
        let copied = origins
            .iter()
            .filter(|other| **other == Some(*origin))
            .count()
            > 1;
        let refused = |part: &str| {
            Error::InvalidOperation(format!(
                "{part} references cells this edit would move, and it cannot be rewritten"
            ))
        };
        let edits = &require_sheet(model, sheet)?.pictures;
        let pictures = if edits.is_empty() {
            Vec::new()
        } else {
            self.effective_pictures(model, origins, axes, sheet)
        };
        match package.drawings_after_shift(*origin, sheet_axes, shift, edits, &pictures) {
            Err(part) => Err(refused(part)),
            Ok(true) if copied => Err(refused(package.drawing_part(*origin).unwrap_or_default())),
            Ok(moves) => Ok(moves),
        }
    }

    /// Refuses to shift cells while a cell formula of `model` names a table and a source table keeps
    /// a formula with cell addresses, which a save leaves as it is.
    fn ensure_table_formulas_stay(&self, model: &WorkbookModel, op: &Op) -> Result<()> {
        match &self.source_package {
            Some(slot)
                if shifts_cells(op) && slot.tables_may_name_cells() && names_a_table(model) =>
            {
                let table = slot.materialize()?.table_with_cell_formula();
                table.map_or(Ok(()), |table| {
                    Err(Error::Operation(OpError::InvalidTable(format!(
                        "Table {table} keeps a formula that names cells. Edit it in another application."
                    ))))
                })
            }
            _ => Ok(()),
        }
    }

    /// Refuses to shift cells in a workbook with a what-if data table, or an array too large to
    /// keep, which a save cannot move. The model holds the cells of both as empty formulas, as it
    /// does those under any array formula.
    fn ensure_data_tables_stay(&self, model: &WorkbookModel, op: &Op) -> Result<()> {
        let Some(slot) = self.source_package.as_ref().filter(|_| shifts_cells(op)) else {
            return Ok(());
        };
        let holds = |package: &xlsx_parse::PreservedPackage| {
            (0..)
                .map_while(|sheet| package.source_cell_facts(sheet))
                .any(|facts| facts.has_data_tables() || facts.dropped_array_ranges)
        };
        if slot.materialized().is_some_and(|package| !holds(package)) {
            return Ok(());
        }
        let blank = |formula: &str| formula.trim().is_empty();
        let empty = model.sheets.iter().enumerate().find_map(|(index, sheet)| {
            let mut cells = sheet.iter_cells();
            let (at, _) = cells.find(|(_, cell)| cell.formula.as_deref().is_some_and(blank))?;
            Some((SheetId(index as u32), at))
        });
        match empty {
            Some((sheet, cell)) if holds(slot.materialize()?) => {
                Err(OpError::FormulaNotRewritable { sheet, cell }.into())
            }
            _ => Ok(()),
        }
    }

    /// Refuses a history step before it changes anything. A step the workbook has always taken goes
    /// where it always did. One it used to refuse is a row or column edit alone, which must not cut
    /// an array formula, nor push anything off the sheet.
    fn ensure_shifts_history(&self, ops: &[Op], refused_before: bool) -> Result<()> {
        let Some(last) = ops.iter().rposition(|op| edited_tracks_sheet(op).is_some()) else {
            return Ok(());
        };
        if refused_before && array_cut_by(&self.model, &ops[last]).is_some() {
            return Err(Error::InvalidOperation(ARRAY_IN_THE_WAY.to_owned()));
        }
        let ensure = |model: &WorkbookModel, op: &Op| {
            self.ensure_table_formulas_stay(model, op)?;
            if refused_before {
                return validate_insert_capacity(model, op);
            }
            match edited_tracks_sheet(op).and_then(|_| refused_row_edits(model)) {
                Some((sheet, cell)) => Err(OpError::FormulaNotRewritable { sheet, cell }.into()),
                None => Ok(()),
            }
        };
        if last == 0 {
            return ensure(&self.model, &ops[0]);
        }
        let slot = self.source_package.as_ref();
        // a deletion pushes nothing off the sheet
        let asks = || match refused_before {
            true => matches!(ops[last], Op::InsertRows { .. } | Op::InsertCols { .. }),
            false => refused_row_edits(&self.model).is_some(),
        };
        if !slot.is_some_and(PackageSlot::tables_may_name_cells) && !asks() {
            return Ok(());
        }
        let mut preview = self.model.clone();
        let mut batch =
            xlsx_ops::InPlaceBatch::without_inverse(&mut preview).with_cell_restoration(true);
        for op in &ops[..last] {
            ensure(batch.workbook(), op)?;
            batch.apply(op)?;
        }
        ensure(batch.workbook(), &ops[last])
    }

    /// Closes recorded row and column edits to undo and redo after an edit outside the history. After
    /// a rename of a table column all of them: they hold the old name, and the formulas that use it.
    /// Else those the workbook used to refuse: an array formula may fill other cells by now.
    fn close_shifting_steps(&mut self, renamed: bool) {
        let (undo, redo) = self.undo.recovery_stacks();
        let undo = self.preserved_undo.iter_mut().zip(undo);
        let redo = self.preserved_redo.iter_mut().zip(redo);
        for (entry, ops) in undo.chain(redo) {
            entry.closed |= (renamed || entry.refused_before) && ops.iter().any(shifts_cells);
        }
    }

    /// Refuses row and column edits that leave a comment or data validation of a source sheet
    /// where a save cannot place it, with every sheet's rows and columns where `axes` puts them
    /// after the batch, and says whether one moves.
    fn ensure_annotations_follow(
        &self,
        preview: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
    ) -> Result<bool> {
        let Some(slot) = self.source_package.as_ref() else {
            return Ok(false);
        };
        if axes == self.preserved.axes.as_slice()
            || axes
                .iter()
                .chain(&self.preserved.axes)
                .flatten()
                .all(xlsx_parse::SheetAxes::is_identity)
            || !slot.may_hold_annotations()
        {
            return Ok(false);
        }
        let package = slot.materialize()?;
        package
            .annotations_follow(preview, origins, axes)
            .and_then(|moves| {
                if moves {
                    return Ok(true);
                }
                package.annotations_follow(
                    &self.model,
                    &self.preserved.origins,
                    &self.preserved.axes,
                )
            })
            .map_err(|error| match error {
                xlsx_parse::ParseError::UnsupportedEdit(message) => {
                    Error::InvalidOperation(message)
                }
                error => error.into(),
            })
    }

    /// A track move is a permutation, which `AxisMap` — monotone by
    /// construction — cannot express, so the save drops the sheet's source
    /// coordinates and reserializes its `sheetData` from the model. The model
    /// keeps inline text but not its runs, and an undo can bring a source value
    /// back after a content write hid its runs, so any inline run in the
    /// sheet's source is at risk; a picture or shape is anchored to cells only
    /// the source drawing holds. Refuse the move rather than drop either; the
    /// applier already reports moves it cannot preserve this way.
    fn ensure_move_keeps_inline_text(&self, origins: &[Option<usize>], op: &Op) -> Result<()> {
        let sheet = match *op {
            Op::MoveRows {
                sheet,
                row,
                count,
                before,
            } => {
                if move_is_noop(row, count, before) {
                    return Ok(());
                }
                sheet
            }
            Op::MoveCols {
                sheet,
                col,
                count,
                before,
            } => {
                if move_is_noop(col, count, before) {
                    return Ok(());
                }
                sheet
            }
            _ => return Ok(()),
        };
        let Some(package) = &self.source_package else {
            return Ok(());
        };
        let Some(origin) = origins.get(sheet.0 as usize).copied().flatten() else {
            return Ok(());
        };
        let package = package.materialize()?;
        let holds_runs = package
            .source_cell_facts(origin)
            .is_some_and(|facts| !facts.rich_inline.is_empty());
        if holds_runs {
            return Err(Error::Operation(OpError::MoveNotSupported {
                sheet,
                reason: "the worksheet holds inline text with formatting runs, and a move \
                         would make the save rewrite it as plain text"
                    .into(),
            }));
        }
        // pictures and shapes follow the move through the sheet's axes: a
        // permutation is now part of the map, so their anchors keep naming the
        // cells they were anchored to without a reserialized sheet
        Ok(())
    }

    fn sheet_names(&self) -> Vec<String> {
        self.model
            .sheets
            .iter()
            .map(|sheet| sheet.name.clone())
            .collect()
    }

    /// Whether an op moves cells a preserved part names and no save rewrites,
    /// which is what a save has to be told about.
    fn moves_referenced_cells(&self, names: &[String], op: &Op) -> bool {
        let Some(package) = self.source_package.as_ref().map(PackageSlot::facts) else {
            return false;
        };
        let (sheet, at, by_rows) = match *op {
            Op::InsertRows { sheet, at, .. } | Op::DeleteRows { sheet, at, .. } => {
                (sheet, at, true)
            }
            Op::InsertCols { sheet, at, .. } | Op::DeleteCols { sheet, at, .. } => {
                (sheet, at, false)
            }
            // a move disturbs every track from the run or its destination,
            // whichever comes first, so the save has to rewrite the preserved
            // references an insert or delete would make it rewrite. A move that
            // keeps every track in place disturbs none of them.
            Op::MoveRows {
                sheet,
                row,
                count,
                before,
            } => {
                if move_is_noop(row, count, before) {
                    return false;
                }
                (sheet, row.min(before), true)
            }
            Op::MoveCols {
                sheet,
                col,
                count,
                before,
            } => {
                if move_is_noop(col, count, before) {
                    return false;
                }
                (sheet, col.min(before), false)
            }
            _ => return false,
        };
        let Some(name) = names.get(sheet.0 as usize) else {
            return true;
        };
        if by_rows {
            package.reference_moved_by_rows(name, at).is_some()
        } else {
            package.reference_moved_by_cols(name, at).is_some()
        }
    }

    /// Rejects edits aimed at a preserved chartsheet or dialogsheet.
    fn ensure_worksheet_sheet(&self, sheet: SheetId) -> Result<()> {
        self.ensure_worksheet_sheet_in(&self.model, &self.preserved.origins, sheet)
    }

    fn ensure_worksheet_sheet_in(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        sheet: SheetId,
    ) -> Result<()> {
        model.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))?;
        let origin = origins.get(sheet.0 as usize).copied().flatten();
        if origin.is_some_and(|origin| {
            self.source_package
                .as_ref()
                .is_some_and(|package| !package.facts().source_sheet_is_worksheet(origin))
        }) {
            return Err(Error::InvalidOperation(format!(
                "sheet {} is not an editable worksheet",
                sheet.0
            )));
        }
        Ok(())
    }

    fn needs_cell_alternate_preview(
        &mut self,
        sheets: impl Iterator<Item = SheetId>,
        styles_may_change: bool,
    ) -> Result<bool> {
        if let Some(needed) = self.cell_alternate_preview_hint(sheets, styles_may_change)? {
            return Ok(needed);
        }
        self.ensure_graph();
        Ok(self.has_alternate_formula_cells(self.graph.as_ref().expect("graph initialized")))
    }

    fn cell_alternate_preview_hint(
        &self,
        sheets: impl Iterator<Item = SheetId>,
        styles_may_change: bool,
    ) -> Result<Option<bool>> {
        let Some(package) = &self.source_package else {
            return Ok(Some(false));
        };
        if package.materialized().is_some() {
            return Ok(Some(self.needs_alternate_preview()));
        }
        for sheet in sheets {
            if let Some(Some(origin)) = self.preserved.origins.get(sheet.0 as usize)
                && package.sheet_has_alternate_content(*origin)?
            {
                return Ok(Some(true));
            }
        }
        if self.preserved.origins.iter().flatten().any(|&origin| {
            package.sheet_may_have_alternate_content(origin)
                && package.sheet_needs_alternate_validation(origin, styles_may_change)
        }) {
            return Ok(Some(true));
        }
        Ok((!self.needs_alternate_preview()).then_some(false))
    }

    fn has_alternate_formula_cells(&self, graph: &DepGraph) -> bool {
        let package = self.source_package.as_ref().expect("source package");
        graph.formula_cells().any(|(sheet, _)| {
            self.preserved
                .origins
                .get(sheet.0 as usize)
                .copied()
                .flatten()
                .is_some_and(|origin| package.sheet_may_have_alternate_content(origin))
        })
    }

    fn needs_alternate_preview(&self) -> bool {
        self.needs_alternate_preview_in(&self.preserved.origins)
    }

    fn needs_alternate_preview_in(&self, origins: &[Option<usize>]) -> bool {
        self.source_package.as_ref().is_some_and(|package| {
            origins
                .iter()
                .flatten()
                .any(|&origin| package.sheet_may_have_alternate_content(origin))
        })
    }

    fn validate_alternate_preview(
        &self,
        model: &WorkbookModel,
        preserved: &PreservedSheetState,
    ) -> Result<()> {
        self.validate_alternate_projection(model, &preserved.origins, &preserved.axes)
    }

    fn validate_prepared_alternate_preview(
        &self,
        model: &WorkbookModel,
        ops: &[Op],
    ) -> Result<bool> {
        if !self.needs_alternate_preview() {
            return Ok(false);
        }
        let mut preserved = self.preserved.clone();
        for op in ops {
            match *op {
                Op::AddSheet { index, .. } => preserved.insert(index),
                Op::RemoveSheet { index } => preserved.remove(index),
                Op::MoveSheet { from, to } => preserved.move_sheet(from, to),
                Op::InsertRows { sheet, .. }
                | Op::DeleteRows { sheet, .. }
                | Op::InsertCols { sheet, .. }
                | Op::DeleteCols { sheet, .. }
                | Op::MoveRows { sheet, .. }
                | Op::MoveCols { sheet, .. } => preserved.shift(sheet, op),
                _ => {}
            }
        }
        self.validate_alternate_preview(model, &preserved)?;
        Ok(true)
    }

    fn validate_alternate_projection(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
    ) -> Result<()> {
        if let Some(package) = &self.source_package
            && self.needs_alternate_preview_in(origins)
        {
            if package.materialized().is_some() {
                return package.validate_alternate_content(
                    model,
                    origins,
                    axes,
                    std::iter::empty(),
                );
            }
            let before_by_origin: HashMap<_, _> = self
                .preserved
                .origins
                .iter()
                .zip(&self.model.sheets)
                .filter_map(|(&origin, sheet)| Some((origin?, sheet)))
                .collect();
            let source_sheets_changed = before_by_origin.len() != origins.iter().flatten().count()
                || origins.iter().zip(&model.sheets).any(|(&origin, sheet)| {
                    origin.is_some_and(|origin| {
                        before_by_origin
                            .get(&origin)
                            .is_none_or(|before| before.name != sheet.name)
                    })
                });
            let all_sheets_may_change = model.shared_strings != self.model.shared_strings
                || source_sheets_changed
                || ((axes != self.preserved.axes.as_slice()
                    || origins != self.preserved.origins.as_slice())
                    && axes
                        .iter()
                        .chain(&self.preserved.axes)
                        .flatten()
                        .any(|axes| !axes.is_identity()));
            let styles_changed = model.styles != self.model.styles;
            let changed_origins =
                origins
                    .iter()
                    .zip(&model.sheets)
                    .filter_map(|(&origin, sheet)| {
                        let origin = origin?;
                        (package.sheet_may_have_alternate_content(origin)
                            && (all_sheets_may_change
                                || package
                                    .sheet_needs_alternate_validation(origin, styles_changed)
                                || before_by_origin.get(&origin).copied() != Some(sheet)))
                        .then_some(origin)
                    });
            package.validate_alternate_content(model, origins, axes, changed_origins)?;
        }
        Ok(())
    }

    fn ensure_table_header_write(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        op: &Op,
    ) -> Result<()> {
        let (sheet, at, table, column, name) = match op {
            Op::SetCell { sheet, at, cell } => {
                if self.is_collaborative()
                    && xlsx_ops::table_header_write_at(model, *sheet, *at, cell).is_some()
                {
                    return Err(shared_table_header_edit());
                }
                let Some((table, column, name)) =
                    xlsx_ops::normalize_table_header(model, *sheet, *at, cell)?
                else {
                    return Ok(());
                };
                (*sheet, *at, table, column, Cow::Owned(name))
            }
            Op::RestoreTableColumn {
                sheet,
                at,
                table,
                caption,
                ..
            } => {
                let Some((index, column)) = xlsx_ops::table_header_at(&model.tables, *sheet, *at)
                    .filter(|(index, column)| {
                        let found = &model.tables[*index];
                        found.name == *table && *column < found.columns.len()
                    })
                else {
                    return Ok(());
                };
                (*sheet, *at, index, column, Cow::Borrowed(caption.as_str()))
            }
            _ => return Ok(()),
        };
        let Some(package) = &self.source_package else {
            return Ok(());
        };
        let unsupported = |error: xlsx_parse::ParseError| {
            xlsx_ops::OpError::TableHeaderUnsupported(error.to_string())
        };
        let package = package
            .materialize()
            .map_err(|error| xlsx_ops::OpError::TableHeaderUnsupported(error.to_string()))?;
        let origin = origins.get(sheet.0 as usize).copied().flatten();
        if let Some(origin) = origin {
            package
                .validate_table_header_cell(origin, at)
                .map_err(unsupported)?;
        }
        let table = &model.tables[table];
        let old = &table.columns[column];
        if old == name.as_ref() {
            return Ok(());
        }
        if table.created.is_none() {
            package
                .validate_table_column_rename(model, origins, table, column, &name)
                .map_err(unsupported)?;
        }
        if old.to_lowercase() == name.to_lowercase() {
            return Ok(());
        }
        let source_sheet = origin
            .and_then(|index| package.source_sheet_name(index))
            .unwrap_or(&model.sheets[sheet.0 as usize].name);
        let source_range = package
            .original_workbook()
            .table(&table.name)
            .map_or(table.range, |table| table.range);
        let table_sheet = &model.sheets[sheet.0 as usize].name;
        let references = |formula: &str, sheet_name: &str, local| {
            xlsx_ops::references_table_column(formula, &table.name, sheet_name, local, old)
        };
        let location = package
            .table_header_reference(
                origin,
                source_range,
                |formula, local| references(formula, source_sheet, local),
                |index| {
                    let Some(current) = origins.iter().position(|origin| *origin == Some(index))
                    else {
                        return false;
                    };
                    let is_table_sheet = current == sheet.0 as usize;
                    model.sheets[current].iter_cells().any(|(cell_ref, cell)| {
                        let local = is_table_sheet && table.range.contains(cell_ref);
                        !(is_table_sheet && cell_ref == at)
                            && cell
                                .formula
                                .as_deref()
                                .is_some_and(|formula| references(formula, table_sheet, local))
                    })
                },
            )
            .map_err(unsupported)?;
        if let Some(location) = location {
            return Err(xlsx_ops::OpError::TableHeaderUnsupported(format!(
                "cannot rename table {} column {old}: a reference in {location} \
                 cannot be safely rewritten",
                table.name
            ))
            .into());
        }
        Ok(())
    }

    fn prepare_alternate_replay(
        &self,
        model: &mut WorkbookModel,
        before: &[String],
        after: &WorkbookStructure,
    ) -> Result<bool> {
        if self.needs_alternate_preview() {
            self.preview_replica_hidden_sizes(model, after, None);
            let mut preserved = self.preserved.clone();
            preserved.rekey(before, &after.sheet_keys);
            preserved.forget_axes();
            self.validate_alternate_preview(model, &preserved)?;
            return Ok(true);
        }
        Ok(false)
    }

    fn ensure_table_header_history(
        &self,
        ops: &[Op],
        target: Option<&PreservedSheetState>,
    ) -> Result<()> {
        if !ops.iter().any(|op| match op {
            Op::RestoreTableColumn { .. } => true,
            Op::RestoreTable {
                table: Some(table), ..
            } => table.created.is_some(),
            _ => false,
        }) {
            return Ok(());
        }
        let mut restored_origins = Vec::new();
        if let Some(target) = target
            && ops.iter().any(|op| matches!(op, Op::AddSheet { .. }))
        {
            let mut target_origins = target.origins.clone();
            for op in ops.iter().rev() {
                let len = target_origins.len();
                match *op {
                    Op::AddSheet { index, .. } if index < len => {
                        restored_origins.push(target_origins.remove(index));
                    }
                    Op::RemoveSheet { index } if index <= len => {
                        target_origins.insert(index, None);
                    }
                    Op::MoveSheet { from, to } if from < len && to < len => {
                        let origin = target_origins.remove(to);
                        target_origins.insert(from, origin);
                    }
                    Op::AddSheet { .. } | Op::RemoveSheet { .. } | Op::MoveSheet { .. } => {
                        return Err(Error::InvalidOperation(
                            "sheet history index out of range".into(),
                        ));
                    }
                    _ => {}
                }
            }
        }
        let mut preview = self.model.clone();
        let mut origins = self.preserved.origins.clone();
        let mut batch =
            xlsx_ops::InPlaceBatch::without_inverse(&mut preview).with_cell_restoration(true);
        for op in ops {
            if matches!(op, Op::RestoreTableColumn { .. }) {
                self.ensure_table_header_write(batch.workbook(), &origins, op)?;
            }
            batch.apply(op)?;
            match *op {
                Op::AddSheet { index, .. } => {
                    origins.insert(index.min(origins.len()), restored_origins.pop().flatten());
                }
                Op::RemoveSheet { index } => {
                    origins.remove(index);
                }
                Op::MoveSheet { from, to } => {
                    let origin = origins.remove(from);
                    origins.insert(to, origin);
                }
                _ => {}
            }
        }
        if preview.defined_names != self.model.defined_names
            && let Some(package) = &self.source_package
        {
            xlsx_parse::validate_defined_name_edits(&preview, package.materialize()?, &origins)
                .map_err(|error| xlsx_ops::OpError::TableHeaderUnsupported(error.to_string()))?;
        }
        Ok(())
    }

    fn commit_precalculated_cells(
        &mut self,
        mut prepared: PreparedCommit,
        touched: &[(SheetId, CellRef, Option<String>)],
        options: CalculationOptions,
        cell_inputs: bool,
    ) -> Result<(MutationResult, Option<Vec<u8>>)> {
        let seeds = touched
            .iter()
            .map(|(sheet, cell, _)| (*sheet, *cell))
            .collect::<Vec<_>>();
        let tables_changed =
            prepared.table_references_rewritten() || self.model.tables != prepared.model.tables;
        let keeps_graph =
            tables_changed || self.is_collaborative() || self.edits_only_values(touched);
        let (graph, result) = self.recalculate_prepared_cells(
            &mut prepared,
            touched,
            &seeds,
            tables_changed,
            options,
            self.graph.as_ref(),
        );
        let update = if cell_inputs {
            self.commit_prepared_cell_inputs(prepared)?
        } else {
            self.commit_prepared(prepared)?
        };
        let mutation = self.adopt_cell_calculation(graph, result, &seeds, options, keeps_graph);
        Ok((mutation, update))
    }

    fn recalculate_prepared_cells(
        &self,
        prepared: &mut PreparedCommit,
        touched: &[(SheetId, CellRef, Option<String>)],
        seeds: &[(SheetId, CellRef)],
        tables_changed: bool,
        options: CalculationOptions,
        previous: Option<&DepGraph>,
    ) -> (DepGraph, RecalcResult) {
        let model = &mut prepared.model;
        if self.is_collaborative() || tables_changed {
            rebuild_and_recalc_all_after(model, previous, options.now_serial, self.rand_seed)
        } else {
            self.calculate_standalone_cell_preview(model, touched, seeds, options, previous)
        }
    }

    fn calculate_standalone_cell_preview(
        &self,
        model: &mut WorkbookModel,
        touched: &[(SheetId, CellRef, Option<String>)],
        seeds: &[(SheetId, CellRef)],
        options: CalculationOptions,
        previous: Option<&DepGraph>,
    ) -> (DepGraph, RecalcResult) {
        let mut graph = self.copy_cell_graph(previous);
        let recalc = recalculate_changed_cell_inputs(
            model,
            &mut graph,
            touched,
            seeds,
            options,
            self.rand_seed,
        );
        (graph, recalc)
    }

    fn copy_cell_graph(&self, previous: Option<&DepGraph>) -> DepGraph {
        let graph = DepGraph::build(&self.model);
        match previous {
            Some(previous) => graph.adopt_unevaluated(previous),
            None => assume_unevaluated(&graph, &self.last_calculation),
        }
        graph
    }

    fn adopt_cell_calculation(
        &mut self,
        graph: DepGraph,
        recalc: RecalcResult,
        seeds: &[(SheetId, CellRef)],
        options: CalculationOptions,
        keeps_graph: bool,
    ) -> MutationResult {
        let mutation = self.mutation_result(true, recalc, seeds);
        self.graph = Some(graph);
        if keeps_graph {
            self.mark_graph_current();
        }
        self.calculated_now = options.now_serial;
        mutation
    }

    /// Commits a single-cell edit without staging a copy of the authority. Returns the update
    /// to publish once the caller has recalculated.
    fn commit_user(&mut self, ops: &[Op]) -> Result<Option<Vec<u8>>> {
        let delta = self.geometry_delta(ops);
        let preserved_before = (!self.is_collaborative()).then(|| {
            (
                self.preserved.clone(),
                self.note_own_values(ops, &[], &delta),
            )
        });
        let names_before = self.sheet_names();
        let prior_styles = self.pre_edit_cell_styles(ops);
        let update = if self.is_collaborative() {
            let staged = self.stage_local_update(ops, SyncOrigin::User)?;
            let new_structure = staged.structure.clone();
            self.authority
                .get_mut()?
                .apply_local_update_v1(&staged.update, SyncOrigin::User)
                .map_err(authority_error)?;
            let mut model = staged.model;
            retain_formula_caches(&self.model, &mut model);
            retain_array_formulas(&self.model, &mut model);
            self.derive_replica_hidden_sizes(&mut model, &new_structure, Some(staged.hidden_sizes));
            self.install_model_with_ops(model, ops, false)?;
            self.mode = WorkbookMode::Collaborative {
                structure: Box::new(new_structure),
            };
            self.update_sheet_info_cache(ops, &prior_styles);
            Some(staged.update)
        } else {
            let deferred = self.defers_staging();
            let update = if deferred {
                self.defer_apply(ops, SyncOrigin::User)?;
                None
            } else {
                let consumers = self.has_update_consumers();
                self.ensure_authority()?;
                self.authority
                    .get_mut()?
                    .apply_ops_with_update(ops, SyncOrigin::User, &self.model.styles, consumers)
                    .map_err(authority_error)?
            };
            let transaction = Transaction::new(ops.to_vec(), Provenance::User);
            self.apply_model_history(deferred, |undo, model| undo.commit(model, &transaction))?;
            self.bump_model_epoch_keeping_results();
            self.queue_geometry_delta(delta);
            self.update_sheet_info_cache(ops, &prior_styles);
            update
        };
        let written = self.apply_preserved_state_ops(&names_before, ops);
        if let Some((before, own_values)) = preserved_before {
            self.preserved_undo.push(PreservedStateHistory {
                before,
                own_values,
                after: self.preserved.clone(),
                proposals_before: None,
                proposals_after: None,
                active_sheet: None,
                closed: false,
                refused_before: false,
                written,
            });
            self.preserved_redo.clear();
        }
        self.edited_since_open = true;
        Ok(update)
    }

    fn apply_model_history<T>(
        &mut self,
        deferred: bool,
        apply: impl FnOnce(
            &mut UndoStack,
            &mut WorkbookModel,
        ) -> std::result::Result<T, xlsx_ops::OpError>,
    ) -> std::result::Result<T, xlsx_ops::OpError> {
        #[cfg(test)]
        let result = if crate::authority::force_full_materialization() {
            let mut model = self.model.clone();
            let result = apply(&mut self.undo, &mut model);
            if result.is_ok() {
                self.model = model;
            }
            result
        } else {
            apply(&mut self.undo, &mut self.model)
        };
        #[cfg(not(test))]
        let result = apply(&mut self.undo, &mut self.model);
        if result.is_err()
            && deferred
            && let Some(deferred) = self.authority.deferred.as_deref_mut()
        {
            deferred.changes.pop();
        }
        result
    }

    /// Makes a committed change visible: advances [`Workbook::version`], then hands observers
    /// the update, so they see the recalculated state it produced.
    fn publish(&mut self, update: Option<Vec<u8>>) {
        self.committed_changes += 1;
        if let Some(update) = update {
            self.emit_update(UpdateEvent {
                update,
                origin: UpdateOrigin::Local,
            });
        }
    }

    fn stage_local_update(&self, ops: &[Op], origin: SyncOrigin) -> Result<StagedLocalUpdate> {
        let structure = match &self.mode {
            WorkbookMode::Collaborative { structure } => structure,
            WorkbookMode::Standalone => return Err(Error::NotCollaborative),
        };
        let staged = self
            .authority()?
            .stage_replica_ops_v1(
                ops,
                origin,
                &self.model.styles,
                None,
                (&self.model, &structure.sheet_keys),
            )
            .map_err(authority_error)?;
        if !structure.allows_transition(&staged.structure) {
            return Err(Error::CollaborativeStructureChanged);
        }
        validate_collaboration_size(&staged.update)?;
        validate_collaboration_state(staged.state_bytes, staged.state_vector_entries)?;
        Ok(staged)
    }

    fn has_update_consumers(&self) -> bool {
        self.is_collaborative()
            || !self
                .update_observers
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner())
                .listeners
                .is_empty()
    }

    fn emit_update(&self, event: UpdateEvent) {
        let listeners = self
            .update_observers
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .listeners
            .values()
            .cloned()
            .collect::<Vec<_>>();
        for listener in listeners {
            let event = event.clone();
            let _ = catch_unwind(AssertUnwindSafe(|| listener(event)));
        }
    }

    /// Forget the memoized `sheet_info`: the model or the active sheet moved
    /// in a way ops alone cannot describe.
    fn invalidate_sheet_info(&self) {
        *self
            .sheet_info_cache
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner()) = None;
    }

    /// Style indices `SetCell` ops overwrite, read before a commit mutates the
    /// model — after it, the prior style is gone. `prior_styles` maps each
    /// `SetCell` target on the active sheet to its pre-commit style; an absent
    /// key means the cell didn't exist.
    fn pre_edit_cell_styles(&self, ops: &[Op]) -> HashMap<CellRef, Option<u32>> {
        if self
            .sheet_info_cache
            .lock()
            .unwrap_or_else(|p| p.into_inner())
            .is_none()
        {
            return HashMap::new();
        }
        ops.iter()
            .filter_map(|op| match op {
                Op::SetCell { sheet, at, .. } if *sheet == self.active_sheet => Some(*at),
                _ => None,
            })
            .filter_map(|at| {
                self.model
                    .sheet(self.active_sheet)
                    .and_then(|sheet| sheet.cell(at))
                    .map(|cell| (at, cell.style))
            })
            .collect()
    }

    fn update_sheet_info_cache(&self, ops: &[Op], prior_styles: &HashMap<CellRef, Option<u32>>) {
        let mut slot = self
            .sheet_info_cache
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let Some(cache) = slot.as_mut() else {
            return;
        };
        for op in ops {
            match op {
                Op::AddSheet { .. }
                | Op::RemoveSheet { .. }
                | Op::MoveSheet { .. }
                | Op::RenameSheet { .. }
                | Op::RestoreSheet { .. }
                | Op::AddTable { .. }
                | Op::RestoreTableColumn { .. } => {
                    *slot = None;
                    return;
                }
                Op::InsertRows { sheet, .. }
                | Op::DeleteRows { sheet, .. }
                | Op::InsertCols { sheet, .. }
                | Op::DeleteCols { sheet, .. }
                // a move permutes the row heights and column widths the memo's
                // content size is measured from, so the sheet's geometry has to
                // be re-read even though its bounds did not change
                | Op::MoveRows { sheet, .. }
                | Op::MoveCols { sheet, .. }
                | Op::SetColWidth { sheet, .. }
                | Op::SetColVisibility { sheet, .. }
                | Op::SetColsVisibility { sheet, .. }
                | Op::RestoreColDimension { sheet, .. }
                | Op::SetRowHeight { sheet, .. }
                | Op::SetRowVisibility { sheet, .. }
                | Op::SetRowsVisibility { sheet, .. }
                | Op::RestoreRowDimension { sheet, .. }
                | Op::SetFreezePane { sheet, .. }
                | Op::SetHyperlinks { sheet, .. }
                | Op::SetHyperlink { sheet, .. }
                | Op::RemoveHyperlink { sheet, .. }
                | Op::RestoreColStyles { sheet, .. }
                | Op::RestoreRowStyles { sheet, .. }
                | Op::RestoreArrayFormula { sheet, .. }
                | Op::ClipArrayFormula { sheet, .. }
                | Op::MergeCells { sheet, .. }
                | Op::UnmergeCells { sheet, .. }
                | Op::PatchRangeStyle { sheet, .. }
                | Op::SetRangeNumberFormat { sheet, .. }
                | Op::ApplyRangeFormat { sheet, .. } => {
                    if *sheet == self.active_sheet {
                        *slot = None;
                        return;
                    }
                }
                Op::SetCell { sheet, at, cell } => {
                    if *sheet != self.active_sheet {
                        continue;
                    }
                    if prior_styles.get(at).copied().flatten() != cell.style {
                        *slot = None;
                        return;
                    }
                    if self
                        .model
                        .sheet(*sheet)
                        .and_then(|sheet| sheet.cell(*at))
                        .is_some()
                    {
                        cache.extend_bounds(*at);
                    } else if prior_styles.contains_key(at) && on_used_edge(cache.bounds, *at) {
                        *slot = None;
                        return;
                    }
                }
                Op::SetCharts { .. }
                | Op::SetChartAnchor { .. }
                | Op::AddPicture { .. }
                | Op::SetPictureAnchor { .. }
                | Op::RemovePicture { .. }
                | Op::SetDefinedNames { .. }
                | Op::SetTables { .. }
                | Op::RestoreTable { .. }
                | Op::AddConditionalFormat { .. }
                | Op::RemoveConditionalFormat { .. }
                | Op::SetConditionalFormats { .. }
                | Op::AddDataValidation { .. }
                | Op::RemoveDataValidation { .. }
                | Op::SetDataValidations { .. }
                | Op::SetAutoFilter { .. }
                | Op::RestoreAutoFilter { .. }
                | Op::SetDefinedName { .. }
                | Op::DeleteDefinedName { .. } => {}
            }
        }
    }

    /// A kept batch moves no value, so the last calculation keeps its cycle and
    /// limited cells and reports nothing changed. `rewritten` are the formula
    /// cells the batch's renames rewrote.
    fn recalculate_scope(
        &mut self,
        scope: CalculationScope,
        rewritten: &[(SheetId, CellRef)],
        options: CalculationOptions,
    ) -> CalculationResult {
        match scope {
            CalculationScope::Kept => {
                self.bump_model_epoch_keeping_results();
                self.last_calculation.changed.clear();
                CalculationResult::default()
            }
            CalculationScope::Renamed if self.graph.is_some() => {
                self.recalculate_renamed(rewritten, options)
            }
            _ => self.rebuild_and_recalculate(options),
        }
    }

    /// The run re-evaluates only what the rename reaches, so every formula
    /// outside it keeps the cycle or limited status it last had.
    fn recalculate_renamed(
        &mut self,
        rewritten: &[(SheetId, CellRef)],
        options: CalculationOptions,
    ) -> CalculationResult {
        self.bump_model_epoch_keeping_results();
        let graph = self.graph.as_mut().expect("graph initialized");
        let seeds = graph.rename_sheets(&self.model, rewritten);
        let (result, recomputed) = recalc_after_with_recomputed(
            &mut self.model,
            graph,
            &seeds,
            options.now_serial,
            self.rand_seed,
        );
        self.dirty_geometry_cells(&result.changed);
        let result = self.renamed_calculation_result(&result, recomputed);
        self.last_calculation = result.clone();
        self.calculated_now = options.now_serial;
        result
    }

    fn renamed_calculation_result(
        &self,
        recalc: &RecalcResult,
        recomputed: Vec<(SheetId, CellRef)>,
    ) -> CalculationResult {
        let recomputed: HashSet<_> = recomputed
            .into_iter()
            .map(|(sheet, cell)| (sheet.0, cell.row, cell.col))
            .collect();
        let untouched = |address: &&CellAddress| {
            !recomputed.contains(&(address.sheet.0, address.cell.row, address.cell.col))
        };
        let previous = &self.last_calculation;
        let mut result = calculation_result(recalc);
        result.cycle_cells = previous
            .cycle_cells
            .iter()
            .filter(untouched)
            .copied()
            .chain(result.cycle_cells)
            .collect();
        let kept: Vec<CellAddress> = previous
            .limited_cells
            .iter()
            .filter(untouched)
            .copied()
            .collect();
        result.budget_exhausted |= previous.budget_exhausted && !kept.is_empty();
        result.limited_cells = kept.into_iter().chain(result.limited_cells).collect();
        result
    }

    fn adopt_calculated_preview(
        &mut self,
        graph: DepGraph,
        recalc: &RecalcResult,
        options: CalculationOptions,
    ) -> CalculationResult {
        self.recalculated_since_open = true;
        self.calculations_since_open = self.calculations_since_open.saturating_add(1);
        self.count_graph_reuse(false);
        self.dirty_geometry_cells(&recalc.changed);
        self.graph = Some(graph);
        self.mark_graph_current();
        let result = calculation_result(recalc);
        self.last_calculation = result.clone();
        self.calculated_now = options.now_serial;
        result
    }

    /// Keeps a current graph; tests check a kept one against a fresh build.
    fn rebuild_and_recalculate(&mut self, options: CalculationOptions) -> CalculationResult {
        let keep = self.graph_current();
        #[cfg(test)]
        let fresh = keep.then(|| self.fresh_full_recalculation(options));
        self.bump_model_epoch_keeping_results();
        self.recalculated_since_open = true;
        self.calculations_since_open = self.calculations_since_open.saturating_add(1);
        self.count_graph_reuse(keep);
        let result = if keep {
            let graph = self.graph.as_mut().expect("graph initialized");
            #[cfg(test)]
            if CORRUPT_KEPT_EDGE.get() {
                assert!(graph.drop_one_edge());
            }
            xlsx_calc::engine::recalc_all_kept(
                &mut self.model,
                graph,
                options.now_serial,
                self.rand_seed,
            )
        } else {
            let (graph, result) = rebuild_and_recalc_all_after(
                &mut self.model,
                self.graph.as_ref(),
                options.now_serial,
                self.rand_seed,
            );
            self.graph = Some(graph);
            result
        };
        self.mark_graph_current();
        self.dirty_geometry_cells(&result.changed);
        let result = calculation_result(&result);
        #[cfg(test)]
        if let Some(fresh) = &fresh
            && let Some(difference) = self.fresh_difference(fresh, &result, options)
        {
            panic!("a kept dependency graph diverged from a fresh build: {difference}");
        }
        self.last_calculation = result.clone();
        self.calculated_now = options.now_serial;
        xlsx_model::progress::pulse();
        result
    }

    #[cfg(any(test, feature = "test-counters"))]
    fn count_graph_reuse(&mut self, kept: bool) {
        if kept {
            self.graph_reuse.keeps += 1;
        } else {
            self.graph_reuse.rebuilds += 1;
        }
    }

    #[cfg(not(any(test, feature = "test-counters")))]
    fn count_graph_reuse(&mut self, _kept: bool) {}

    fn graph_current(&self) -> bool {
        self.graph.is_some() && self.graph_reuse.current_at == Some(self.model_epoch)
    }

    fn mark_graph_current(&mut self) {
        self.graph_reuse.current_at = Some(self.model_epoch);
    }

    /// Whether the graph is current and stays so after `touched`, which set or clear no formula.
    fn keeps_graph_current(&self, touched: &[(SheetId, CellRef, Option<String>)]) -> bool {
        self.graph_current() && !self.is_collaborative() && self.edits_only_values(touched)
    }

    fn edits_only_values(&self, touched: &[(SheetId, CellRef, Option<String>)]) -> bool {
        touched.iter().all(|(sheet, cell, formula)| {
            formula.is_none()
                && current_cell_state(&self.model, *sheet, *cell)
                    .formula
                    .is_none()
        })
    }

    /// Full recalculations that kept the dependency graph, and those that rebuilt it.
    #[doc(hidden)]
    #[cfg(any(test, feature = "test-counters"))]
    pub fn graph_reuse_counts(&self) -> (u64, u64) {
        (self.graph_reuse.keeps, self.graph_reuse.rebuilds)
    }

    /// [`Workbook::recalculate_all`], returning how it differs from one over a fresh graph.
    #[cfg(test)]
    pub(crate) fn recalculate_all_beside_fresh(
        &mut self,
        options: CalculationOptions,
    ) -> Option<String> {
        let fresh = self.fresh_full_recalculation(options);
        let result = self.recalculate_all(options);
        self.fresh_difference(&fresh, &result, options)
    }

    #[cfg(test)]
    fn fresh_full_recalculation(&self, options: CalculationOptions) -> FreshRecalculation {
        let mut model = self.model.clone();
        let (graph, result) = xlsx_calc::engine::rebuild_and_recalc_all_beside(
            &mut model,
            self.graph.as_ref(),
            options.now_serial,
            self.rand_seed,
        );
        FreshRecalculation {
            model,
            graph,
            result,
        }
    }

    /// What evaluation decides counts only when no clock or random draw tells the runs apart.
    #[cfg(test)]
    fn fresh_difference(
        &self,
        fresh: &FreshRecalculation,
        result: &CalculationResult,
        options: CalculationOptions,
    ) -> Option<String> {
        let graph = self.graph.as_ref()?;
        let evaluated = (options.now_serial.is_some() && self.rand_seed.is_some())
            || graph.volatile_cells().next().is_none();
        xlsx_calc::engine::full_recalculation_difference(
            (&self.model, graph),
            (&fresh.model, &fresh.graph),
            evaluated,
        )
        .or_else(|| {
            (evaluated && calculation_result(&fresh.result) != *result)
                .then(|| "the result lists differ".to_owned())
        })
    }

    /// Derives what a recalculation would leave unevaluated, for a session
    /// opened or restored without one, under the calculation context it was
    /// saved with, if any: the uncomputable and unknown calls the formulas
    /// reach over the values held and the cells reading them, not the engine's
    /// other gaps.
    pub(crate) fn derive_unevaluated(&mut self, context: Option<CalculationOptions>) {
        if self.may_call_uncomputable() {
            self.ensure_graph();
            let graph = self.graph.as_ref().expect("graph initialized");
            let now_serial = context.and_then(|context| context.now_serial);
            xlsx_calc::derive_unevaluated(&self.model, graph, now_serial, self.rand_seed);
            self.adopt_derived_unevaluated();
        }
    }

    /// takes the list a derivation marked on the graph as the session's.
    pub(crate) fn adopt_derived_unevaluated(&mut self) {
        if let Some(graph) = &self.graph {
            self.last_calculation.unevaluated_cells = unevaluated_cells(&graph.unevaluated_cells());
        }
    }

    /// whether any formula's text may call an uncomputable or unknown
    /// function, so a workbook without one derives nothing and builds no graph
    /// for it.
    fn may_call_uncomputable(&self) -> bool {
        let may_call = xlsx_calc::functions::may_call_uncomputable;
        self.model
            .defined_names
            .iter()
            .any(|defined| may_call(&defined.formula))
            || self.model.sheets.iter().any(|sheet| {
                sheet
                    .iter_cells()
                    .any(|(_, cell)| cell.formula.as_deref().is_some_and(may_call))
            })
    }

    fn ensure_graph(&mut self) {
        if self.graph.is_none() {
            self.graph = Some(self.copy_cell_graph(None));
            self.mark_graph_current();
        }
    }

    fn recalculate_cell_inputs(
        &mut self,
        touched: &[(SheetId, CellRef, Option<String>)],
        seeds: &[(SheetId, CellRef)],
        tables_changed: bool,
        options: CalculationOptions,
    ) -> RecalcResult {
        let result = recalculate_committed_cell_inputs(
            &mut self.model,
            &mut self.graph,
            touched,
            seeds,
            tables_changed,
            options,
            self.rand_seed,
        );
        if tables_changed {
            self.mark_graph_current();
        }
        result
    }

    fn mutation_result(
        &mut self,
        applied: bool,
        result: RecalcResult,
        seeds: &[(SheetId, CellRef)],
    ) -> MutationResult {
        self.dirty_geometry_cells(&result.changed);
        let seeds: HashSet<_> = seeds
            .iter()
            .map(|(sheet, cell)| (sheet.0, cell.row, cell.col))
            .collect();
        self.last_calculation = calculation_result(&result);
        MutationResult {
            applied,
            changed: result
                .changed
                .into_iter()
                .filter(|(sheet, cell)| !seeds.contains(&(sheet.0, cell.row, cell.col)))
                .map(|(sheet, cell)| CellAddress { sheet, cell })
                .collect(),
            cycle_cells: result
                .cycle_cells
                .into_iter()
                .map(|(sheet, cell)| CellAddress { sheet, cell })
                .collect(),
            limited_cells: result
                .limited_cells
                .into_iter()
                .map(|(sheet, cell)| CellAddress { sheet, cell })
                .collect(),
        }
    }

    fn active_sheet_after_ops(&self, ops: &[Op], active: SheetId) -> Option<SheetId> {
        let mut index = active.0 as usize;
        for op in ops {
            match *op {
                Op::AddSheet { index: added, .. } if index >= added => index += 1,
                Op::RemoveSheet { index: removed } => {
                    if index == removed {
                        return None;
                    }
                    if index > removed {
                        index -= 1;
                    }
                }
                Op::MoveSheet { from, to } => {
                    if index == from {
                        index = to;
                    } else if from < to && index > from && index <= to {
                        index -= 1;
                    } else if from > to && index >= to && index < from {
                        index += 1;
                    }
                }
                _ => {}
            }
        }
        Some(SheetId(index as u32))
    }

    /// `before` are the sheet names as they stood when `ops` were applied, so
    /// each op is read against the names it actually named rather than the ones
    /// the batch left behind. Returns the source cells written for the first time.
    fn apply_preserved_state_ops(&mut self, before: &[String], ops: &[Op]) -> Vec<SourceCell> {
        let mut written = Vec::new();
        let mut names = before.to_vec();
        for op in ops {
            self.moved_references_since_open |= self.moves_referenced_cells(&names, op);
            rename_sheet_view(&mut names, op);
        }
        for op in ops {
            match *op {
                // the text an emptied cell gets back by undo is the source's own
                Op::SetCell { ref cell, .. }
                    if cell.value == CellValue::Empty && cell.formula.is_none() => {}
                Op::SetCell { sheet, at, .. } => {
                    written.extend(self.invalidate_text_source(sheet, at));
                }
                Op::AddSheet { index, .. } => self.preserved.insert(index),
                Op::RemoveSheet { index } => self.preserved.remove(index),
                Op::MoveSheet { from, to } => self.preserved.move_sheet(from, to),
                Op::InsertRows { sheet, .. }
                | Op::DeleteRows { sheet, .. }
                | Op::InsertCols { sheet, .. }
                | Op::DeleteCols { sheet, .. }
                // a move carries each cell's shared-string provenance to its new
                // address the way an insert or delete does, and drops the
                // sheet's source coordinates, which a permutation cannot express
                | Op::MoveRows { sheet, .. }
                | Op::MoveCols { sheet, .. } => self.preserved.shift(sheet, op),
                _ => {}
            }
        }
        written
    }

    /// A sheet leaving or joining the appended tail shifts the ones after it,
    /// so whatever this replica holds by position follows the sheet it meant.
    fn rebase_sheet_positions(&mut self, before: &[String], after: &[String]) {
        if before == after {
            return;
        }
        self.preserved.rekey(before, after);
        let moved = |sheet: u32| {
            let key = before.get(sheet as usize)?;
            after.iter().position(|known| known == key)
        };
        let active = moved(self.active_sheet.0).map(|index| SheetId(index as u32));
        self.restore_active_sheet(active);
        let mut proposals = self.proposals.list().to_vec();
        for edit in proposals
            .iter_mut()
            .flat_map(|proposal| &mut proposal.edits)
        {
            match moved(edit.sheet) {
                Some(index) => edit.sheet = index as u32,
                None => edit.stale = Some(true),
            }
        }
        self.adopt_rebased_proposals(Some(proposals));
    }

    fn clamped_sheet(sheet: SheetId, model: &WorkbookModel) -> SheetId {
        let last = model.sheets.len().saturating_sub(1) as u32;
        SheetId(sheet.0.min(last))
    }

    fn history_sheet(&self, choice: SheetId, fallback: Option<SheetId>) -> Option<SheetId> {
        let index = Self::clamped_sheet(choice, &self.model).0 as usize;
        let keep = self.sheet_is_visible(index) || self.visible_sheet_neighbor(index).is_none();
        keep.then_some(choice).or(fallback)
    }

    fn restore_active_sheet(&mut self, previous: Option<SheetId>) {
        self.active_sheet = Self::clamped_sheet(previous.unwrap_or(self.active_sheet), &self.model);
        let index = self.active_sheet.0 as usize;
        if previous.is_none()
            && !self.sheet_is_visible(index)
            && let Some(neighbor) = self.visible_sheet_neighbor(index)
        {
            self.active_sheet = SheetId(neighbor as u32);
        }
    }

    pub fn last_calculation(&self) -> &CalculationResult {
        &self.last_calculation
    }
}

fn uniform<T: PartialEq + Clone>(mut values: impl Iterator<Item = T>) -> Option<T> {
    let first = values.next()?;
    values.all(|value| value == first).then_some(first)
}

fn number_format_kind(format: &NumberFormat) -> (NumberFormatKind, Option<String>) {
    match format {
        NumberFormat::Builtin { id: 0 } => (NumberFormatKind::Automatic, None),
        NumberFormat::Builtin { id: 49 } => (NumberFormatKind::PlainText, None),
        NumberFormat::Builtin { id: 9 | 10 } => (NumberFormatKind::Percent, None),
        NumberFormat::Builtin { id: 11 | 48 } => (NumberFormatKind::Scientific, None),
        NumberFormat::Builtin {
            id: 5..=8 | 41..=44,
        } => (NumberFormatKind::Currency, None),
        NumberFormat::Builtin { id: 14..=17 | 22 } => (NumberFormatKind::Date, None),
        NumberFormat::Builtin {
            id: 18..=21 | 45..=47,
        } => (NumberFormatKind::Time, None),
        NumberFormat::Builtin {
            id: 1..=4 | 37..=40,
        } => (NumberFormatKind::Number, None),
        NumberFormat::Builtin { .. } => (NumberFormatKind::Custom, None),
        NumberFormat::Custom { pattern }
            if pattern.contains('$')
                || pattern.contains('€')
                || pattern.contains('£')
                || pattern.contains('¥') =>
        {
            (NumberFormatKind::Currency, Some(pattern.clone()))
        }
        NumberFormat::Custom { pattern } if pattern.contains('%') => {
            (NumberFormatKind::Percent, Some(pattern.clone()))
        }
        NumberFormat::Custom { pattern } if pattern.contains("E+") || pattern.contains("E-") => {
            (NumberFormatKind::Scientific, Some(pattern.clone()))
        }
        NumberFormat::Custom { pattern } => (NumberFormatKind::Custom, Some(pattern.clone())),
    }
}

fn border_edges(border: &Border) -> [Option<&BorderEdge>; 4] {
    [
        border.left.as_ref(),
        border.top.as_ref(),
        border.right.as_ref(),
        border.bottom.as_ref(),
    ]
}

fn uniform_border_value<T: PartialEq + Clone>(
    formats: &[(CellRef, CellFormat)],
    value: impl Fn(&BorderEdge) -> T,
) -> Option<T> {
    uniform(
        formats
            .iter()
            .flat_map(|(_, format)| border_edges(&format.border))
            .flatten()
            .map(value),
    )
}

fn border_line_style(style: BorderStyle) -> BorderLineStyle {
    match style {
        BorderStyle::Dashed
        | BorderStyle::MediumDashed
        | BorderStyle::DashDot
        | BorderStyle::MediumDashDot
        | BorderStyle::DashDotDot
        | BorderStyle::MediumDashDotDot
        | BorderStyle::SlantDashDot => BorderLineStyle::Dashed,
        BorderStyle::Dotted | BorderStyle::Hair => BorderLineStyle::Dotted,
        BorderStyle::Double => BorderLineStyle::Double,
        BorderStyle::Thin | BorderStyle::Medium | BorderStyle::Thick => BorderLineStyle::Solid,
    }
}

fn detect_border_preset(
    formats: &[(CellRef, CellFormat)],
    range: CellRange,
) -> Option<BorderPreset> {
    if formats
        .iter()
        .all(|(_, format)| border_edges(&format.border).iter().all(Option::is_none))
    {
        return Some(BorderPreset::None);
    }
    [
        BorderPreset::All,
        BorderPreset::Outer,
        BorderPreset::Inner,
        BorderPreset::Horizontal,
        BorderPreset::Vertical,
        BorderPreset::Left,
        BorderPreset::Top,
        BorderPreset::Right,
        BorderPreset::Bottom,
    ]
    .into_iter()
    .find(|preset| {
        formats.iter().all(|(at, format)| {
            let border = &format.border;
            border.left.is_some() == border_expected(*preset, range, *at, 0)
                && border.top.is_some() == border_expected(*preset, range, *at, 1)
                && border.right.is_some() == border_expected(*preset, range, *at, 2)
                && border.bottom.is_some() == border_expected(*preset, range, *at, 3)
        })
    })
}

fn border_expected(preset: BorderPreset, range: CellRange, at: CellRef, side: u8) -> bool {
    let boundary = match side {
        0 => at.col == range.start.col,
        1 => at.row == range.start.row,
        2 => at.col == range.end.col,
        _ => at.row == range.end.row,
    };
    match preset {
        BorderPreset::All => true,
        BorderPreset::Inner => !boundary,
        BorderPreset::Horizontal => matches!(side, 1 | 3) && !boundary,
        BorderPreset::Vertical => matches!(side, 0 | 2) && !boundary,
        BorderPreset::Outer => boundary,
        BorderPreset::Left => side == 0 && boundary,
        BorderPreset::Top => side == 1 && boundary,
        BorderPreset::Right => side == 2 && boundary,
        BorderPreset::Bottom => side == 3 && boundary,
        BorderPreset::None => false,
    }
}

fn ranges_intersect(left: CellRange, right: CellRange) -> bool {
    left.start.row <= right.end.row
        && left.end.row >= right.start.row
        && left.start.col <= right.end.col
        && left.end.col >= right.start.col
}

fn authority_error(error: AuthorityError) -> Error {
    match error {
        AuthorityError::UndoRefused => Error::CollaborativeUndoRefused,
        AuthorityError::ClientIdConflict(client_id) => Error::ClientIdConflict(client_id),
        AuthorityError::InvalidStateVector(error) => Error::InvalidStateVector(error),
        AuthorityError::InvalidUpdate(error) => Error::InvalidUpdate(error),
        AuthorityError::InvalidState(error) => Error::CollaborativeState(error),
    }
}

fn validate_collaboration_client_id(client_id: u64) -> Result<()> {
    if client_id > MAX_COLLABORATION_CLIENT_ID {
        Err(Error::InvalidClientId {
            client_id,
            max: MAX_COLLABORATION_CLIENT_ID,
        })
    } else {
        Ok(())
    }
}

fn validate_collaboration_size(bytes: &[u8]) -> Result<()> {
    if bytes.len() > MAX_COLLABORATION_BYTES {
        Err(Error::CollaborationDataTooLarge {
            bytes: bytes.len(),
            max: MAX_COLLABORATION_BYTES,
        })
    } else {
        Ok(())
    }
}

fn validate_collaboration_state(bytes: usize, state_vector_entries: usize) -> Result<()> {
    if bytes > MAX_COLLABORATION_BYTES {
        return Err(Error::CollaborationDataTooLarge {
            bytes,
            max: MAX_COLLABORATION_BYTES,
        });
    }
    validate_collaboration_state_entries(state_vector_entries)
}

fn validate_collaboration_state_entries(entries: usize) -> Result<()> {
    if entries > MAX_COLLABORATION_STATE_VECTOR_ENTRIES as usize {
        Err(Error::CollaborativeState(format!(
            "state vector contains {entries} entries, exceeds the {MAX_COLLABORATION_STATE_VECTOR_ENTRIES}-entry limit"
        )))
    } else {
        Ok(())
    }
}

/// runs one marked mutation against a caller-supplied clock and reads its
/// stage durations off the marks; a stage the mutation skipped reads 0.
fn profiled<T>(
    now: &mut impl FnMut() -> f64,
    run: impl FnOnce(&mut dyn FnMut(EditStage)) -> Result<T>,
) -> Result<(T, EditProfile)> {
    let started = now();
    let mut stamps: Vec<(EditStage, f64)> = Vec::with_capacity(3);
    let value = run(&mut |stage| stamps.push((stage, now())))?;
    let finished = now();
    let at = |stage: EditStage| stamps.iter().find(|(s, _)| *s == stage).map(|(_, t)| *t);
    let validated = at(EditStage::Validated).unwrap_or(finished);
    let applied = at(EditStage::Applied).unwrap_or(validated);
    let recalculated = at(EditStage::Recalculated).unwrap_or(applied);
    Ok((
        value,
        EditProfile {
            validate_ms: validated - started,
            apply_ms: applied - validated,
            recalc_ms: recalculated - applied,
            result_ms: finished - recalculated,
        },
    ))
}

/// marks on `graph` the cells `calculation` left unevaluated.
fn assume_unevaluated(graph: &DepGraph, calculation: &CalculationResult) {
    graph.assume_unevaluated(calculation.unevaluated_cells.iter().map(|cell| {
        xlsx_calc::UnevaluatedCell {
            sheet: cell.address.sheet,
            cell: cell.address.cell,
            functions: cell.functions.clone(),
        }
    }));
}

fn recalculate_committed_cell_inputs(
    model: &mut WorkbookModel,
    graph: &mut Option<DepGraph>,
    touched: &[(SheetId, CellRef, Option<String>)],
    seeds: &[(SheetId, CellRef)],
    tables_changed: bool,
    options: CalculationOptions,
    rand_seed: Option<u32>,
) -> RecalcResult {
    if tables_changed {
        let (rebuilt, result) =
            rebuild_and_recalc_all_after(model, graph.as_ref(), options.now_serial, rand_seed);
        *graph = Some(rebuilt);
        result
    } else {
        recalculate_changed_cell_inputs(
            model,
            graph.as_mut().expect("graph initialized"),
            touched,
            seeds,
            options,
            rand_seed,
        )
    }
}

fn recalculate_changed_cell_inputs(
    model: &mut WorkbookModel,
    graph: &mut DepGraph,
    touched: &[(SheetId, CellRef, Option<String>)],
    seeds: &[(SheetId, CellRef)],
    options: CalculationOptions,
    rand_seed: Option<u32>,
) -> RecalcResult {
    for (sheet, cell, formula) in touched {
        graph.set_formula(*sheet, *cell, formula.as_deref());
    }
    recalc_after_with_seed(model, graph, seeds, options.now_serial, rand_seed)
}

fn calculation_result(result: &RecalcResult) -> CalculationResult {
    CalculationResult {
        changed: result
            .changed
            .iter()
            .map(|&(sheet, cell)| CellAddress { sheet, cell })
            .collect(),
        cycle_cells: result
            .cycle_cells
            .iter()
            .map(|&(sheet, cell)| CellAddress { sheet, cell })
            .collect(),
        limited_cells: result
            .limited_cells
            .iter()
            .map(|&(sheet, cell)| CellAddress { sheet, cell })
            .collect(),
        budget_exhausted: result.budget_exhausted,
        unevaluated_cells: unevaluated_cells(&result.unevaluated_cells),
    }
}

fn unevaluated_cells(cells: &[xlsx_calc::UnevaluatedCell]) -> Vec<UnevaluatedCell> {
    cells
        .iter()
        .map(|cell| UnevaluatedCell {
            address: CellAddress {
                sheet: cell.sheet,
                cell: cell.cell,
            },
            functions: cell.functions.clone(),
        })
        .collect()
}

/// the collaboration document carries cells, not the rectangle a `t="array"`
/// formula fills, so each projection re-adopts the anchors it still holds.
fn retain_array_formulas(current: &WorkbookModel, projected: &mut WorkbookModel) {
    for (index, sheet) in projected.sheets.iter_mut().enumerate() {
        let Some(source) = current.sheets.get(index) else {
            continue;
        };
        let anchors: Vec<_> = source
            .array_formulas()
            .filter(|(at, _)| {
                let formula = sheet.cell(*at).and_then(|cell| cell.formula.as_deref());
                formula.is_some()
                    && formula == source.cell(*at).and_then(|cell| cell.formula.as_deref())
            })
            .collect();
        for (at, range) in anchors {
            sheet.set_array_formula(at, range);
        }
    }
}

fn retain_formula_caches(current: &WorkbookModel, projected: &mut WorkbookModel) {
    for (sheet_index, sheet) in projected.sheets.iter_mut().enumerate() {
        let Some(current_sheet) = current.sheets.get(sheet_index) else {
            continue;
        };
        let caches = sheet
            .iter_cells()
            .filter_map(|(at, cell)| {
                let formula = cell.formula.as_deref()?;
                let current_cell = current_sheet.cell(at)?;
                (current_cell.formula.as_deref() == Some(formula))
                    .then(|| (at, current_cell.value.clone()))
            })
            .collect::<Vec<_>>();
        for (at, value) in caches {
            let mut cell = sheet.cell(at).cloned().expect("cache target exists");
            cell.value = value;
            sheet.set_cell(at, cell);
        }
    }
}

fn changed_cells_between(before: &WorkbookModel, after: &WorkbookModel) -> Vec<CellAddress> {
    let mut changed = Vec::new();
    for sheet_index in 0..before.sheets.len().max(after.sheets.len()) {
        let sheet = SheetId(sheet_index as u32);
        let mut cells = BTreeSet::new();
        if let Some(before_sheet) = before.sheets.get(sheet_index) {
            cells.extend(
                before_sheet
                    .iter_cells()
                    .map(|(cell, _)| (cell.row, cell.col)),
            );
        }
        if let Some(after_sheet) = after.sheets.get(sheet_index) {
            cells.extend(
                after_sheet
                    .iter_cells()
                    .map(|(cell, _)| (cell.row, cell.col)),
            );
        }
        for (row, col) in cells {
            let cell = CellRef::new(row, col);
            let before_cell = before
                .sheets
                .get(sheet_index)
                .and_then(|sheet| sheet.cell(cell));
            let after_cell = after
                .sheets
                .get(sheet_index)
                .and_then(|sheet| sheet.cell(cell));
            if before_cell != after_cell {
                changed.push(CellAddress { sheet, cell });
            }
        }
    }
    changed
}

/// Refuses an edit that would move a table created since the workbook was opened.
fn refuse_created_table_shift(model: &WorkbookModel, op: &Op) -> Result<()> {
    let (sheet, at, rows) = match *op {
        Op::InsertRows { sheet, at, .. } | Op::DeleteRows { sheet, at, .. } => (sheet, at, true),
        Op::InsertCols { sheet, at, .. } | Op::DeleteCols { sheet, at, .. } => (sheet, at, false),
        _ => return Ok(()),
    };
    match model.tables.iter().find(|table| {
        let end = table.range.end;
        table.created.is_some()
            && table.sheet == sheet
            && at <= if rows { end.row } else { end.col }
    }) {
        Some(table) => Err(Error::InvalidOperation(format!(
            "table {:?} covers cells this edit would move, and tables cannot be moved yet",
            table.name
        ))),
        None => Ok(()),
    }
}

/// What a collaborative batch may not do. `sheets` is the sheet count the batch
/// starts from, so a batch can append more than one sheet.
fn refuse_collaborative_structure(ops: &[Op], mut sheets: usize) -> Result<()> {
    for op in ops {
        match op {
            Op::AddPicture { .. } | Op::SetPictureAnchor { .. } | Op::RemovePicture { .. } => {
                return Err(Error::CollaborativeStructureOperation);
            }
            Op::AddSheet { index, .. } if *index == sheets => sheets += 1,
            Op::AddSheet { .. } => return Err(Error::CollaborativeSheetPosition),
            Op::SetDefinedName { name, .. } | Op::DeleteDefinedName { name, .. }
                if !name.eq_ignore_ascii_case(FILTER_DATABASE_NAME) => {}
            Op::AddConditionalFormat { .. }
            | Op::RemoveConditionalFormat { .. }
            | Op::SetAutoFilter { .. } => {}
            // data validation edits are read one release before they are written, so
            // tabs of both releases agree
            op if is_structural_op(op) && !is_collaborative_local_layout_op(op) => {
                return Err(Error::CollaborativeStructureOperation);
            }
            _ => {}
        }
    }
    Ok(())
}

/// The rules a sheet may grow to in a collaborative session, the most the
/// reader takes back from a file. Replicas may pass it together, so only local
/// growth stops here.
const MAX_SHARED_RULES_PER_SHEET: usize = 65_536;

fn refuse_rule_growth(before: &WorkbookModel, after: &WorkbookModel) -> Result<()> {
    let rules = |sheet: &xlsx_model::Sheet| {
        sheet
            .conditional_formats
            .iter()
            .map(|group| group.rules.len())
            .sum::<usize>()
    };
    for (index, sheet) in after.sheets.iter().enumerate() {
        let count = rules(sheet);
        if count > MAX_SHARED_RULES_PER_SHEET
            && before
                .sheets
                .get(index)
                .is_none_or(|sheet| rules(sheet) < count)
        {
            return Err(Error::InvalidOperation(
                "this sheet holds the most conditional formats a collaborative session keeps"
                    .to_owned(),
            ));
        }
    }
    Ok(())
}

fn validate_model(model: &WorkbookModel) -> Result<()> {
    if xlsx_model::workbook::defined_names_bytes(&model.defined_names)
        > xlsx_model::workbook::MAX_DEFINED_NAME_BYTES
    {
        return Err(Error::InvalidOperation(
            "defined name table exceeds the size limit".to_owned(),
        ));
    }
    validate_model_sheets(model)
}

/// A batch applied to a scratch model plus its inverse; committing adopts the
/// scratch model instead of replaying.
struct StagedApply {
    model: WorkbookModel,
    inverse: Vec<Op>,
    /// The ops have a row or column edit that the workbook used to refuse.
    refused_before: bool,
}

struct StagedOps {
    apply: StagedApply,
    origins: Vec<Option<usize>>,
    axes: Vec<Option<xlsx_parse::SheetAxes>>,
    auxiliary_changed: bool,
}

struct PreparedOps {
    commit: PreparedCommit,
    active_sheet: Option<SheetId>,
    active_sheet_history: Option<SheetId>,
    scope: CalculationScope,
    rewritten: Vec<(SheetId, CellRef)>,
    staged_calculation: Option<(DepGraph, RecalcResult, Option<CalculationResult>)>,
}

enum PreviousDimensions<'a> {
    Take(&'a mut WorkbookModel),
    Copy(&'a WorkbookModel),
}

impl StagedApply {
    fn new(model: WorkbookModel, inverse: Vec<Op>) -> Self {
        Self {
            model,
            inverse,
            refused_before: false,
        }
    }
}

impl Workbook {
    /// Model writes funnel through here, `commit_*` or `rebuild_and_recalculate`;
    /// charts revalidate against their refresh value after the bump. Screen
    /// frames paint no conditional result from before it.
    fn bump_model_epoch(&mut self) {
        self.model_epoch = self.model_epoch.wrapping_add(1);
        self.conditional_cells_moved();
    }

    /// [`Self::bump_model_epoch`] for cell inputs written in place, typed into
    /// one cell or sent as a batch, or a recalculation, after which screen
    /// frames may paint a cell's conditional result from before it until the
    /// cell is decided again.
    fn bump_model_epoch_keeping_results(&mut self) {
        self.model_epoch = self.model_epoch.wrapping_add(1);
    }

    fn conditional_cells_moved(&mut self) {
        self.conditional_cache
            .get_mut()
            .unwrap_or_else(|e| e.into_inner())
            .cells_moved();
    }

    /// The one way a model becomes this workbook's own. Per-op commit paths
    /// fold their op list into the `sheet_info` memo after this; wholesale
    /// replacements (snapshot restore, remote state, replayed history) must
    /// `invalidate_sheet_info` instead — there is no op list that explains
    /// what changed.
    fn install_model(&mut self, model: WorkbookModel) -> Result<()> {
        self.bump_model_epoch();
        self.clear_geometry();
        self.invalidate_sheet_info();
        self.model = model;
        Ok(())
    }

    fn with_staged_model<T>(&mut self, read: impl FnOnce(&WorkbookModel) -> T) -> T {
        if self.is_collaborative() {
            with_shared_model(&mut self.model, read)
        } else {
            read(&self.model)
        }
    }

    fn derive_replica_hidden_sizes(
        &mut self,
        model: &mut WorkbookModel,
        next: &WorkbookStructure,
        authored: Option<LocalDimensions>,
    ) {
        if let WorkbookMode::Collaborative { structure } = &self.mode {
            derive_replica_hidden_sizes(
                (model, &next.sheet_keys),
                (
                    PreviousDimensions::Take(&mut self.model),
                    &structure.sheet_keys,
                ),
                authored,
            );
        }
    }

    fn preview_replica_hidden_sizes(
        &self,
        model: &mut WorkbookModel,
        next: &WorkbookStructure,
        authored: Option<LocalDimensions>,
    ) {
        if let WorkbookMode::Collaborative { structure } = &self.mode {
            derive_replica_hidden_sizes(
                (model, &next.sheet_keys),
                (PreviousDimensions::Copy(&self.model), &structure.sheet_keys),
                authored,
            );
        }
    }
}

/// Everything a single sheet must satisfy on its own. A batch of ops passes
/// through states no finished model may hold, so the cross-sheet invariants
/// are checked once the batch is whole rather than after every op.
fn validate_model_sheets(model: &WorkbookModel) -> Result<()> {
    if model.sheets.is_empty() {
        return Err(Error::NoSheets);
    }
    for defined in &model.defined_names {
        if defined
            .local_sheet
            .is_some_and(|sheet| sheet.0 as usize >= model.sheets.len())
        {
            return Err(Error::InvalidOperation(format!(
                "defined name {} has an invalid sheet scope",
                defined.name
            )));
        }
        if defined.formula.len() > xlsx_calc::lexer::MAX_FORMULA_BYTES {
            return Err(Error::InvalidOperation(format!(
                "defined name {} has a formula above the length limit",
                defined.name
            )));
        }
    }
    let mut names = HashSet::with_capacity(model.sheets.len());
    for sheet in &model.sheets {
        if let Some(pane) = sheet.freeze_pane
            && (pane.rows > MAX_ROWS
                || pane.cols > MAX_COLS
                || pane.top_left.row >= MAX_ROWS
                || pane.top_left.col >= MAX_COLS)
        {
            return Err(Error::InvalidOperation(format!(
                "sheet {} has an invalid freeze pane",
                sheet.name
            )));
        }
        validate_hyperlinks(&sheet.hyperlinks)?;
        validate_charts(&sheet.charts)?;
        validate_sheet_name(&sheet.name)?;
        if !names.insert(sheet.name.to_lowercase()) {
            return Err(Error::InvalidOperation(format!(
                "duplicate sheet name: {}",
                sheet.name
            )));
        }
        for (cell, stored) in sheet.iter_cells() {
            xlsx_model::progress::tick();
            validate_cell_ref(cell)?;
            if matches!(stored.value, CellValue::Number { value } if !value.is_finite()) {
                return Err(Error::InvalidOperation(
                    "workbook contains a non-finite cell number".to_string(),
                ));
            }
            if matches!(&stored.value, CellValue::Text { value } if value.chars().count() > xlsx_calc::eval::MAX_CELL_TEXT_CHARS)
            {
                return Err(Error::InvalidOperation(
                    "workbook contains cell text above Excel's length limit".to_string(),
                ));
            }
            if stored
                .formula
                .as_ref()
                .is_some_and(|formula| formula.len() > xlsx_calc::lexer::MAX_FORMULA_BYTES)
            {
                return Err(Error::InvalidOperation(
                    "workbook contains a formula above the length limit".to_string(),
                ));
            }
            if stored
                .style
                .is_some_and(|style| style as usize >= model.styles.cell_xfs.len().max(1))
            {
                return Err(Error::InvalidOperation(
                    "workbook contains an invalid cell style index".to_string(),
                ));
            }
        }
        for (&column, &width) in &sheet.col_widths {
            if column >= MAX_COLS || !width.is_finite() || !(0.0..=MAX_COL_WIDTH).contains(&width) {
                return Err(Error::InvalidOperation(
                    "workbook contains an invalid column width".to_string(),
                ));
            }
        }
        for (&row, &height) in &sheet.row_heights {
            if row >= MAX_ROWS || !height.is_finite() || !(0.0..=MAX_ROW_HEIGHT).contains(&height) {
                return Err(Error::InvalidOperation(
                    "workbook contains an invalid row height".to_string(),
                ));
            }
        }
        for (&column, &width) in &sheet.hidden_col_widths {
            if column >= MAX_COLS
                || !width.is_finite()
                || !(0.0..=MAX_COL_WIDTH).contains(&width)
                || width == 0.0
                || sheet.col_widths.get(&column) != Some(&0.0)
            {
                return Err(Error::InvalidOperation(
                    "workbook contains an invalid hidden column width".to_string(),
                ));
            }
        }
        for (&row, &height) in &sheet.hidden_row_heights {
            if row >= MAX_ROWS
                || !height.is_finite()
                || !(0.0..=MAX_ROW_HEIGHT).contains(&height)
                || height == 0.0
                || sheet.row_heights.get(&row) != Some(&0.0)
            {
                return Err(Error::InvalidOperation(
                    "workbook contains an invalid hidden row height".to_string(),
                ));
            }
        }
        for range in &sheet.merges {
            validate_range(*range)?;
        }
        if merge_overlap::any_overlap(&sheet.merges) {
            return Err(Error::InvalidOperation(
                "workbook contains overlapping merged ranges".to_string(),
            ));
        }
    }
    Ok(())
}

/// One anchor in one drawing is a single element, whatever number of sheets
/// point at it. A local batch that repins only some of them would build a
/// workbook that saves nowhere, so it is refused before it is committed.
///
/// This is a local decision about a local edit. It cannot be asked of an
/// arriving update: two replicas can each hold a legal half and only disagree
/// once merged, and a merge that can be refused is a merge that depends on
/// delivery order. What arrives is projected instead.
fn validate_shared_drawings(model: &WorkbookModel) -> Result<()> {
    match xlsx_parse::conflicting_drawing_anchor(model) {
        Some((drawing, index, _, _)) => Err(Error::InvalidOperation(format!(
            "anchor {index} of {drawing} is held by two sheets that disagree on where it sits"
        ))),
        None => Ok(()),
    }
}

fn worksheet_edit_target(op: &Op) -> Option<SheetId> {
    match op {
        Op::SetCell { sheet, .. }
        | Op::InsertRows { sheet, .. }
        | Op::DeleteRows { sheet, .. }
        | Op::InsertCols { sheet, .. }
        | Op::DeleteCols { sheet, .. }
        | Op::MoveRows { sheet, .. }
        | Op::MoveCols { sheet, .. }
        | Op::RestoreArrayFormula { sheet, .. }
        | Op::ClipArrayFormula { sheet, .. }
        | Op::SetColWidth { sheet, .. }
        | Op::SetColVisibility { sheet, .. }
        | Op::SetColsVisibility { sheet, .. }
        | Op::RestoreColDimension { sheet, .. }
        | Op::SetRowHeight { sheet, .. }
        | Op::SetRowVisibility { sheet, .. }
        | Op::SetRowsVisibility { sheet, .. }
        | Op::RestoreRowDimension { sheet, .. }
        | Op::SetFreezePane { sheet, .. }
        | Op::SetHyperlinks { sheet, .. }
        | Op::SetHyperlink { sheet, .. }
        | Op::RemoveHyperlink { sheet, .. }
        | Op::AddConditionalFormat { sheet, .. }
        | Op::RemoveConditionalFormat { sheet, .. }
        | Op::SetConditionalFormats { sheet, .. }
        | Op::AddDataValidation { sheet, .. }
        | Op::RemoveDataValidation { sheet, .. }
        | Op::SetDataValidations { sheet, .. }
        | Op::SetAutoFilter { sheet, .. }
        | Op::RestoreAutoFilter { sheet, .. }
        | Op::AddTable { sheet, .. }
        | Op::RestoreColStyles { sheet, .. }
        | Op::RestoreRowStyles { sheet, .. }
        | Op::SetCharts { sheet, .. }
        | Op::SetChartAnchor { sheet, .. }
        | Op::AddPicture { sheet, .. }
        | Op::SetPictureAnchor { sheet, .. }
        | Op::RemovePicture { sheet, .. }
        | Op::MergeCells { sheet, .. }
        | Op::UnmergeCells { sheet, .. }
        | Op::PatchRangeStyle { sheet, .. }
        | Op::SetRangeNumberFormat { sheet, .. }
        | Op::ApplyRangeFormat { sheet, .. } => Some(*sheet),
        Op::AddSheet { .. }
        | Op::RemoveSheet { .. }
        | Op::MoveSheet { .. }
        | Op::RenameSheet { .. }
        | Op::RestoreSheet { .. }
        | Op::SetDefinedNames { .. }
        | Op::SetTables { .. }
        | Op::RestoreTable { .. }
        | Op::RestoreTableColumn { .. }
        | Op::SetDefinedName { .. }
        | Op::DeleteDefinedName { .. } => None,
    }
}

fn validate_op(model: &WorkbookModel, op: &Op) -> Result<()> {
    match op {
        Op::SetCell { sheet, at, .. } => {
            require_sheet(model, *sheet)?;
            validate_cell_ref(*at)?;
        }
        Op::InsertRows {
            sheet, at, count, ..
        }
        | Op::DeleteRows {
            sheet, at, count, ..
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("row", *at, *count, MAX_ROWS)?;
        }
        Op::InsertCols {
            sheet, at, count, ..
        }
        | Op::DeleteCols {
            sheet, at, count, ..
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("column", *at, *count, MAX_COLS)?;
        }
        // a move is a structural track edit like an insert or delete, but its
        // run and destination are both user coordinates, so both are checked
        // here. `before` may name the gap after the last track, which is where
        // a move past the end lands and the applier accepts. Whether the moved
        // tracks can carry the sheet's merges and tables is the applier's
        // call: `MoveNotSupported` from `apply`.
        Op::MoveRows {
            sheet,
            row,
            count,
            before,
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("row", *row, *count, MAX_ROWS)?;
            if *before > MAX_ROWS {
                return Err(Error::InvalidOperation(format!(
                    "row move destination {} is out of range",
                    u64::from(*before) + 1
                )));
            }
        }
        Op::MoveCols {
            sheet,
            col,
            count,
            before,
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("column", *col, *count, MAX_COLS)?;
            if *before > MAX_COLS {
                return Err(Error::InvalidOperation(format!(
                    "column move destination {} is out of range",
                    u64::from(*before) + 1
                )));
            }
        }
        Op::RestoreArrayFormula {
            sheet,
            anchor,
            spill,
        } => {
            require_sheet(model, *sheet)?;
            validate_range(*spill)?;
            validate_cell_ref(*anchor)?;
            if !spill.contains(*anchor) {
                return Err(Error::InvalidOperation(format!(
                    "array formula anchor {anchor:?} is outside its restored range"
                )));
            }
        }
        Op::ClipArrayFormula {
            sheet,
            anchor,
            spill,
        } => {
            require_sheet(model, *sheet)?;
            validate_range(*spill)?;
            validate_cell_ref(*anchor)?;
            if !spill.contains(*anchor) {
                return Err(Error::InvalidOperation(format!(
                    "array formula anchor {anchor:?} is outside its clipped range"
                )));
            }
        }
        Op::SetColWidth { sheet, col, width } => {
            require_sheet(model, *sheet)?;
            if *col >= MAX_COLS {
                return Err(Error::InvalidOperation(format!(
                    "column {} is out of range",
                    u64::from(*col) + 1
                )));
            }
            if width
                .is_some_and(|width| !width.is_finite() || !(0.0..=MAX_COL_WIDTH).contains(&width))
            {
                return Err(Error::InvalidOperation(format!(
                    "column width must be between 0 and {MAX_COL_WIDTH}"
                )));
            }
        }
        Op::SetColVisibility { sheet, col, .. } => {
            require_sheet(model, *sheet)?;
            if *col >= MAX_COLS {
                return Err(Error::InvalidOperation(format!(
                    "column {} is out of range",
                    u64::from(*col) + 1
                )));
            }
        }
        // a visibility range is refused the way an insert or delete of the
        // same span is: a zero count or a span past the sheet edge is not a
        // range the sheet can hold
        Op::SetColsVisibility {
            sheet, col, count, ..
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("column", *col, *count, MAX_COLS)?;
        }
        Op::SetRowsVisibility {
            sheet, row, count, ..
        } => {
            require_sheet(model, *sheet)?;
            validate_axis("row", *row, *count, MAX_ROWS)?;
        }
        Op::RestoreColDimension {
            sheet,
            col,
            width,
            hidden_width,
        } => {
            require_sheet(model, *sheet)?;
            if *col >= MAX_COLS
                || width.is_some_and(|value| {
                    !value.is_finite() || !(0.0..=MAX_COL_WIDTH).contains(&value)
                })
                || hidden_width.is_some_and(|value| {
                    !value.is_finite() || !(0.0..=MAX_COL_WIDTH).contains(&value) || value == 0.0
                })
                || hidden_width.is_some() && *width != Some(0.0)
            {
                return Err(Error::InvalidOperation(
                    "invalid column dimension restore".to_string(),
                ));
            }
        }
        Op::SetRowHeight { sheet, row, height } => {
            require_sheet(model, *sheet)?;
            if *row >= MAX_ROWS {
                return Err(Error::InvalidOperation(format!(
                    "row {} is out of range",
                    u64::from(*row) + 1
                )));
            }
            if height.is_some_and(|height| {
                !height.is_finite() || !(0.0..=MAX_ROW_HEIGHT).contains(&height)
            }) {
                return Err(Error::InvalidOperation(format!(
                    "row height must be between 0 and {MAX_ROW_HEIGHT}"
                )));
            }
        }
        Op::SetRowVisibility { sheet, row, .. } => {
            require_sheet(model, *sheet)?;
            if *row >= MAX_ROWS {
                return Err(Error::InvalidOperation(format!(
                    "row {} is out of range",
                    u64::from(*row) + 1
                )));
            }
        }
        Op::RestoreRowDimension {
            sheet,
            row,
            height,
            hidden_height,
        } => {
            require_sheet(model, *sheet)?;
            if *row >= MAX_ROWS
                || height.is_some_and(|value| {
                    !value.is_finite() || !(0.0..=MAX_ROW_HEIGHT).contains(&value)
                })
                || hidden_height.is_some_and(|value| {
                    !value.is_finite() || !(0.0..=MAX_ROW_HEIGHT).contains(&value) || value == 0.0
                })
                || hidden_height.is_some() && *height != Some(0.0)
            {
                return Err(Error::InvalidOperation(
                    "invalid row dimension restore".to_string(),
                ));
            }
        }
        Op::SetAutoFilter { sheet, range } => {
            require_sheet(model, *sheet)?;
            if let Some(range) = range {
                validate_cell_ref(range.start)?;
                validate_cell_ref(range.end)?;
            }
        }
        Op::AddTable { sheet, range, .. } => {
            require_sheet(model, *sheet)?;
            validate_range(*range)?;
        }
        Op::SetFreezePane { sheet, pane } => {
            require_sheet(model, *sheet)?;
            if pane.is_some_and(|pane| {
                pane.rows > MAX_ROWS
                    || pane.cols > MAX_COLS
                    || pane.top_left.row >= MAX_ROWS
                    || pane.top_left.col >= MAX_COLS
            }) {
                return Err(Error::InvalidOperation(
                    "freeze pane is out of range".to_string(),
                ));
            }
        }
        Op::SetHyperlinks { sheet, hyperlinks } => {
            require_sheet(model, *sheet)?;
            validate_hyperlinks(hyperlinks)?;
        }
        Op::SetHyperlink { sheet, hyperlink } => {
            validate_hyperlink_edit_baseline(&require_sheet(model, *sheet)?.hyperlinks)
                .map_err(Error::InvalidOperation)?;
            validate_hyperlinks(std::slice::from_ref(hyperlink))?;
            if [
                &hyperlink.external_target,
                &hyperlink.location,
                &hyperlink.tooltip,
                &hyperlink.display,
            ]
            .into_iter()
            .flatten()
            .any(String::is_empty)
            {
                return Err(Error::InvalidOperation(
                    "hyperlink field must not be empty".to_string(),
                ));
            }
        }
        Op::RemoveHyperlink { sheet, range } => {
            validate_hyperlink_edit_baseline(&require_sheet(model, *sheet)?.hyperlinks)
                .map_err(Error::InvalidOperation)?;
            validate_range(*range)?;
        }
        Op::AddConditionalFormat { sheet, range, .. }
        | Op::AddDataValidation { sheet, range, .. }
        | Op::RemoveDataValidation { sheet, range } => {
            require_sheet(model, *sheet)?;
            validate_range(*range)?;
        }
        Op::RemoveConditionalFormat { sheet, id } => {
            require_sheet(model, *sheet)?;
            if id.is_empty() {
                return Err(Error::InvalidOperation(
                    "conditional format id must not be empty".to_string(),
                ));
            }
        }
        Op::AddPicture { .. } | Op::SetPictureAnchor { .. } | Op::RemovePicture { .. } => {
            pictures::validate(model, op)?;
        }
        Op::SetChartAnchor {
            sheet,
            frame,
            part,
            from,
            to,
        } => {
            let sheet_ref = require_sheet(model, *sheet)?;
            let chart = sheet_ref
                .charts
                .iter()
                .find(|chart| chart.frame_id() == *frame)
                .ok_or_else(|| chart_frame_not_found(frame))?;
            if !chart.is_recorded_frame(part, *from) {
                return Err(Error::ChartFrameShifted {
                    frame: frame.clone(),
                });
            }
            validate_anchor_change(*from, *to, frame)?;
            // a peer judges this anchor on its own terms, so this replica has
            // to as well: anything it accepts that they refuse would be
            // published and dropped, taking the rest of the session with it.
            validate_intrinsic_anchor(*to)?;
            resolve_chart_anchor(*to, &GridGeometry::new(sheet_ref, &model.styles), 0, 0)
                .map_err(|error| Error::InvalidOperation(error.to_string()))?;
        }
        Op::MergeCells { sheet, range } | Op::UnmergeCells { sheet, range } => {
            require_sheet(model, *sheet)?;
            validate_range(*range)?;
            if matches!(op, Op::MergeCells { .. })
                && range.start.row == range.end.row
                && range.start.col == range.end.col
            {
                return Err(Error::InvalidOperation(
                    "merged range must contain at least two cells".to_string(),
                ));
            }
        }
        Op::PatchRangeStyle { sheet, range, .. }
        | Op::SetRangeNumberFormat { sheet, range, .. }
        | Op::ApplyRangeFormat { sheet, range, .. } => {
            require_sheet(model, *sheet)?;
            validate_range(*range)?;
            validate_range_size(*range)?;
        }
        Op::AddSheet { index, .. } => {
            if *index > model.sheets.len() {
                return Err(Error::InvalidOperation(format!(
                    "sheet index {index} out of range"
                )));
            }
        }
        Op::RemoveSheet { index } => {
            if *index >= model.sheets.len() {
                return Err(Error::InvalidOperation(format!(
                    "sheet index {index} out of range"
                )));
            }
        }
        Op::MoveSheet { from, to } => {
            require_sheet(model, SheetId(*from as u32))?;
            require_sheet(model, SheetId(*to as u32))?;
        }
        Op::RenameSheet { sheet, .. } => {
            require_sheet(model, *sheet)?;
        }
        Op::SetDefinedName { .. } | Op::DeleteDefinedName { .. } => {}
        Op::RestoreSheet { .. }
        | Op::SetDefinedNames { .. }
        | Op::SetTables { .. }
        | Op::RestoreTable { .. }
        | Op::RestoreTableColumn { .. }
        | Op::SetCharts { .. }
        | Op::SetConditionalFormats { .. }
        | Op::SetDataValidations { .. }
        | Op::RestoreAutoFilter { .. }
        | Op::RestoreColStyles { .. }
        | Op::RestoreRowStyles { .. } => {
            return Err(Error::InvalidOperation(
                "restore sheet operations are internal".to_string(),
            ));
        }
    }
    Ok(())
}

fn validate_insert_capacity(model: &WorkbookModel, op: &Op) -> Result<()> {
    match *op {
        Op::InsertRows {
            sheet, at, count, ..
        } => {
            let sheet = require_sheet(model, sheet)?;
            let cutoff = MAX_ROWS - count;
            let loses_cells = sheet
                .iter_cells()
                .any(|(cell, _)| cell.row >= at && cell.row >= cutoff);
            let loses_merges = sheet
                .merges
                .iter()
                .any(|range| range.end.row >= at && range.end.row >= cutoff);
            let loses_hyperlinks = sheet
                .hyperlinks
                .iter()
                .any(|link| link.range.end.row >= at && link.range.end.row >= cutoff);
            if loses_cells || loses_merges || loses_hyperlinks {
                return Err(Error::InvalidOperation(
                    "row insertion would discard content at the sheet boundary".to_string(),
                ));
            }
            refuse_off_grid_chart_anchors(sheet, op, "row")?;
        }
        Op::InsertCols {
            sheet, at, count, ..
        } => {
            let sheet = require_sheet(model, sheet)?;
            let cutoff = MAX_COLS - count;
            let loses_cells = sheet
                .iter_cells()
                .any(|(cell, _)| cell.col >= at && cell.col >= cutoff);
            let loses_merges = sheet
                .merges
                .iter()
                .any(|range| range.end.col >= at && range.end.col >= cutoff);
            let loses_hyperlinks = sheet
                .hyperlinks
                .iter()
                .any(|link| link.range.end.col >= at && link.range.end.col >= cutoff);
            if loses_cells || loses_merges || loses_hyperlinks {
                return Err(Error::InvalidOperation(
                    "column insertion would discard content at the sheet boundary".to_string(),
                ));
            }
            refuse_off_grid_chart_anchors(sheet, op, "column")?;
        }
        _ => {}
    }
    Ok(())
}

/// An insertion that would push a marker a chart must move off the grid is
/// refused: clamping it would resize an object whose `editAs` forbids resizing.
fn refuse_off_grid_chart_anchors(sheet: &Sheet, op: &Op, axis: &str) -> Result<()> {
    let fits = |anchor| insertion_keeps_chart_anchor_on_grid(anchor, op);
    if !sheet.pictures.is_empty()
        && (sheet.pictures.added.iter().any(|p| !fits(p.anchor))
            || sheet
                .pictures
                .changed
                .values()
                .any(|p| !p.removed && !fits(p.anchor)))
    {
        return Err(Error::InvalidOperation(pictures::BOUNDS.into()));
    }
    if sheet
        .charts
        .iter()
        .all(|chart| insertion_keeps_chart_anchor_on_grid(chart.anchor, op))
    {
        return Ok(());
    }
    Err(Error::InvalidOperation(format!(
        "{axis} insertion would push a chart anchor past the sheet boundary"
    )))
}

fn require_sheet(model: &WorkbookModel, sheet: SheetId) -> Result<&Sheet> {
    model.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))
}

fn validate_sheet_name(name: &str) -> Result<()> {
    let invalid = name.is_empty()
        || name.chars().count() > 31
        || name.starts_with('\'')
        || name.ends_with('\'')
        || name
            .chars()
            .any(|character| matches!(character, ':' | '\\' | '/' | '?' | '*' | '[' | ']'));
    if invalid {
        return Err(Error::InvalidOperation(format!(
            "invalid sheet name: {name:?}"
        )));
    }
    Ok(())
}

fn validate_cell_ref(cell: CellRef) -> Result<()> {
    if cell.row >= MAX_ROWS || cell.col >= MAX_COLS {
        return Err(Error::CellOutOfRange(cell));
    }
    Ok(())
}

fn validate_range(range: CellRange) -> Result<()> {
    validate_cell_ref(range.start)?;
    validate_cell_ref(range.end)?;
    if range.start.row > range.end.row || range.start.col > range.end.col {
        return Err(Error::InvalidOperation(
            "range start must be above and left of range end".to_string(),
        ));
    }
    Ok(())
}

/// Row-major cells of a validated range.
fn cells_in(range: CellRange) -> impl Iterator<Item = CellRef> {
    (range.start.row..=range.end.row).flat_map(move |row| {
        (range.start.col..=range.end.col).map(move |col| CellRef::new(row, col))
    })
}

/// A chart part is only ever preserved from the package it was read with;
/// this crate cannot create one. A chart-bearing model with no source package
/// would save as a workbook that lost every chart, so it is refused instead.
fn validate_chart_source(model: &WorkbookModel, has_source_package: bool) -> Result<()> {
    if !has_source_package
        && model
            .sheets
            .iter()
            .any(|sheet| !sheet.pictures.changed.is_empty())
    {
        return Err(Error::InvalidOperation(pictures::STALE.into()));
    }
    if has_source_package || model.sheets.iter().all(|sheet| sheet.charts.is_empty()) {
        return Ok(());
    }
    Err(Error::InvalidOperation(
        "charts can only be preserved from a source package, and this workbook has none"
            .to_string(),
    ))
}

fn validate_charts(charts: &[SheetChart]) -> Result<()> {
    if charts.len() > MAX_CHARTS_PER_SHEET {
        return Err(Error::InvalidOperation(
            "sheet contains too many charts".to_string(),
        ));
    }
    let mut identities = HashSet::with_capacity(charts.len());
    for chart in charts {
        if chart.part.is_empty() || chart.drawing.is_empty() {
            return Err(Error::InvalidOperation(
                "chart must name its part and drawing".to_string(),
            ));
        }
        if chart.part.len() > MAX_CHART_FIELD_BYTES
            || chart.drawing.len() > MAX_CHART_FIELD_BYTES
            || chart.refs.len() > MAX_CHART_REFS_PER_CHART
        {
            return Err(Error::InvalidOperation(
                "chart exceeds the supported size".to_string(),
            ));
        }
        for path in [&chart.part, &chart.drawing] {
            if !is_package_part_path(path) {
                return Err(Error::InvalidOperation(format!(
                    "chart names {path}, which is not a package part path"
                )));
            }
        }
        if chart.anchor_index >= MAX_CHART_ANCHORS_PER_DRAWING {
            return Err(Error::InvalidOperation(
                "chart anchor index is out of range".to_string(),
            ));
        }
        if !identities.insert((&chart.drawing, chart.anchor_index)) {
            return Err(Error::InvalidOperation(
                "two charts claim the same drawing anchor".to_string(),
            ));
        }
        if let Some(xml) = &chart.raw_xml
            && xml.len() > xlsx_parse::MAX_TREE_BYTES
        {
            return Err(Error::InvalidOperation(
                "chart XML exceeds the supported size".into(),
            ));
        }
        validate_chart_anchor(chart.anchor)?;
        for reference in &chart.refs {
            if reference.formula.len() > MAX_CHART_FIELD_BYTES {
                return Err(Error::InvalidOperation(
                    "chart reference exceeds the supported length".to_string(),
                ));
            }
        }
    }
    Ok(())
}

fn chart_frame_not_found(frame: &str) -> Error {
    Error::InvalidOperation(format!("no chart frame on this sheet is named {frame}"))
}

/// Exactly what a save can express when a chart's anchor changes, so an op is
/// refused here rather than written back with part of it dropped. A save writes
/// a grid-anchored marker whole, cell and offset alike, so both corners of a
/// two-cell anchor are free: it may be moved and resized. A one-cell anchor's
/// size lives in `xdr:ext`, which is never patched, so only its corner moves.
/// An absolute anchor carries its position in attributes the writer cannot
/// rewrite, and no anchor may change kind, which would rename the element.
fn validate_anchor_change(authored: ChartAnchor, moved: ChartAnchor, frame: &str) -> Result<()> {
    match (authored, moved) {
        (
            ChartAnchor::TwoCell { edit_as, .. },
            ChartAnchor::TwoCell {
                edit_as: moved_edit_as,
                ..
            },
        ) if edit_as == moved_edit_as => Ok(()),
        (
            ChartAnchor::OneCell { extent, .. },
            ChartAnchor::OneCell {
                extent: moved_extent,
                ..
            },
        ) if extent == moved_extent => Ok(()),
        (ChartAnchor::Absolute { .. }, _) | (_, ChartAnchor::Absolute { .. }) => {
            Err(Error::InvalidOperation(format!(
                "chart {frame} is pinned to the sheet and cannot be moved"
            )))
        }
        (ChartAnchor::TwoCell { .. }, ChartAnchor::TwoCell { .. }) => Err(Error::InvalidOperation(
            format!("chart {frame} cannot change how it follows a grid edit"),
        )),
        (ChartAnchor::OneCell { .. }, ChartAnchor::OneCell { .. }) => Err(Error::InvalidOperation(
            format!("chart {frame} cannot be resized: a one-cell extent is not written back"),
        )),
        _ => Err(Error::InvalidOperation(format!(
            "chart {frame} cannot change its anchor kind"
        ))),
    }
}

/// Both corners of an anchor must land on the grid; an off-grid one would be
/// written back as an address no consumer can read.
fn validate_chart_anchor(anchor: ChartAnchor) -> Result<()> {
    let cells = match anchor {
        ChartAnchor::TwoCell { from, to, .. } => vec![from, to],
        ChartAnchor::OneCell { from, .. } => vec![from],
        ChartAnchor::Absolute { .. } => Vec::new(),
    };
    for cell in cells {
        if cell.row >= MAX_ROWS || cell.col >= MAX_COLS {
            return Err(Error::InvalidOperation(
                "chart anchor is off the sheet grid".to_string(),
            ));
        }
    }
    Ok(())
}

/// Beyond any sheet: an offset this large is not a position, it is a number
/// that got somewhere it should not have. Bounding it keeps the pixel
/// arithmetic downstream finite.
const MAX_ANCHOR_OFFSET_EMU: i64 = 1 << 40;

/// What an anchor must satisfy on its own, whatever grid it sits over. These
/// are the properties a peer cannot make true or false by resizing a column,
/// so they are the only ones a merge may be decided on — and they are what the
/// drawing writer needs, since it writes grid markers rather than pixels.
fn validate_intrinsic_anchor(anchor: ChartAnchor) -> Result<()> {
    let offset = |value: i64| {
        (0..=MAX_ANCHOR_OFFSET_EMU)
            .contains(&value)
            .then_some(())
            .ok_or_else(|| Error::InvalidOperation("anchor offset is out of range".to_string()))
    };
    let extent = |value: i64| {
        (1..=MAX_ANCHOR_OFFSET_EMU)
            .contains(&value)
            .then_some(())
            .ok_or_else(|| Error::InvalidOperation("anchor extent is not positive".to_string()))
    };
    match anchor {
        ChartAnchor::TwoCell { from, to, .. } => {
            for cell in [from, to] {
                offset(cell.col_off)?;
                offset(cell.row_off)?;
            }
            if (to.col, to.col_off) <= (from.col, from.col_off)
                || (to.row, to.row_off) <= (from.row, from.row_off)
            {
                return Err(Error::InvalidOperation(
                    "anchor corners are inverted or coincident".to_string(),
                ));
            }
        }
        ChartAnchor::OneCell { from, extent: size } => {
            offset(from.col_off)?;
            offset(from.row_off)?;
            extent(size.cx)?;
            extent(size.cy)?;
        }
        ChartAnchor::Absolute { pos, extent: size } => {
            offset(pos.x)?;
            offset(pos.y)?;
            extent(size.cx)?;
            extent(size.cy)?;
        }
    }
    Ok(())
}

/// A relative, traversal-free package path, so a peer cannot name a part
/// outside the package or one whose name the writer cannot round-trip.
fn is_package_part_path(path: &str) -> bool {
    !path.starts_with('/')
        && !path.contains('\\')
        && path
            .split('/')
            .all(|segment| !segment.is_empty() && segment != "." && segment != "..")
        && path.chars().all(|character| {
            !character.is_control() && character != '"' && character != '<' && character != '>'
        })
}

fn validate_hyperlinks(hyperlinks: &[Hyperlink]) -> Result<()> {
    if hyperlinks.len() > MAX_HYPERLINKS_PER_SHEET {
        return Err(Error::InvalidOperation(
            "sheet contains too many hyperlinks".to_string(),
        ));
    }
    for hyperlink in hyperlinks {
        validate_range(hyperlink.range)?;
        if hyperlink
            .external_target
            .as_deref()
            .is_none_or(|value| value.is_empty())
            && hyperlink
                .location
                .as_deref()
                .is_none_or(|value| value.is_empty())
        {
            return Err(Error::InvalidOperation(
                "hyperlink must have a destination".to_string(),
            ));
        }
        for value in [
            &hyperlink.external_target,
            &hyperlink.location,
            &hyperlink.tooltip,
            &hyperlink.display,
        ]
        .into_iter()
        .flatten()
        {
            if value.len() > MAX_HYPERLINK_FIELD_BYTES {
                return Err(Error::InvalidOperation(
                    "hyperlink field exceeds its length limit".to_string(),
                ));
            }
        }
    }
    Ok(())
}

fn validate_range_size(range: CellRange) -> Result<()> {
    let rows = u64::from(range.end.row - range.start.row + 1);
    let cols = u64::from(range.end.col - range.start.col + 1);
    if rows * cols > MAX_RANGE_CELLS {
        return Err(Error::RangeTooLarge {
            rows,
            cols,
            max: MAX_RANGE_CELLS,
        });
    }
    Ok(())
}

/// Whether a formula's text reaches the workbook as new entry, written in a
/// form a file can store ([`entered_formula`]), or carried from content it
/// already holds.
#[derive(Clone, Copy, PartialEq, Eq)]
enum FormulaEntry {
    Introduced,
    Carried,
}

/// `formula` as entered into `at`: the formula the cell already holds in
/// `model` stays as it is, and new text goes through
/// [`formula_entry::storable_formula`]. Callers pass text already normalized
/// against the stored formula ([`committed_formula`]), so a re-commit as
/// displayed counts as the stored formula.
pub(crate) fn entered_formula(
    model: &WorkbookModel,
    sheet: SheetId,
    at: CellRef,
    formula: Option<String>,
) -> Result<Option<String>> {
    if formula.is_some() && xlsx_ops::table_header_at(&model.tables, sheet, at).is_some() {
        return Err(xlsx_ops::OpError::TableHeaderUnsupported(
            "formulas are not supported in Excel table headers".into(),
        )
        .into());
    }
    match formula {
        Some(formula) if stored_formula(model, sheet, at) != Some(formula.as_str()) => {
            formula_entry::storable_formula(formula).map(Some)
        }
        formula => Ok(formula),
    }
}

fn validate_cell_state(state: &CellState) -> Result<()> {
    validate_cell_input_state(state, false)
}

fn ensure_open(step: Option<&PreservedStateHistory>) -> Result<()> {
    if step.is_some_and(|step| step.closed) {
        return Err(Error::InvalidOperation(
            "The workbook was changed outside the undo history since this step, so the step cannot be undone or redone.".into(),
        ));
    }
    Ok(())
}

fn shifts_cells(op: &Op) -> bool {
    matches!(
        op,
        Op::InsertRows { .. }
            | Op::DeleteRows { .. }
            | Op::InsertCols { .. }
            | Op::DeleteCols { .. }
    )
}

/// The sheet whose rows or columns `op` puts in, takes out or moves. None for a move to where they
/// are.
fn edited_tracks_sheet(op: &Op) -> Option<SheetId> {
    match *op {
        Op::InsertRows { sheet, .. }
        | Op::DeleteRows { sheet, .. }
        | Op::InsertCols { sheet, .. }
        | Op::DeleteCols { sheet, .. } => Some(sheet),
        Op::MoveRows {
            sheet,
            row: at,
            count,
            before,
        }
        | Op::MoveCols {
            sheet,
            col: at,
            count,
            before,
        } => (!move_is_noop(at, count, before)).then_some(sheet),
        _ => None,
    }
}

/// Why a step with a row or column edit is refused where every such edit used to be.
const STEP_OF_ITS_OWN: &str =
    "In this workbook, insert or delete rows and columns in a step of their own.";

/// Why a step with a row or column edit is neither undone nor redone.
const ARRAY_IN_THE_WAY: &str =
    "The step would change cells that an array formula fills, so it cannot be undone or redone.";

/// The first array formula that the row or column edit `op` [`cuts`]. The next result would overwrite
/// what the edit put there.
fn array_cut_by(model: &WorkbookModel, op: &Op) -> Option<(SheetId, CellRef)> {
    let sheet = edited_tracks_sheet(op)?;
    let mut arrays = model.sheet(sheet)?.array_formulas();
    let (at, _) = arrays.find(|(_, filled)| cuts(*filled, op))?;
    Some((sheet, at))
}

/// An array formula that shows `#SPILL!` on the sheet `op` deletes from. It may fill the place of the
/// deleted cells, and an undo could not bring them back then.
fn blocked_array(model: &WorkbookModel, op: &Op) -> Option<(SheetId, CellRef)> {
    let (Op::DeleteRows { sheet, .. } | Op::DeleteCols { sheet, .. }) = *op else {
        return None;
    };
    let edited = model.sheet(sheet)?;
    let blocked = CellValue::Error {
        value: ErrorValue::Spill,
    };
    let shows = |at| edited.cell(at).is_some_and(|cell| cell.value == blocked);
    let (at, _) = edited.array_formulas().find(|(at, _)| shows(*at))?;
    Some((sheet, at))
}

/// Whether the row or column edit `op` takes some of `range` and leaves some, or opens a gap in it.
fn cuts(range: CellRange, op: &Op) -> bool {
    let rows = (range.start.row, range.end.row);
    let cols = (range.start.col, range.end.col);
    let splits = |(first, last): (u32, u32), at: u32| first < at && at <= last;
    let takes_part = |(first, last): (u32, u32), at: u32, count: u32| {
        let end = at.saturating_add(count);
        count > 0 && at <= last && first < end && (first < at || end <= last)
    };
    let moves_apart = |tracks: (u32, u32), at: u32, count: u32, before: u32| {
        let stays = before >= at && before <= at.saturating_add(count);
        !stays && (takes_part(tracks, at, count) || splits(tracks, before))
    };
    match *op {
        Op::InsertRows { at, count, .. } => count > 0 && splits(rows, at),
        Op::InsertCols { at, count, .. } => count > 0 && splits(cols, at),
        Op::DeleteRows { at, count, .. } => takes_part(rows, at, count),
        Op::DeleteCols { at, count, .. } => takes_part(cols, at, count),
        Op::MoveRows {
            row, count, before, ..
        } => moves_apart(rows, row, count, before),
        Op::MoveCols {
            col, count, before, ..
        } => moves_apart(cols, col, count, before),
        _ => false,
    }
}

/// Whether a formula in a cell of `model` reads a table.
fn names_a_table(model: &WorkbookModel) -> bool {
    let formulas = model.sheets.iter().flat_map(|sheet| {
        sheet
            .iter_cells()
            .filter_map(|(_, cell)| cell.formula.as_deref())
    });
    formulas
        .filter(|formula| formula.contains('['))
        .filter_map(|formula| xlsx_calc::lexer::lex_for_rewrite(formula).ok())
        .flatten()
        .any(|token| matches!(token.kind, xlsx_calc::lexer::TokKind::TableRef { .. }))
}

/// The formulas of the cells and conditional formats of `model`, each with its sheet.
fn calculating_formulas(model: &WorkbookModel) -> impl Iterator<Item = (SheetId, &String)> {
    model.sheets.iter().zip(0..).flat_map(|(sheet, index)| {
        let cells = sheet.iter_cells();
        let cells = cells.filter_map(|(_, cell)| cell.formula.as_ref());
        let rules = sheet.conditional_formats.iter();
        let rules = rules.flat_map(|group| &group.rules);
        let formulas = cells.chain(rules.flat_map(|rule| &rule.formulas));
        formulas.map(move |formula| (SheetId(index), formula))
    })
}

/// Whether a cell or a conditional format of `model` calculates with one of `tables`, in lower
/// case, by its name or through defined names. A name nothing calculates with does not count.
fn calculates_with_a_table(model: &WorkbookModel, tables: &[String]) -> bool {
    let mut names = HashMap::new();
    for name in &model.defined_names {
        let key = (name.local_sheet, name.name.to_ascii_lowercase());
        names.entry(key).or_insert(name);
    }
    let through_names = names.values().any(|name| {
        name.formula.contains('[') && names_unless_table(&name.formula, tables, &[]).is_none()
    });
    let mut followed = HashSet::new();
    let mut pending = Vec::new();
    calculating_formulas(model).any(|(sheet, formula)| {
        if through_names || formula.contains('[') {
            pending.push((sheet, formula));
        }
        while let Some((sheet, formula)) = pending.pop() {
            let Some(used) = names_unless_table(formula, tables, &model.defined_names) else {
                return true;
            };
            for (scope, name) in used {
                let scope = scope.map(|scope| Some(model.sheet_by_name(&scope)?.0));
                let Some(from) = scope.unwrap_or(Some(sheet)) else {
                    continue;
                };
                let key = name.to_ascii_lowercase();
                if !followed.insert((from, key.clone())) {
                    continue;
                }
                let own = names.get(&(Some(from), key.clone()));
                if let Some(name) = own.or_else(|| names.get(&(None, key))) {
                    pending.push((name.local_sheet.unwrap_or(from), &name.formula));
                }
            }
        }
        false
    })
}

/// The names `formula` calculates with, each with the sheet it is written with, or `None` when it
/// holds one of `tables`. A formula that does not read counts as each of `names` in its text, and
/// as any table when a bracket says it can hold one.
fn names_unless_table(
    formula: &str,
    tables: &[String],
    names: &[DefinedName],
) -> Option<Vec<(Option<String>, String)>> {
    use xlsx_calc::functions::may_call_uncomputable;
    use xlsx_calc::lexer::{TokKind, lex_for_rewrite};
    let Ok(tokens) = lex_for_rewrite(formula) else {
        let text = formula.to_lowercase();
        let names = names.iter().map(|name| name.name.clone());
        let names = names.filter(|name| text.contains(&name.to_lowercase()));
        return (!formula.contains('[')).then(|| names.map(|name| (None, name)).collect());
    };
    let mut used = Vec::new();
    let mut tokens = tokens.into_iter().map(|token| token.kind).peekable();
    while let Some(token) = tokens.next() {
        let (scope, name) = match token {
            TokKind::TableRef { table, .. } if tables.contains(&table.to_lowercase()) => {
                return None;
            }
            TokKind::Ident(name) => (None, name),
            TokKind::Name { scope, name } => (scope, name),
            _ => continue,
        };
        // a name can be a function of its own, but it never hides a built-in one
        if tokens.peek() != Some(&TokKind::LParen) || may_call_uncomputable(&format!("{name}(")) {
            used.push((scope, name));
        }
    }
    Some(used)
}

fn validate_cell_input_state(state: &CellState, table_header: bool) -> Result<()> {
    if matches!(state.value, CellValue::Number { value } if !value.is_finite()) {
        return Err(Error::InvalidOperation(
            "cell number must be finite".to_string(),
        ));
    }
    if !table_header
        && let CellValue::Text { value } = &state.value
        && value.chars().count() > xlsx_calc::eval::MAX_CELL_TEXT_CHARS
    {
        return Err(Error::InvalidOperation(
            "cell text exceeds Excel's length limit".to_string(),
        ));
    }
    if state
        .formula
        .as_ref()
        .is_some_and(|formula| formula.len() > xlsx_calc::lexer::MAX_FORMULA_BYTES)
    {
        return Err(Error::InvalidOperation(
            "formula exceeds the length limit".to_string(),
        ));
    }
    Ok(())
}

/// The style a write leaves on `cell`: its own, or for a missing cell its row's or column's
/// default. A clear leaves a missing cell missing and pins an unstyled cell to the default
/// style where a row or column default would otherwise take over.
fn written_cell_style(
    workbook: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    clears: bool,
) -> Option<u32> {
    let sheet = workbook.sheet(sheet);
    written_style(
        sheet.and_then(|sheet| sheet.cell(cell)),
        || sheet.and_then(|sheet| sheet.inherited_style(cell)),
        clears,
    )
}

fn written_style(
    existing: Option<&xlsx_model::Cell>,
    inherited: impl FnOnce() -> Option<u32>,
    clears: bool,
) -> Option<u32> {
    match existing {
        None if clears => None,
        None => inherited(),
        Some(existing) if clears && existing.style.is_none() => inherited()
            .is_some_and(|inherited| inherited != 0)
            .then_some(0),
        Some(existing) => existing.style,
    }
}

fn edit_cell_state(
    workbook: &WorkbookModel,
    names: &DefinedFunctionNames,
    sheet: SheetId,
    cell: CellRef,
    input: &str,
    now_serial: Option<f64>,
) -> (CellState, Option<Op>) {
    edit_cell_state_with_separators(
        workbook,
        names,
        sheet,
        cell,
        input,
        now_serial,
        &FormatConventions::default(),
    )
}

/// The error a cell holds when `input` is all that is typed into it, in any
/// letter case. The errors only a formula can give stay texts.
fn typed_error(input: &str) -> Option<ErrorValue> {
    [
        ErrorValue::Null,
        ErrorValue::Div0,
        ErrorValue::Value,
        ErrorValue::Ref,
        ErrorValue::Name,
        ErrorValue::Num,
        ErrorValue::NA,
    ]
    .into_iter()
    .find(|error| error.as_str().eq_ignore_ascii_case(input))
}

fn edit_cell_state_with_separators(
    workbook: &WorkbookModel,
    names: &DefinedFunctionNames,
    sheet: SheetId,
    cell: CellRef,
    input: &str,
    now_serial: Option<f64>,
    conventions: &FormatConventions,
) -> (CellState, Option<Op>) {
    if xlsx_ops::table_header_at(&workbook.tables, sheet, cell).is_some() {
        let style = written_cell_style(workbook, sheet, cell, false);
        let state = match input.strip_prefix('=') {
            Some(formula) => CellState {
                formula: Some(formula.to_owned()),
                style,
                ..CellState::default()
            },
            None => CellState {
                value: CellValue::Text {
                    value: input.strip_prefix('\'').unwrap_or(input).to_owned(),
                },
                formula: None,
                style,
            },
        };
        return (state, None);
    }
    let style = workbook
        .sheet(sheet)
        .and_then(|sheet| sheet.effective_style(cell));
    let number_format = workbook
        .styles
        .resolved_format(Some(style.unwrap_or(0)))
        .number_format;
    let holds_text = matches!(
        number_format,
        xlsx_model::FormatCode::Builtin(49) | xlsx_model::FormatCode::Custom("@")
    );
    let (parsed, inferred) = xlsx_ops::parse_input_with_separators(
        input,
        number_format,
        workbook.date_system,
        now_serial,
        conventions,
    );
    let visible = names.visible_from(Some(sheet));
    let parsed = match (parsed, formula_locale(conventions)) {
        (xlsx_ops::ParsedInput::Formula(text), Some(locale)) => {
            let text = match stored_formula(workbook, sheet, cell) {
                Some(stored) if localized_input(stored, locale, visible) == input => {
                    stored.to_owned()
                }
                _ => formula_from_locale(&text, locale, visible).into_owned(),
            };
            xlsx_ops::ParsedInput::Formula(text)
        }
        (parsed, _) => parsed,
    };
    let kept = match &parsed {
        xlsx_ops::ParsedInput::Formula(text) => kept_formula(workbook, sheet, cell, text),
        _ => None,
    };
    let mut state = match kept {
        Some(stored) => CellState {
            formula: Some(stored.to_owned()),
            ..CellState::default()
        },
        None => match parsed {
            xlsx_ops::ParsedInput::Formula(text) => {
                match typed_formula(workbook, sheet, &text, visible) {
                    Some(formula) => CellState {
                        formula: Some(formula.into_owned()),
                        ..CellState::default()
                    },
                    None => CellState {
                        value: CellValue::Text {
                            value: input.to_owned(),
                        },
                        ..CellState::default()
                    },
                }
            }
            parsed => match typed_error(input).filter(|_| !holds_text) {
                Some(value) => CellState {
                    value: CellValue::Error { value },
                    ..CellState::default()
                },
                None => xlsx_ops::cell_state_from_parsed(input, parsed),
            },
        },
    };
    state.formula = state
        .formula
        .map(|typed| committed_formula(typed, stored_formula(workbook, sheet, cell), visible));
    state.style = written_cell_style(workbook, sheet, cell, input.is_empty());
    let format = inferred.map(|id| {
        let mut format = workbook.styles.cell_format(Some(style.unwrap_or(0)));
        format.number_format = NumberFormat::Builtin { id };
        Op::ApplyRangeFormat {
            sheet,
            range: CellRange::new(cell, cell),
            format: CapturedFormat {
                rows: 1,
                columns: 1,
                source_formats: vec![xlsx_ops::PreservedCellFormat {
                    format: format.clone(),
                    source_xf: None,
                    derived_from: Some(style.unwrap_or(0)),
                }],
                formats: vec![format],
                kept: Vec::new(),
                source_styles: Vec::new(),
            },
        }
    });
    (state, format)
}

fn stored_formula(workbook: &WorkbookModel, sheet: SheetId, cell: CellRef) -> Option<&str> {
    workbook.sheet(sheet)?.cell(cell)?.formula.as_deref()
}

/// `typed`, or `stored` when `typed` saves as exactly that text with the
/// defined `names` in its scope, so committing shown formula text unchanged
/// leaves the stored text as it was.
fn committed_formula(typed: String, stored: Option<&str>, names: FormulaNames<'_>) -> String {
    match stored {
        Some(stored) if typed != stored && saves_as(&typed, stored, names) => stored.to_owned(),
        _ => typed,
    }
}

/// An op that re-commits a cell formula or defined name in a form that saves
/// as exactly the stored text keeps the stored text.
fn keep_stored_formula(
    batch: &mut xlsx_ops::InPlaceBatch<'_>,
    names: &DefinedFunctionNames,
    op: &mut Op,
) {
    match op {
        Op::SetCell { sheet, at, cell } => {
            cell.formula = cell.formula.take().map(|typed| {
                committed_formula(
                    typed,
                    stored_formula(batch.workbook(), *sheet, *at),
                    names.visible_from(Some(*sheet)),
                )
            });
        }
        Op::SetDefinedName {
            name,
            refers_to,
            scope,
            ..
        } => {
            let stored = batch
                .defined_name(name, *scope)
                .map(|defined| defined.formula.as_str());
            *refers_to = committed_formula(
                std::mem::take(refers_to),
                stored,
                names.visible_from(*scope),
            );
        }
        _ => {}
    }
}

/// The formula `cell` stores when `typed` is that text, or that text without the leading `=`
/// some producers store; re-committing keeps it even when the engine cannot parse it.
fn kept_formula<'a>(
    workbook: &'a WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    typed: &str,
) -> Option<&'a str> {
    stored_formula(workbook, sheet, cell)
        .filter(|stored| *stored == typed || stored.strip_prefix('=') == Some(typed))
}

fn current_cell_state(workbook: &WorkbookModel, sheet: SheetId, cell: CellRef) -> CellState {
    workbook
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map(CellState::from)
        .unwrap_or_default()
}

fn cell_states_semantically_equal(left: &CellState, right: &CellState) -> bool {
    match (&left.formula, &right.formula) {
        (Some(left_formula), Some(right_formula)) => {
            left_formula == right_formula && left.style == right.style
        }
        _ => left == right,
    }
}

fn shared_table_header_edit() -> Error {
    xlsx_ops::OpError::TableHeaderUnsupported(
        "table header edits are not supported in a shared session".into(),
    )
    .into()
}

#[cfg(test)]
thread_local! {
    static CELL_WRITE_CHECKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn cell_write_is_unchanged(
    model: &WorkbookModel,
    sheet: SheetId,
    at: CellRef,
    cell: &CellState,
) -> Result<bool> {
    #[cfg(test)]
    CELL_WRITE_CHECKS.set(CELL_WRITE_CHECKS.get() + 1);
    let old = current_cell_state(model, sheet, at);
    if let Some((table, column, name)) = xlsx_ops::normalize_table_header(model, sheet, at, cell)? {
        if model.tables[table].columns[column] != name {
            return Ok(false);
        }
        let cell = CellState {
            value: CellValue::Text { value: name },
            formula: None,
            style: cell.style,
        };
        return Ok(cell_states_semantically_equal(&old, &cell));
    }
    Ok(cell_states_semantically_equal(&old, cell))
}

fn models_semantically_equal(left: &WorkbookModel, right: &WorkbookModel) -> bool {
    if left.date_system != right.date_system
        || left.shared_strings != right.shared_strings
        || left.styles != right.styles
        || left.defined_names != right.defined_names
        || left.tables != right.tables
        || left.sheets.len() != right.sheets.len()
    {
        return false;
    }
    left.sheets.iter().zip(&right.sheets).all(|(left, right)| {
        if left.name != right.name
            || left.merges != right.merges
            || left.col_widths != right.col_widths
            || left.row_heights != right.row_heights
            || left.hidden_col_widths != right.hidden_col_widths
            || left.hidden_row_heights != right.hidden_row_heights
        {
            return false;
        }
        let mut left_cells = left.iter_cells();
        let mut right_cells = right.iter_cells();
        loop {
            match (left_cells.next(), right_cells.next()) {
                (Some((left_at, left_cell)), Some((right_at, right_cell))) => {
                    if left_at != right_at
                        || !cell_states_semantically_equal(
                            &CellState::from(left_cell),
                            &CellState::from(right_cell),
                        )
                    {
                        return false;
                    }
                }
                (None, None) => return true,
                _ => return false,
            }
        }
    })
}

fn display_text_at(workbook: &WorkbookModel, sheet: SheetId, cell: CellRef) -> Result<String> {
    let sheet_ref = workbook.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))?;
    Ok(match sheet_ref.cell(cell) {
        Some(cell) => display_text(&workbook.styles, workbook.date_system, cell),
        None => String::new(),
    })
}

/// a character in small letters, wherever in a word it stands: a word written in small
/// letters ends in `ς`, where its capitals and its middle have the same sigma.
fn caseless(character: char) -> impl Iterator<Item = char> + Clone {
    let lower = character.to_lowercase();
    lower.map(|lower| if lower == 'ς' { 'σ' } else { lower })
}

/// Whether `needle` occurs in `text` without regard to case, without allocating.
/// `needle` must already be [`caseless`].
fn contains_caseless(text: &str, needle: &str) -> bool {
    if needle.is_empty() {
        return true;
    }
    if text.is_ascii() {
        return needle.is_ascii()
            && text
                .as_bytes()
                .windows(needle.len())
                .any(|window| window.eq_ignore_ascii_case(needle.as_bytes()));
    }
    let mut needle_chars = needle.chars();
    let Some(first) = needle_chars.next() else {
        return true;
    };
    let mut stream = text.chars().flat_map(caseless);
    while let Some(c) = stream.next() {
        if c != first {
            continue;
        }
        let mut rest = stream.clone();
        if needle_chars.clone().all(|want| rest.next() == Some(want)) {
            return true;
        }
    }
    false
}

fn apply_proposed_number_format(
    workbook: &mut WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    format: &NumberFormatMutation,
) -> Result<()> {
    xlsx_ops::apply_in_place(
        workbook,
        &Op::SetRangeNumberFormat {
            sheet,
            range: CellRange::new(cell, cell),
            format: format.clone(),
        },
    )?;
    Ok(())
}

fn proposal_ghosts(
    committed: &WorkbookModel,
    preview: &WorkbookModel,
    edits: &[ProposedEdit],
) -> Result<Vec<ProposalGhost>> {
    let direct: BTreeSet<_> = edits
        .iter()
        .map(|edit| (edit.sheet, edit.row, edit.col))
        .collect();
    let mut ghosts = edits
        .iter()
        .map(|edit| ProposalGhost {
            sheet: edit.sheet,
            row: edit.row,
            col: edit.col,
            old_text: edit.old_text.clone(),
            new_text: edit.new_text.clone(),
            alignment_value: proposal_alignment_value(
                committed,
                preview,
                SheetId(edit.sheet),
                CellRef::new(edit.row, edit.col),
            ),
        })
        .collect::<Vec<_>>();

    for address in changed_cells_between(committed, preview) {
        let key = (address.sheet.0, address.cell.row, address.cell.col);
        if direct.contains(&key) {
            continue;
        }
        let committed_formula = committed
            .sheet(address.sheet)
            .and_then(|sheet| sheet.cell(address.cell))
            .is_some_and(|cell| cell.formula.is_some());
        let preview_formula = preview
            .sheet(address.sheet)
            .and_then(|sheet| sheet.cell(address.cell))
            .is_some_and(|cell| cell.formula.is_some());
        if !committed_formula || !preview_formula {
            continue;
        }
        let old_text = display_text_at(committed, address.sheet, address.cell)?;
        let new_text = display_text_at(preview, address.sheet, address.cell)?;
        if old_text == new_text {
            continue;
        }
        ghosts.push(ProposalGhost {
            sheet: address.sheet.0,
            row: address.cell.row,
            col: address.cell.col,
            old_text,
            new_text,
            alignment_value: proposal_alignment_value(
                committed,
                preview,
                address.sheet,
                address.cell,
            ),
        });
    }
    ghosts.sort_by_key(|ghost| (ghost.sheet, ghost.row, ghost.col));
    Ok(ghosts)
}

fn proposal_alignment_value(
    committed: &WorkbookModel,
    preview: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
) -> CellValue {
    let new_value = preview
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map(|cell| cell.value.clone())
        .unwrap_or_default();
    if !matches!(new_value, CellValue::Empty) {
        return new_value;
    }
    committed
        .sheet(sheet)
        .and_then(|sheet| sheet.cell(cell))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

const LEAP_YEAR_SERIAL: f64 = 45_292.0;

/// Notes the language an application shows formulas in; criteria that are
/// nothing in English are read in it.
fn show_formulas_in(styles: &Stylesheet, formula_locale: Option<&str>) {
    if let Some(tag) = formula_locale {
        styles.set_application_language(FormulaLocale::find(tag).map(FormulaLocale::language));
    }
}

/// Adds the cells `reread` that changed after the edit of `edited` to its result.
fn also_changed(mutation: &mut MutationResult, reread: Vec<CellAddress>, edited: CellAddress) {
    if !reread.is_empty() {
        let at = |address: &CellAddress| (address.sheet.0, address.cell.row, address.cell.col);
        let others = reread.into_iter().filter(|address| *address != edited);
        mutation.changed.extend(others);
        mutation.changed.sort_by_key(at);
        mutation.changed.dedup_by_key(|address| at(address));
    }
}

fn formula_locale(conventions: &FormatConventions) -> Option<&'static FormulaLocale> {
    FormulaLocale::find(conventions.formula_locale.as_deref()?)
}

/// The input a cell with the formula `stored` shows for editing in `locale`.
fn localized_input(stored: &str, locale: &FormulaLocale, names: FormulaNames<'_>) -> String {
    let shown = display_formula(stored, names);
    format!("={}", formula_to_locale(&shown, locale, names))
}

/// The input a cell shows for editing, and whether it is a formula.
fn shown_input(
    model: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    names: FormulaNames<'_>,
) -> (String, bool) {
    shown_input_with_separators(model, sheet, cell, names, None)
}

fn shown_input_with_separators(
    model: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    names: FormulaNames<'_>,
    conventions: Option<&FormatConventions>,
) -> (String, bool) {
    let (input, formula) = shown_input_ref(model, sheet, cell, names, conventions);
    (input.into_owned(), formula)
}

fn shown_input_ref<'a>(
    model: &'a WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    names: FormulaNames<'_>,
    conventions: Option<&FormatConventions>,
) -> (Cow<'a, str>, bool) {
    match model.sheet(sheet).and_then(|sheet| sheet.cell(cell)) {
        Some(stored) => match &stored.formula {
            Some(formula) => {
                let shown = match conventions.and_then(formula_locale) {
                    Some(locale) => localized_input(formula, locale, names),
                    None => format!("={}", display_formula(formula, names)),
                };
                (shown.into(), true)
            }
            None => (
                value_to_input(model, sheet, cell, &stored.value, conventions),
                false,
            ),
        },
        None => (Cow::Borrowed(""), false),
    }
}

fn value_to_input<'a>(
    workbook: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    value: &'a CellValue,
    conventions: Option<&FormatConventions>,
) -> Cow<'a, str> {
    let number_format = || {
        let style = workbook
            .sheet(sheet)
            .and_then(|sheet| sheet.effective_style(cell));
        workbook.styles.format_code_for(style.unwrap_or(0))
    };
    match value {
        CellValue::Empty => Cow::Borrowed(""),
        CellValue::Number { value } => Cow::Owned(match conventions {
            Some(conventions) => {
                xlsx_ops::date_input(*value, number_format(), workbook.date_system, conventions)
                    .unwrap_or_else(|| conventions.separators.decimal_text(value.to_string()))
            }
            None => value.to_string(),
        }),
        CellValue::Bool { value } => Cow::Borrowed(if *value { "TRUE" } else { "FALSE" }),
        CellValue::Text { value } => {
            let default = FormatConventions::default();
            let conventions = conventions.unwrap_or(&default);
            let general = xlsx_model::FormatCode::Builtin(0);
            let format = number_format();
            let stays_text = (format != general)
                .then_some(format)
                .into_iter()
                .chain([general])
                .all(|format| {
                    [None, Some(LEAP_YEAR_SERIAL)].into_iter().all(|now| {
                        matches!(
                            xlsx_ops::parse_input_with_separators(
                                value,
                                format.clone(),
                                workbook.date_system,
                                now,
                                conventions,
                            ).0,
                            xlsx_ops::ParsedInput::Text(text) if text == *value
                        )
                    })
                });
            if stays_text && typed_error(value).is_none() {
                Cow::Borrowed(value)
            } else {
                Cow::Owned(format!("'{value}"))
            }
        }
        CellValue::Error { value } => Cow::Borrowed(value.as_str()),
    }
}

/// The formula bar's text for `stored`, split into the `'` that keeps text typed as text and the rest.
fn entered_text(
    workbook: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    stored: &xlsx_model::Cell,
    names: FormulaNames<'_>,
) -> (&'static str, String) {
    if let Some(formula) = &stored.formula {
        return ("", format!("={}", display_formula(formula, names)));
    }
    let input = value_to_input(workbook, sheet, cell, &stored.value, None);
    match input.strip_prefix('\'') {
        Some(text) if matches!(stored.value, CellValue::Text { .. }) => ("'", text.to_owned()),
        _ => ("", input.into_owned()),
    }
}

/// Whether `input` typed into `cell` reads as a formula the engine cannot parse.
fn typed_formula_fails(
    workbook: &WorkbookModel,
    sheet: SheetId,
    cell: CellRef,
    input: &str,
) -> bool {
    let style = workbook
        .sheet(sheet)
        .and_then(|sheet| sheet.effective_style(cell));
    let number_format = workbook
        .styles
        .resolved_format(Some(style.unwrap_or(0)))
        .number_format;
    matches!(
        xlsx_ops::parse_input_with_context(input, number_format, workbook.date_system, None).0,
        xlsx_ops::ParsedInput::Formula(source)
            if typed_formula(workbook, sheet, &source, FormulaNames::default()).is_none()
    )
}

/// The formula a cell of `sheet` keeps for `text` typed without its `=`, or
/// `None` when it is none.
fn typed_formula<'a>(
    workbook: &WorkbookModel,
    sheet: SheetId,
    text: &'a str,
    names: FormulaNames<'_>,
) -> Option<Cow<'a, str>> {
    if xlsx_ops::is_formula_source(text)
        || xlsx_calc::parser::parse_formula_for_cell(text, workbook, sheet).is_ok()
    {
        return Some(Cow::Borrowed(text));
    }
    formula_with_own_names(text, names).map(Cow::Owned)
}

/// The largest unscaled extent within `extent` whose scaled, rounded-up pixel size stays within `cap`.
fn capped_extent(extent: f32, cap: Option<u32>, scale: f32) -> f32 {
    let Some(cap) = cap else {
        return extent;
    };
    let mut limit = cap as f32 / scale;
    while limit > 0.0 && (limit * scale).ceil() > cap as f32 {
        limit = limit.next_down();
    }
    extent.min(limit)
}

fn validate_viewport(viewport: &Viewport) -> Result<()> {
    if !viewport.x.is_finite()
        || !viewport.y.is_finite()
        || !viewport.width.is_finite()
        || !viewport.height.is_finite()
        || viewport.width <= 0.0
        || viewport.height <= 0.0
        || !(viewport.x + viewport.width).is_finite()
        || !(viewport.y + viewport.height).is_finite()
    {
        return Err(Error::InvalidViewport);
    }
    Ok(())
}

impl Workbook {
    /// The conditional-format effects on the `rows` by `cols` cells of
    /// `sheet`, and how many of them `budget` left undecided. A cell with rich
    /// text runs takes only the fill.
    fn conditional_effects(
        &self,
        sheet: SheetId,
        rows: &[std::ops::Range<u32>],
        cols: &[std::ops::Range<u32>],
        budget: Budget<'_>,
    ) -> (xlsx_render::CellFormats, u32) {
        let mut cache = self
            .conditional_cache
            .lock()
            .unwrap_or_else(|e| e.into_inner());
        self.conditional_effects_in(&mut cache, sheet, rows, cols, budget)
    }

    fn conditional_effects_in(
        &self,
        cache: &mut crate::conditional::Cache,
        sheet: SheetId,
        rows: &[Range<u32>],
        cols: &[Range<u32>],
        budget: Budget<'_>,
    ) -> (CellFormats, u32) {
        let (mut formats, pending) = cache.effects(
            (self.model_epoch, self.calculated_now),
            &self.last_calculation.limited_cells,
            &self.preserved.axes,
            &self.model,
            sheet,
            rows,
            cols,
            budget,
        );
        cache.set_withheld_rich_text(self.keep_rich_text_fonts(sheet, &mut formats));
        (formats, pending)
    }

    /// Sets the evaluation one frame on screen spends on conditional formats.
    #[doc(hidden)]
    pub fn set_conditional_budget(&self, visits: u64) {
        self.conditional_cache
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .set_budget(visits);
    }

    #[doc(hidden)]
    pub fn conditional_stats(&self) -> crate::ConditionalStats {
        self.conditional_cache
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .stats()
    }

    fn chart_part(&self, chart: &SheetChart) -> std::result::Result<&[u8], RenderError> {
        self.source_package
            .as_ref()
            .ok_or_else(|| RenderError::ChartSourceUnavailable {
                part: chart.part.clone(),
            })?
            .facts()
            .chart_part_bytes(&chart.part)
            .ok_or_else(|| RenderError::ChartPartMissing {
                part: chart.part.clone(),
            })
    }

    /// Resolves a chart against `owner`, revalidating its refresh value per epoch.
    fn resolve_chart_space(
        &self,
        owner: &str,
        chart: &SheetChart,
    ) -> std::result::Result<Arc<ChartSpace>, RenderError> {
        let epoch = self.model_epoch;
        let key = (chart.part.clone(), owner.to_owned());
        let mut cache = self.chart_cache.lock().unwrap_or_else(|e| e.into_inner());
        if cache.edited_epoch != epoch {
            cache.edited.clear();
            cache.edited_epoch = epoch;
        }
        let failed = || RenderError::ChartParseFailed {
            part: chart.part.clone(),
        };
        if let Some(space) = cache.edited.get(&key) {
            return space.clone().ok_or_else(failed);
        }
        let theme = &self.model.styles.theme;
        if chart.raw_xml.is_some() {
            let space = self
                .chart_bytes(chart, &self.model, owner)
                .ok()
                .and_then(|bytes| xlsx_parse::edited_chart_space(&bytes, &self.model, owner, theme))
                .map(|space| Arc::new(self.with_user_shapes(chart, space)));
            cache.edited.insert(key, space.clone());
            return space.ok_or_else(failed);
        }
        let (plan, source) = if let Some(hit) = cache.spaces.get(&key) {
            if hit.epoch == epoch {
                return Ok(Arc::clone(&hit.space));
            }
            (Arc::clone(&hit.plan), None)
        } else {
            let bytes = self.chart_part(chart)?;
            let plan = Arc::clone(
                cache
                    .plans
                    .entry(chart.part.clone())
                    .or_insert_with(|| Arc::new(ChartRefreshPlan::new(bytes))),
            );
            (plan, Some(bytes))
        };
        let file = || self.chart_file();
        if plan.references_moved(&chart.refs)
            && let Ok(bytes) = self.chart_bytes(chart, &self.model, owner)
        {
            let moved = ChartRefreshPlan::new(&bytes);
            let refresh = moved.refresh_with_file(&plan, &self.model, owner, file);
            let space = moved
                .chart_space(&refresh, &bytes, theme)
                .map(|space| Arc::new(self.with_user_shapes(chart, space)));
            cache.edited.insert(key, space.clone());
            return space.ok_or_else(failed);
        }
        let refresh = plan.refresh_with_file(&plan, &self.model, owner, file);
        if let Some(hit) = cache.spaces.get_mut(&key)
            && refresh == hit.refresh
            && hit.theme == *theme
        {
            hit.epoch = epoch;
            return Ok(Arc::clone(&hit.space));
        }
        let bytes = match source {
            Some(bytes) => bytes,
            None => self.chart_part(chart)?,
        };
        let space = plan
            .chart_space(&refresh, bytes, theme)
            .map(|space| Arc::new(self.with_user_shapes(chart, space)))
            .ok_or_else(failed)?;
        let sheets = &self.model.sheets;
        cache
            .spaces
            .retain(|(_, owner), _| sheets.iter().any(|sheet| sheet.name == *owner));
        cache.spaces.insert(
            key,
            CachedChartSpace {
                plan,
                refresh,
                theme: self.model.styles.theme.clone(),
                epoch,
                space: Arc::clone(&space),
            },
        );
        Ok(space)
    }

    /// The package the charts were read from, and where its sheets, rows and columns are now.
    #[allow(clippy::type_complexity)]
    fn chart_file(
        &self,
    ) -> Option<(
        &xlsx_parse::PreservedPackage,
        &[Option<usize>],
        &[Option<xlsx_parse::SheetAxes>],
    )> {
        let package = self.source_package.as_ref()?.materialize().ok()?;
        Some((package, &self.preserved.origins, &self.preserved.axes))
    }

    /// For betteroffice-agents, no promise: of each sheet its index in the opened file and where
    /// the rows and columns of that sheet are now, and a number that changes with the structure.
    #[doc(hidden)]
    #[allow(clippy::type_complexity)]
    pub fn opened_places(
        &self,
    ) -> Result<(&[Option<usize>], &[Option<xlsx_parse::SheetAxes>], i64)> {
        let structure = self.authority()?.structure_generation();
        let structure = structure.map_err(authority_error)?;
        Ok((&self.preserved.origins, &self.preserved.axes, structure))
    }

    /// `space` with the shapes of the chart's `c:userShapes` part.
    fn with_user_shapes(&self, chart: &SheetChart, mut space: ChartSpace) -> ChartSpace {
        space.user_shapes = self
            .source_package
            .as_ref()
            .and_then(|package| package.facts().chart_user_shapes_bytes(&chart.part))
            .map(|bytes| xlsx_parse::chart_user_shapes(bytes, &self.model.styles.theme))
            .unwrap_or_default();
        space
    }

    /// The pictures `sheet` draws, anchored where a save places them.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn sheet_pictures(&self, sheet: SheetId) -> Arc<Vec<SheetPicture>> {
        self.pictures_in_view(sheet, None)
    }

    /// [`Self::sheet_pictures`] for a frame of `view`: a box plot outside it may still hold the
    /// values of the source file. Kept until the model changes, so scrolling copies nothing.
    fn pictures_in_view(
        &self,
        sheet: SheetId,
        view: Option<(&GridGeometry, &Viewport)>,
    ) -> Arc<Vec<SheetPicture>> {
        let index = sheet.0 as usize;
        let Some(model) = self.model.sheets.get(index) else {
            return Arc::default();
        };
        let origin = self.preserved.origins.get(index).copied().flatten();
        let (origin, authored) = match (origin, self.source_package.as_ref()) {
            (Some(origin), Some(package)) => (origin, self.source_pictures(package, origin)),
            _ => Default::default(),
        };
        if authored.is_empty() && model.pictures.added.is_empty() {
            return authored;
        }
        let editable = self.edits_pictures(sheet, &authored);
        let mut cache = self.chart_cache.lock().unwrap_or_else(|e| e.into_inner());
        let shown = match cache.shown.entry(index) {
            Entry::Occupied(entry)
                if (entry.get().epoch, entry.get().editable) == (self.model_epoch, editable) =>
            {
                entry.into_mut()
            }
            entry => entry
                .insert_entry(self.shown_pictures((sheet, model), origin, &authored, editable))
                .into_mut(),
        };
        let due: Vec<usize> = shown
            .unread
            .iter()
            .copied()
            .filter(|&at| {
                view.is_none_or(|(geometry, viewport)| {
                    xlsx_render::chart::anchor_in_view(
                        shown.pictures[at].anchor,
                        model,
                        geometry,
                        viewport,
                    )
                })
            })
            .collect();
        if !due.is_empty() {
            let pictures = Arc::make_mut(&mut shown.pictures);
            for &at in &due {
                if let PictureContent::BoxPlot(plot) = &mut pictures[at].content {
                    self.read_box_plot(sheet, plot);
                }
            }
            shown.unread.retain(|at| !due.contains(at));
        }
        Arc::clone(&shown.pictures)
    }

    /// The cells of `sheet` whose value is a picture placed in them. In a shared workbook, which
    /// shows none, those that still have the value of one.
    pub(super) fn picture_cells(&self, sheet: SheetId) -> Vec<CellRef> {
        let index = sheet.0 as usize;
        let origin = self.preserved.origins.get(index).copied().flatten();
        let axes = self.preserved.axes.get(index).and_then(Option::as_ref);
        let (Some(origin), Some(axes)) = (origin, axes) else {
            return Vec::new();
        };
        let Some(package) = self.source_package.as_ref() else {
            return Vec::new();
        };
        let held = |picture: &SheetPicture| {
            let PictureContent::CellImage { .. } = &picture.content else {
                return None;
            };
            let ChartAnchor::TwoCell { from, .. } = &picture.anchor else {
                return None;
            };
            let source = CellRef::new(from.row, from.col);
            let row = axes.rows.current(source.row)?;
            let at = CellRef::new(row, axes.cols.current(source.col)?);
            let mut picture = picture.clone();
            picture.anchor = xlsx_parse::followed_anchor(&picture.anchor, axes)?;
            self.current_picture(sheet, picture)?;
            (self.is_collaborative() || self.keeps_source_content(origin, source)).then_some(at)
        };
        let authored = self.source_pictures(package, origin);
        authored.iter().filter_map(held).collect()
    }

    /// [`Self::picture_cells`], none in a shared workbook, whose writes are not all known.
    pub(super) fn known_pictures(&self, sheet: SheetId) -> Vec<CellRef> {
        match self.is_collaborative() {
            true => Vec::new(),
            false => self.picture_cells(sheet),
        }
    }

    fn writes_pictures(&self, ops: &[Op]) -> bool {
        let mut on: Option<(SheetId, Vec<CellRef>)> = None;
        ops.iter().any(|op| {
            let Op::SetCell { sheet, at, .. } = op else {
                return false;
            };
            if on.as_ref().is_none_or(|(held, _)| held != sheet) {
                on = Some((*sheet, self.known_pictures(*sheet)));
            }
            on.as_ref()
                .is_some_and(|(_, pictures)| pictures.contains(at))
        })
    }

    /// The `authored` pictures of source sheet `origin` as `sheet` shows them now, without the
    /// cells its box plots name.
    fn shown_pictures(
        &self,
        (sheet, model): (SheetId, &Sheet),
        origin: usize,
        authored: &[SheetPicture],
        editable: bool,
    ) -> ShownPictures {
        let axes = self
            .preserved
            .axes
            .get(sheet.0 as usize)
            .and_then(Option::as_ref);
        let mut pictures: Vec<SheetPicture> = authored
            .iter()
            .filter_map(|picture| {
                let mut picture = picture.clone();
                if let (PictureContent::CellImage { .. }, ChartAnchor::TwoCell { from, .. }) =
                    (&picture.content, &picture.anchor)
                {
                    let axes = axes?;
                    // The picture of a deleted cell goes with it, and one of a cell written
                    // since may belong to another cell by now.
                    axes.rows.current(from.row)?;
                    axes.cols.current(from.col)?;
                    if !self.keeps_source_content(origin, CellRef::new(from.row, from.col)) {
                        return None;
                    }
                }
                picture.anchor = pictures::source_anchor(model, &picture, axes)?;
                self.current_picture(sheet, picture)
            })
            .collect();
        pictures.extend(pictures::added_pictures(&self.model, model));
        pictures::name(model, &mut pictures, editable);
        ShownPictures {
            epoch: self.model_epoch,
            editable,
            unread: (0..pictures.len())
                .filter(|&at| matches!(pictures[at].content, PictureContent::BoxPlot(_)))
                .collect(),
            pictures: Arc::new(pictures),
        }
    }

    /// The values of the cells `formula` of the source file names, on the sheet that had the name
    /// there.
    fn source_reference_values(
        &self,
        sheet: SheetId,
        formula: &Option<String>,
    ) -> Option<Vec<CellValue>> {
        let formula = formula.as_deref()?;
        let sheet_named = |name: &str| {
            let names = self.source_sheet_names.get_or_init(|| {
                let package = self.source_package.as_ref();
                package.map_or_else(Vec::new, PackageSlot::source_sheet_names)
            });
            let origin = names
                .iter()
                .position(|source| source.eq_ignore_ascii_case(name));
            let mut origins = self.preserved.origins.iter();
            origins.position(|now| now.is_some() && *now == origin)
        };
        let axes = &self.preserved.axes;
        xlsx_parse::reference_values(formula, &self.model, sheet, axes, sheet_named)
    }

    /// Replaces the cached points of `plot` with the cells it names.
    fn read_box_plot(&self, sheet: SheetId, plot: &mut BoxPlot) {
        let values = |formula: &Option<String>| self.source_reference_values(sheet, formula);
        let label = |value: &CellValue| format_value(value, "General", self.model.date_system).text;
        for series in &mut plot.series {
            if let Some(found) = values(&series.formula) {
                series.values = found
                    .iter()
                    .map(|value| match value {
                        CellValue::Number { value } => *value,
                        _ => f64::NAN,
                    })
                    .collect();
            }
            if let Some(found) = values(&series.category_formula) {
                series.categories = found.iter().map(label).collect();
            }
            if let Some(name) = values(&series.name_formula)
                && let Some(name) = name.first()
            {
                series.name = Some(label(name));
            }
        }
    }

    /// `picture` with what it takes from cells; `None` for the picture of a cell whose value is
    /// no longer that picture.
    fn current_picture(&self, sheet: SheetId, mut picture: SheetPicture) -> Option<SheetPicture> {
        let model = self.model.sheets.get(sheet.0 as usize)?;
        match &mut picture.content {
            PictureContent::CellImage { .. } => {
                let ChartAnchor::TwoCell { from, to, .. } = &mut picture.anchor else {
                    return None;
                };
                let at = CellRef::new(from.row, from.col);
                // an array formula that has its room fills the cell with a value of its own
                let blocked = CellValue::Error {
                    value: ErrorValue::Spill,
                };
                let fills = |anchor| model.cell(anchor).is_some_and(|cell| cell.value != blocked);
                if model
                    .array_formulas()
                    .any(|(anchor, filled)| filled.contains(at) && fills(anchor))
                {
                    return None;
                }
                model.cell(at).filter(|cell| {
                    cell.formula.is_none()
                        && matches!(
                            cell.value,
                            CellValue::Error {
                                value: ErrorValue::Value
                            }
                        )
                })?;
                let end = model
                    .merges
                    .iter()
                    .find(|merge| merge.start == at)
                    .map_or(at, |merge| merge.end);
                (to.row, to.col) = (end.row + 1, end.col + 1);
                if to.row >= MAX_ROWS || to.col >= MAX_COLS {
                    return None;
                }
            }
            PictureContent::Control(control) => {
                if let Some(value) = self
                    .source_reference_values(sheet, &control.link)
                    .and_then(|found| found.into_iter().next())
                {
                    control.checked = match (value, control.option) {
                        (CellValue::Number { value }, Some(option)) => {
                            Some(value == f64::from(option))
                        }
                        (_, Some(_)) => Some(false),
                        (CellValue::Bool { value }, None) => Some(value),
                        (CellValue::Number { value }, None) => Some(value != 0.0),
                        (CellValue::Error { .. }, None) => None,
                        (CellValue::Empty | CellValue::Text { .. }, None) => Some(false),
                    };
                }
            }
            _ => {}
        }
        Some(picture)
    }

    fn source_pictures(&self, package: &PackageSlot, origin: usize) -> Arc<Vec<SheetPicture>> {
        let mut cache = self.chart_cache.lock().unwrap_or_else(|e| e.into_inner());
        Arc::clone(cache.pictures.entry(origin).or_insert_with(|| {
            let theme = &self.model.styles.theme;
            Arc::new(package.source_sheet_pictures(origin, theme))
        }))
    }

    /// The encoded bytes of the image an `image` draw command names by `asset_id`.
    pub fn media_bytes(&self, asset_id: &str) -> Result<Vec<u8>> {
        let missing = || Error::InvalidOperation(format!("no picture draws {asset_id}"));
        if let Some(data) = self.model.picture_media.get(asset_id) {
            return Ok(data.to_vec());
        }
        let package = self.source_package.as_ref().ok_or_else(missing)?;
        let holds = |pictures: &[SheetPicture]| {
            pictures.iter().any(|picture| {
                picture
                    .media()
                    .is_some_and(|media| same_part(media, asset_id))
            })
        };
        // A frame names the image, so its sheet is read already.
        let read = {
            let cache = self.chart_cache.lock().unwrap_or_else(|e| e.into_inner());
            cache.pictures.values().any(|pictures| holds(pictures))
        };
        let drawn = read
            || (0..package.facts().source_sheet_count())
                .any(|origin| holds(&self.source_pictures(package, origin)));
        drawn
            .then(|| package.part_bytes(asset_id))
            .flatten()
            .ok_or_else(missing)
    }
}

fn validate_display_region(
    sheet: &Sheet,
    geometry: &GridGeometry,
    viewport: &Viewport,
) -> Result<()> {
    validate_viewport(viewport)?;
    let (rows, columns) = geometry.viewport_range(viewport);
    let (frozen_rows, frozen_cols) = sheet
        .freeze_pane
        .map_or((0, 0), |pane| (pane.rows, pane.cols));
    let row_count =
        visible_count(rows, |rows| sheet.hidden_row_spans(rows))
            .saturating_add(visible_count(0..frozen_rows, |rows| {
                sheet.hidden_row_spans(rows)
            }));
    let column_count = visible_count(columns, |columns| sheet.hidden_col_spans(columns))
        .saturating_add(visible_count(0..frozen_cols, |columns| {
            sheet.hidden_col_spans(columns)
        }));
    validate_display_cells(row_count, column_count)
}

fn visible_count<I: Iterator<Item = (u32, u32)>>(
    range: Range<u32>,
    hidden: impl FnOnce(RangeInclusive<u32>) -> I,
) -> u64 {
    if range.is_empty() {
        return 0;
    }
    let count = u64::from(range.end - range.start);
    let hidden = hidden(range.start..=range.end - 1)
        .map(|(first, last)| u64::from(last - first) + 1)
        .sum::<u64>();
    count - hidden
}

fn validate_display_cells(row_count: u64, column_count: u64) -> Result<()> {
    let cells = row_count.saturating_mul(column_count);
    if cells > MAX_DISPLAY_CELLS {
        return Err(Error::DisplayTooLarge {
            cells,
            max: MAX_DISPLAY_CELLS,
        });
    }
    Ok(())
}

/// Whether a default-range render of `viewport` would clear every guard
/// the PNG export applies. The used range itself is the caller's
/// to answer for; this decides only whether a chart may widen the frame.
fn renderable(sheet: &Sheet, geometry: &GridGeometry, viewport: &Viewport, scale: f32) -> bool {
    let width = ((viewport.width * scale).ceil() as u32).max(1);
    let height = ((viewport.height * scale).ceil() as u32).max(1);
    validate_render_size(width, height).is_ok()
        && validate_display_region(sheet, geometry, viewport).is_ok()
}

/// The viewport `options` render of `sheet`, and its size in pixels.
fn png_viewport(
    sheet: &Sheet,
    geometry: &GridGeometry,
    options: &RenderOptions,
    pictures: &[SheetPicture],
) -> Result<(Viewport, u32, u32)> {
    let mut viewport = match options.range {
        Some(range) => viewport_for_range_with_geometry(geometry, range),
        None => viewport_for_used_range_with_geometry(sheet, geometry, |grown| {
            renderable(sheet, geometry, grown, options.scale)
        }),
    };
    if options.range.is_none() {
        pictures::grow_viewport(&mut viewport, sheet, geometry, pictures, options.scale);
    }
    viewport.width = capped_extent(viewport.width, options.max_width, options.scale);
    viewport.height = capped_extent(viewport.height, options.max_height, options.scale);
    validate_viewport(&viewport)?;
    let width = ((viewport.width * options.scale).ceil() as u32).max(1);
    let height = ((viewport.height * options.scale).ceil() as u32).max(1);
    validate_render_size(width, height)?;
    validate_display_region(sheet, geometry, &viewport)?;
    Ok((viewport, width, height))
}

fn validate_render_size(width: u32, height: u32) -> Result<()> {
    if width > MAX_PIXMAP_DIM || height > MAX_PIXMAP_DIM {
        return Err(Error::RenderTooLarge {
            width,
            height,
            max: MAX_PIXMAP_DIM,
        });
    }
    if u64::from(width) * u64::from(height) > MAX_PIXMAP_PIXELS {
        return Err(Error::RenderAreaTooLarge {
            width,
            height,
            max_pixels: MAX_PIXMAP_PIXELS,
        });
    }
    Ok(())
}

fn validate_axis(axis: &str, at: u32, count: u32, limit: u32) -> Result<()> {
    if count == 0 {
        return Err(Error::InvalidOperation(format!(
            "{axis} operation count must be positive"
        )));
    }
    if at >= limit || count > limit - at {
        return Err(Error::InvalidOperation(format!(
            "{axis} operation exceeds sheet bounds"
        )));
    }
    Ok(())
}

/// Whether a track move leaves every track where it was: no tracks to move, or
/// a destination inside the run it would move, which is where the run already
/// sits. Mirrors the applier's own test, so a no-op is not refused for moving
/// references it never moves.
fn move_is_noop(at: u32, count: u32, before: u32) -> bool {
    count == 0 || (before >= at && before <= at.saturating_add(count))
}

/// Carries a sheet-name view across one op, so the next op in a batch resolves
/// its sheet ids the way the model will.
fn rename_sheet_view(names: &mut Vec<String>, op: &Op) {
    match op {
        Op::AddSheet { index, name } => names.insert((*index).min(names.len()), name.clone()),
        Op::RemoveSheet { index } if *index < names.len() => {
            names.remove(*index);
        }
        Op::MoveSheet { from, to } => {
            let name = names.remove(*from);
            names.insert(*to, name);
        }
        Op::RenameSheet { sheet, name } | Op::RestoreSheet { sheet, name, .. } => {
            if let Some(slot) = names.get_mut(sheet.0 as usize) {
                *slot = name.clone();
            }
        }
        _ => {}
    }
}

/// How much of the workbook a committed batch recalculates.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
enum CalculationScope {
    /// Nothing the engine reads moved, so the graph and every value stand.
    Kept,
    /// Sheet names moved: references re-resolve, and the formulas whose
    /// result the new names can change re-evaluate with the volatile cells.
    Renamed,
    Full,
}

impl CalculationScope {
    /// What `ops` require of the engine, judged against `model` before they
    /// apply. The engine reads values, formulas, sheet names, defined names,
    /// tables, array extents and used extents; merges, panes and charts never
    /// reach it, and styles reach it only through the number formats a
    /// workbook that calculates with precision as displayed rounds to.
    fn of(model: &WorkbookModel, ops: &[Op]) -> Self {
        ops.iter()
            .map(|op| Self::of_op(model, op))
            .max()
            .unwrap_or(Self::Kept)
    }

    fn of_op(model: &WorkbookModel, op: &Op) -> Self {
        match op {
            Op::PatchRangeStyle { .. }
            | Op::SetRangeNumberFormat { .. }
            | Op::ApplyRangeFormat { .. }
            | Op::RestoreColStyles { .. }
            | Op::RestoreRowStyles { .. }
                if !model.full_precision =>
            {
                Self::Full
            }
            Op::PatchRangeStyle { .. }
            | Op::SetRangeNumberFormat { .. }
            | Op::ApplyRangeFormat { .. }
            | Op::MergeCells { .. }
            | Op::UnmergeCells { .. }
            | Op::SetFreezePane { .. }
            | Op::SetHyperlinks { .. }
            | Op::SetHyperlink { .. }
            | Op::RemoveHyperlink { .. }
            | Op::AddConditionalFormat { .. }
            | Op::RemoveConditionalFormat { .. }
            | Op::SetConditionalFormats { .. }
            | Op::AddDataValidation { .. }
            | Op::RemoveDataValidation { .. }
            | Op::SetDataValidations { .. }
            | Op::SetAutoFilter { .. }
            | Op::RestoreAutoFilter { .. }
            | Op::RestoreColStyles { .. }
            | Op::RestoreRowStyles { .. }
            | Op::SetCharts { .. }
            | Op::SetChartAnchor { .. }
            | Op::AddPicture { .. }
            | Op::SetPictureAnchor { .. }
            | Op::RemovePicture { .. } => Self::Kept,
            Op::SetCell { sheet, at, cell } => {
                let style = model
                    .sheet(*sheet)
                    .and_then(|sheet| sheet.cell(*at))
                    .and_then(|cell| cell.style);
                if cell_content(model, *sheet, *at) == (&cell.value, cell.formula.as_deref())
                    && (model.full_precision || style == cell.style)
                {
                    Self::Kept
                } else {
                    Self::Full
                }
            }
            Op::RenameSheet { .. } => Self::Renamed,
            // undo and redo of a rename restore formulas that an edit outside
            // history may have changed in more than their sheet names
            Op::RestoreSheet { .. } => Self::Full,
            // a zero size hides a row or column, which hidden-aware functions read
            Op::SetColWidth { .. }
            | Op::SetColVisibility { .. }
            | Op::SetColsVisibility { .. }
            | Op::RestoreColDimension { .. }
            | Op::SetRowHeight { .. }
            | Op::SetRowVisibility { .. }
            | Op::SetRowsVisibility { .. }
            | Op::RestoreRowDimension { .. } => Self::Full,
            Op::SetDefinedNames { .. }
            | Op::SetTables { .. }
            | Op::RestoreTable { .. }
            | Op::AddTable { .. }
            | Op::RestoreTableColumn { .. }
            | Op::SetDefinedName { .. }
            | Op::DeleteDefinedName { .. }
            | Op::AddSheet { .. }
            | Op::RemoveSheet { .. }
            | Op::MoveSheet { .. }
            | Op::InsertRows { .. }
            | Op::DeleteRows { .. }
            | Op::InsertCols { .. }
            | Op::DeleteCols { .. }
            // a move relocates cell values, formulas and their references the
            // way an insert or delete does, so the engine's graph and answers
            // are rebuilt rather than carried
            | Op::MoveRows { .. }
            | Op::MoveCols { .. }
            // an array restore or clip rewrites the extent the engine spills
            // from
            | Op::RestoreArrayFormula { .. }
            | Op::ClipArrayFormula { .. } => Self::Full,
        }
    }

    /// The scope once the batch has applied: one that kept every value still
    /// recalculates in full when it moved anything else the engine reads.
    fn confirmed(self, before: &CalculationInputs<'_>, after: &WorkbookModel) -> Self {
        if self != Self::Full && before.kept_in(after, self == Self::Renamed) {
            self
        } else {
            Self::Full
        }
    }
}

/// The sheets `ops` name. A kept batch moves nothing the engine reads on any
/// other sheet, and a rename only rewrites formula text there, which
/// [`DepGraph::rename_sheets`] re-resolves.
fn reached_sheets(ops: &[Op]) -> BTreeSet<SheetId> {
    let mut sheets = BTreeSet::new();
    for op in ops {
        match op {
            Op::RenameSheet { sheet, .. } => {
                sheets.insert(*sheet);
            }
            Op::RestoreSheet {
                sheet, formulas, ..
            } => {
                sheets.insert(*sheet);
                sheets.extend(formulas.iter().map(|(sheet, ..)| *sheet));
            }
            Op::RestoreTableColumn {
                sheet, formulas, ..
            } => {
                sheets.insert(*sheet);
                sheets.extend(formulas.iter().map(|(sheet, ..)| *sheet));
            }
            op => sheets.extend(worksheet_edit_target(op)),
        }
    }
    sheets
}

/// The formula cells whose text a batch's renames rewrote: its inverse
/// restores each of them.
fn rewritten_formulas(inverse: &[Op]) -> Vec<(SheetId, CellRef)> {
    let mut rewritten = Vec::new();
    for op in inverse {
        match op {
            Op::RestoreSheet { formulas, .. } => {
                rewritten.extend(formulas.iter().map(|(sheet, at, _)| (*sheet, *at)));
            }
            Op::RestoreTableColumn {
                sheet,
                at,
                formulas,
                ..
            } => {
                rewritten.push((*sheet, *at));
                rewritten.extend(formulas.iter().map(|(sheet, at, _)| (*sheet, *at)));
            }
            _ => {}
        }
    }
    rewritten
}

/// What the engine reads that a batch can reach: the workbook-level inputs
/// and the sheets its ops name.
struct CalculationInputs<'a> {
    defined_names: Cow<'a, [xlsx_model::DefinedName]>,
    tables: Cow<'a, [xlsx_model::Table]>,
    date_system: xlsx_model::DateSystem,
    sheet_names: Vec<Cow<'a, str>>,
    sheets: Vec<(SheetId, Option<Cow<'a, Sheet>>)>,
    /// currency text coercion follows the workbook's formats, so a batch
    /// that changes these symbols moves results anywhere
    currency_symbols: Vec<char>,
}

impl<'a> CalculationInputs<'a> {
    fn of(model: &'a WorkbookModel, sheets: &BTreeSet<SheetId>) -> Self {
        Self {
            defined_names: Cow::Borrowed(&model.defined_names),
            tables: Cow::Borrowed(&model.tables),
            date_system: model.date_system,
            sheet_names: model
                .sheets
                .iter()
                .map(|sheet| Cow::Borrowed(sheet.name.as_str()))
                .collect(),
            sheets: sheets
                .iter()
                .map(|&id| (id, model.sheet(id).map(Cow::Borrowed)))
                .collect(),
            currency_symbols: xlsx_calc::currency_symbols(model),
        }
    }

    /// A copy for history, which replays a batch in place.
    fn into_owned(self) -> CalculationInputs<'static> {
        CalculationInputs {
            defined_names: Cow::Owned(self.defined_names.into_owned()),
            tables: Cow::Owned(self.tables.into_owned()),
            date_system: self.date_system,
            sheet_names: self
                .sheet_names
                .into_iter()
                .map(|name| Cow::Owned(name.into_owned()))
                .collect(),
            sheets: self
                .sheets
                .into_iter()
                .map(|(id, sheet)| (id, sheet.map(|sheet| Cow::Owned(sheet.into_owned()))))
                .collect(),
            currency_symbols: self.currency_symbols,
        }
    }

    /// Whether `after` holds everything the engine read here. A rename
    /// rewrites the formulas and defined names that name the renamed sheet, so
    /// with `renamed` only their presence has to match.
    fn kept_in(&self, after: &WorkbookModel, renamed: bool) -> bool {
        keeps_defined_names(&self.defined_names, &after.defined_names, renamed)
            && self.date_system == after.date_system
            && self.tables[..] == after.tables[..]
            && self.currency_symbols == xlsx_calc::currency_symbols(after)
            && self.sheet_names.len() == after.sheets.len()
            && (renamed || keeps_sheet_names(&self.sheet_names, &after.sheets))
            && self
                .sheets
                .iter()
                .all(|(id, sheet)| match (sheet, after.sheet(*id)) {
                    (Some(old), Some(new)) => keeps_sheet_inputs(old, new, renamed),
                    _ => false,
                })
    }
}

fn keeps_sheet_names(names: &[Cow<'_, str>], sheets: &[Sheet]) -> bool {
    names
        .iter()
        .zip(sheets)
        .all(|(name, sheet)| **name == *sheet.name)
}

/// The value and formula `model` holds at a cell; an absent cell holds neither.
fn cell_content(model: &WorkbookModel, sheet: SheetId, at: CellRef) -> (&CellValue, Option<&str>) {
    match model.sheet(sheet).and_then(|sheet| sheet.cell(at)) {
        Some(cell) => (&cell.value, cell.formula.as_deref()),
        None => (&CellValue::Empty, None),
    }
}

fn keeps_defined_names(
    before: &[xlsx_model::DefinedName],
    after: &[xlsx_model::DefinedName],
    renamed: bool,
) -> bool {
    if !renamed {
        return before == after;
    }
    before.len() == after.len()
        && before
            .iter()
            .zip(after)
            .all(|(old, new)| old.name == new.name && old.local_sheet == new.local_sheet)
}

/// One pass over both sheets' cells in address order. Cells holding only a
/// style read as empty, but they still count toward the used extent, which
/// whole-row and whole-column reads are cut to; that extent is scanned only
/// when a cell or hyperlink came or went.
fn keeps_sheet_inputs(before: &Sheet, after: &Sheet, renamed: bool) -> bool {
    let mut before_cells = before.iter_cells().peekable();
    let mut after_cells = after.iter_cells().peekable();
    let mut moved = before.hyperlinks != after.hyperlinks;
    loop {
        let next = match (before_cells.peek(), after_cells.peek()) {
            (None, None) => break,
            (Some((at, _)), Some((to, _))) => (at.row, at.col).cmp(&(to.row, to.col)),
            (Some(_), None) => Ordering::Less,
            (None, Some(_)) => Ordering::Greater,
        };
        let kept = match next {
            Ordering::Less => before_cells.next().is_some_and(|(_, cell)| !reads(cell)),
            Ordering::Greater => after_cells.next().is_some_and(|(_, cell)| !reads(cell)),
            Ordering::Equal => before_cells
                .next()
                .zip(after_cells.next())
                .is_some_and(|((_, old), (_, new))| reads_same(old, new, renamed)),
        };
        if !kept {
            return false;
        }
        moved |= next != Ordering::Equal;
    }
    let end = |sheet: &Sheet| sheet.used_range().map(|range| range.end);
    before.array_formulas().eq(after.array_formulas())
        && before.auto_filter == after.auto_filter
        && (!moved || end(before) == end(after))
}

fn reads(cell: &xlsx_model::Cell) -> bool {
    cell.formula.is_some() || cell.value != CellValue::Empty
}

fn reads_same(old: &xlsx_model::Cell, new: &xlsx_model::Cell, renamed: bool) -> bool {
    let formulas = if renamed {
        old.formula.is_some() == new.formula.is_some()
    } else {
        old.formula == new.formula
    };
    old.value == new.value && formulas
}

#[cfg(test)]
impl Workbook {
    fn open_internal_oracle(
        bytes: &[u8],
        build_graph: bool,
        client_id: Option<u64>,
    ) -> Result<Self> {
        let parts = ooxml_opc::unzip_parts(bytes).map_err(Error::Package)?;
        let mut names = HashSet::with_capacity(parts.len());
        for (name, _) in &parts {
            if !names.insert(name) {
                return Err(Error::DuplicatePart(name.clone()));
            }
        }
        let parsed = xlsx_parse::parse_workbook_with_owned_package(parts)?;
        let mut workbook = Self::from_source_oracle(
            parsed.workbook,
            Some(parsed.package),
            parsed.active_sheet,
            build_graph,
            client_id,
            &parsed.legacy_dimensions,
            (parsed.legacy_styles.as_ref(), &[]),
        )?;
        workbook.source_container = Some(ooxml_opc::SourceContainer::new(bytes.to_vec()));
        Ok(workbook)
    }

    fn from_source_oracle(
        model: WorkbookModel,
        source_package: Option<xlsx_parse::PreservedPackage>,
        active_sheet: SheetId,
        build_graph: bool,
        client_id: Option<u64>,
        legacy_dimensions: &[xlsx_parse::LegacySheetDimensions],
        legacy_styles: (Option<&Stylesheet>, &[Stylesheet]),
    ) -> Result<Self> {
        validate_model(&model)?;
        validate_chart_source(&model, source_package.is_some())?;
        let active_sheet = if (active_sheet.0 as usize) < model.sheets.len() {
            active_sheet
        } else {
            SheetId(0)
        };
        if let Some(client_id) = client_id {
            validate_collaboration_client_id(client_id)?;
        }
        let authority = WorkbookAuthority::from_source_oracle(
            &model,
            client_id,
            legacy_dimensions,
            legacy_styles.0,
            legacy_styles.1,
        )
        .map_err(authority_error)?;
        if client_id.is_some() {
            validate_collaboration_size(&authority.encode_state_as_update_v1())?;
            validate_collaboration_state_entries(authority.state_vector_entries())?;
        }
        let mut projected = authority.materialize_oracle().map_err(authority_error)?;
        retain_array_formulas(&model, &mut projected);
        let structure = if client_id.is_some() {
            let structure = authority.structure_oracle().map_err(authority_error)?;
            derive_source_hidden_sizes(&mut projected, &structure.sheet_keys, Some(&model));
            Some(structure)
        } else {
            for (source, target) in model.sheets.iter().zip(&mut projected.sheets) {
                target.hidden_col_widths = source.hidden_col_widths.clone();
                target.hidden_row_heights = source.hidden_row_heights.clone();
            }
            None
        };
        let model = projected;
        validate_model(&model)?;
        let opened_anchors = model
            .sheets
            .iter()
            .flat_map(|sheet| &sheet.charts)
            .map(|chart| (chart.frame_id(), chart.anchor))
            .collect();
        let graph = build_graph.then(|| DepGraph::build(&model));
        let mode = match structure {
            Some(structure) => WorkbookMode::Collaborative {
                structure: Box::new(structure),
            },
            None => WorkbookMode::Standalone,
        };
        let preserved = match &source_package {
            Some(package) => PreservedSheetState {
                origins: (0..model.sheets.len())
                    .map(|index| (index < package.source_sheet_count()).then_some(index))
                    .collect(),
                shared_string_cells: Arc::new(
                    (0..model.sheets.len())
                        .map(|index| package.source_shared_string_cells(index))
                        .collect(),
                ),
                axes: vec![Some(xlsx_parse::SheetAxes::default()); model.sheets.len()],
                created: vec![false; model.sheets.len()],
            },
            None => PreservedSheetState {
                origins: vec![None; model.sheets.len()],
                shared_string_cells: Arc::new(vec![Default::default(); model.sheets.len()]),
                axes: vec![None; model.sheets.len()],
                created: vec![false; model.sheets.len()],
            },
        };
        let version_nonce = batch::mint_nonce();
        Ok(Self {
            authority: AuthoritySlot::built(authority),
            mode,
            pending_remote_updates: Vec::new(),
            model,
            source_package: source_package.map(PackageSlot::Present),
            snapshot_package_lineage: None,
            source_container: None,
            preserved,
            invalidated_text_sources: Some(BTreeSet::new()),
            preserved_undo: Vec::new(),
            preserved_redo: Vec::new(),
            edited_since_open: false,
            recalculated_since_open: false,
            calculations_since_open: 0,
            moved_references_since_open: false,
            active_sheet,
            undo: UndoStack::new(),
            graph,
            graph_reuse: GraphReuse {
                current_at: build_graph.then_some(0),
                ..GraphReuse::default()
            },
            rand_seed: None,
            calculated_now: None,
            proposals: ProposalSet::new(),
            last_calculation: CalculationResult::default(),
            update_observers: Arc::new(Mutex::new(UpdateObservers::default())),
            opened_anchors,
            sheet_info_cache: Mutex::new(None),
            model_epoch: 0,
            geometry_cache: Mutex::new(HashMap::new()),
            version_nonce,
            committed_changes: 0,
            chart_cache: Mutex::new(ChartCache::default()),
            source_sheet_names: OnceLock::new(),
            conditional_cache: Mutex::new(crate::conditional::Cache::default()),
            print_cache: Mutex::default(),
            source_part_hashes: Mutex::new(BTreeMap::new()),
            #[cfg(feature = "fonts")]
            font_manager: betteroffice_fonts::FontManager::new(
                &crate::OpenOptions::default().font_source,
                crate::OpenOptions::default().font_loading,
            )?,
            #[cfg(all(feature = "fonts", feature = "raster"))]
            fonts: Mutex::new(crate::font::FontRegistry::default()),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn assert_open_paths_equal(
        actual: Result<Workbook>,
        expected: Result<Workbook>,
        label: &str,
    ) -> bool {
        match (actual, expected) {
            (Ok(actual), Ok(expected)) => {
                assert_eq!(actual.model, expected.model, "{label}");
                assert_eq!(actual.active_sheet, expected.active_sheet, "{label}");
                assert_eq!(
                    actual.encode_state_vector_v1(),
                    expected.encode_state_vector_v1(),
                    "{label}"
                );
                assert_eq!(
                    actual.encode_state_as_update_v1(),
                    expected.encode_state_as_update_v1(),
                    "{label}"
                );
                match (&actual.mode, &expected.mode) {
                    (
                        WorkbookMode::Collaborative { structure: actual },
                        WorkbookMode::Collaborative {
                            structure: expected,
                        },
                    ) => {
                        assert_eq!(actual, expected, "{label}");
                    }
                    (WorkbookMode::Standalone, WorkbookMode::Standalone) => {
                        assert_eq!(
                            actual.authority_for_test().structure().unwrap(),
                            expected.authority_for_test().structure_oracle().unwrap(),
                            "{label}"
                        );
                    }
                    _ => panic!("{label}: workbook modes differ"),
                }
                match (actual.save(), expected.save()) {
                    (Ok(actual), Ok(expected)) => {
                        assert_eq!(actual, expected, "{label}");
                        true
                    }
                    (Err(actual), Err(expected)) => {
                        assert_eq!(format!("{actual:?}"), format!("{expected:?}"), "{label}");
                        false
                    }
                    _ => panic!("{label}: save results differ"),
                }
            }
            (Err(actual), Err(expected)) => {
                assert_eq!(format!("{actual:?}"), format!("{expected:?}"), "{label}");
                false
            }
            (Err(error), Ok(_)) => panic!("{label}: single projection failed: {error:?}"),
            (Ok(_), Err(error)) => panic!("{label}: oracle failed: {error:?}"),
        }
    }

    fn append_xml(parts: &mut Vec<(String, Vec<u8>)>, name: &str, closing: &str, markup: &str) {
        match parts.iter_mut().find(|(path, _)| path == name) {
            Some((_, bytes)) => {
                let xml = std::str::from_utf8(bytes).unwrap();
                assert!(xml.contains(closing));
                *bytes = xml
                    .replace(closing, &format!("{markup}{closing}"))
                    .into_bytes();
            }
            None => {
                assert_eq!(closing, "</Relationships>");
                parts.push((name.into(), format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{markup}</Relationships>"#
                ).into_bytes()));
            }
        }
    }

    fn generated_source_parts(model: &WorkbookModel) -> Vec<(String, Vec<u8>)> {
        let mut without_charts = model.clone();
        for sheet in &mut without_charts.sheets {
            sheet.charts.clear();
        }
        let mut parts = xlsx_parse::serialize_workbook(&without_charts).unwrap();
        if model.sheets[0].charts.is_empty() {
            return parts;
        }
        append_xml(
            &mut parts,
            "xl/worksheets/sheet1.xml",
            "</worksheet>",
            r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdDrawing"/><tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdTable"/></tableParts>"#,
        );
        append_xml(
            &mut parts,
            "xl/worksheets/_rels/sheet1.xml.rels",
            "</Relationships>",
            r#"<Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>"#,
        );
        append_xml(
            &mut parts,
            "[Content_Types].xml",
            "</Types>",
            r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>"#,
        );
        parts.extend([
            (
                "xl/drawings/drawing1.xml".into(),
                br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="100000" cy="200000"/><xdr:graphicFrame><c:chart r:id="rIdChart"/></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#.to_vec(),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels".into(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
            ),
            (
                "xl/charts/chart1.xml".into(),
                br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec(),
            ),
            (
                "xl/tables/table1.xml".into(),
                br#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Data" displayName="Data" ref="A6:B7"><tableColumns count="2"><tableColumn id="1" name="First"/><tableColumn id="2" name="Second"/></tableColumns></table>"#.to_vec(),
            ),
        ]);
        parts
    }

    #[test]
    fn a_header_rename_is_refused_when_table_part_paths_differ_only_in_case() {
        let sheet = SheetId(0);
        let at = CellRef::new(0, 0);
        let mut model = WorkbookModel {
            sheets: vec![xlsx_model::Sheet::new("Sheet1")],
            ..WorkbookModel::default()
        };
        model.sheets[0].set_cell(
            at,
            xlsx_model::Cell {
                value: CellValue::Text {
                    value: "Old".into(),
                },
                ..xlsx_model::Cell::default()
            },
        );
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        append_xml(
            &mut parts,
            "xl/worksheets/_rels/sheet1.xml.rels",
            "</Relationships>",
            r#"<Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>"#,
        );
        let table = br#"<table displayName="Table1" ref="A1:A2"><tableColumns count="1"><tableColumn name="Old"/></tableColumns></table>"#;
        parts.extend([
            ("xl/tables/table1.xml".into(), table.to_vec()),
            ("xl/tables/Table1.xml".into(), table.to_vec()),
        ]);
        let parsed = xlsx_parse::parse_workbook_with_owned_package(parts).unwrap();
        let mut workbook = Workbook::from_source(
            parsed.workbook,
            Some(parsed.package),
            parsed.active_sheet,
            true,
            None,
            &parsed.legacy_dimensions,
            (parsed.legacy_styles.as_ref(), &[]),
        )
        .unwrap();
        let version = workbook.version();
        let error = workbook
            .edit_cell(sheet, at, "New", CalculationOptions::default())
            .unwrap_err();
        assert!(matches!(
            error,
            Error::Operation(xlsx_ops::OpError::TableHeaderUnsupported(reason))
                if reason.contains("multiple destinations")
        ));
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.model.tables[0].columns, ["Old"]);
    }

    #[test]
    fn single_projection_workbooks_match_double_projection_matrix() {
        for case in crate::authority::open_test_cases::matrix() {
            let parts = generated_source_parts(&case.model);
            let parsed = xlsx_parse::parse_workbook_with_owned_package(parts).unwrap();
            assert_eq!(
                parsed.workbook.sheets[0].charts,
                case.model.sheets[0].charts
            );
            assert_eq!(parsed.workbook.tables, case.model.tables);
            for client_id in [None, Some(11)] {
                let actual = Workbook::from_source(
                    case.model.clone(),
                    Some(parsed.package.clone()),
                    SheetId(0),
                    true,
                    client_id,
                    &case.legacy_dimensions,
                    (case.legacy_styles.as_ref(), &[]),
                )
                .unwrap();
                assert_eq!(
                    actual.model.sheets[0].array_formula(CellRef::new(2, 1)),
                    case.model.sheets[0].array_formula(CellRef::new(2, 1)),
                    "{}",
                    case.label
                );
                let expected = Workbook::from_source_oracle(
                    case.model.clone(),
                    Some(parsed.package.clone()),
                    SheetId(0),
                    true,
                    client_id,
                    &case.legacy_dimensions,
                    (case.legacy_styles.as_ref(), &[]),
                )
                .unwrap();
                assert!(assert_open_paths_equal(
                    Ok(actual),
                    Ok(expected),
                    &case.label
                ));
                if case
                    .model
                    .sheets
                    .iter()
                    .all(|sheet| sheet.charts.is_empty())
                {
                    assert!(assert_open_paths_equal(
                        Workbook::from_source(
                            case.model.clone(),
                            None,
                            SheetId(99),
                            false,
                            client_id,
                            &case.legacy_dimensions,
                            (case.legacy_styles.as_ref(), &[]),
                        ),
                        Workbook::from_source_oracle(
                            case.model.clone(),
                            None,
                            SheetId(99),
                            false,
                            client_id,
                            &case.legacy_dimensions,
                            (case.legacy_styles.as_ref(), &[]),
                        ),
                        &case.label,
                    ));
                }
            }
        }
    }

    fn source_with_sheet_data(sheet_data: &str) -> Vec<u8> {
        let case = crate::authority::open_test_cases::matrix().remove(0);
        let mut parts = generated_source_parts(&case.model);
        let (_, sheet) = parts
            .iter_mut()
            .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
            .unwrap();
        let xml = std::str::from_utf8(sheet).unwrap();
        let start = xml.find("<sheetData>").unwrap();
        let end = xml.find("</sheetData>").unwrap() + "</sheetData>".len();
        *sheet = format!("{}{}{}", &xml[..start], sheet_data, &xml[end..]).into_bytes();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn peer_hydration_preserves_seeded_edits_and_active_sheet() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<Workbook>();
        let mut model = crate::authority::open_test_cases::matrix().remove(0).model;
        model.sheets[0].set_cell(
            CellRef::new(0, 1),
            xlsx_model::Cell {
                value: CellValue::Number { value: 0.0 },
                formula: Some("RANDBETWEEN(1,1000000)+A1".into()),
                style: None,
            },
        );
        model.sheets.push(Sheet::new("Second"));
        let bytes = ooxml_opc::rezip_parts(&generated_source_parts(&model)).unwrap();
        let options = CalculationOptions {
            now_serial: Some(45_000.25),
        };
        let mut worker =
            Workbook::open_recalculated_with_seed(&bytes, options, Some(0x5eed)).unwrap();
        let active = SheetId((worker.sheet_count() - 1) as u32);
        assert_ne!(active, worker.active_sheet());
        worker.set_active_sheet(active).unwrap();
        let hydration = worker.peer_hydration_json().unwrap();
        let mut peer = Workbook::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        assert_eq!(peer.active_sheet(), active);
        assert_eq!(peer.rand_seed(), Some(0x5eed));
        assert_eq!(peer.model, worker.model);
        assert_eq!(peer.version(), worker.version());
        for input in ["3", "4"] {
            let cell = CellRef::new(0, 0);
            let expected = worker.edit_cell(SheetId(0), cell, input, options).unwrap();
            let actual = peer.edit_cell(SheetId(0), cell, input, options).unwrap();
            assert_eq!(actual, expected);
            assert_eq!(peer.model, worker.model);
            assert_eq!(peer.version(), worker.version());
            assert!(matches!(
                peer.model.sheets[0].cell(CellRef::new(0, 1)).unwrap().value,
                CellValue::Number { value } if value > 0.0
            ));
        }
    }

    #[test]
    fn peer_hydration_refuses_pending_proposals() {
        let bytes = source_with_sheet_data(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData>"#,
        );
        let mut worker =
            Workbook::open_recalculated(&bytes, CalculationOptions::default()).unwrap();
        worker
            .propose(
                ProposalRequest {
                    agent_id: "agent".into(),
                    note: None,
                    edits: vec![crate::ProposalEditInput {
                        sheet: SheetId(0),
                        cell: CellRef::new(0, 0),
                        input: "3".into(),
                        number_format: None,
                    }],
                },
                CalculationOptions::default(),
            )
            .unwrap();
        assert!(!worker.edited_since_open);
        assert_eq!(worker.proposals().len(), 1);
        assert!(matches!(
            worker.peer_hydration_json(),
            Err(Error::InvalidOperation(_))
        ));
    }

    #[test]
    fn peer_hydration_preserves_rejected_proposal_id_counter() {
        let bytes = source_with_sheet_data(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData>"#,
        );
        let options = CalculationOptions::default();
        let mut worker = Workbook::open_recalculated(&bytes, options).unwrap();
        let request = ProposalRequest {
            agent_id: "agent".into(),
            note: None,
            edits: vec![crate::ProposalEditInput {
                sheet: SheetId(0),
                cell: CellRef::new(0, 0),
                input: "3".into(),
                number_format: None,
            }],
        };
        let first = worker.propose(request.clone(), options).unwrap();
        assert_eq!(first.id, "p1");
        assert!(worker.reject_proposal(&first.id));
        assert!(worker.proposals().is_empty());
        let hydration = worker.peer_hydration_json().unwrap();
        let mut peer = Workbook::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        let original_proposal = worker.propose(request.clone(), options).unwrap();
        let peer_proposal = peer.propose(request, options).unwrap();
        assert_eq!(original_proposal.id, "p2");
        assert_eq!(peer_proposal.id, original_proposal.id);
        assert_eq!(peer_proposal, original_proposal);
        let accepted = worker
            .accept_proposal(&peer_proposal.id, false, options)
            .unwrap();
        assert_eq!(accepted.proposal_id, peer_proposal.id);
        assert!(accepted.mutation.applied);
        let peer_accepted = peer
            .accept_proposal(&peer_proposal.id, false, options)
            .unwrap();
        assert_eq!(peer_accepted, accepted);
        assert_eq!(peer.model, worker.model);
        assert_eq!(peer.version(), worker.version());
        assert_eq!(peer.save().unwrap(), worker.save().unwrap());
    }

    fn opening_hydration_bytes() -> Vec<u8> {
        source_with_sheet_data(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1" s="1"><f>A1+3</f><v>999</v></c><c r="C1"><f>NOW()</f><v>0</v></c><c r="D1"><f>RANDBETWEEN(1,1000000)</f><v>0</v></c><c r="E1"><f t="array" ref="E1:E2">SEQUENCE(4)</f><v>1</v></c><c r="G1"><f t="array" ref="G1:G4">SEQUENCE(2)</f><v>1</v></c><c r="I1"><f>1/0</f><v>0</v></c></row><row r="2"><c r="E2"><v>2</v></c><c r="G2"><v>2</v></c></row><row r="3"><c r="G3"><v>3</v></c></row><row r="4"><c r="G4"><v>4</v></c></row></sheetData>"#,
        )
    }

    fn assert_hydrated_opening_equal(peer: &Workbook, worker: &Workbook) {
        assert_eq!(peer.model, worker.model);
        for (actual, expected) in peer.model.sheets.iter().zip(&worker.model.sheets) {
            assert_eq!(
                actual.array_formulas().collect::<Vec<_>>(),
                expected.array_formulas().collect::<Vec<_>>()
            );
        }
        assert_eq!(peer.version(), worker.version());
        assert_eq!(peer.last_calculation(), worker.last_calculation());
        assert_eq!(peer.rand_seed(), worker.rand_seed());
        assert_eq!(peer.active_sheet(), worker.active_sheet());
        assert_eq!(peer.recalculated_since_open, worker.recalculated_since_open);
        assert_eq!(peer.calculations_since_open, worker.calculations_since_open);
        assert_eq!(peer.save().unwrap(), worker.save().unwrap());
    }

    #[test]
    fn peer_hydration_opening_delta_preserves_stale_volatile_and_resized_spills() {
        let bytes = opening_hydration_bytes();
        let worker = Workbook::open_recalculated_with_seed(
            &bytes,
            CalculationOptions {
                now_serial: Some(45_000.25),
            },
            Some(0x5eed),
        )
        .unwrap();
        let hydration = worker.peer_hydration_json().unwrap();
        let transferred: PeerHydration = serde_json::from_str(&hydration).unwrap();
        assert!(transferred.delta);
        assert_eq!(transferred.calculations_since_open, 1);
        let changed: HashSet<_> = worker
            .last_calculation
            .changed
            .iter()
            .map(|address| (address.sheet.0 as usize, address.cell))
            .collect();
        let sent: HashSet<_> = transferred
            .cells
            .iter()
            .enumerate()
            .flat_map(|(sheet, cells)| cells.iter().map(move |(at, _, _, _)| (sheet, *at)))
            .chain(
                transferred
                    .deleted_cells
                    .iter()
                    .enumerate()
                    .flat_map(|(sheet, cells)| cells.iter().map(move |at| (sheet, *at))),
            )
            .collect();
        assert_eq!(sent, changed);
        assert!(!sent.contains(&(0, CellRef::new(0, 0))));
        assert!(transferred.deleted_cells[0].contains(&CellRef::new(2, 6)));
        assert!(transferred.deleted_cells[0].contains(&CellRef::new(3, 6)));
        let sheet = &worker.model.sheets[0];
        assert_eq!(
            sheet.cell(CellRef::new(0, 1)).unwrap().value,
            CellValue::Number { value: 5.0 }
        );
        assert_eq!(
            sheet.cell(CellRef::new(0, 2)).unwrap().value,
            CellValue::Number { value: 45_000.25 }
        );
        assert!(matches!(
            sheet.cell(CellRef::new(0, 3)).unwrap().value,
            CellValue::Number { value } if value > 0.0
        ));
        assert_eq!(
            sheet.array_formula(CellRef::new(0, 4)),
            Some(CellRange::parse_a1("E1:E4").unwrap())
        );
        assert_eq!(
            sheet.array_formula(CellRef::new(0, 6)),
            Some(CellRange::parse_a1("G1:G2").unwrap())
        );
        let peer = Workbook::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        assert_hydrated_opening_equal(&peer, &worker);
    }

    #[test]
    fn peer_hydration_uses_full_cells_after_two_calculations() {
        let bytes = opening_hydration_bytes();
        let mut worker = Workbook::open_recalculated_with_seed(
            &bytes,
            CalculationOptions {
                now_serial: Some(45_000.25),
            },
            Some(0x5eed),
        )
        .unwrap();
        worker.recalculate(CalculationOptions {
            now_serial: Some(45_001.5),
        });
        let hydration = worker.peer_hydration_json().unwrap();
        let transferred: PeerHydration = serde_json::from_str(&hydration).unwrap();
        assert!(!transferred.delta);
        assert_eq!(transferred.calculations_since_open, 2);
        assert!(transferred.deleted_cells.iter().all(Vec::is_empty));
        for (cells, sheet) in transferred.cells.iter().zip(&worker.model.sheets) {
            assert_eq!(cells.len(), sheet.iter_cells().count());
        }
        assert!(
            transferred.cells[0]
                .iter()
                .any(|(at, _, _, _)| *at == CellRef::new(0, 0))
        );
        assert!(
            !worker
                .last_calculation
                .changed
                .iter()
                .any(|address| address.cell == CellRef::new(0, 1))
        );
        let peer = Workbook::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        assert_hydrated_opening_equal(&peer, &worker);
    }

    #[test]
    fn single_projection_open_matches_double_projection_with_shared_and_array_formulas() {
        let bytes = source_with_sheet_data(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="D1"><f t="shared" si="0" ref="D1:D2">A1+1</f><v>3</v></c></row><row r="2"><c r="A2"><f>A1+1</f><v>3</v></c><c r="D2"><f t="shared" si="0"/><v>4</v></c></row><row r="3"><c r="B3"><f t="array" ref="B3:B4">ROW(A1:A2)</f><v>1</v></c></row><row r="4"><c r="B4"><v>2</v></c></row><row r="5"><c r="A5" s="1"/><c r="B5" s="0"/></row></sheetData>"#,
        );
        for build_graph in [false, true] {
            for client_id in [None, Some(11)] {
                let actual = Workbook::open_internal(&bytes, build_graph, client_id).unwrap();
                let expected =
                    Workbook::open_internal_oracle(&bytes, build_graph, client_id).unwrap();
                assert_eq!(
                    actual.model.sheets[0]
                        .cell(CellRef::new(1, 3))
                        .unwrap()
                        .formula
                        .as_deref(),
                    Some("A2+1")
                );
                assert!(
                    actual.model.sheets[0]
                        .array_formula(CellRef::new(2, 1))
                        .is_some()
                );
                assert!(
                    actual.model.sheets[0]
                        .cell(CellRef::new(4, 0))
                        .unwrap()
                        .style
                        .is_some()
                );
                assert!(assert_open_paths_equal(
                    Ok(actual),
                    Ok(expected),
                    "shared and array formulas"
                ));
            }
        }
    }

    #[test]
    fn single_projection_seeded_recalculated_open_matches_double_projection() {
        let bytes = source_with_sheet_data(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>RANDBETWEEN(1,1000000)</f><v>0</v></c><c r="C1"><f>RANDBETWEEN(1,1000)+A1</f><v>0</v></c><c r="D1"><f>NOW()+B1</f><v>0</v></c></row></sheetData>"#,
        );
        let options = CalculationOptions {
            now_serial: Some(45_000.25),
        };
        let actual = Workbook::open_recalculated_with_seed(&bytes, options, Some(0x5eed)).unwrap();
        let mut expected = Workbook::open_internal_oracle(&bytes, false, None).unwrap();
        expected.set_rand_seed(Some(0x5eed));
        expected.recalculate(options);
        assert!(matches!(
            actual.model.sheets[0].cell(CellRef::new(0, 1)).unwrap().value,
            CellValue::Number { value } if value != 0.0
        ));
        assert!(assert_open_paths_equal(
            Ok(actual),
            Ok(expected),
            "seeded recalculated open"
        ));
    }

    #[test]
    fn single_projection_open_matches_double_projection_xlsx_fixtures() {
        fn collect_xlsx(dir: &std::path::Path, paths: &mut Vec<std::path::PathBuf>) {
            for entry in std::fs::read_dir(dir).unwrap() {
                let entry = entry.unwrap();
                let kind = entry.file_type().unwrap();
                if kind.is_dir() {
                    collect_xlsx(&entry.path(), paths);
                } else if kind.is_file()
                    && entry.path().extension().is_some_and(|ext| ext == "xlsx")
                {
                    paths.push(entry.path());
                }
            }
        }
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../packages/xlsx/test-fixtures");
        let mut paths = Vec::new();
        collect_xlsx(&root, &mut paths);
        paths.sort();
        assert!(!paths.is_empty());
        for path in paths {
            let bytes = std::fs::read(&path).unwrap();
            for client_id in [None, Some(11)] {
                let _ = assert_open_paths_equal(
                    Workbook::open_internal(&bytes, true, client_id),
                    Workbook::open_internal_oracle(&bytes, true, client_id),
                    &format!("{} client_id={client_id:?}", path.display()),
                );
            }
        }
    }

    #[test]
    fn visible_merged_ranges_include_viewport_edges_and_exclude_frozen_gaps() {
        let mut sheet = Sheet::new("Frozen");
        sheet.freeze_pane = Some(FreezePane::new(2, 2, CellRef::new(10, 10)));
        let expected: Vec<_> = [
            "A1:B1", "L9:L11", "I12:K12", "N13:P13", "M14:M16", "I9:K11", "B2:K2", "A2:A11",
            "L12:M12",
        ]
        .into_iter()
        .map(|range| CellRange::parse_a1(range).unwrap())
        .collect();
        sheet.merges = expected.clone();
        sheet.merges.extend(
            ["D4:E5", "L4:L5", "D13:E13", "Q17:R18"]
                .into_iter()
                .map(|range| CellRange::parse_a1(range).unwrap()),
        );
        let geometry = GridGeometry::new(&sheet, &Stylesheet::default());
        let col_width = geometry.col_x(11) - geometry.col_x(10);
        let row_height = geometry.row_y(11) - geometry.row_y(10);
        let viewport = Viewport {
            x: geometry.col_x(10) - geometry.col_x(2) + col_width / 4.0,
            y: geometry.row_y(10) - geometry.row_y(2) + row_height / 4.0,
            width: geometry.col_x(2) + geometry.col_x(14) - geometry.col_x(10) - col_width / 2.0,
            height: geometry.row_y(2) + geometry.row_y(14) - geometry.row_y(10) - row_height / 2.0,
        };
        let workbook = Workbook::from_model(WorkbookModel {
            sheets: vec![Sheet::new("First"), sheet],
            ..Default::default()
        })
        .unwrap();
        let version = workbook.version();
        let saved = workbook.save().unwrap();
        let grid = workbook
            .display_list_for(SheetId(1), &viewport)
            .unwrap()
            .grid;
        assert_eq!(grid.row_indices.unwrap(), [0, 1, 10, 11, 12, 13]);
        assert_eq!(grid.col_indices.unwrap(), [0, 1, 10, 11, 12, 13]);
        assert_eq!(
            workbook
                .visible_merged_ranges(SheetId(1), &viewport)
                .unwrap(),
            expected
        );
        assert!(
            workbook
                .visible_merged_ranges(SheetId(2), &viewport)
                .is_err()
        );
        assert!(
            workbook
                .visible_merged_ranges(
                    SheetId(1),
                    &Viewport {
                        width: 0.0,
                        ..viewport
                    },
                )
                .is_err()
        );
        assert_eq!(workbook.active_sheet(), SheetId(0));
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.save().unwrap(), saved);
    }

    #[test]
    fn contains_caseless_matches_folded_texts() {
        let texts = [
            "Hello World",
            "ALPHA",
            "alpha",
            "aaa",
            "25.00%",
            "",
            "İSTANBUL",
            "İ",
            "i̇",
            "STRİNG THEORY",
            "ΟΣ",
            "ΑΣΑ",
            "ΣΟΦΟΣ",
            "ὈΣΟΣ",
            "AΣ'Σ",
            "Σ",
            "ΣA",
            "A Σ. Σ",
            "Κ",
            "10Κ run",
            "ǅungla",
            "ẞtraße",
            "ﬃle",
            "mixed ΣΩΕΛτα İcl",
            "ΕΛΛΗΝΙΚΆ",
            "ΟΔΟΣ ΚΑΙ ΣΤΑΘΜΟΣ",
        ];
        let queries = [
            "hello",
            "ALPHA",
            "world",
            "aa",
            "aaa",
            "5.00%",
            "i",
            "i̇",
            "̇",
            "İ",
            "İstanbul",
            "string",
            "ος",
            "οσ",
            "ασα",
            "σοφοσ",
            "ς",
            "σ",
            "ς.",
            "σ ς",
            "κ",
            "10κ",
            "ungla",
            "ǆungla",
            "strasse",
            "straße",
            "ﬃ",
            "file",
            "ελληνικά",
            "Σ",
            "σταθμοσ",
            "a",
            "z",
            "",
        ];
        for text in texts {
            for query in queries {
                let folded = |text: &str| text.to_lowercase().replace('ς', "σ");
                let needle = folded(query);
                let expected = folded(text).contains(&needle);
                let actual = contains_caseless(text, &needle);
                assert_eq!(actual, expected, "text={text:?} query={query:?}");
            }
        }
    }

    #[test]
    fn contains_caseless_handles_edge_cases() {
        // ASCII haystack vs non-ASCII needle can never match.
        assert!(!contains_caseless("Hello World", "wörld"));
        // Kelvin sign 'K' (U+212A) lowercases to ASCII 'k'.
        assert!(contains_caseless("10\u{212a} run", "10k"));
        // A sigma is found at the end of a word as inside it.
        assert!(contains_caseless("ΟΔΟΣ", "ο\u{3c3}"));
        assert!(contains_caseless("οδο\u{3c2}", "ο\u{3c3}"));
    }
}

#[cfg(test)]
mod geometry_tests;

#[cfg(test)]
impl Workbook {
    pub(crate) fn authority_for_test(&self) -> &WorkbookAuthority {
        self.authority().unwrap()
    }

    pub(crate) fn authority_mut_for_test(&mut self) -> &mut WorkbookAuthority {
        self.ensure_authority().unwrap();
        self.authority.get_mut().unwrap()
    }

    pub(crate) fn set_authority_for_test(&mut self, authority: WorkbookAuthority) {
        self.authority = AuthoritySlot::built(authority);
    }

    pub(crate) fn authority_is_built_for_test(&self) -> bool {
        self.authority.built.get().is_some()
    }

    pub(crate) fn deferred_changes_for_test(&self) -> usize {
        self.authority
            .deferred
            .as_ref()
            .map_or(0, |deferred| deferred.changes.len())
    }
}
