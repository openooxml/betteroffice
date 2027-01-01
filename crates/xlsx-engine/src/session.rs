use betteroffice_xlsx::{
    CalculationOptions, CapturedFormat, CellAddress, CellInput as WorkbookCellInput, CellRange,
    CellRef, DisplayList, EditProfile, Error, FormatConventions, HydratedWorkbook, MutationResult,
    NumberFormatMutation, Op, PeerHydration as WorkbookPeerHydration, PrintMetrics, Proposal,
    ProposalEditInput as WorkbookProposalEditInput, ProposalRequest, ProtectedSheets,
    RenderOptions, SelectionDirection, SheetId, SheetInfoWire as SheetInfo, SnapshotBudget,
    StylePatch, UpdateEvent, UpdateSubscription, Viewport, Workbook, WorkbookSnapshotEncoder,
};
use serde::{Deserialize, Serialize};

fn range_png_options(args: &str) -> Result<RenderOptions, String> {
    #[derive(Deserialize)]
    #[serde(rename_all = "camelCase")]
    struct Args {
        range: Option<String>,
        scale: Option<f32>,
        max_width: Option<u32>,
        max_height: Option<u32>,
    }

    let args: Args = serde_json::from_str(args).map_err(|error| format!("bad args: {error}"))?;
    let range = args.range.map(|range| parse_range(&range)).transpose()?;
    Ok(RenderOptions {
        range,
        scale: args.scale.unwrap_or(1.0),
        max_width: args.max_width,
        max_height: args.max_height,
        ..RenderOptions::default()
    })
}

pub struct Session {
    workbook: Workbook,
    calculation_context: Option<CalculationOptions>,
    snapshot: Option<PeerSnapshot>,
}

struct PeerSnapshot {
    encoder: WorkbookSnapshotEncoder,
    version: String,
}

#[derive(Serialize, Deserialize)]
struct PeerHydration {
    workbook: WorkbookPeerHydration,
    calculation_context: Option<CalculationOptions>,
}

/// A clock and a seed, the language an application shows formulas in, or all.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct WorkbookCalculationContext {
    now_serial: Option<f64>,
    rand_seed: Option<u32>,
    formula_locale: Option<String>,
}

impl WorkbookCalculationContext {
    fn read(context: &str) -> Result<Self, String> {
        serde_json::from_str(context).map_err(|error| format!("bad calculation context: {error}"))
    }

    /// The clock; without one, which only a language allows, the host's counts.
    fn options(&self) -> Result<Option<CalculationOptions>, String> {
        match (self.now_serial, self.rand_seed) {
            (Some(now_serial), Some(_)) if !now_serial.is_finite() => {
                Err("nowSerial must be finite".to_owned())
            }
            (Some(_), Some(_)) => Ok(Some(CalculationOptions {
                now_serial: self.now_serial,
            })),
            (None, None) if self.formula_locale.is_some() => Ok(None),
            _ => Err("a calculation context needs nowSerial and randSeed".to_owned()),
        }
    }
}

#[derive(Deserialize)]
struct EditArgs {
    #[serde(default, rename = "formatConventions")]
    conventions: FormatConventions,
    sheet: u32,
    row: u32,
    col: u32,
    input: String,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

#[derive(Deserialize)]
struct EditBatchArgs {
    sheet: u32,
    edits: Vec<CellEditInput>,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

#[derive(Deserialize)]
struct MoveRangeArgs {
    sheet: u32,
    source: String,
    destination: String,
}

#[derive(Deserialize)]
struct FillRangeArgs {
    sheet: u32,
    source: String,
    destination: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CellEditInput {
    row: u32,
    col: u32,
    input: String,
    copy_from: Option<CellRef>,
}

#[derive(Deserialize)]
struct FormulaMove {
    formula: String,
    from: CellRef,
    to: CellRef,
}

#[derive(Serialize)]
#[serde(untagged)]
enum MovedFormula {
    Moved { ok: bool, formula: String },
    Refused { ok: bool, error: &'static str },
}

/// A formula, without its `=`, copied from `origin` to `cell` as a paste moves it.
fn moved_formula(formula: &str, origin: CellRef, cell: CellRef) -> Result<String, &'static str> {
    if origin.row >= betteroffice_xlsx::MAX_ROWS || origin.col >= betteroffice_xlsx::MAX_COLS {
        return Err("bad edit args: copy origin is outside the grid");
    }
    betteroffice_xlsx::translate_formula(formula, origin, cell)
        .map_err(|_| "formula exceeds the length limit")
}

#[derive(Deserialize)]
struct OpsArgs {
    ops: Vec<Op>,
}

#[derive(Deserialize)]
struct SelectionDataArgs {
    sheet: u32,
    row: u32,
    col: u32,
    direction: Option<SelectionDirection>,
}

#[derive(Deserialize)]
struct CellArgs {
    sheet: u32,
    row: u32,
    col: u32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SearchTextArgs {
    query: String,
    #[serde(default)]
    case_sensitive: bool,
    limit: Option<u32>,
}

#[derive(Serialize)]
struct CellPosition {
    x: f32,
    y: f32,
}

#[derive(Deserialize)]
struct RangeArgs {
    #[serde(rename = "formatConventions")]
    conventions: Option<FormatConventions>,
    sheet: u32,
    range: String,
}

#[derive(Deserialize)]
struct ChartHitArgs {
    viewport: Viewport,
    x: f32,
    y: f32,
}

#[derive(Deserialize)]
struct MoveChartArgs {
    sheet: u32,
    /// a `ChartRegion` id: the frame, not the chart part backing it.
    chart: String,
    dx: f32,
    dy: f32,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

/// Pixel movement of each frame edge; an omitted edge stays put.
#[derive(Deserialize)]
struct ResizeChartArgs {
    sheet: u32,
    /// a `ChartRegion` id: the frame, not the chart part backing it.
    chart: String,
    #[serde(default)]
    left: f32,
    #[serde(default)]
    top: f32,
    #[serde(default)]
    right: f32,
    #[serde(default)]
    bottom: f32,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

/// The arguments of every picture method, in one type to keep the engine small.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct PictureArgs {
    sheet: u32,
    picture: String,
    at: Option<String>,
    content_type: Option<String>,
    width: Option<f32>,
    height: Option<f32>,
    alt_text: Option<String>,
    dx: Option<f32>,
    dy: Option<f32>,
    #[serde(default)]
    left: f32,
    #[serde(default)]
    top: f32,
    #[serde(default)]
    right: f32,
    #[serde(default)]
    bottom: f32,
    #[serde(default)]
    protected_sheets: Protection,
}

fn picture_args(args: &str) -> Result<PictureArgs, String> {
    serde_json::from_str(args).map_err(|error| format!("bad picture args: {error}"))
}

#[derive(Deserialize)]
struct StyleArgs {
    sheet: u32,
    range: String,
    patch: StylePatch,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

#[derive(Deserialize)]
struct NumberFormatArgs {
    sheet: u32,
    range: String,
    format: NumberFormatMutation,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

#[derive(Deserialize)]
struct ApplyFormatArgs {
    sheet: u32,
    range: String,
    format: CapturedFormat,
    #[serde(default, rename = "protectedSheets")]
    protected_sheets: Protection,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct EditResult {
    applied: bool,
    sheet_info: SheetInfo,
    changed: Vec<String>,
    limited_cells: Vec<String>,
}

#[derive(Serialize)]
struct ProfiledEditResult {
    #[serde(flatten)]
    result: EditResult,
    profile: EditProfile,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct DisplayListProfile {
    build_ms: f64,
    encode_ms: f64,
}

#[derive(Deserialize)]
struct ScreenViewport {
    #[serde(flatten)]
    viewport: Viewport,
    #[serde(default, rename = "formatConventions")]
    conventions: FormatConventions,
}

/// A screen frame's display list with the visible cells whose conditional
/// formats it left undecided.
#[derive(Serialize)]
struct ScreenFrame<'a> {
    #[serde(flatten)]
    display_list: &'a DisplayList,
    #[serde(rename = "numberDecimal", skip_serializing_if = "Option::is_none")]
    decimal: Option<char>,
    #[serde(rename = "conditionalPending", skip_serializing_if = "is_zero")]
    pending: u32,
}

fn is_zero(count: &u32) -> bool {
    *count == 0
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ProposeArgs {
    agent_id: String,
    #[serde(default)]
    note: Option<String>,
    edits: Vec<ProposeEditInput>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ProposeEditInput {
    sheet: u32,
    row: u32,
    col: u32,
    input: String,
    #[serde(default)]
    number_format: Option<NumberFormatMutation>,
}

#[derive(Deserialize)]
struct AcceptArgs {
    id: String,
    #[serde(default)]
    force: bool,
}

#[derive(Deserialize)]
struct IdArgs {
    id: String,
}

#[derive(Serialize)]
struct ProposalList {
    proposals: Vec<ListedProposal>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ListedProposal {
    #[serde(flatten)]
    proposal: Proposal,
    stale_targets: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    force_blocked: Option<bool>,
}

#[derive(Serialize)]
struct RejectResult {
    removed: bool,
}

/// A stale acceptance, sent as JSON so the sheet of each drifted cell survives the boundary.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct StaleProposal {
    code: &'static str,
    message: String,
    cells: Vec<String>,
    targets: Vec<StaleTarget>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct StaleTarget {
    sheet: u32,
    sheet_id: String,
    row: u32,
    col: u32,
    a1: String,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct AcceptResult {
    applied: bool,
    sheet_info: SheetInfo,
    changed: Vec<String>,
    limited_cells: Vec<String>,
    proposal_id: String,
}

impl Session {
    /// Checkpoints are only restorable by the same engine version and codec.
    pub fn recovery_checkpoint(
        &self,
        through_seq: u64,
        preserve_history: bool,
    ) -> Result<Vec<u8>, String> {
        self.workbook
            .recovery_checkpoint_with_history(
                through_seq,
                self.calculation_context,
                preserve_history,
            )
            .map_err(|error| error.to_string())
    }

    /// Checkpoints are only restorable by the same engine version and codec.
    pub fn open_recovery_checkpoint(bytes: &[u8], expected_seq: u64) -> Result<Self, String> {
        let (workbook, through_seq, calculation_context, _) =
            Workbook::restore_recovery_checkpoint(bytes).map_err(|error| error.to_string())?;
        if through_seq != expected_seq {
            return Err("Recovery checkpoint sequence mismatch".into());
        }
        Ok(Self {
            workbook,
            calculation_context,
            snapshot: None,
        })
    }

    pub fn begin_peer_snapshot(&mut self, records: usize, bytes: usize) -> Result<(), String> {
        self.snapshot = None;
        let budget = SnapshotBudget::new(records, bytes).map_err(|error| error.to_string())?;
        let encoder =
            WorkbookSnapshotEncoder::new(&self.workbook, self.calculation_context, budget)
                .map_err(|error| error.to_string())?;
        if let Some(reason) = encoder.split_fallback_reason() {
            return Err(reason.to_owned());
        }
        self.snapshot = Some(PeerSnapshot {
            encoder,
            version: self.document_version(),
        });
        Ok(())
    }

    pub fn next_peer_snapshot_chunk(&mut self) -> Result<Option<Vec<u8>>, String> {
        let mut snapshot = self
            .snapshot
            .take()
            .ok_or_else(|| "workbook peer snapshot is not active".to_owned())?;
        if snapshot.version != self.document_version() {
            return Err("workbook changed during peer snapshot".to_owned());
        }
        let chunk = snapshot
            .encoder
            .next(&self.workbook)
            .map_err(|error| error.to_string())?;
        if let Some(reason) = snapshot.encoder.split_fallback_reason() {
            return Err(reason.to_owned());
        }
        self.snapshot = Some(snapshot);
        Ok(chunk)
    }

    pub fn end_peer_snapshot(&mut self) {
        self.snapshot = None;
    }

    pub fn from_hydrated_workbook(hydrated: HydratedWorkbook) -> Self {
        let (workbook, calculation_context) = hydrated.into_parts();
        Self {
            workbook,
            calculation_context,
            snapshot: None,
        }
    }

    #[doc(hidden)]
    pub fn adopt_peer_version(&mut self, version: &str) -> Result<(), String> {
        self.workbook
            .adopt_peer_version(version)
            .map_err(|error| error.to_string())
    }

    #[doc(hidden)]
    pub fn peer_hydration_json(&self) -> Result<String, String> {
        let workbook = self
            .workbook
            .peer_hydration()
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&PeerHydration {
            workbook,
            calculation_context: self.calculation_context,
        })
        .map_err(|error| error.to_string())
    }

    #[doc(hidden)]
    pub fn open_with_peer_hydration_json(bytes: &[u8], hydration: &str) -> Result<Self, String> {
        let hydration: PeerHydration = serde_json::from_str(hydration)
            .map_err(|error| format!("bad peer hydration: {error}"))?;
        let workbook = Workbook::open_with_peer_hydration(bytes, hydration.workbook)
            .map_err(|error| error.to_string())?;
        Ok(Self {
            workbook,
            calculation_context: hydration.calculation_context,
            snapshot: None,
        })
    }

    pub fn open(bytes: &[u8], now_serial: Option<f64>) -> Result<Self, String> {
        Workbook::open_recalculated(bytes, calculation_options(now_serial))
            .map(|workbook| Self {
                workbook,
                calculation_context: None,
                snapshot: None,
            })
            .map_err(|error| error.to_string())
    }

    pub fn open_with_calculation_json(
        bytes: &[u8],
        context: &str,
        now_serial: Option<f64>,
    ) -> Result<Self, String> {
        let context = WorkbookCalculationContext::read(context)?;
        let calculation_context = context.options()?;
        let options = calculation_context.unwrap_or_else(|| calculation_options(now_serial));
        let locale = context.formula_locale.as_deref();
        Workbook::open_recalculated_in(bytes, options, context.rand_seed, locale)
            .map(|workbook| Self {
                workbook,
                calculation_context,
                snapshot: None,
            })
            .map_err(|error| error.to_string())
    }

    /// [`Workbook::open_recalculating_stale`], under `context` when given, as in
    /// [`Session::open_with_calculation_json`].
    pub fn open_recalculating_stale(
        bytes: &[u8],
        now_serial: Option<f64>,
        context: Option<&str>,
    ) -> Result<Self, String> {
        let context = context.map(WorkbookCalculationContext::read).transpose()?;
        let context = context.as_ref();
        let calculation_context = match context {
            Some(context) => context.options()?,
            None => None,
        };
        let options = calculation_context.unwrap_or_else(|| calculation_options(now_serial));
        let rand_seed = context.and_then(|context| context.rand_seed);
        let locale = context.and_then(|context| context.formula_locale.as_deref());
        Workbook::open_recalculating_stale_in(bytes, options, rand_seed, locale)
            .map(|workbook| Self {
                workbook,
                calculation_context,
                snapshot: None,
            })
            .map_err(|error| error.to_string())
    }

    /// Sets the clock and the seed, or gives both back to the host by `null`. A
    /// language alone leaves them as they are.
    pub fn set_calculation_context_json(
        &mut self,
        context: &str,
        now_serial: Option<f64>,
    ) -> Result<(), String> {
        let context: Option<WorkbookCalculationContext> = serde_json::from_str(context)
            .map_err(|error| format!("bad calculation context: {error}"))?;
        let options = match &context {
            Some(context) => context.options()?,
            None => None,
        };
        if options.is_some() && self.workbook.is_collaborative() {
            return Err(
                "calculation context is unavailable for collaborative workbooks".to_owned(),
            );
        }
        if options.is_some() || context.is_none() {
            let rand_seed = context.as_ref().and_then(|context| context.rand_seed);
            self.workbook.set_rand_seed(rand_seed);
            self.calculation_context = options;
        }
        if let Some(locale) = context.and_then(|context| context.formula_locale) {
            let options = self.calculation_options(now_serial);
            self.workbook.show_formulas_in(&locale, options);
        }
        Ok(())
    }

    fn calculation_options(&self, now_serial: Option<f64>) -> CalculationOptions {
        self.calculation_context
            .unwrap_or_else(|| calculation_options(now_serial))
    }

    pub fn open_collaborative(
        bytes: &[u8],
        client_id: u64,
        now_serial: Option<f64>,
    ) -> Result<Self, String> {
        Workbook::open_collaborative_recalculated(bytes, client_id, calculation_options(now_serial))
            .map(|workbook| Self {
                workbook,
                calculation_context: None,
                snapshot: None,
            })
            .map_err(|error| error.to_string())
    }

    pub fn client_id(&self) -> u64 {
        self.workbook.client_id()
    }

    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.workbook.encode_state_vector_v1()
    }

    pub fn encode_state_as_update(&self) -> Result<Vec<u8>, String> {
        self.workbook
            .try_encode_state_as_update_v1()
            .map_err(|error| error.to_string())
    }

    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>, String> {
        self.workbook
            .encode_diff_v1(remote_state_vector)
            .map_err(|error| error.to_string())
    }

    pub fn apply_update_json(
        &mut self,
        update: &[u8],
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let result = self
            .workbook
            .apply_update_v1(update, self.calculation_options(now_serial))
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn observe_update_v1<F>(&self, callback: F) -> Result<UpdateSubscription, String>
    where
        F: Fn(UpdateEvent) + Send + Sync + 'static,
    {
        self.workbook
            .observe_update_v1(callback)
            .map_err(|error| error.to_string())
    }

    pub fn print_display_list_json(&self, args: &str) -> Result<String, String> {
        #[derive(Deserialize)]
        struct Args {
            sheet: u32,
            range: String,
            metrics: PrintMetrics,
            gridlines: bool,
        }
        let args: Args = serde_json::from_str(args).map_err(|e| format!("bad print args: {e}"))?;
        let range = CellRange::parse_a1(&args.range).map_err(|e| e.to_string())?;
        let display_list = self
            .workbook
            .print_display_list(SheetId(args.sheet), range, &args.metrics, args.gridlines)
            .map_err(display_error)?;
        serde_json::to_string(&display_list).map_err(|e| e.to_string())
    }

    pub fn display_list_json(&self, viewport_json: &str) -> Result<String, String> {
        self.display_list_for_json(self.workbook.active_sheet().0, viewport_json)
    }

    /// @experimental
    pub fn display_list_for_json(&self, sheet: u32, viewport_json: &str) -> Result<String, String> {
        self.frame_json(SheetId(sheet), viewport_json, None)
    }

    /// [`Self::display_list_for_json`] with the frame's conditional formats
    /// also bounded by `clock`; no `sheet` is the active one.
    pub fn display_list_timed_json(
        &self,
        sheet: Option<u32>,
        viewport_json: &str,
        clock: &dyn betteroffice_xlsx::FrameClock,
    ) -> Result<String, String> {
        let sheet = sheet.map_or(self.workbook.active_sheet(), SheetId);
        self.frame_json(sheet, viewport_json, Some(clock))
    }

    fn frame_json(
        &self,
        sheet: SheetId,
        viewport_json: &str,
        clock: Option<&dyn betteroffice_xlsx::FrameClock>,
    ) -> Result<String, String> {
        let ScreenViewport {
            viewport,
            conventions,
        } = serde_json::from_str(viewport_json)
            .map_err(|error| format!("bad viewport: {error}"))?;
        let (display_list, pending) = self
            .workbook
            .display_list_frame_with_separators(sheet, &viewport, clock, &conventions)
            .map_err(display_error)?;
        let decimal = conventions.separators.decimal;
        serde_json::to_string(&ScreenFrame {
            display_list: &display_list,
            decimal: (decimal != '.').then_some(decimal),
            pending,
        })
        .map_err(|error| error.to_string())
    }

    /// `display_list_json` split into build and encode time by `now`, returned
    /// as `{"displayList": ..., "profile": {"buildMs", "encodeMs"}}`; `now`
    /// also bounds the frame's conditional formats.
    pub fn display_list_profiled_json(
        &self,
        viewport_json: &str,
        now: &mut impl FnMut() -> f64,
    ) -> Result<String, String> {
        let ScreenViewport {
            viewport,
            conventions,
        } = serde_json::from_str(viewport_json)
            .map_err(|error| format!("bad viewport: {error}"))?;
        let now = std::cell::RefCell::new(now);
        let clock = || (*now.borrow_mut())();
        let started = clock();
        let (display_list, pending) = self
            .workbook
            .display_list_frame_with_separators(
                self.workbook.active_sheet(),
                &viewport,
                Some(&clock),
                &conventions,
            )
            .map_err(display_error)?;
        let built = clock();
        let decimal = conventions.separators.decimal;
        let json = serde_json::to_string(&ScreenFrame {
            display_list: &display_list,
            decimal: (decimal != '.').then_some(decimal),
            pending,
        })
        .map_err(|error| error.to_string())?;
        let encoded = clock();
        let profile = serde_json::to_string(&DisplayListProfile {
            build_ms: built - started,
            encode_ms: encoded - built,
        })
        .map_err(|error| error.to_string())?;
        Ok(format!("{{\"displayList\":{json},\"profile\":{profile}}}"))
    }

    pub fn chart_at_point_json(&self, args: &str) -> Result<String, String> {
        let args: ChartHitArgs =
            serde_json::from_str(args).map_err(|error| format!("bad chart hit args: {error}"))?;
        let hit = self
            .workbook
            .chart_at_point(&args.viewport, args.x, args.y)
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&hit).map_err(|error| error.to_string())
    }

    pub fn media_bytes(&self, asset_id: &str) -> Result<Vec<u8>, String> {
        self.workbook
            .media_bytes(asset_id)
            .map_err(|error| error.to_string())
    }

    pub fn move_chart_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: MoveChartArgs =
            serde_json::from_str(args).map_err(|error| format!("bad chart move args: {error}"))?;
        let result = self
            .workbook
            .move_chart_with_protection(
                SheetId(args.sheet),
                &args.chart,
                args.dx,
                args.dy,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn resize_chart_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: ResizeChartArgs = serde_json::from_str(args)
            .map_err(|error| format!("bad chart resize args: {error}"))?;
        let result = self
            .workbook
            .resize_chart_with_protection(
                SheetId(args.sheet),
                &args.chart,
                betteroffice_xlsx::ChartResize {
                    left: args.left,
                    top: args.top,
                    right: args.right,
                    bottom: args.bottom,
                },
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    #[cfg(feature = "pdf")]
    pub(crate) fn export_pdf(
        &self,
        options: &crate::PdfOptions,
    ) -> betteroffice_xlsx::Result<betteroffice_xlsx::PdfExport> {
        self.workbook.export_pdf(options)
    }

    pub fn pictures_json(&self, sheet: u32) -> Result<String, String> {
        let pictures = self
            .workbook
            .pictures(SheetId(sheet))
            .map_err(|error| error.to_string())?;
        let result: Vec<_> = pictures
            .into_iter()
            .map(|(id, alt_text, anchor_range, editable)| {
                serde_json::json!({
                    "id": id, "altText": alt_text, "anchorRange": anchor_range, "editable": editable
                })
            })
            .collect();
        serde_json::to_string(&result).map_err(|error| error.to_string())
    }

    pub fn add_picture_json(
        &mut self,
        args: &str,
        bytes: &[u8],
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        #[derive(Serialize)]
        struct Added {
            #[serde(flatten)]
            result: EditResult,
            #[serde(rename = "pictureId")]
            picture_id: String,
        }

        let args = picture_args(args)?;
        let (Some(at), Some(content_type)) = (args.at, args.content_type) else {
            return Err("bad picture args: missing at or contentType".into());
        };
        let at = CellRef::parse_a1(&at.to_ascii_uppercase())
            .map_err(|error| format!("bad picture at: {error}"))?;
        let result = self
            .workbook
            .add_picture(
                SheetId(args.sheet),
                &args.picture,
                at,
                &content_type,
                bytes.into(),
                args.width,
                args.height,
                args.alt_text,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&Added {
            result: self.edit_payload(result)?,
            picture_id: args.picture,
        })
        .map_err(|error| error.to_string())
    }

    pub fn move_picture_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args = picture_args(args)?;
        let (Some(dx), Some(dy)) = (args.dx, args.dy) else {
            return Err("bad picture args: missing dx or dy".into());
        };
        let result = self
            .workbook
            .move_picture(
                SheetId(args.sheet),
                &args.picture,
                dx,
                dy,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn resize_picture_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args = picture_args(args)?;
        let result = self
            .workbook
            .resize_picture(
                SheetId(args.sheet),
                &args.picture,
                betteroffice_xlsx::ChartResize {
                    left: args.left,
                    top: args.top,
                    right: args.right,
                    bottom: args.bottom,
                },
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn remove_picture_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args = picture_args(args)?;
        let result = self
            .workbook
            .remove_picture(
                SheetId(args.sheet),
                &args.picture,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    #[cfg(feature = "raster")]
    pub fn render_png(&self, viewport_json: &str) -> Result<Vec<u8>, String> {
        let viewport: Viewport = serde_json::from_str(viewport_json)
            .map_err(|error| format!("bad viewport: {error}"))?;
        self.workbook
            .render_png(
                betteroffice_xlsx::PngTarget::Viewport {
                    sheet: self.workbook.active_sheet(),
                    viewport,
                },
                &RenderOptions::default(),
            )
            .map(|rendered| rendered.bytes)
            .map_err(|error| error.to_string())
    }

    /// Renders `{ sheet, viewport }` or `{ sheet, range }` with `{ scale, maxWidth, maxHeight }`.
    #[cfg(feature = "raster")]
    pub fn render_png_target(
        &self,
        target_json: &str,
        options_json: &str,
    ) -> Result<Vec<u8>, String> {
        self.render_png_target_with_faces(target_json, options_json, None)
    }

    /// [`Self::render_png_target`]. `Some` paints with those faces alone, for this export only.
    #[cfg(feature = "raster")]
    pub fn render_png_target_with_faces(
        &self,
        target_json: &str,
        options_json: &str,
        faces: Option<&[betteroffice_xlsx::PngFontFace<'_>]>,
    ) -> Result<Vec<u8>, String> {
        self.render_png_target_report(target_json, options_json, faces)
            .map(|rendered| rendered.bytes)
    }

    /// [`Self::render_png_target_with_faces`], with what the export left out.
    #[cfg(feature = "raster")]
    pub fn render_png_target_report(
        &self,
        target_json: &str,
        options_json: &str,
        faces: Option<&[betteroffice_xlsx::PngFontFace<'_>]>,
    ) -> Result<betteroffice_xlsx::RenderedPng, String> {
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields)]
        struct ViewportTarget {
            sheet: u32,
            viewport: ViewportBox,
        }
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields)]
        struct ViewportBox {
            x: f32,
            y: f32,
            width: f32,
            height: f32,
        }
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields)]
        struct RangeTarget {
            sheet: u32,
            range: String,
        }
        #[derive(Deserialize)]
        #[serde(untagged)]
        enum Target {
            Viewport(ViewportTarget),
            Range(RangeTarget),
        }
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields, rename_all = "camelCase")]
        struct Options {
            scale: Option<f32>,
            max_width: Option<u32>,
            max_height: Option<u32>,
        }

        let target: Target = serde_json::from_str(target_json)
            .map_err(|_| "target must be { sheet, viewport } or { sheet, range }".to_owned())?;
        let options: Options =
            serde_json::from_str(options_json).map_err(|error| format!("bad options: {error}"))?;
        let count = self.workbook.sheet_count();
        let sheet = |index: u32| {
            if (index as usize) < count {
                Ok(SheetId(index))
            } else {
                Err(format!(
                    "sheet index {index} out of range for {count} sheet(s)"
                ))
            }
        };
        let options = RenderOptions {
            scale: options.scale.unwrap_or(1.0),
            max_width: options.max_width,
            max_height: options.max_height,
            ..RenderOptions::default()
        };
        if let Target::Range(RangeTarget {
            sheet: index,
            range,
        }) = &target
            && range == "used"
        {
            return self
                .workbook
                .render_sheet_with_faces(sheet(*index)?, &options, faces)
                .map_err(|error| error.to_string());
        }
        let target = match target {
            Target::Viewport(target) => betteroffice_xlsx::PngTarget::Viewport {
                sheet: sheet(target.sheet)?,
                viewport: Viewport {
                    x: target.viewport.x,
                    y: target.viewport.y,
                    width: target.viewport.width,
                    height: target.viewport.height,
                },
            },
            Target::Range(target) => betteroffice_xlsx::PngTarget::Range {
                sheet: sheet(target.sheet)?,
                range: parse_range(&target.range)?,
            },
        };
        self.workbook
            .render_png_with_faces(target, &options, faces)
            .map_err(|error| error.to_string())
    }

    pub fn png_display_list_json(&self, viewport_json: &str) -> Result<String, String> {
        let viewport: Viewport = serde_json::from_str(viewport_json)
            .map_err(|error| format!("bad viewport: {error}"))?;
        let (display_list, _, _) = self
            .workbook
            .png_display_list_for(self.workbook.active_sheet(), &viewport)
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&display_list).map_err(|error| error.to_string())
    }

    pub fn range_png_display_list_json(&self, args: &str) -> Result<String, String> {
        let options = range_png_options(args)?;
        let (display_list, _, _) = self
            .workbook
            .range_png_display_list_for(self.workbook.active_sheet(), &options)
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&display_list).map_err(|error| error.to_string())
    }

    #[cfg(feature = "raster")]
    pub fn render_range_png(&self, args: &str) -> Result<Vec<u8>, String> {
        let options = range_png_options(args)?;
        let sheet = self.workbook.active_sheet();
        let rendered = match options.range {
            Some(range) => self.workbook.render_png(
                betteroffice_xlsx::PngTarget::Range { sheet, range },
                &options,
            ),
            None => self.workbook.render_sheet(sheet, &options),
        };
        rendered
            .map(|rendered| rendered.bytes)
            .map_err(|error| error.to_string())
    }

    pub fn sheet_info_json(&self) -> Result<String, String> {
        self.workbook
            .sheet_info_json()
            .map_err(|error| error.to_string())
    }

    pub fn sheet_count(&self) -> usize {
        self.workbook.sheet_count()
    }

    pub fn sheet_info_for_json(&self, sheet: u32) -> Result<String, String> {
        self.workbook
            .sheet_info_for_json(SheetId(sheet))
            .map_err(|error| error.to_string())
    }

    pub fn charts_json(&self, sheet: u32) -> Result<String, String> {
        self.workbook
            .charts_json(SheetId(sheet))
            .map_err(|error| error.to_string())
    }

    pub fn edit_charts_json(
        &mut self,
        edits: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let edits =
            serde_json::from_str(edits).map_err(|error| format!("bad chart edits: {error}"))?;
        let result = self
            .workbook
            .edit_charts(edits, self.calculation_options(now_serial))
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn conditional_formats_json(&self, sheet: u32) -> Result<String, String> {
        self.workbook
            .conditional_formats_json(SheetId(sheet))
            .map_err(|error| error.to_string())
    }

    pub fn data_validations_json(&self, sheet: u32, range: Option<&str>) -> Result<String, String> {
        self.workbook
            .data_validations_json(SheetId(sheet), range)
            .map_err(|error| error.to_string())
    }

    pub fn read_sheet_layout_json(&self, sheet: u32, request: &str) -> Result<String, String> {
        self.workbook
            .read_sheet_layout_json(SheetId(sheet), request)
            .map_err(|error| error.to_string())
    }

    /// Recalculate every formula with the handle clock (or `now_serial`), counting it as an
    /// edit so the next save writes the recalculated values, and report the calculation
    /// status.
    pub fn recalculate_json(&mut self, now_serial: Option<f64>) -> Result<String, String> {
        let options = self.calculation_options(now_serial);
        self.workbook.recalculate_all(options);
        self.calculation_status_json()
    }

    pub fn calculation_status_json(&self) -> Result<String, String> {
        self.workbook
            .calculation_status_json()
            .map_err(|error| error.to_string())
    }

    pub fn set_active_sheet(&mut self, index: u32) -> Result<(), String> {
        self.workbook
            .set_active_sheet(SheetId(index))
            .map_err(|error| error.to_string())
    }

    pub fn edit_cell_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: EditArgs =
            serde_json::from_str(args).map_err(|error| format!("bad edit args: {error}"))?;
        let result = self
            .workbook
            .edit_cell_with_separators(
                SheetId(args.sheet),
                CellRef::new(args.row, args.col),
                &args.input,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
                &args.conventions,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    /// `edit_cell_json` with the facade's stage profile attached under `profile`.
    pub fn edit_cell_profiled_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
        now: &mut impl FnMut() -> f64,
    ) -> Result<String, String> {
        let args: EditArgs =
            serde_json::from_str(args).map_err(|error| format!("bad edit args: {error}"))?;
        let (result, profile) = self
            .workbook
            .edit_cell_profiled_with_protection(
                SheetId(args.sheet),
                CellRef::new(args.row, args.col),
                &args.input,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
                now,
            )
            .map_err(|error| error.to_string())?;
        self.profiled_edit_result(result, profile)
    }

    pub fn edit_cells_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: EditBatchArgs =
            serde_json::from_str(args).map_err(|error| format!("bad edit args: {error}"))?;
        let protection = args.protected_sheets.policy()?;
        let (edits, copied): (Vec<_>, Vec<_>) = args
            .edits
            .into_iter()
            .map(|edit| {
                let cell = CellRef::new(edit.row, edit.col);
                Ok(match (edit.copy_from, edit.input.strip_prefix('=')) {
                    (Some(origin), Some(formula)) => (
                        WorkbookCellInput {
                            cell,
                            input: format!("={}", moved_formula(formula, origin, cell)?),
                        },
                        true,
                    ),
                    _ => (
                        WorkbookCellInput {
                            cell,
                            input: edit.input,
                        },
                        false,
                    ),
                })
            })
            .collect::<Result<Vec<_>, String>>()?
            .into_iter()
            .unzip();
        let result = self
            .workbook
            .edit_pasted_cells_with_protection(
                SheetId(args.sheet),
                &edits,
                &copied,
                self.calculation_options(now_serial),
                protection,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    /// Formulas, without their `=`, moved from one cell to another as a paste moves them: per
    /// item `{ ok: true, formula }`, or `{ ok: false, error }` when the paste would refuse it.
    pub fn translate_formulas_json(args: &str) -> Result<String, String> {
        let moves: Vec<FormulaMove> =
            serde_json::from_str(args).map_err(|error| format!("bad translate args: {error}"))?;
        let moved: Vec<MovedFormula> = moves
            .into_iter()
            .map(
                |item| match moved_formula(&item.formula, item.from, item.to) {
                    Ok(formula) => MovedFormula::Moved { ok: true, formula },
                    Err(error) => MovedFormula::Refused { ok: false, error },
                },
            )
            .collect();
        serde_json::to_string(&moved).map_err(|error| error.to_string())
    }

    pub fn move_range_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: MoveRangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad move range args: {error}"))?;
        let source = parse_range(&args.source)?;
        let destination = CellRef::parse_a1(&args.destination)
            .map_err(|error| format!("bad move destination: {error}"))?;
        let result = self
            .workbook
            .move_range(
                SheetId(args.sheet),
                source,
                destination,
                self.calculation_options(now_serial),
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    /// Copies `source` over the filled rectangle `destination` as one undo step.
    pub fn fill_range_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: FillRangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad fill args: {error}"))?;
        let source = parse_range(&args.source)?;
        let destination = parse_range(&args.destination)?;
        let result = self
            .workbook
            .fill_range(
                SheetId(args.sheet),
                source,
                destination,
                self.calculation_options(now_serial),
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn apply_ops_json(
        &mut self,
        transaction_json: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: OpsArgs =
            serde_json::from_str(transaction_json).map_err(|error| format!("bad ops: {error}"))?;
        let result = self
            .workbook
            .apply_ops(args.ops, self.calculation_options(now_serial))
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    /// `apply_ops_json` with the facade's stage profile attached under `profile`.
    pub fn apply_ops_profiled_json(
        &mut self,
        transaction_json: &str,
        now_serial: Option<f64>,
        now: &mut impl FnMut() -> f64,
    ) -> Result<String, String> {
        let args: OpsArgs =
            serde_json::from_str(transaction_json).map_err(|error| format!("bad ops: {error}"))?;
        let (result, profile) = self
            .workbook
            .apply_ops_profiled(args.ops, self.calculation_options(now_serial), now)
            .map_err(|error| error.to_string())?;
        self.profiled_edit_result(result, profile)
    }

    pub fn undo_json(&mut self, now_serial: Option<f64>) -> Result<String, String> {
        let result = self
            .workbook
            .undo(self.calculation_options(now_serial))
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn redo_json(&mut self, now_serial: Option<f64>) -> Result<String, String> {
        let result = self
            .workbook
            .redo(self.calculation_options(now_serial))
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn cell_json(&self, args: &str) -> Result<String, String> {
        let args: CellArgs =
            serde_json::from_str(args).map_err(|error| format!("bad cell args: {error}"))?;
        self.workbook
            .cell_json(SheetId(args.sheet), CellRef::new(args.row, args.col))
            .map_err(|error| error.to_string())
    }

    pub fn search_text_json(&self, args: &str) -> Result<String, String> {
        let args: SearchTextArgs =
            serde_json::from_str(args).map_err(|error| format!("bad search text args: {error}"))?;
        self.workbook
            .search_text_json(&args.query, args.case_sensitive, args.limit)
            .map_err(|error| error.to_string())
    }

    pub fn cell_position_json(&self, args: &str) -> Result<String, String> {
        let args: CellArgs =
            serde_json::from_str(args).map_err(|error| format!("bad cell args: {error}"))?;
        let (x, y) = self
            .workbook
            .cell_scroll_position(SheetId(args.sheet), CellRef::new(args.row, args.col))
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&CellPosition { x, y }).map_err(|error| error.to_string())
    }

    pub fn selection_data_json(&self, args: &str) -> Result<String, String> {
        let args: SelectionDataArgs =
            serde_json::from_str(args).map_err(|error| format!("bad selection args: {error}"))?;
        let data = self
            .workbook
            .selection_data(
                SheetId(args.sheet),
                CellRef::new(args.row, args.col),
                args.direction,
            )
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&data).map_err(|error| error.to_string())
    }

    pub fn cell_rect_json(&self, args: &str) -> Result<String, String> {
        let args: CellArgs =
            serde_json::from_str(args).map_err(|error| format!("bad cell args: {error}"))?;
        let rect = self
            .workbook
            .cell_rect(SheetId(args.sheet), CellRef::new(args.row, args.col))
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&rect).map_err(|error| error.to_string())
    }

    pub fn range_cells_json(&self, args: &str) -> Result<String, String> {
        let args: RangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad range args: {error}"))?;
        let range = parse_range(&args.range)?;
        let cells = self
            .workbook
            .range_cells_json_with_separators(SheetId(args.sheet), range, args.conventions.as_ref())
            .map_err(|error| error.to_string())?;
        Ok(format!(r#"{{"cells":{cells}}}"#))
    }

    pub fn patch_range_style_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: StyleArgs =
            serde_json::from_str(args).map_err(|error| format!("bad style args: {error}"))?;
        let range = parse_range(&args.range)?;
        let result = self
            .workbook
            .patch_range_style_with_protection(
                SheetId(args.sheet),
                range,
                args.patch,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn set_range_number_format_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: NumberFormatArgs = serde_json::from_str(args)
            .map_err(|error| format!("bad number format args: {error}"))?;
        let range = parse_range(&args.range)?;
        let result = self
            .workbook
            .set_range_number_format_with_protection(
                SheetId(args.sheet),
                range,
                args.format,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn selection_formatting_json(&self, args: &str) -> Result<String, String> {
        let args: RangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad range args: {error}"))?;
        self.workbook
            .selection_formatting_json(SheetId(args.sheet), parse_range(&args.range)?)
            .map_err(|error| error.to_string())
    }

    pub fn capture_format_json(&self, args: &str) -> Result<String, String> {
        let args: RangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad range args: {error}"))?;
        let format = self
            .workbook
            .capture_format(SheetId(args.sheet), parse_range(&args.range)?)
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&format).map_err(|error| error.to_string())
    }

    pub fn apply_format_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: ApplyFormatArgs =
            serde_json::from_str(args).map_err(|error| format!("bad format args: {error}"))?;
        let range = parse_range(&args.range)?;
        let result = self
            .workbook
            .apply_format_with_protection(
                SheetId(args.sheet),
                range,
                args.format,
                self.calculation_options(now_serial),
                args.protected_sheets.policy()?,
            )
            .map_err(|error| error.to_string())?;
        self.edit_result(result)
    }

    pub fn merged_ranges_json(&self, args: &str) -> Result<String, String> {
        let args: RangeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad range args: {error}"))?;
        let ranges = self
            .workbook
            .merged_range_list_json(SheetId(args.sheet), parse_range(&args.range)?)
            .map_err(|error| error.to_string())?;
        Ok(format!(r#"{{"ranges":{ranges}}}"#))
    }

    pub fn visible_merged_ranges_json(
        &self,
        sheet: u32,
        viewport_json: &str,
    ) -> Result<String, String> {
        let ranges = self
            .workbook
            .visible_merged_ranges_json(SheetId(sheet), viewport_json)
            .map_err(|error| match error {
                Error::InvalidRequest(message) => format!("bad viewport: {message}"),
                error => error.to_string(),
            })?;
        Ok(format!(r#"{{"ranges":{ranges}}}"#))
    }

    pub fn history_state_json(&self) -> Result<String, String> {
        serde_json::to_string(&self.workbook.history_state()).map_err(|error| error.to_string())
    }

    pub fn propose_json(&mut self, args: &str, now_serial: Option<f64>) -> Result<String, String> {
        let args: ProposeArgs =
            serde_json::from_str(args).map_err(|error| format!("bad propose args: {error}"))?;
        let proposal = self
            .workbook
            .propose(
                ProposalRequest {
                    agent_id: args.agent_id,
                    note: args.note,
                    edits: args
                        .edits
                        .into_iter()
                        .map(|edit| WorkbookProposalEditInput {
                            sheet: SheetId(edit.sheet),
                            cell: CellRef::new(edit.row, edit.col),
                            input: edit.input,
                            number_format: edit.number_format,
                        })
                        .collect(),
                },
                self.calculation_options(now_serial),
            )
            .map_err(|error| error.to_string())?;
        serde_json::to_string(&self.listed_proposal(proposal)).map_err(|error| error.to_string())
    }

    pub fn list_proposals_json(&self) -> Result<String, String> {
        serde_json::to_string(&ProposalList {
            proposals: self
                .workbook
                .proposals()
                .iter()
                .cloned()
                .map(|proposal| self.listed_proposal(proposal))
                .collect(),
        })
        .map_err(|error| error.to_string())
    }

    fn listed_proposal(&self, mut proposal: Proposal) -> ListedProposal {
        let force_blocked = proposal
            .edits
            .iter()
            .any(|edit| edit.stale == Some(true))
            .then_some(true);
        let mut stale_targets = Vec::new();
        for edit in &mut proposal.edits {
            if self.workbook.proposal_edit_is_stale(edit) {
                edit.stale = Some(true);
                stale_targets.push(CellRef::new(edit.row, edit.col).to_a1());
            }
        }
        ListedProposal {
            proposal,
            stale_targets,
            force_blocked,
        }
    }

    pub fn accept_proposal_json(
        &mut self,
        args: &str,
        now_serial: Option<f64>,
    ) -> Result<String, String> {
        let args: AcceptArgs =
            serde_json::from_str(args).map_err(|error| format!("bad accept args: {error}"))?;
        let result = self
            .workbook
            .accept_proposal(&args.id, args.force, self.calculation_options(now_serial))
            .map_err(|error| self.proposal_error(error))?;
        serde_json::to_string(&AcceptResult {
            applied: result.mutation.applied,
            sheet_info: self.sheet_info()?,
            changed: self.changed_list(&result.mutation.changed),
            limited_cells: self.changed_list(&result.mutation.limited_cells),
            proposal_id: result.proposal_id,
        })
        .map_err(|error| error.to_string())
    }

    pub fn reject_proposal_json(&mut self, args: &str) -> Result<String, String> {
        let args: IdArgs =
            serde_json::from_str(args).map_err(|error| format!("bad reject args: {error}"))?;
        serde_json::to_string(&RejectResult {
            removed: self.workbook.reject_proposal(&args.id),
        })
        .map_err(|error| error.to_string())
    }

    pub fn save(&self) -> Result<Vec<u8>, String> {
        self.workbook.save().map_err(|error| error.to_string())
    }

    pub fn save_warnings_json(&self) -> Result<String, String> {
        serde_json::to_string(&self.workbook.save_warnings()).map_err(|error| error.to_string())
    }

    pub fn document_version(&self) -> String {
        self.workbook.version().to_string()
    }

    /// `{"ok":true,"version","sheets","ranges","calculation"}` or a refusal; malformed
    /// requests are errors.
    pub fn read_cells_json(&self, request: &str) -> Result<String, String> {
        self.workbook
            .read_cells_json(request)
            .map_err(|error| error.to_string())
    }

    pub fn list_defined_names_json(&self, request: &str) -> Result<String, String> {
        self.workbook
            .list_defined_names_json(request)
            .map_err(|error| error.to_string())
    }

    pub fn find_text_json(&self, request: &str) -> Result<String, String> {
        self.workbook
            .find_text_json(request)
            .map_err(|error| error.to_string())
    }

    pub fn validate_edits_json(&self, request: &str) -> Result<String, String> {
        self.workbook
            .validate_edits_json(request)
            .map_err(|error| error.to_string())
    }

    pub fn apply_edits_json(&mut self, request: &str) -> Result<String, String> {
        match self.calculation_context {
            Some(context) => self
                .workbook
                .apply_edits_json_with_calculation(request, context),
            None => self.workbook.apply_edits_json(request),
        }
        .map_err(|error| error.to_string())
    }

    /// `{"ok":true,"version","content"}` or a refusal; nothing is recalculated.
    pub fn export_structured_json(&self, options: &str) -> Result<String, String> {
        self.workbook
            .export_structured_json(options)
            .map_err(|error| error.to_string())
    }

    pub fn export_markdown_json(
        &self,
        options: &str,
        markdown_options: &str,
    ) -> Result<String, String> {
        self.workbook
            .export_markdown_json(options, markdown_options)
            .map_err(|error| error.to_string())
    }

    fn proposal_error(&self, error: Error) -> String {
        let message = error.to_string();
        let Error::StaleProposal(cells) = error else {
            return message;
        };
        let Ok(info) = self.workbook.sheet_info() else {
            return message;
        };
        let stale = StaleProposal {
            code: "staleProposal",
            cells: cells.iter().map(|address| address.cell.to_a1()).collect(),
            targets: cells
                .iter()
                .map(|address| StaleTarget {
                    sheet: address.sheet.0,
                    sheet_id: info
                        .sheet_ids
                        .get(address.sheet.0 as usize)
                        .cloned()
                        .unwrap_or_default(),
                    row: address.cell.row,
                    col: address.cell.col,
                    a1: address.cell.to_a1(),
                })
                .collect(),
            message,
        };
        serde_json::to_string(&stale).unwrap_or(stale.message)
    }

    pub fn version() -> &'static str {
        env!("CARGO_PKG_VERSION")
    }

    fn sheet_info(&self) -> Result<SheetInfo, String> {
        let info = self
            .workbook
            .sheet_info()
            .map_err(|error| error.to_string())?;
        let auto_filter = self
            .workbook
            .auto_filter(info.active_sheet)
            .map_err(|error| error.to_string())?;
        Ok(SheetInfo::new(info, auto_filter))
    }

    fn edit_result(&self, result: MutationResult) -> Result<String, String> {
        serde_json::to_string(&self.edit_payload(result)?).map_err(|error| error.to_string())
    }

    fn profiled_edit_result(
        &self,
        result: MutationResult,
        profile: EditProfile,
    ) -> Result<String, String> {
        serde_json::to_string(&ProfiledEditResult {
            result: self.edit_payload(result)?,
            profile,
        })
        .map_err(|error| error.to_string())
    }

    fn edit_payload(&self, result: MutationResult) -> Result<EditResult, String> {
        Ok(EditResult {
            applied: result.applied,
            sheet_info: self.sheet_info()?,
            changed: self.changed_list(&result.changed),
            limited_cells: self.changed_list(&result.limited_cells),
        })
    }

    fn changed_list(&self, changed: &[CellAddress]) -> Vec<String> {
        changed
            .iter()
            .map(|address| self.workbook.format_address(*address))
            .collect()
    }
}

/// Exports `.xlsx` bytes without the recalculation and clock [`Session::open`] applies.
pub fn export_xlsx_structured_json(bytes: &[u8], options: &str) -> Result<String, String> {
    betteroffice_xlsx::export_xlsx_structured_json(bytes, options)
        .map_err(|error| error.to_string())
}

pub fn export_xlsx_markdown_json(
    bytes: &[u8],
    options: &str,
    markdown_options: &str,
) -> Result<String, String> {
    betteroffice_xlsx::export_xlsx_markdown_json(bytes, options, markdown_options)
        .map_err(|error| error.to_string())
}

pub fn render_xlsx_markdown_json(content: &str, options: &str) -> Result<String, String> {
    betteroffice_xlsx::render_xlsx_markdown_json(content, options)
        .map_err(|error| error.to_string())
}

fn display_error(error: Error) -> String {
    let message = error.to_string();
    match error {
        Error::DisplayTooLarge { cells, max } => serde_json::json!({
            "code": "displayTooLarge",
            "cells": cells,
            "maxCells": max,
            "message": message,
        })
        .to_string(),
        _ => message,
    }
}

fn calculation_options(now_serial: Option<f64>) -> CalculationOptions {
    CalculationOptions { now_serial }
}

/// An A1 range in either case, as Excel reads one: `a1:b2` is `A1:B2`.
fn parse_range(range: &str) -> Result<CellRange, String> {
    CellRange::parse_a1(&range.to_ascii_uppercase()).map_err(|error| format!("bad range: {error}"))
}

/// A direct write's `protectedSheets`: absent means `refuse`, and a supplied value other
/// than the strings `refuse` and `allow`, `null` too, is refused once the write is made.
#[derive(Clone, Copy, Deserialize)]
#[serde(from = "SuppliedProtection")]
struct Protection(Option<ProtectedSheets>);

#[derive(Deserialize)]
#[serde(untagged)]
enum SuppliedProtection {
    Named(String),
    Other(serde::de::IgnoredAny),
}

impl From<SuppliedProtection> for Protection {
    fn from(supplied: SuppliedProtection) -> Self {
        Self(match supplied {
            SuppliedProtection::Named(name) => ProtectedSheets::parse(&name).ok(),
            SuppliedProtection::Other(_) => None,
        })
    }
}

impl Default for Protection {
    fn default() -> Self {
        Self(Some(ProtectedSheets::Refuse))
    }
}

impl Protection {
    fn policy(self) -> Result<ProtectedSheets, String> {
        self.0
            .map_or_else(|| ProtectedSheets::parse(""), Ok)
            .map_err(|error| error.to_string())
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn ranges_parse_in_either_case() {
        assert_eq!(super::parse_range("a1:b2"), super::parse_range("A1:B2"));
        assert_eq!(super::parse_range("c3"), super::parse_range("C3"));
        assert!(
            super::parse_range("not a range")
                .unwrap_err()
                .starts_with("bad range: ")
        );
    }

    use super::*;
    use xlsx_model::{Cell, CellValue, Sheet, Workbook as WorkbookModel};

    #[test]
    fn picture_commands_on_a_new_workbook_survive_history_and_save() {
        let mut model = WorkbookModel::default();
        model.sheets.push(Sheet::new("Empty"));
        let mut session = Session {
            workbook: Workbook::from_model(model).unwrap(),
            calculation_context: None,
            snapshot: None,
        };
        let png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x01\0\0\0\x01\x08\x04\0\0\0\xb5\x1c\x0c\x02\
                    \0\0\0\x0bIDATx\xdacd\xf8\x0f\0\x01\x05\x01\x01\x27\x18\xe3f\0\0\0\0IEND\xaeB\x60\x82";
        let args = r#"{"sheet":0,"picture":"logo","at":"B2","contentType":"image/png","width":48}"#;
        let added = session.add_picture_json(args, png, None).unwrap();
        assert_eq!(
            serde_json::from_str::<serde_json::Value>(&added).unwrap()["pictureId"],
            "logo"
        );
        session
            .move_picture_json(r#"{"sheet":0,"picture":"logo","dx":50,"dy":30}"#, None)
            .unwrap();
        session
            .resize_picture_json(r#"{"sheet":0,"picture":"logo","right":20}"#, None)
            .unwrap();
        session
            .remove_picture_json(r#"{"sheet":0,"picture":"logo"}"#, None)
            .unwrap();
        assert_eq!(session.pictures_json(0).unwrap(), "[]");
        session.undo_json(None).unwrap();
        let reopened = Session::open(&session.save().unwrap(), None).unwrap();
        assert_ne!(reopened.pictures_json(0).unwrap(), "[]");
        session.redo_json(None).unwrap();
        assert_eq!(session.pictures_json(0).unwrap(), "[]");
    }

    #[test]
    fn protected_sheets_supplied_values_other_than_refuse_or_allow_are_invalid_requests() {
        type Door = fn(&mut Session, &str) -> Result<String, String>;
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let captured = session
            .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
            .unwrap();
        let format = format!(r#""range":"A1","format":{captured}"#);
        let doors: [(&str, Door); 12] = [
            (r#""row":0,"col":0,"input":"written""#, |session, args| {
                session.edit_cell_json(args, None)
            }),
            (r#""row":0,"col":0,"input":"written""#, |session, args| {
                session.edit_cell_profiled_json(args, None, &mut || 0.0)
            }),
            (
                r#""edits":[{"row":0,"col":0,"input":"written"}]"#,
                |session, args| session.edit_cells_json(args, None),
            ),
            (r#""range":"A1","patch":{"bold":true}"#, |session, args| {
                session.patch_range_style_json(args, None)
            }),
            (
                r#""range":"A1","format":{"type":"percent"}"#,
                |session, args| session.set_range_number_format_json(args, None),
            ),
            (&format, |session, args| {
                session.apply_format_json(args, None)
            }),
            (r#""chart":"none","dx":1,"dy":1"#, |session, args| {
                session.move_chart_json(args, None)
            }),
            (r#""chart":"none","right":1"#, |session, args| {
                session.resize_chart_json(args, None)
            }),
            (
                r#""picture":"none","at":"B2","contentType":"image/png""#,
                |session, args| session.add_picture_json(args, b"", None),
            ),
            (r#""picture":"none","dx":1,"dy":1"#, |session, args| {
                session.move_picture_json(args, None)
            }),
            (r#""picture":"none","right":1"#, |session, args| {
                session.resize_picture_json(args, None)
            }),
            (r#""picture":"none""#, |session, args| {
                session.remove_picture_json(args, None)
            }),
        ];
        let invalid = Err("malformed request: protectedSheets must be refuse or allow".to_owned());
        for (args, door) in doors {
            for value in [
                "null",
                "5",
                "-1.5",
                "true",
                "\"Allow\"",
                "\"\"",
                "{}",
                r#"{"allow":[1]}"#,
                "[\"allow\"]",
            ] {
                let request = format!(r#"{{"sheet":0,{args},"protectedSheets":{value}}}"#);
                assert_eq!(door(&mut session, &request), invalid, "{request}");
            }
        }
        let read = || -> serde_json::Value {
            serde_json::from_str(&session.cell_json(r#"{"sheet":0,"row":0,"col":0}"#).unwrap())
                .unwrap()
        };
        assert_eq!(read()["input"], "Hello");
        for value in [
            "",
            r#","protectedSheets":"refuse""#,
            r#","protectedSheets":"allow""#,
        ] {
            let edit = format!(r#"{{"sheet":0,"row":0,"col":0,"input":"written"{value}}}"#);
            assert!(session.edit_cell_json(&edit, None).is_ok(), "{edit}");
        }
    }

    const VIEWPORT: &str = r#"{"x":0,"y":0,"width":300,"height":120}"#;

    fn display_value(session: &Session) -> serde_json::Value {
        serde_json::from_str(&session.display_list_json(VIEWPORT).unwrap()).unwrap()
    }

    fn text_command<'a>(display: &'a serde_json::Value, text: &str) -> &'a serde_json::Value {
        display["commands"]
            .as_array()
            .unwrap()
            .iter()
            .find(|command| command["op"] == "text" && command["text"] == text)
            .unwrap()
    }

    fn sample_xlsx() -> Vec<u8> {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::parse_a1("A1").unwrap(),
            Cell {
                value: CellValue::Text {
                    value: "Hello".into(),
                },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            CellRef::parse_a1("B2").unwrap(),
            Cell {
                value: CellValue::Number { value: 42.0 },
                ..Cell::default()
            },
        );
        let mut model = WorkbookModel::default();
        model.sheets.push(sheet);
        model.sheets.push(Sheet::new("Empty"));
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn formula_xlsx() -> Vec<u8> {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::parse_a1("A1").unwrap(),
            Cell {
                value: CellValue::Number { value: 10.0 },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            CellRef::parse_a1("A2").unwrap(),
            Cell {
                value: CellValue::Number { value: 5.0 },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            CellRef::parse_a1("B1").unwrap(),
            Cell {
                value: CellValue::Number { value: 999.0 },
                formula: Some("SUM(A1:A2)".into()),
                ..Cell::default()
            },
        );
        let mut model = WorkbookModel::default();
        model.sheets.push(sheet);
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn opening_a_long_formula_chain_reports_progress() {
        thread_local! {
            static CALLS: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
        }
        fn count() {
            CALLS.with(|calls| calls.set(calls.get() + 1));
        }
        const ROWS: u32 = 20_000;
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number { value: 1.0 },
                ..Cell::default()
            },
        );
        for row in 1..ROWS {
            sheet.set_cell(
                CellRef::new(row, 0),
                Cell {
                    formula: Some(format!("{}+1", CellRef::new(row - 1, 0).to_a1())),
                    ..Cell::default()
                },
            );
        }
        let mut model = WorkbookModel::default();
        model.sheets.push(sheet);
        let bytes =
            ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();

        betteroffice_xlsx::set_progress_hook(Some(count));
        let session = Session::open(&bytes, None);
        betteroffice_xlsx::set_progress_hook(None);

        assert!(session.is_ok());
        assert!(CALLS.with(|calls| calls.get()) >= 4);
    }

    #[test]
    fn peer_hydration_nests_workbook_state_and_preserves_calculation_context() {
        let bytes = formula_xlsx();
        let mut worker = Session::open_with_calculation_json(
            &bytes,
            r#"{"nowSerial":45000.75,"randSeed":42}"#,
            None,
        )
        .unwrap();
        let hydration = worker.peer_hydration_json().unwrap();
        let transferred: serde_json::Value = serde_json::from_str(&hydration).unwrap();
        assert!(transferred["workbook"].is_object());
        assert_eq!(transferred["workbook"]["delta"], true);
        assert_eq!(transferred["workbook"]["rand_seed"], 42);
        let mut peer = Session::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        assert_eq!(peer.workbook.version(), worker.workbook.version());
        assert_eq!(peer.workbook.rand_seed(), worker.workbook.rand_seed());
        assert_eq!(peer.calculation_context, worker.calculation_context);
        assert_eq!(
            peer.workbook.save().unwrap(),
            worker.workbook.save().unwrap()
        );
        let edit = r#"{"sheet":0,"edits":[{"row":0,"col":0,"input":"=NOW()"},{"row":0,"col":2,"input":"=RANDBETWEEN(1,1000000)"}]}"#;
        assert_eq!(
            peer.edit_cells_json(edit, Some(1.0)).unwrap(),
            worker.edit_cells_json(edit, Some(2.0)).unwrap(),
        );
        assert_eq!(peer.workbook.version(), worker.workbook.version());
        assert_eq!(
            peer.workbook.save().unwrap(),
            worker.workbook.save().unwrap()
        );
    }

    #[test]
    fn a_full_calculation_file_saves_its_source_bytes_after_peer_hydration() {
        const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
        let parts: Vec<(String, Vec<u8>)> = [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned(),
            ),
            (
                "_rels/.rels",
                format!(r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
            ),
            (
                "xl/workbook.xml",
                format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>"#),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                format!(r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#),
            ),
            (
                "xl/worksheets/sheet1.xml",
                format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><f>SUM(2,3)</f><v>999</v></c><c r="B1"><f>4+5</f></c><c r="C1"><f>1+1</f><v/></c></row></sheetData></worksheet>"#),
            ),
        ]
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let worker = Session::open_with_calculation_json(
            &bytes,
            r#"{"nowSerial":45000.75,"randSeed":42}"#,
            None,
        )
        .unwrap();
        let hydration = worker.peer_hydration_json().unwrap();
        let peer = Session::open_with_peer_hydration_json(&bytes, &hydration).unwrap();
        assert_eq!(worker.save().unwrap(), bytes);
        assert_eq!(peer.save().unwrap(), bytes);
    }

    #[test]
    fn open_recalculating_stale_keeps_cached_results_under_an_optional_context() {
        let bytes = formula_xlsx();
        let b1 = |session: &Session| {
            session.workbook.model().sheets[0]
                .cell(CellRef::parse_a1("B1").unwrap())
                .map(|cell| cell.value.clone())
        };
        let recalculated = Session::open(&bytes, None).unwrap();
        assert_eq!(b1(&recalculated), Some(CellValue::Number { value: 15.0 }));
        for context in [None, Some(r#"{"nowSerial":45000.75,"randSeed":42}"#)] {
            let session = Session::open_recalculating_stale(&bytes, None, context).unwrap();
            assert_eq!(b1(&session), Some(CellValue::Number { value: 999.0 }));
            assert_eq!(session.calculation_context.is_some(), context.is_some());
        }
        assert!(Session::open_recalculating_stale(&bytes, None, Some("{}")).is_err());
    }

    #[test]
    fn calculation_context_overrides_boundary_clocks_and_null_restores_defaults() {
        let mut session = Session::open_with_calculation_json(
            &sample_xlsx(),
            r#"{"nowSerial":45000.75,"randSeed":42}"#,
            None,
        )
        .unwrap();
        session
            .edit_cells_json(
                r#"{"sheet":0,"edits":[{"row":9,"col":0,"input":"=NOW()"},{"row":9,"col":1,"input":"=TODAY()"},{"row":9,"col":2,"input":"=RANDBETWEEN(1,1000000)"},{"row":9,"col":3,"input":"=RANDBETWEEN(1,1000000)"}]}"#,
                Some(1.0),
            )
            .unwrap();
        let value = |session: &Session, column| {
            session
                .workbook
                .sheet(SheetId(0))
                .unwrap()
                .cell(CellRef::new(9, column))
                .unwrap()
                .value
                .clone()
        };
        assert_eq!(value(&session, 0), CellValue::Number { value: 45_000.75 });
        assert_eq!(value(&session, 1), CellValue::Number { value: 45_000.0 });
        let random = value(&session, 2);
        let random_integer = value(&session, 3);
        session
            .apply_ops_json(
                r#"{"ops":[{"type":"setRowHeight","sheet":0,"row":9,"height":25}]}"#,
                Some(2.0),
            )
            .unwrap();
        assert_eq!(value(&session, 0), CellValue::Number { value: 45_000.75 });
        assert_eq!(value(&session, 2), random);
        session.undo_json(Some(3.0)).unwrap();
        session.redo_json(Some(4.0)).unwrap();
        assert_eq!(value(&session, 2), random);
        let batch = serde_json::json!({
            "expectVersion": session.document_version(),
            "steps": [{
                "op": "setCellInputs",
                "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "Z40" } },
                "inputs": [["1"]]
            }]
        });
        session.apply_edits_json(&batch.to_string()).unwrap();
        assert_eq!(value(&session, 0), CellValue::Number { value: 45_000.75 });
        assert_eq!(value(&session, 2), random);
        session.set_calculation_context_json("null", None).unwrap();
        assert_eq!(session.workbook.rand_seed(), None);
        session
            .edit_cell_json(
                r#"{"sheet":0,"row":39,"col":25,"input":"2"}"#,
                Some(46_000.25),
            )
            .unwrap();
        assert_eq!(value(&session, 0), CellValue::Number { value: 46_000.25 });
        let mut draws = vec![value(&session, 3)];
        for input in ["3", "4", "5"] {
            session
                .edit_cell_json(
                    &serde_json::json!({ "sheet": 0, "row": 39, "col": 25, "input": input })
                        .to_string(),
                    Some(46_000.25),
                )
                .unwrap();
            draws.push(value(&session, 3));
        }
        assert!(draws.iter().any(|draw| *draw != random_integer));
    }

    #[test]
    fn clock_only_batch_overrides_preserve_the_session_seed_and_save_bytes() {
        let bytes = sample_xlsx();
        let context = r#"{"nowSerial":45000.75,"randSeed":42}"#;
        let mut first = Session::open_with_calculation_json(&bytes, context, None).unwrap();
        let mut second = Session::open_with_calculation_json(&bytes, context, None).unwrap();
        for session in [&mut first, &mut second] {
            let request = serde_json::json!({
                "expectVersion": session.document_version(),
                "calculation": { "nowSerial": 46_000.25 },
                "steps": [{
                    "op": "setFormulas",
                    "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A10:B10" } },
                    "formulas": [["NOW()", "RANDBETWEEN(1,1000000)"]]
                }]
            });
            let result: serde_json::Value =
                serde_json::from_str(&session.apply_edits_json(&request.to_string()).unwrap())
                    .unwrap();
            assert_eq!(result["ok"], true);
            assert_eq!(result["applied"], true);
            assert_eq!(session.workbook.rand_seed(), Some(42));
            assert_eq!(
                session.calculation_options(None).now_serial,
                Some(45_000.75)
            );
        }
        let values = |session: &Session| {
            [0, 1].map(|column| {
                session
                    .workbook
                    .sheet(SheetId(0))
                    .unwrap()
                    .cell(CellRef::new(9, column))
                    .unwrap()
                    .value
                    .clone()
            })
        };
        let first_values = values(&first);
        assert_eq!(first_values[0], CellValue::Number { value: 46_000.25 });
        assert!(
            matches!(first_values[1], CellValue::Number { value } if (1.0..=1_000_000.0).contains(&value))
        );
        assert_eq!(first_values, values(&second));
        assert_eq!(first.save().unwrap(), second.save().unwrap());
    }

    #[test]
    fn calculation_context_json_rejects_invalid_shapes_without_replacing_the_context() {
        let bytes = sample_xlsx();
        let context = r#"{"nowSerial":45000.75,"randSeed":42}"#;
        let mut session = Session::open_with_calculation_json(&bytes, context, None).unwrap();
        for invalid in [
            "null",
            "[]",
            "{}",
            "1",
            r#"{"nowSerial":45000}"#,
            r#"{"randSeed":42}"#,
            r#"{"nowSerial":1e400,"randSeed":42}"#,
            r#"{"nowSerial":45000,"randSeed":-1}"#,
            r#"{"nowSerial":45000,"randSeed":0.5}"#,
            r#"{"nowSerial":45000,"randSeed":4294967296}"#,
            r#"{"nowSerial":45000,"randSeed":"42"}"#,
            r#"{"nowSerial":45000,"randSeed":42,"extra":true}"#,
        ] {
            assert!(Session::open_with_calculation_json(&bytes, invalid, None).is_err());
            if invalid != "null" {
                assert!(session.set_calculation_context_json(invalid, None).is_err());
                assert_eq!(
                    session.calculation_context,
                    Some(CalculationOptions {
                        now_serial: Some(45_000.75),
                    })
                );
                assert_eq!(session.workbook.rand_seed(), Some(42));
            }
        }
        let mut collaborative = Session::open_collaborative(&bytes, 731, None).unwrap();
        assert!(
            collaborative
                .set_calculation_context_json(context, None)
                .is_err()
        );
        collaborative
            .set_calculation_context_json("null", None)
            .unwrap();
    }

    fn currency_xlsx() -> Vec<u8> {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::parse_a1("A1").unwrap(),
            Cell {
                value: CellValue::Number { value: 1000.0 },
                style: Some(1),
                ..Cell::default()
            },
        );
        let mut model = WorkbookModel::default();
        model.styles.num_fmts.push((164, "$#,##0.00".into()));
        model.styles.cell_xfs.push(Default::default());
        model.styles.cell_xfs.push(xlsx_model::Xf {
            num_fmt_id: Some(164),
            ..Default::default()
        });
        model.sheets.push(sheet);
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn display_lists_degrade_above_cell_limit() {
        let session = Session::open(&sample_xlsx(), None).unwrap();
        let viewport = r#"{"x":0,"y":0,"width":100,"height":6000000}"#;
        let mut clock = || 0.0;
        for result in [
            session.display_list_json(viewport),
            session.display_list_for_json(0, viewport),
            session.display_list_profiled_json(viewport, &mut clock),
        ] {
            let value: serde_json::Value = serde_json::from_str(&result.unwrap()).unwrap();
            let frame = value.get("displayList").unwrap_or(&value);
            assert_eq!(frame["truncated"], true);
            let rows = frame["grid"]["rowOffsets"].as_array().unwrap().len() - 1;
            let cols = frame["grid"]["colOffsets"].as_array().unwrap().len() - 1;
            assert!(rows * cols <= betteroffice_xlsx::MAX_DISPLAY_CELLS as usize);
        }
    }

    #[test]
    fn display_lists_render_sheets_with_hidden_unused_columns() {
        let mut sheet = Sheet::new("Form");
        for row in 0..20 {
            for col in 0..8 {
                sheet.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        value: CellValue::Text {
                            value: format!("r{row}c{col}"),
                        },
                        ..Cell::default()
                    },
                );
            }
        }
        for col in 8..xlsx_model::MAX_COLS {
            sheet.col_widths.insert(col, 0.0);
        }
        let model = WorkbookModel {
            sheets: vec![sheet],
            ..WorkbookModel::default()
        };
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let session = Session::open(&bytes, None).unwrap();
        let viewport = r#"{"x":0,"y":0,"width":1600,"height":1000}"#;
        for result in [
            session.display_list_json(viewport),
            session.display_list_for_json(0, viewport),
        ] {
            let frame: serde_json::Value = serde_json::from_str(&result.unwrap()).unwrap();
            assert_eq!(frame["grid"]["colOffsets"].as_array().unwrap().len(), 9);
            assert_eq!(
                frame["grid"]["hiddenColSpans"],
                serde_json::json!([[8, xlsx_model::MAX_COLS - 1]])
            );
            assert!(frame.to_string().contains("r19c7"));
        }
    }

    #[test]
    fn cell_edit_succeeds_when_auto_sized_content_height_is_infinite() {
        let mut model = WorkbookModel::default();
        model.styles.fonts.extend([
            xlsx_model::Font::default(),
            xlsx_model::Font {
                size_pt: Some(1e40),
                ..Default::default()
            },
        ]);
        model.styles.cell_xfs.extend([
            xlsx_model::Xf {
                font: Some(0),
                ..Default::default()
            },
            xlsx_model::Xf {
                font: Some(1),
                ..Default::default()
            },
        ]);
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Text {
                    value: "Hello".into(),
                },
                style: Some(1),
                ..Default::default()
            },
        );
        model.sheets.push(sheet);
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut session = Session::open(&bytes, None).unwrap();
        assert_eq!(
            session.workbook.model().styles.font_for(1).unwrap().size_pt,
            Some(1e40)
        );
        assert!(
            session
                .workbook
                .sheet_info()
                .unwrap()
                .content_height
                .is_infinite()
        );

        let response = session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"updated"}"#, None)
            .unwrap();
        let response: serde_json::Value = serde_json::from_str(&response).unwrap();
        assert_eq!(response["applied"], true);
        assert_eq!(
            response["sheetInfo"].get("contentHeight"),
            Some(&serde_json::Value::Null)
        );
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(0, 0))
                .unwrap()
                .input,
            "updated"
        );
    }

    #[test]
    fn preserves_display_and_sheet_info_wire_shapes() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let display = session
            .display_list_json(r#"{"x":0,"y":0,"width":300,"height":120}"#)
            .unwrap();
        assert!(display.contains(r#""op":"fillRect""#));
        assert!(display.contains("Hello"));

        let info = session.sheet_info_json().unwrap();
        assert!(info.contains(r#""sheetIds":["sheet:0","sheet:1"]"#));
        assert!(info.contains(r#""sheetNames":["Data","Empty"]"#));
        assert!(info.contains(r#""activeSheet":0"#));
        assert!(info.contains(r#""frozenRows":0"#));
        assert!(info.contains(r#""frozenCols":0"#));
        assert!(info.contains(r#""initialScrollX":0.0"#));
        assert!(info.contains(r#""initialScrollY":0.0"#));
        let position: serde_json::Value = serde_json::from_str(
            &session
                .cell_position_json(r#"{"sheet":0,"row":3,"col":2}"#)
                .unwrap(),
        )
        .unwrap();
        assert!(position["x"].as_f64().unwrap() > 0.0);
        assert!(position["y"].as_f64().unwrap() > 0.0);
        assert_eq!(
            session.calculation_status_json().unwrap(),
            r#"{"limitedCells":[],"unevaluatedCells":[]}"#
        );
        session.set_active_sheet(1).unwrap();
        assert!(
            session
                .sheet_info_json()
                .unwrap()
                .contains(r#""activeSheet":1"#)
        );
    }

    #[test]
    fn opening_and_painting_preserve_source_bytes() {
        let source = formula_xlsx();
        for session in [
            Session::open(&source, Some(45000.25)).unwrap(),
            Session::open_collaborative(&source, 706, Some(45000.25)).unwrap(),
        ] {
            assert_eq!(
                session.workbook.model().sheets[0]
                    .cell(CellRef::parse_a1("B1").unwrap())
                    .unwrap()
                    .value,
                CellValue::Number { value: 15.0 },
            );
            text_command(&display_value(&session), "15");
            assert_eq!(session.save().unwrap(), source);
        }
    }

    #[test]
    fn selection_data_json_uses_the_model_without_changing_state() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let empty: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":0,"col":0,"direction":"usedRange"}"#)
                .unwrap(),
        )
        .unwrap();
        assert!(empty["usedRange"].is_null());
        assert!(empty["edge"].is_null());
        session
            .edit_cell_json(r#"{"sheet":1,"row":900000,"col":50,"input":"=1"}"#, None)
            .unwrap();
        let version = session.document_version();
        let saved = session.save().unwrap();
        let data: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":800000,"col":50,"direction":"down"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(
            data["edge"],
            serde_json::json!({ "row": 900000, "col": 50 })
        );
        let region: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":900000,"col":50}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(
            region["region"],
            serde_json::json!({
                "top": 900000, "left": 50, "bottom": 900000, "right": 50,
            })
        );
        assert!(region["usedRange"].is_null());
        assert!(region["edge"].is_null());
        let used: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":0,"col":0,"direction":"usedRange"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(used["usedRange"]["bottom"], 900000);
        assert_eq!(used["usedRange"]["right"], 50);
        assert!(used["region"].is_null());
        assert_eq!(
            used["edge"],
            serde_json::json!({ "row": 900000, "col": 50 })
        );
        let merge: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":900000,"col":50,"direction":"merge"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(
            merge,
            serde_json::json!({ "merge": null, "edge": null, "region": null, "usedRange": null })
        );
        let row_end: serde_json::Value = serde_json::from_str(
            &session
                .selection_data_json(r#"{"sheet":1,"row":900000,"col":3,"direction":"rowEnd"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(
            row_end["edge"],
            serde_json::json!({ "row": 900000, "col": 50 })
        );
        assert!(
            session
                .selection_data_json(r#"{"sheet":2,"row":0,"col":0}"#)
                .is_err()
        );
        assert!(
            session
                .selection_data_json(r#"{"sheet":0,"row":1048576,"col":0}"#)
                .is_err()
        );
        assert!(
            session
                .selection_data_json(r#"{"sheet":0,"row":0,"col":0,"direction":"diagonal"}"#)
                .is_err()
        );
        assert_eq!(session.workbook.active_sheet(), SheetId(0));
        assert_eq!(session.document_version(), version);
        assert_eq!(session.save().unwrap(), saved);
    }

    #[test]
    fn sheet_view_json_reads_preserve_active_sheet_version_and_saved_bytes() {
        let bytes = sample_xlsx();
        let mut session = Session::open(&bytes, None).unwrap();
        let mut reference = Session::open(&bytes, None).unwrap();
        let info = session.sheet_info_json().unwrap();
        let version = session.document_version();
        let saved = session.save().unwrap();
        reference.set_active_sheet(1).unwrap();
        assert_eq!(
            session.sheet_info_for_json(1).unwrap(),
            reference.sheet_info_json().unwrap()
        );
        let rect: serde_json::Value = serde_json::from_str(
            &session
                .cell_rect_json(r#"{"sheet":1,"row":3,"col":2}"#)
                .unwrap(),
        )
        .unwrap();
        let at: serde_json::Value = serde_json::from_str(
            &session
                .cell_position_json(r#"{"sheet":1,"row":3,"col":2}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(rect["x"], at["x"]);
        assert_eq!(rect["y"], at["y"]);
        assert!(rect["w"].as_f64().unwrap() > 0.0);
        assert!(rect["h"].as_f64().unwrap() > 0.0);
        assert!(session.sheet_info_for_json(2).is_err());
        assert!(
            session
                .cell_rect_json(r#"{"sheet":1,"row":1048576,"col":0}"#)
                .is_err()
        );
        assert_eq!(session.sheet_info_json().unwrap(), info);
        assert_eq!(session.document_version(), version);
        assert_eq!(session.save().unwrap(), saved);
        session
            .edit_cell_json(r#"{"sheet":1,"row":70,"col":20,"input":"grown"}"#, None)
            .unwrap();
        assert_ne!(session.document_version(), version);
        assert_ne!(
            session.sheet_info_for_json(1).unwrap(),
            reference.sheet_info_json().unwrap()
        );
        assert_eq!(session.workbook.active_sheet(), SheetId(0));
    }

    #[test]
    fn edits_recalculate_undo_and_save() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"1"}"#, None)
            .unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":1,"col":0,"input":"2"}"#, None)
            .unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":2,"col":0,"input":"=SUM(A1:A2)"}"#, None)
            .unwrap();
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":2,"col":0}"#)
                .unwrap()
                .contains(r#""input":"=SUM(A1:A2)""#)
        );
        assert!(
            session
                .undo_json(None)
                .unwrap()
                .contains(r#""applied":true"#)
        );
        assert!(
            session
                .redo_json(None)
                .unwrap()
                .contains(r#""applied":true"#)
        );

        let bytes = session.save().unwrap();
        let reopened = Session::open(&bytes, None).unwrap();
        assert!(
            reopened
                .cell_json(r#"{"sheet":0,"row":2,"col":0}"#)
                .unwrap()
                .contains(r#""isFormula":true"#)
        );
    }

    #[test]
    fn copied_cell_inputs_rebase_only_internal_formulas_and_undo_as_a_batch() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let before = session.workbook.history_state().undo_depth;
        session.edit_cells_json(
            r#"{"sheet":0,"edits":[{"row":42,"col":3,"input":"=A1+$B$1+A$2+$B2","copyFrom":{"row":40,"col":3}},{"row":43,"col":3,"input":"=A1","copyFrom":{"row":40,"col":3}},{"row":42,"col":4,"input":"=A1"}]}"#,
            None,
        ).unwrap();
        for (row, col, expected) in [(42, 3, "=A3+$B$1+A$2+$B4"), (43, 3, "=A4"), (42, 4, "=A1")] {
            assert_eq!(
                session
                    .workbook
                    .cell(SheetId(0), CellRef::new(row, col))
                    .unwrap()
                    .input,
                expected
            );
        }
        assert_eq!(session.workbook.history_state().undo_depth, before + 1);
        session.undo_json(None).unwrap();
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(42, 3))
                .unwrap()
                .input,
            ""
        );
        session.redo_json(None).unwrap();
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(42, 3))
                .unwrap()
                .input,
            "=A3+$B$1+A$2+$B4"
        );
    }

    #[test]
    fn range_inputs_mark_array_anchors_and_spill_members() {
        for formula in ["SUM(A1:A2)", "_xlfn.SEQUENCE(2)"] {
            let mut sheet = Sheet::new("Data");
            let anchor = CellRef::new(0, 1);
            sheet.set_cell(
                anchor,
                Cell {
                    formula: Some(formula.into()),
                    ..Cell::default()
                },
            );
            sheet.set_array_formula(anchor, CellRange::new(anchor, CellRef::new(1, 1)));
            let mut model = WorkbookModel::default();
            model.sheets.push(sheet);
            let parts = xlsx_parse::serialize_workbook(&model).unwrap();
            let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
            let session = Session::open(&bytes, None).unwrap();
            let before = session.workbook.save().unwrap();
            let result = session
                .range_cells_json(r#"{"sheet":0,"range":"A1:B2"}"#)
                .unwrap();
            let result: serde_json::Value = serde_json::from_str(&result).unwrap();
            assert_eq!(result["cells"][0][1]["isArrayFormula"], true);
            assert_eq!(result["cells"][1][1]["isArrayFormula"], true);
            assert!(result["cells"][0][0].get("isArrayFormula").is_none());
            let member = session
                .range_cells_json(r#"{"sheet":0,"range":"B2"}"#)
                .unwrap();
            assert!(member.contains(r#""isArrayFormula":true"#));
            assert!(
                session
                    .cell_json(r#"{"sheet":0,"row":1,"col":1}"#)
                    .unwrap()
                    .contains(r#""isArrayFormula":true"#)
            );
            assert_eq!(session.workbook.save().unwrap(), before);
        }
    }

    #[test]
    fn move_range_json_commits_one_formula_aware_edit() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":40,"col":0,"input":"19"}"#, None)
            .unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":40,"col":1,"input":"=A41*2"}"#, None)
            .unwrap();
        let before = session.workbook.history_state().undo_depth;
        let result = session
            .move_range_json(
                r#"{"sheet":0,"source":"A41:B41","destination":"D43"}"#,
                None,
            )
            .unwrap();
        assert!(result.contains(r#""applied":true"#));
        assert_eq!(session.workbook.history_state().undo_depth, before + 1);
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(42, 4))
                .unwrap()
                .input,
            "=D43*2"
        );
        assert!(
            session
                .move_range_json(
                    r#"{"sheet":0,"source":"D43:E43","destination":"XFE1"}"#,
                    None,
                )
                .is_err()
        );
        assert_eq!(session.workbook.history_state().undo_depth, before + 1);
    }

    #[test]
    fn fill_range_json_commits_one_undoable_formula_aware_edit() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .edit_cells_json(
                r#"{"sheet":0,"edits":[{"row":0,"col":2,"input":"5"},{"row":1,"col":2,"input":"=C1+$C$1"}]}"#,
                None,
            )
            .unwrap();
        let before = session.workbook.history_state().undo_depth;
        let result = session
            .fill_range_json(
                r#"{"sheet":0,"source":"C1:C2","destination":"C1:C4"}"#,
                None,
            )
            .unwrap();
        assert!(result.contains(r#""applied":true"#));
        assert_eq!(session.workbook.history_state().undo_depth, before + 1);
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(2, 2))
                .unwrap()
                .input,
            "5"
        );
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(3, 2))
                .unwrap()
                .input,
            "=C3+$C$1"
        );
        assert!(
            session
                .fill_range_json(
                    r#"{"sheet":0,"source":"C1:C2","destination":"C2:C4"}"#,
                    None,
                )
                .is_err()
        );
        assert_eq!(session.workbook.history_state().undo_depth, before + 1);
        session.undo_json(None).unwrap();
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(3, 2))
                .unwrap()
                .input,
            ""
        );
        assert_eq!(
            session
                .workbook
                .cell(SheetId(0), CellRef::new(1, 2))
                .unwrap()
                .input,
            "=C1+$C$1"
        );
    }

    #[test]
    fn quoted_text_and_batch_undo_keep_wire_behavior() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"'42"}"#, None)
            .unwrap();
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":0,"col":0}"#)
                .unwrap()
                .contains(r#""input":"'42""#)
        );

        session
            .edit_cells_json(
                r#"{"sheet":0,"edits":[{"row":0,"col":0,"input":"x"},{"row":0,"col":1,"input":"y"}]}"#,
                None,
            )
            .unwrap();
        session.undo_json(None).unwrap();
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":0,"col":0}"#)
                .unwrap()
                .contains(r#""input":"'42""#)
        );
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":0,"col":1}"#)
                .unwrap()
                .contains(r#""input":"""#)
        );
    }

    #[test]
    fn changed_addresses_and_range_shape_stay_stable() {
        let mut session = Session::open(&formula_xlsx(), None).unwrap();
        let result = session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"20"}"#, None)
            .unwrap();
        assert!(result.contains(r#""changed":["B1"]"#), "{result}");
        let range = session
            .range_cells_json(r#"{"sheet":0,"range":"A1:B2"}"#)
            .unwrap();
        let value: serde_json::Value = serde_json::from_str(&range).unwrap();
        assert_eq!(value["cells"].as_array().unwrap().len(), 2);
        assert_eq!(value["cells"][0].as_array().unwrap().len(), 2);
    }

    #[test]
    fn formatting_queries_round_trip_and_undo() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let initial = session
            .selection_formatting_json(r#"{"sheet":0,"range":"A1:B2"}"#)
            .unwrap();
        assert!(initial.contains(r#""bold":false"#), "{initial}");
        let result = session
            .patch_range_style_json(
                r##"{"sheet":0,"range":"A1:B2","patch":{"bold":true,"fontFamily":"Arial","textColor":"#123456"}}"##,
                None,
            )
            .unwrap();
        assert!(result.contains(r#""applied":true"#));
        let formatting = session
            .selection_formatting_json(r#"{"sheet":0,"range":"A1:B2"}"#)
            .unwrap();
        assert!(formatting.contains(r#""bold":true"#), "{formatting}");
        assert!(
            formatting.contains(r#""fontFamily":"Arial""#),
            "{formatting}"
        );
        assert!(
            formatting.contains(r##""textColor":"#123456""##),
            "{formatting}"
        );
        session
            .set_range_number_format_json(
                r#"{"sheet":0,"range":"A1:B2","format":{"type":"percent"}}"#,
                None,
            )
            .unwrap();
        let formatting = session
            .selection_formatting_json(r#"{"sheet":0,"range":"A1:B2"}"#)
            .unwrap();
        assert!(formatting.contains(r#""numberFormat":"percent""#));
        let captured = session
            .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
            .unwrap();
        session
            .apply_format_json(
                &format!(r#"{{"sheet":0,"range":"C3","format":{captured}}}"#),
                None,
            )
            .unwrap();
        let target = session
            .selection_formatting_json(r#"{"sheet":0,"range":"C3"}"#)
            .unwrap();
        assert!(target.contains(r#""bold":true"#));
        assert_eq!(
            session.history_state_json().unwrap(),
            r#"{"canUndo":true,"canRedo":false,"undoDepth":3,"redoDepth":0}"#
        );
        session.undo_json(None).unwrap();
        let history = session.history_state_json().unwrap();
        assert!(history.contains(r#""undoDepth":2"#));
        assert!(history.contains(r#""redoDepth":1"#));
        let reopened = Session::open(&session.save().unwrap(), None).unwrap();
        let formatting = reopened
            .selection_formatting_json(r#"{"sheet":0,"range":"A1:B2"}"#)
            .unwrap();
        assert!(formatting.contains(r#""bold":true"#));
    }

    #[test]
    fn format_facets_capture_apply_and_reopen() {
        let expected = serde_json::json!({
            "font": null, "fill": null, "border": null, "num_fmt_id": null,
            "alignment": {"h": "Fill", "v": null, "wrap_text": false, "shrink_to_fit": false,
                "text_rotation": 255, "indent": 4, "relative_indent": -2,
                "justify_last_line": true, "reading_order": 2},
            "protection": {"locked": false, "hidden": true},
            "xf_id": 1, "quote_prefix": true, "pivot_button": true
        });
        let mut model = WorkbookModel {
            sheets: vec![Sheet::new("Data")],
            ..Default::default()
        };
        model.styles.fonts.push(xlsx_model::Font::default());
        model.styles.fills.push(xlsx_model::Fill::None);
        model.styles.borders.push(xlsx_model::Border::default());
        model
            .styles
            .cell_xfs
            .push(serde_json::from_value(expected.clone()).unwrap());
        model.sheets[0].set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number { value: 7.0 },
                style: Some(0),
                ..Default::default()
            },
        );
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let (_, styles) = parts
            .iter_mut()
            .find(|(name, _)| name == "xl/styles.xml")
            .unwrap();
        let xml = std::str::from_utf8(styles).unwrap()
            .replace("<cellXfs", concat!(
                r#"<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>"#,
                r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs"#,
            ))
            .replace("</styleSheet>", concat!(
                r#"<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/>"#,
                r#"<cellStyle name="Custom" xfId="1"/></cellStyles></styleSheet>"#,
            ));
        *styles = xml.into_bytes();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut session = Session::open(&bytes, None).unwrap();
        session
            .patch_range_style_json(r#"{"sheet":0,"range":"A1","patch":{"bold":true}}"#, None)
            .unwrap();
        let captured = session
            .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
            .unwrap();
        let value: serde_json::Value = serde_json::from_str(&captured).unwrap();
        assert_eq!(value["formats"][0]["protection"], expected["protection"]);
        assert_eq!(value["formats"][0]["alignment"], expected["alignment"]);
        assert_eq!(value["formats"][0]["xfId"], expected["xf_id"]);
        assert_eq!(value["formats"][0]["quotePrefix"], expected["quote_prefix"]);
        assert_eq!(value["formats"][0]["pivotButton"], expected["pivot_button"]);
        session
            .apply_format_json(
                &format!(r#"{{"sheet":0,"range":"B1","format":{captured}}}"#),
                None,
            )
            .unwrap();
        let saved = session.save().unwrap();
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let styles = std::str::from_utf8(
            &parts
                .iter()
                .find(|(name, _)| name == "xl/styles.xml")
                .unwrap()
                .1,
        )
        .unwrap();
        assert!(styles.contains(r#"applyProtection="1""#));
        assert!(styles.find("<alignment").unwrap() < styles.find("<protection").unwrap());
        let reopened = Session::open(&saved, None).unwrap();
        let target: serde_json::Value = serde_json::from_str(
            &reopened
                .capture_format_json(r#"{"sheet":0,"range":"B1"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(without_provenance(target), without_provenance(value));
    }

    /// Capture provenance names xf indices, which a save renumbers.
    fn without_provenance(mut capture: serde_json::Value) -> serde_json::Value {
        let fields = capture.as_object_mut().unwrap();
        fields.remove("sourceStyles");
        fields.remove("sourceFormats");
        capture
    }

    #[test]
    fn pattern_border_full_format_wire_round_trip() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let mut captured: serde_json::Value = serde_json::from_str(
            &session
                .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
                .unwrap(),
        )
        .unwrap();
        captured["formats"][0]["fill"] = serde_json::json!({"Pattern": {
            "pattern": "lightUp", "fg": {"Rgb": "#123456"}, "bg": {"Rgb": "#fedcba"}
        }});
        captured["formats"][0]["border"]["top"] =
            serde_json::json!({"style": "MediumDashed", "color": {"Indexed": 5}});
        session
            .apply_format_json(
                &serde_json::json!({"sheet": 0, "range": "A1", "format": captured}).to_string(),
                None,
            )
            .unwrap();
        session
            .patch_range_style_json(r#"{"sheet":0,"range":"A1","patch":{"bold":true}}"#, None)
            .unwrap();
        let source: serde_json::Value = serde_json::from_str(
            &session
                .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(source["formats"][0]["fill"], captured["formats"][0]["fill"]);
        assert_eq!(
            source["formats"][0]["border"],
            captured["formats"][0]["border"]
        );
        let reopened = Session::open(&session.save().unwrap(), None).unwrap();
        let target: serde_json::Value = serde_json::from_str(
            &reopened
                .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
                .unwrap(),
        )
        .unwrap();
        assert_eq!(without_provenance(target), without_provenance(source));
    }

    #[test]
    fn formatting_mutations_change_display_list_json() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let before_patch = display_value(&session);
        assert_eq!(text_command(&before_patch, "Hello")["fontSize"], 11.0);

        session
            .patch_range_style_json(
                r#"{"sheet":0,"range":"A1","patch":{"bold":true,"fontFamily":"Arial"}}"#,
                None,
            )
            .unwrap();
        let after_patch = display_value(&session);
        assert_ne!(after_patch, before_patch);
        assert_eq!(text_command(&after_patch, "Hello")["bold"], true);
        assert_eq!(text_command(&after_patch, "Hello")["fontSize"], 11.0);
        assert_eq!(text_command(&after_patch, "Hello")["fontFamily"], "Arial");

        let captured = session
            .capture_format_json(r#"{"sheet":0,"range":"A1"}"#)
            .unwrap();
        let before_apply = display_value(&session);
        session
            .apply_format_json(
                &format!(r#"{{"sheet":0,"range":"B2","format":{captured}}}"#),
                None,
            )
            .unwrap();
        let after_apply = display_value(&session);
        assert_ne!(after_apply, before_apply);
        assert_eq!(text_command(&after_apply, "42")["bold"], true);
        assert_eq!(text_command(&after_apply, "42")["fontFamily"], "Arial");
    }

    #[test]
    fn remote_formatting_changes_display_list_json() {
        let bytes = sample_xlsx();
        let mut left = Session::open_collaborative(&bytes, 11, None).unwrap();
        let mut right = Session::open_collaborative(&bytes, 12, None).unwrap();
        let before = display_value(&right);

        left.patch_range_style_json(
            r#"{"sheet":0,"range":"A1","patch":{"bold":true,"italic":true}}"#,
            None,
        )
        .unwrap();
        let update = left.encode_diff(&right.encode_state_vector()).unwrap();
        right.apply_update_json(&update, None).unwrap();

        let after = display_value(&right);
        assert_ne!(after, before);
        assert_eq!(text_command(&after, "Hello")["bold"], true);
        assert_eq!(text_command(&after, "Hello")["italic"], true);
        assert_eq!(text_command(&after, "Hello")["fontSize"], 11.0);
    }

    #[test]
    fn merge_query_returns_intersections() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .apply_ops_json(
                r#"{"ops":[{"type":"mergeCells","sheet":0,"range":{"start":{"row":1,"col":1},"end":{"row":2,"col":2}}}]}"#,
                None,
            )
            .unwrap();
        let merged = session
            .merged_ranges_json(r#"{"sheet":0,"range":"C3:D4"}"#)
            .unwrap();
        assert!(merged.contains(r#""start":{"row":1,"col":1}"#), "{merged}");
        assert_eq!(
            session
                .merged_ranges_json(r#"{"sheet":0,"range":"A1"}"#)
                .unwrap(),
            r#"{"ranges":[]}"#
        );
    }

    #[test]
    fn mixed_selection_formatting_omits_the_mixed_property() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        session
            .patch_range_style_json(r#"{"sheet":0,"range":"A1","patch":{"bold":true}}"#, None)
            .unwrap();
        let mixed = session
            .selection_formatting_json(r#"{"sheet":0,"range":"A1:B1"}"#)
            .unwrap();
        assert!(!mixed.contains(r#""bold""#), "{mixed}");
        let uniform = session
            .selection_formatting_json(r#"{"sheet":0,"range":"A1"}"#)
            .unwrap();
        assert!(uniform.contains(r#""bold":true"#), "{uniform}");
    }

    #[test]
    fn calculation_limits_are_visible_on_the_wire() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        // a cell in the far corner gives Empty the extent the limit is for,
        // now that a whole-column read costs only the rows a sheet reaches
        session
            .edit_cell_json(r#"{"sheet":1,"row":1048575,"col":16383,"input":"1"}"#, None)
            .unwrap();
        let result = session
            .edit_cell_json(
                r#"{"sheet":0,"row":2,"col":0,"input":"=SUM(Empty!A1:XFD1048576)"}"#,
                None,
            )
            .unwrap();
        assert!(result.contains(r#""limitedCells":["A3"]"#), "{result}");
        assert_eq!(
            session.calculation_status_json().unwrap(),
            r#"{"limitedCells":["A3"],"unevaluatedCells":[]}"#
        );
    }

    #[test]
    fn a_spent_recalculation_is_visible_on_the_wire() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        for row in 0..11 {
            let edit = format!(
                r#"{{"sheet":0,"row":{row},"col":21,"input":"=ROWS(SEQUENCE(1000000+U1))"}}"#
            );
            session.edit_cell_json(&edit, None).unwrap();
        }
        assert!(
            !session
                .calculation_status_json()
                .unwrap()
                .contains("budgetExhausted")
        );
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":20,"input":"1"}"#, None)
            .unwrap();
        let status = session.calculation_status_json().unwrap();
        assert!(status.contains(r#""budgetExhausted":true"#), "{status}");
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":22,"input":"1"}"#, None)
            .unwrap();
        assert_eq!(
            session.calculation_status_json().unwrap(),
            r#"{"limitedCells":[],"unevaluatedCells":[]}"#
        );
    }

    #[test]
    fn profiled_calls_carry_their_stage_profile() {
        let mut session = Session::open(&formula_xlsx(), None).unwrap();
        let mut ticks = 0.0;
        let mut clock = || {
            ticks += 1.0;
            ticks
        };
        let edited: serde_json::Value = serde_json::from_str(
            &session
                .edit_cell_profiled_json(
                    r#"{"sheet":0,"row":0,"col":0,"input":"7"}"#,
                    None,
                    &mut clock,
                )
                .unwrap(),
        )
        .unwrap();
        assert_eq!(edited["applied"], true);
        assert_eq!(edited["profile"]["applyMs"], 1.0);
        assert_eq!(edited["profile"]["recalcMs"], 1.0);

        let shifted: serde_json::Value = serde_json::from_str(
            &session
                .apply_ops_profiled_json(
                    r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
                    None,
                    &mut clock,
                )
                .unwrap(),
        )
        .unwrap();
        assert_eq!(shifted["applied"], true);
        assert_eq!(shifted["profile"]["validateMs"], 1.0);

        let listed: serde_json::Value = serde_json::from_str(
            &session
                .display_list_profiled_json(r#"{"x":0,"y":0,"width":400,"height":300}"#, &mut clock)
                .unwrap(),
        )
        .unwrap();
        assert!(listed["displayList"]["commands"].is_array());
        assert_eq!(listed["profile"]["buildMs"], 1.0);
        assert_eq!(listed["profile"]["encodeMs"], 1.0);
    }

    #[test]
    fn structural_ops_remap_and_undo_across_the_json_boundary() {
        let mut session = Session::open(&formula_xlsx(), None).unwrap();
        let result = session
            .apply_ops_json(
                r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
                None,
            )
            .unwrap();
        assert!(result.contains(r#""applied":true"#));
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":1,"col":1}"#)
                .unwrap()
                .contains(r#""input":"=SUM(A2:A3)""#)
        );

        session.undo_json(None).unwrap();
        assert!(
            session
                .cell_json(r#"{"sheet":0,"row":0,"col":1}"#)
                .unwrap()
                .contains(r#""input":"=SUM(A1:A2)""#)
        );
    }

    #[test]
    fn track_moves_are_refused_before_the_batch_applies() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let saved = session.save().unwrap();
        let set = r#"{"type":"setCell","sheet":0,"at":{"row":0,"col":2},"cell":{"value":{"kind":"text","value":"Probe"}}}"#;
        for mv in [
            r#"{"type":"moveCols","sheet":0,"col":0,"count":1,"before":2}"#,
            r#"{"type":"moveRows","sheet":0,"row":0,"count":1,"before":2}"#,
        ] {
            let transaction = format!(r#"{{"ops":[{set},{mv}]}}"#);
            for result in [
                session.apply_ops_json(&transaction, None),
                session.apply_ops_profiled_json(&transaction, None, &mut || 0.0),
            ] {
                assert_eq!(
                    result.unwrap_err(),
                    "cannot move sheet 0 tracks: moving rows or columns is not supported yet"
                );
                assert!(
                    !session
                        .cell_json(r#"{"sheet":0,"row":0,"col":2}"#)
                        .unwrap()
                        .contains(r#""input":"Probe""#)
                );
            }
            assert!(
                session
                    .cell_json(r#"{"sheet":0,"row":0,"col":0}"#)
                    .unwrap()
                    .contains(r#""input":"Hello""#)
            );
            assert!(
                session
                    .cell_json(r#"{"sheet":0,"row":1,"col":1}"#)
                    .unwrap()
                    .contains(r#""input":"42""#)
            );
            assert!(
                session
                    .undo_json(None)
                    .unwrap()
                    .contains(r#""applied":false"#)
            );
            assert_eq!(session.save().unwrap(), saved);
        }
    }

    #[test]
    fn collaborative_freeze_panes_cross_the_json_boundary() {
        let bytes = sample_xlsx();
        let mut left = Session::open_collaborative(&bytes, 715, None).unwrap();
        let mut right = Session::open_collaborative(&bytes, 716, None).unwrap();
        let result = left.apply_ops_json(
            r#"{"ops":[{"type":"setFreezePane","sheet":0,"pane":{"rows":1,"cols":0,"top_left":{"row":1,"col":0}}}]}"#,
            None,
        ).unwrap();
        assert!(result.contains(r#""applied":true"#), "{result}");
        assert!(
            left.sheet_info_json()
                .unwrap()
                .contains(r#""frozenRows":1"#)
        );
        right
            .apply_update_json(
                &left.encode_diff(&right.encode_state_vector()).unwrap(),
                None,
            )
            .unwrap();
        assert!(
            right
                .sheet_info_json()
                .unwrap()
                .contains(r#""frozenRows":1"#)
        );
        left.undo_json(None).unwrap();
        assert!(
            left.sheet_info_json()
                .unwrap()
                .contains(r#""frozenRows":0"#)
        );
    }

    #[test]
    fn collaborative_merges_cross_the_json_boundary() {
        let bytes = sample_xlsx();
        let mut left = Session::open_collaborative(&bytes, 717, None).unwrap();
        let mut right = Session::open_collaborative(&bytes, 718, None).unwrap();
        let operation = r#"{"ops":[{"type":"mergeCells","sheet":0,"range":{"start":{"row":0,"col":0},"end":{"row":1,"col":1}}}]}"#;
        assert!(
            left.apply_ops_json(operation, None)
                .unwrap()
                .contains(r#""applied":true"#)
        );
        right
            .apply_update_json(
                &left.encode_diff(&right.encode_state_vector()).unwrap(),
                None,
            )
            .unwrap();
        let query = r#"{"sheet":0,"range":"A1:B2"}"#;
        assert!(
            right
                .merged_ranges_json(query)
                .unwrap()
                .contains(r#""start":{"row":0,"col":0}"#)
        );
        left.undo_json(None).unwrap();
        right
            .apply_update_json(
                &left.encode_diff(&right.encode_state_vector()).unwrap(),
                None,
            )
            .unwrap();
        assert_eq!(right.merged_ranges_json(query).unwrap(), r#"{"ranges":[]}"#);
    }

    #[test]
    fn proposals_preserve_wire_behavior() {
        let mut session = Session::open(&sample_xlsx(), None).unwrap();
        let proposal = session
            .propose_json(
                r#"{"agentId":"agent","note":null,"edits":[{"sheet":0,"row":0,"col":0,"input":"new"}]}"#,
                None,
            )
            .unwrap();
        assert!(proposal.contains(r#""id":"p1""#));
        assert!(proposal.contains(r#""cells":["#));
        assert_eq!(json(&proposal)["staleTargets"], serde_json::json!([]));
        assert_eq!(
            json(&session.list_proposals_json().unwrap())["proposals"][0],
            json(&proposal)
        );
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"moved"}"#, None)
            .unwrap();
        let listed = json(&session.list_proposals_json().unwrap());
        assert_eq!(listed["proposals"][0]["cells"][0]["stale"], true);
        assert_eq!(
            listed["proposals"][0]["staleTargets"],
            serde_json::json!(["A1"])
        );
        assert!(listed["proposals"][0].get("forceBlocked").is_none());
        let error: serde_json::Value = serde_json::from_str(
            &session
                .accept_proposal_json(r#"{"id":"p1"}"#, None)
                .unwrap_err(),
        )
        .unwrap();
        assert_eq!(error["code"], "staleProposal");
        assert_eq!(error["message"], "stale: A1");
        assert_eq!(error["cells"], serde_json::json!(["A1"]));
        assert_eq!(
            error["targets"],
            serde_json::json!([{ "sheet": 0, "sheetId": "sheet:0", "row": 0, "col": 0, "a1": "A1" }])
        );
        assert!(
            session
                .accept_proposal_json(r#"{"id":"p1","force":true}"#, None)
                .unwrap()
                .contains(r#""proposalId":"p1""#)
        );
    }

    #[test]
    fn structural_proposal_staleness_blocks_force_on_the_wire_until_undo() {
        for (input, operation) in [
            (
                "42",
                r#"{"ops":[{"type":"deleteRows","sheet":0,"at":0,"count":1}]}"#,
            ),
            (
                "=SUM(Table1[Amount])",
                r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
            ),
        ] {
            let mut session = Session::open(&sample_xlsx(), None).unwrap();
            session
                .propose_json(
                    &serde_json::json!({
                        "agentId": "agent",
                        "edits": [{ "sheet": 0, "row": 0, "col": 0, "input": input }],
                    })
                    .to_string(),
                    None,
                )
                .unwrap();
            let listed = json(&session.list_proposals_json().unwrap());
            assert!(listed["proposals"][0].get("forceBlocked").is_none());
            session.apply_ops_json(operation, None).unwrap();
            let listed = json(&session.list_proposals_json().unwrap());
            assert_eq!(listed["proposals"][0]["forceBlocked"], true);
            assert_eq!(listed["proposals"][0]["cells"][0]["stale"], true);
            assert_eq!(
                listed["proposals"][0]["staleTargets"],
                serde_json::json!([listed["proposals"][0]["cells"][0]["a1"]])
            );
            assert!(
                session
                    .accept_proposal_json(r#"{"id":"p1","force":true}"#, None)
                    .is_err()
            );
            session.undo_json(None).unwrap();
            let listed = json(&session.list_proposals_json().unwrap());
            assert!(listed["proposals"][0].get("forceBlocked").is_none());
            assert!(listed["proposals"][0]["cells"][0].get("stale").is_none());
            assert_eq!(
                listed["proposals"][0]["staleTargets"],
                serde_json::json!([])
            );
        }
    }

    #[test]
    fn proposal_previews_remain_number_format_aware() {
        let mut session = Session::open(&currency_xlsx(), None).unwrap();
        let first = session
            .propose_json(
                r#"{"agentId":"agent","note":null,"edits":[{"sheet":0,"row":0,"col":0,"input":"2000"}]}"#,
                None,
            )
            .unwrap();
        assert!(first.contains(r#""id":"p1""#));
        assert!(first.contains(r#""oldText":"$1,000.00""#), "{first}");
        assert!(first.contains(r#""newText":"$2,000.00""#), "{first}");
        let second = session
            .propose_json(
                r#"{"agentId":"agent","note":null,"edits":[{"sheet":0,"row":0,"col":1,"input":"1"}]}"#,
                None,
            )
            .unwrap();
        assert!(second.contains(r#""id":"p2""#));
        let ghosted = session
            .display_list_json(r#"{"x":0,"y":0,"width":200,"height":80}"#)
            .unwrap();
        let rendered: serde_json::Value = serde_json::from_str(&ghosted).unwrap();
        let commands = rendered["commands"].as_array().unwrap();
        for (text, color) in [("$2,000.00", "#2e7d32"), ("$1,000.00", "#c62828")] {
            assert!(
                commands
                    .iter()
                    .any(|command| command["text"] == text && command["color"] == color)
            );
        }
        assert!(ghosted.contains(r#""strike":true"#), "{ghosted}");
        session
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"3000"}"#, None)
            .unwrap();
        let display = session
            .display_list_json(r#"{"x":0,"y":0,"width":200,"height":80}"#)
            .unwrap();
        assert!(display.contains("$3,000.00"), "{display}");
        assert!(!display.contains(r##""color":"#c62828""##), "{display}");
    }

    fn json(text: &str) -> serde_json::Value {
        serde_json::from_str(text).unwrap()
    }

    #[test]
    fn edit_batches_return_refusals_as_data_and_malformed_requests_as_errors() {
        let mut session = Session::open(&formula_xlsx(), None).unwrap();
        let version = session.document_version();
        let read = json(
            &session
                .read_cells_json(
                    r#"{"ranges":[{"sheetId":"sheet:0","range":{"kind":"a1","a1":"B1"}}]}"#,
                )
                .unwrap(),
        );
        assert_eq!(read["ok"], true);
        assert_eq!(read["version"], version.as_str());
        assert_eq!(read["ranges"][0]["cells"][0][0]["formula"], "SUM(A1:A2)");
        assert_eq!(read["ranges"][0]["cells"][0][0]["displayText"], "15");

        let batch = |version: &str, input: &str| {
            format!(
                r#"{{"expectVersion":"{version}","steps":[{{"op":"setCellInputs","target":{{"sheetId":"sheet:0","range":{{"kind":"a1","a1":"A1"}}}},"inputs":[["{input}"]]}}]}}"#
            )
        };
        let validated = json(&session.validate_edits_json(&batch(&version, "20")).unwrap());
        assert_eq!(validated["ok"], true);
        assert_eq!(validated["wouldApply"], true);
        assert_eq!(session.document_version(), version);

        let applied = json(&session.apply_edits_json(&batch(&version, "20")).unwrap());
        assert_eq!(applied["ok"], true);
        assert_eq!(applied["applied"], true);
        assert_eq!(applied["source"], "host");
        assert_eq!(applied["calculation"]["changed"][0]["a1"], "B1");
        assert_eq!(applied["version"], session.document_version().as_str());

        let stale = json(&session.apply_edits_json(&batch(&version, "30")).unwrap());
        assert_eq!(stale["ok"], false);
        assert_eq!(stale["failure"]["code"], "stale-version");
        assert_eq!(stale["version"], session.document_version().as_str());

        let found = json(&session.find_text_json(r#"{"text":"25"}"#).unwrap());
        assert_eq!(found["matches"][0]["cell"]["a1"], "B1");
        assert_eq!(found["truncated"], false);

        let oversized = json(
            &session
                .apply_edits_json(&format!(
                    r#"{{"expectVersion":"x","steps":[],"padding":"{}"}}"#,
                    "x".repeat(betteroffice_xlsx::MAX_REQUEST_BYTES)
                ))
                .unwrap(),
        );
        assert_eq!(oversized["failure"]["code"], "limit-exceeded");
        assert!(session.apply_edits_json("{}").is_err());
        assert!(session.read_cells_json(r#"{"ranges":[{}]}"#).is_err());
        assert!(session.find_text_json("not json").is_err());
    }

    #[test]
    fn exports_carry_the_version_live_and_skip_recalculation_from_bytes() {
        let bytes = formula_xlsx();
        let session = Session::open(&bytes, None).unwrap();
        let version = session.document_version();
        let live = json(&session.export_structured_json("{}").unwrap());
        assert_eq!(live["ok"], true);
        assert_eq!(live["version"], version.as_str());
        assert_eq!(live["content"]["anchorScope"], "session");
        let refused = json(
            &session
                .export_structured_json(r#"{"scope":[{"sheet":5}]}"#)
                .unwrap(),
        );
        assert_eq!(refused["ok"], false);
        assert_eq!(refused["failure"]["code"], "invalid-scope");
        assert_eq!(refused["failure"]["target"], serde_json::Value::Null);
        let markdown = json(&session.export_markdown_json("{}", "{}").unwrap());
        assert_eq!(markdown["ok"], true);
        assert!(
            markdown["content"]["markdown"]
                .as_str()
                .unwrap()
                .contains("<!-- xlsx-export:0 -->")
        );
        assert!(
            session
                .export_structured_json(r#"{"maxCells":"many"}"#)
                .is_err()
        );
        assert_eq!(session.document_version(), version);

        let wire = export_xlsx_structured_json(&bytes, "{}").unwrap();
        assert_eq!(export_xlsx_structured_json(&bytes, "{}").unwrap(), wire);
        let snapshot = json(&wire);
        assert_eq!(snapshot["anchorScope"], "snapshot");
        assert!(snapshot.get("version").is_none());
        assert_eq!(snapshot["sheets"][0]["cells"][1]["value"]["value"], 999.0);
        assert_eq!(
            live["content"]["sheets"][0]["cells"][1]["value"]["value"],
            15.0
        );
        let rendered = json(&render_xlsx_markdown_json(&wire, "{}").unwrap());
        let markdown = json(&export_xlsx_markdown_json(&bytes, "{}", "{}").unwrap());
        assert_eq!(rendered, markdown);
        assert!(export_xlsx_structured_json(&bytes, r#"{"maxCells":0}"#).is_err());
        assert!(render_xlsx_markdown_json("{}", "{}").is_err());
    }

    #[test]
    fn range_cap_and_bad_input_are_errors() {
        let session = Session::open(&sample_xlsx(), None).unwrap();
        assert!(session.display_list_json("not json").is_err());
        assert!(
            session
                .range_cells_json(r#"{"sheet":0,"range":"A1:D100000"}"#)
                .unwrap_err()
                .contains("cap")
        );
    }

    #[test]
    fn collaborative_sessions_handshake_and_converge() {
        let bytes = sample_xlsx();
        let mut left = Session::open_collaborative(&bytes, 101, None).unwrap();
        let mut right = Session::open_collaborative(&bytes, 202, None).unwrap();
        let baseline = left.encode_state_vector();

        assert_eq!(left.client_id(), 101);
        assert_eq!(right.client_id(), 202);
        assert_eq!(baseline, right.encode_state_vector());
        assert_eq!(
            left.encode_state_as_update(),
            right.encode_state_as_update()
        );
        let unchanged = left.encode_diff(&right.encode_state_vector()).unwrap();
        assert!(
            right
                .apply_update_json(&unchanged, None)
                .unwrap()
                .contains(r#""applied":false"#)
        );

        left.edit_cell_json(r#"{"sheet":0,"row":0,"col":0,"input":"left"}"#, None)
            .unwrap();
        right
            .edit_cell_json(r#"{"sheet":0,"row":0,"col":1,"input":"right"}"#, None)
            .unwrap();
        let left_update = left.encode_diff(&baseline).unwrap();
        let right_update = right.encode_diff(&baseline).unwrap();
        assert!(
            left.apply_update_json(&right_update, None)
                .unwrap()
                .contains(
                    r#""sheetInfo":{"sheetIds":["sheet:0","sheet:1"],"sheetNames":["Data","Empty"]"#
                )
        );
        right.apply_update_json(&left_update, None).unwrap();

        assert_eq!(left.encode_state_vector(), right.encode_state_vector());
        assert_eq!(left.workbook.model(), right.workbook.model());
        assert_eq!(left.workbook.model().styles, right.workbook.model().styles);
        assert_eq!(display_value(&left), display_value(&right));
        assert!(
            left.cell_json(r#"{"sheet":0,"row":0,"col":0}"#)
                .unwrap()
                .contains(r#""input":"left""#)
        );
        assert!(
            right
                .cell_json(r#"{"sheet":0,"row":0,"col":1}"#)
                .unwrap()
                .contains(r#""input":"right""#)
        );
    }

    #[test]
    fn collaborative_invalid_bytes_roll_back() {
        assert!(Session::open_collaborative(&[1, 2, 3], 303, None).is_err());
        let bytes = sample_xlsx();
        let mut session = Session::open_collaborative(&bytes, 303, None).unwrap();
        let state = session.encode_state_as_update();
        let cell = session.cell_json(r#"{"sheet":0,"row":0,"col":0}"#).unwrap();

        assert!(session.encode_diff(&[0xff]).is_err());
        assert!(session.apply_update_json(&[0xff], None).is_err());
        assert_eq!(session.encode_state_as_update(), state);
        assert_eq!(
            session.cell_json(r#"{"sheet":0,"row":0,"col":0}"#).unwrap(),
            cell
        );
    }

    #[test]
    fn collaborative_sessions_reject_structural_updates() {
        let bytes = sample_xlsx();
        let mut target = Session::open_collaborative(&bytes, 404, None).unwrap();
        let target_state = target.encode_state_as_update();
        assert!(
            target
                .apply_ops_json(
                    r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
                    None,
                )
                .unwrap_err()
                .contains("structural operations")
        );

        let mut source = Session::open(&bytes, None).unwrap();
        source
            .apply_ops_json(
                r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
                None,
            )
            .unwrap();
        let update = source.encode_diff(&target.encode_state_vector()).unwrap();
        assert!(
            target
                .apply_update_json(&update, None)
                .unwrap_err()
                .contains("frozen workbook structure")
        );
        assert_eq!(target.encode_state_as_update(), target_state);
    }

    #[test]
    fn png_display_lists_validate_viewports_ranges_and_scales() {
        let session = Session::open(&sample_xlsx(), None).unwrap();
        let viewport = r#"{"x":13.37,"y":21.125,"width":300.3,"height":180.7}"#;
        let list: serde_json::Value =
            serde_json::from_str(&session.png_display_list_json(viewport).unwrap()).unwrap();
        assert!(!list["commands"].as_array().unwrap().is_empty());
        let list: serde_json::Value = serde_json::from_str(
            &session
                .range_png_display_list_json(
                    r#"{"range":"A1:B2","scale":1.3,"maxWidth":100,"maxHeight":50}"#,
                )
                .unwrap(),
        )
        .unwrap();
        assert!(list["width"].as_f64().unwrap() <= 100.0001);
        assert!(list["height"].as_f64().unwrap() <= 50.0001);
        for viewport in [
            "not json",
            r#"{"x":0,"y":0,"width":-1,"height":120}"#,
            r#"{"x":0,"y":0,"width":17000,"height":120}"#,
        ] {
            let error = session.png_display_list_json(viewport).unwrap_err();
            assert!(!error.is_empty());
            #[cfg(feature = "raster")]
            assert_eq!(error, session.render_png(viewport).unwrap_err());
        }
        for args in [
            "not json",
            r#"{"range":"nope"}"#,
            r#"{"range":"A1:B2","scale":0}"#,
            r#"{"range":"A1:B2","scale":-1}"#,
        ] {
            let error = session.range_png_display_list_json(args).unwrap_err();
            assert!(!error.is_empty());
            #[cfg(feature = "raster")]
            assert_eq!(error, session.render_range_png(args).unwrap_err());
        }
    }

    #[cfg(feature = "raster")]
    #[test]
    fn raster_methods_produce_png() {
        let session = Session::open(&sample_xlsx(), None).unwrap();
        let png = session
            .render_png(r#"{"x":0,"y":0,"width":240,"height":120}"#)
            .unwrap();
        assert_eq!(&png[..8], &[0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a]);
        let one = session.render_range_png(r#"{"range":"A1:B2"}"#).unwrap();
        let two = session
            .render_range_png(r#"{"range":"A1:B2","scale":2}"#)
            .unwrap();
        assert!(two.len() > one.len());
        assert!(
            session
                .render_range_png(r#"{"range":"A1:B2","scale":0}"#)
                .is_err()
        );
        assert!(session.render_range_png(r#"{"range":"nope"}"#).is_err());
    }

    /// 2000 rows of `row` in A:J, every third row painted red by a rule that
    /// sums its whole column for each cell.
    fn costly_conditional_xlsx() -> Vec<u8> {
        let rows: String = (1..=2000)
            .map(|row| {
                let cells: String = "ABCDEFGHIJ"
                    .chars()
                    .map(|col| format!(r#"<c r="{col}{row}"><v>{row}</v></c>"#))
                    .collect();
                format!(r#"<row r="{row}">{cells}</row>"#)
            })
            .collect();
        let parts: Vec<(String, Vec<u8>)> = vec![
            ("xl/workbook.xml".into(), br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec()),
            ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec()),
            ("xl/worksheets/sheet1.xml".into(), format!(r#"<worksheet><sheetData>{rows}</sheetData><conditionalFormatting sqref="A1:J2000"><cfRule type="expression" dxfId="0" priority="1"><formula>AND(MOD(A1,3)=0,SUM(A$1:A$2000)&gt;0)</formula></cfRule></conditionalFormatting></worksheet>"#).into_bytes()),
            ("xl/styles.xml".into(), br#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>"#.to_vec()),
        ];
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn red_fills(list: &serde_json::Value) -> usize {
        list["commands"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|command| command["op"] == "fillRect" && command["color"] == "#ffc7ce")
            .count()
    }

    #[test]
    fn screen_frames_settle_conditional_formats_and_exports_never_wait() {
        let session = Session::open(&costly_conditional_xlsx(), None).unwrap();
        let viewport = r#"{"x":0,"y":0,"width":640,"height":600}"#;
        let frame = || -> serde_json::Value {
            serde_json::from_str(&session.display_list_json(viewport).unwrap()).unwrap()
        };
        let first = frame();
        assert!(
            first["conditionalPending"]
                .as_u64()
                .is_some_and(|pending| pending > 0)
        );
        let (settled, frames) = (2..=10)
            .map(|count| (frame(), count))
            .find(|(list, _)| list.get("conditionalPending").is_none())
            .expect("conditional formats settle within 10 frames");
        assert!(frames > 1);
        assert!(red_fills(&settled) > red_fills(&first));
        let export: serde_json::Value =
            serde_json::from_str(&session.png_display_list_json(viewport).unwrap()).unwrap();
        assert!(export.get("conditionalPending").is_none());
        assert_eq!(export["commands"], settled["commands"]);

        let fresh = Session::open(&costly_conditional_xlsx(), None).unwrap();
        let range: serde_json::Value = serde_json::from_str(
            &fresh
                .range_png_display_list_json(r#"{"range":"A1:J30"}"#)
                .unwrap(),
        )
        .unwrap();
        assert!(range.get("conditionalPending").is_none());
        assert_eq!(red_fills(&range), 100);
        let fresh = Session::open(&costly_conditional_xlsx(), None).unwrap();
        let export: serde_json::Value =
            serde_json::from_str(&fresh.png_display_list_json(viewport).unwrap()).unwrap();
        assert!(export.get("conditionalPending").is_none());
        assert_eq!(export["commands"], settled["commands"]);
    }

    const RULED_VIEW: &str = r#"{"x":0,"y":0,"width":640,"height":800}"#;

    /// 30 rows of `row + col` in A:D, zero in the 1-based `(row, col)` cells of
    /// `zeros`, each cell above zero painted red by its rule.
    fn positive_xlsx(zeros: &[(u32, u32)]) -> Vec<u8> {
        let rows: String = (1..=30)
            .map(|row| {
                let cells: String = (0..4).map(|col| positive_cell(row, col, zeros)).collect();
                format!(r#"<row r="{row}">{cells}</row>"#)
            })
            .collect();
        let parts: Vec<(String, Vec<u8>)> = vec![
            ("xl/workbook.xml".into(), br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec()),
            ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec()),
            ("xl/worksheets/sheet1.xml".into(), format!(r#"<worksheet><sheetData>{rows}</sheetData><conditionalFormatting sqref="A1:D30"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting></worksheet>"#).into_bytes()),
            ("xl/styles.xml".into(), br#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>"#.to_vec()),
        ];
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn positive_cell(row: u32, col: u32, zeros: &[(u32, u32)]) -> String {
        let letter = char::from(b'A' + col as u8);
        let value = if zeros.contains(&(row, col)) {
            0
        } else {
            row + col
        };
        format!(r#"<c r="{letter}{row}"><v>{value}</v></c>"#)
    }

    fn pending(list: &serde_json::Value) -> u64 {
        list["conditionalPending"].as_u64().unwrap_or(0)
    }

    /// Every fill a frame paints, as its rectangle and colour, sorted.
    fn fills(list: &serde_json::Value) -> Vec<String> {
        let mut fills: Vec<String> = list["commands"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|command| command["op"] == "fillRect")
            .map(|command| {
                format!(
                    "{} {} {} {} {}",
                    command["x"], command["y"], command["w"], command["h"], command["color"]
                )
            })
            .collect();
        fills.sort();
        fills
    }

    /// A screen frame of the whole ruled area with the frame budget alone,
    /// which decides all of its cells.
    fn settled_frame(session: &Session) -> serde_json::Value {
        let frame: serde_json::Value =
            serde_json::from_str(&session.display_list_json(RULED_VIEW).unwrap()).unwrap();
        assert_eq!(pending(&frame), 0);
        frame
    }

    /// A screen frame under a clock that moves a second on every reading, so
    /// the frame stops at its first clock check.
    fn stopped_frame(session: &Session) -> serde_json::Value {
        let readings = std::cell::Cell::new(0.0);
        let clock = || {
            readings.set(readings.get() + 1000.0);
            readings.get()
        };
        let json = session
            .display_list_timed_json(None, RULED_VIEW, &clock)
            .unwrap();
        serde_json::from_str(&json).unwrap()
    }

    /// Stopped frames until one decides every cell, each passed to `check`,
    /// and how many that took; fails past 40 frames.
    fn settle_stopped(
        session: &Session,
        check: impl Fn(&serde_json::Value),
    ) -> (serde_json::Value, usize) {
        for count in 1..=40 {
            let frame = stopped_frame(session);
            check(&frame);
            if pending(&frame) == 0 {
                return (frame, count);
            }
        }
        panic!("conditional formats still pending after 40 frames");
    }

    /// The call a typed edit of D30 reaches in the editor.
    fn type_into_d30(session: &mut Session, input: &str) {
        let args = format!(r#"{{"sheet":0,"row":29,"col":3,"input":"{input}"}}"#);
        session.edit_cell_json(&args, None).unwrap();
    }

    #[test]
    fn a_typed_edit_that_changes_no_result_keeps_every_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        let settled = settled_frame(&session);
        assert_eq!(red_fills(&settled), 120);
        let before = fills(&settled);
        type_into_d30(&mut session, "7");
        let stopped = stopped_frame(&session);
        assert!(pending(&stopped) > 0);
        assert_eq!(fills(&stopped), before);
        let (after, frames) = settle_stopped(&session, |frame| assert_eq!(fills(frame), before));
        assert!(frames > 1);
        assert_eq!(fills(&after), before);
    }

    #[test]
    fn a_typed_edit_that_changes_a_result_shows_its_previous_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        let before = fills(&settled_frame(&session));
        type_into_d30(&mut session, "0");
        let stopped = stopped_frame(&session);
        assert!(pending(&stopped) > 0);
        assert_eq!(fills(&stopped), before);
        let (after, _) = settle_stopped(&session, |_| {});
        let reference = Session::open(&positive_xlsx(&[(30, 3)]), None).unwrap();
        let expected = settled_frame(&reference);
        assert_eq!(red_fills(&expected), 119);
        assert_eq!(fills(&after), fills(&expected));
    }

    #[test]
    fn clearing_one_cell_with_the_delete_key_shows_the_previous_fills_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        let before = fills(&settled_frame(&session));
        let clear = r#"{"sheet":0,"edits":[{"row":29,"col":3,"input":""}]}"#;
        session.edit_cells_json(clear, None).unwrap();
        let stopped = stopped_frame(&session);
        assert!(pending(&stopped) > 0);
        assert_eq!(fills(&stopped), before);
        let (after, _) = settle_stopped(&session, |_| {});
        let reference = Session::open(&positive_xlsx(&[(30, 3)]), None).unwrap();
        assert_eq!(fills(&after), fills(&settled_frame(&reference)));
    }

    const CLEAR_D30: &str = r#"{"sheet":0,"edits":[{"row":29,"col":3,"input":""}]}"#;
    const CLEAR_D28_D30: &str = r#"{"sheet":0,"edits":[{"row":27,"col":3,"input":""},{"row":28,"col":3,"input":""},{"row":29,"col":3,"input":""}]}"#;
    const PASTE_C30_D30: &str =
        r#"{"sheet":0,"edits":[{"row":29,"col":2,"input":"5"},{"row":29,"col":3,"input":"0"}]}"#;

    /// Typing 0 into D30, then the batches the editor sends to clear D30, to
    /// clear D28:D30 and to paste values over C30:D30.
    const VALUE_EDITS: [Option<&str>; 4] = [
        None,
        Some(CLEAR_D30),
        Some(CLEAR_D28_D30),
        Some(PASTE_C30_D30),
    ];

    fn write_values(session: &mut Session, edit: Option<&str>) {
        let result = match edit {
            Some(batch) => session.edit_cells_json(batch, None),
            None => session.edit_cell_json(r#"{"sheet":0,"row":29,"col":3,"input":"0"}"#, None),
        }
        .unwrap();
        assert_applied(&result);
    }

    fn assert_applied(result: &str) {
        assert!(result.contains(r#""applied":true"#), "{result}");
    }

    /// Asserts that a screen frame decides every ruled cell and paints all 120
    /// red, so a later frame with fewer fills shows dropped results.
    fn assert_all_fills_settled(session: &Session) {
        assert_eq!(red_fills(&settled_frame(session)), 120);
    }

    /// Asserts that a frame stopped right after an edit paints the fills of
    /// `before`, and that stopped frames then settle to the fills of a one-shot
    /// render, `red` of them red.
    fn assert_previous_fills_kept(session: &Session, before: &[String], red: usize) {
        let stopped = stopped_frame(session);
        assert!(pending(&stopped) > 0);
        assert_eq!(fills(&stopped), before);
        let (after, _) = settle_stopped(session, |_| {});
        let one_shot: serde_json::Value =
            serde_json::from_str(&session.png_display_list_json(RULED_VIEW).unwrap()).unwrap();
        assert_eq!(red_fills(&one_shot), red);
        assert_eq!(fills(&after), fills(&one_shot));
    }

    /// Asserts that a frame stopped right after a change paints only the cells
    /// it decided before its first clock check, eight at most.
    fn assert_previous_fills_dropped(session: &Session, change: &str) {
        let stopped = stopped_frame(session);
        assert!(pending(&stopped) > 0, "{change}");
        let red = red_fills(&stopped);
        assert!(red <= 8, "{change}: {red} red fills");
    }

    #[test]
    fn clearing_several_cells_shows_the_previous_fills_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        let before = fills(&settled_frame(&session));
        session.edit_cells_json(CLEAR_D28_D30, None).unwrap();
        assert_previous_fills_kept(&session, &before, 117);
    }

    #[test]
    fn pasting_values_over_a_range_shows_the_previous_fills_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        let before = fills(&settled_frame(&session));
        session.edit_cells_json(PASTE_C30_D30, None).unwrap();
        assert_previous_fills_kept(&session, &before, 119);
    }

    /// The write a descending sort of A1:D30 by column A sends for a cell.
    fn sorted_write(row: u32, col: u32) -> String {
        let value = 30 - row + col;
        format!(
            r#"{{"type":"setCell","sheet":0,"at":{{"row":{row},"col":{col}}},"cell":{{"value":{{"kind":"number","value":{value}}}}}}}"#
        )
    }

    #[test]
    fn a_sort_paints_no_previous_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        assert_all_fills_settled(&session);
        let format = session
            .capture_format_json(r#"{"sheet":0,"range":"A1:D30"}"#)
            .unwrap();
        let mut ops: Vec<String> = (0..30u32)
            .flat_map(|row| (0..4u32).map(move |col| sorted_write(row, col)))
            .collect();
        ops.push(format!(
            r#"{{"type":"applyRangeFormat","sheet":0,"range":{{"start":{{"row":0,"col":0}},"end":{{"row":29,"col":3}}}},"format":{format}}}"#
        ));
        let sorted = session
            .apply_ops_json(&format!(r#"{{"ops":[{}]}}"#, ops.join(",")), None)
            .unwrap();
        assert_applied(&sorted);
        assert_previous_fills_dropped(&session, "sort");
    }

    #[test]
    fn an_inserted_row_paints_no_previous_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        assert_all_fills_settled(&session);
        let inserted = session
            .apply_ops_json(
                r#"{"ops":[{"type":"insertRows","sheet":0,"at":0,"count":1}]}"#,
                None,
            )
            .unwrap();
        assert_applied(&inserted);
        assert_previous_fills_dropped(&session, "insert row");
    }

    #[test]
    fn a_paste_that_carries_a_style_paints_no_previous_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        assert_all_fills_settled(&session);
        let paste = r#"{"ops":[{"type":"setCell","sheet":0,"at":{"row":29,"col":3},"cell":{"value":{"kind":"number","value":0}}},{"type":"patchRangeStyle","sheet":0,"range":{"start":{"row":29,"col":3},"end":{"row":29,"col":3}},"patch":{"bold":true}}]}"#;
        assert_applied(&session.apply_ops_json(paste, None).unwrap());
        assert_previous_fills_dropped(&session, "styled paste");
    }

    #[test]
    fn a_fill_paints_no_previous_fill_until_decided() {
        let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
        assert_all_fills_settled(&session);
        let filled = session
            .fill_range_json(
                r#"{"sheet":0,"source":"C29:D29","destination":"C29:D30"}"#,
                None,
            )
            .unwrap();
        assert_applied(&filled);
        assert_previous_fills_dropped(&session, "fill");
    }

    #[test]
    fn undoing_or_redoing_a_value_edit_paints_no_previous_fill_until_decided() {
        for edit in VALUE_EDITS {
            let mut session = Session::open(&positive_xlsx(&[]), None).unwrap();
            assert_all_fills_settled(&session);
            write_values(&mut session, edit);
            settle_stopped(&session, |_| {});
            assert_applied(&session.undo_json(None).unwrap());
            assert_previous_fills_dropped(&session, &format!("undo {edit:?}"));
            assert_all_fills_settled(&session);
            assert_applied(&session.redo_json(None).unwrap());
            assert_previous_fills_dropped(&session, &format!("redo {edit:?}"));
        }
    }

    #[test]
    fn value_edits_in_a_collaborative_session_paint_no_previous_fill_until_decided() {
        for edit in VALUE_EDITS {
            let mut session = Session::open_collaborative(&positive_xlsx(&[]), 721, None).unwrap();
            assert_all_fills_settled(&session);
            write_values(&mut session, edit);
            assert_previous_fills_dropped(&session, &format!("{edit:?}"));
        }
    }
}
