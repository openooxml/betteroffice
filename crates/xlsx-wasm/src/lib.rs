//! the single wasm-bindgen boundary: coarse json-string calls over the pure
//! `Session` methods in `core.rs`.

use wasm_bindgen::prelude::*;
#[cfg(feature = "peer-snapshot")]
use xlsx_engine::SnapshotBuilder;
use xlsx_engine::{Document, EngineError, ErrorKind, Host};

#[wasm_bindgen(typescript_custom_section)]
const DECODED_FONT_FACE: &str =
    r#"export interface DecodedFontFace { font: Uint8Array; payload?: Uint8Array; }"#;

/// Decodes one font pack face (codec "zstd" or "woff2t+zstd") with this engine's linked decoder.
/// Returns owned bytes and an optional transformed payload. Non-zstd input passes through.
/// The default output limit is 64 MiB; woff2t decoding is always capped at 64 MiB.
#[wasm_bindgen(js_name = decodeFontFace, unchecked_return_type = "DecodedFontFace")]
pub fn decode_font_face(
    bytes: &[u8],
    codec: &str,
    #[wasm_bindgen(unchecked_optional_param_type = "Uint8Array | null")] dict: Option<Vec<u8>>,
    #[wasm_bindgen(js_name = maxOutput, unchecked_optional_param_type = "number | null")]
    max_output: Option<f64>,
) -> Result<JsValue, JsError> {
    let decoded =
        betteroffice_fonts::decode_font_face_js(bytes, codec, dict.as_deref(), max_output)
            .map_err(|error| JsError::new(&error.to_string()))?;
    let object = js_sys::Object::new();
    js_sys::Reflect::set(
        &object,
        &"font".into(),
        &js_sys::Uint8Array::from(decoded.font.as_slice()),
    )
    .map_err(|_| JsError::new("cannot create decoded font face"))?;
    if let Some(payload) = decoded.payload {
        js_sys::Reflect::set(
            &object,
            &"payload".into(),
            &js_sys::Uint8Array::from(payload.as_slice()),
        )
        .map_err(|_| JsError::new("cannot create decoded font face"))?;
    }
    Ok(object.into())
}

/// days from the 1900 epoch to 1970-01-01, phantom-1900 leap day included.
const UNIX_EPOCH_SERIAL: f64 = 25569.0;
const MS_PER_DAY: f64 = 86_400_000.0;

/// current local time as a 1900-system serial for volatile cells; computed only
/// at the wasm boundary so the pure core stays deterministic and native-testable.
fn now_serial() -> Result<Option<f64>, EngineError> {
    let ms = js_sys::Date::now();
    let offset = js_sys::Date::new(&ms.into()).get_timezone_offset();
    Ok(Some(
        (ms - offset * 60_000.0) / MS_PER_DAY + UNIX_EPOCH_SERIAL,
    ))
}

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_namespace = performance, js_name = now)]
    fn performance_now() -> f64;
}

#[cfg(target_arch = "wasm32")]
#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_namespace = console, js_name = error)]
    fn console_error(message: &str);
}

/// wasm panics abort, so a trap reaches JS as a bare `RuntimeError:
/// unreachable executed`. Log the panic first so it stays diagnosable.
#[cfg(target_arch = "wasm32")]
#[wasm_bindgen(start)]
pub fn install_panic_hook() {
    static INSTALLED: std::sync::Once = std::sync::Once::new();
    INSTALLED.call_once(|| {
        std::panic::set_hook(Box::new(|info| {
            console_error(&format!("[xlsx-wasm] panic: {info}"));
        }));
    });
}

/// records the size of an allocation the engine could not get: wasm aborts on
/// allocation failure, so the trap that follows is told apart from a panic.
#[cfg(target_arch = "wasm32")]
mod allocator {
    use std::alloc::{GlobalAlloc, Layout, System};
    use std::sync::atomic::{AtomicUsize, Ordering};

    pub(crate) static FAILED: AtomicUsize = AtomicUsize::new(0);

    struct Recording;

    fn record(ptr: *mut u8, size: usize) -> *mut u8 {
        if ptr.is_null() {
            FAILED.store(size.max(1), Ordering::Relaxed);
        }
        ptr
    }

    unsafe impl GlobalAlloc for Recording {
        unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
            record(unsafe { System.alloc(layout) }, layout.size())
        }

        unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
            record(unsafe { System.alloc_zeroed(layout) }, layout.size())
        }

        unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
            unsafe { System.dealloc(ptr, layout) }
        }

        unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
            record(unsafe { System.realloc(ptr, layout, new_size) }, new_size)
        }
    }

    #[global_allocator]
    static ALLOCATOR: Recording = Recording;
}

/// bytes of the last allocation the engine could not get, or 0.
#[cfg(target_arch = "wasm32")]
#[wasm_bindgen(js_name = allocationFailure)]
pub fn allocation_failure() -> f64 {
    allocator::FAILED.load(std::sync::atomic::Ordering::Relaxed) as f64
}

/// tells the worker host that a long engine call is still running, through
/// `globalThis.__betterofficeEngineProgress` when the host installed one.
fn engine_progress() {
    let hook = js_sys::Reflect::get(&js_sys::global(), &"__betterofficeEngineProgress".into());
    if let Ok(hook) = hook.and_then(|hook| hook.dyn_into::<js_sys::Function>()) {
        let _ = hook.call0(&JsValue::UNDEFINED);
    }
}

fn wasm_host() -> Host {
    Host {
        now_serial,
        timer_ms: performance_now,
        progress: engine_progress,
        version: xlsx_engine::Session::version(),
    }
}

fn map_engine_error(error: EngineError) -> JsValue {
    match error.kind {
        ErrorKind::Message => JsValue::from_str(&error.message),
        ErrorKind::Error => js_sys::Error::new(&error.message).into(),
        ErrorKind::TypeError => js_sys::TypeError::new(&error.message).into(),
        ErrorKind::PendingException => unreachable!(),
    }
}

/// a workbook handle exposed to js; wraps the pure `Session`.
#[wasm_bindgen]
pub struct XlsxDocument {
    inner: Document,
}

#[wasm_bindgen]
pub struct XlsxSnapshotBuilder {
    #[cfg(feature = "peer-snapshot")]
    inner: SnapshotBuilder,
}

#[cfg(not(feature = "peer-snapshot"))]
fn peer_snapshot_unavailable() -> JsValue {
    JsValue::from_str("peer snapshots not in this build")
}

#[wasm_bindgen]
impl XlsxSnapshotBuilder {
    #[wasm_bindgen(constructor)]
    pub fn new() -> XlsxSnapshotBuilder {
        Self {
            #[cfg(feature = "peer-snapshot")]
            inner: SnapshotBuilder::new(wasm_host()),
        }
    }

    pub fn push(&mut self, chunk: &[u8]) -> Result<(), JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            self.inner.push(chunk).map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            let _ = chunk;
            Err(peer_snapshot_unavailable())
        }
    }

    pub fn advance(&mut self, records: usize, bytes: usize) -> Result<bool, JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            self.inner.advance(records, bytes).map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            let _ = (records, bytes);
            Err(peer_snapshot_unavailable())
        }
    }

    pub fn finish(self) -> Result<XlsxDocument, JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            self.inner
                .finish()
                .map(|inner| XlsxDocument { inner })
                .map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            Err(peer_snapshot_unavailable())
        }
    }
}

impl Default for XlsxSnapshotBuilder {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl XlsxDocument {
    /// Checkpoints are only restorable by the same engine version and codec.
    #[wasm_bindgen(js_name = recoveryCheckpoint)]
    pub fn recovery_checkpoint(
        &self,
        through_seq: f64,
        preserve_history: Option<bool>,
    ) -> Result<Vec<u8>, JsValue> {
        self.inner
            .recovery_checkpoint(through_seq, preserve_history)
            .map_err(map_engine_error)
    }

    /// Checkpoints are only restorable by the same engine version and codec.
    #[wasm_bindgen(js_name = openRecoveryCheckpoint)]
    pub fn open_recovery_checkpoint(
        bytes: &[u8],
        through_seq: f64,
    ) -> Result<XlsxDocument, JsValue> {
        Document::open_recovery_checkpoint(bytes, through_seq, wasm_host())
            .map(|inner| XlsxDocument { inner })
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = beginPeerSnapshot)]
    pub fn begin_peer_snapshot(&mut self, records: usize, bytes: usize) -> Result<(), JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            self.inner
                .begin_peer_snapshot(records, bytes)
                .map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            let _ = (records, bytes);
            Err(peer_snapshot_unavailable())
        }
    }

    #[wasm_bindgen(js_name = nextPeerSnapshotChunk)]
    pub fn next_peer_snapshot_chunk(&mut self) -> Result<Option<js_sys::Uint8Array>, JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            self.inner
                .next_peer_snapshot_chunk()
                .map(|chunk| chunk.map(|bytes| js_sys::Uint8Array::from(bytes.as_slice())))
                .map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            Err(peer_snapshot_unavailable())
        }
    }

    #[wasm_bindgen(js_name = endPeerSnapshot)]
    pub fn end_peer_snapshot(&mut self) {
        #[cfg(feature = "peer-snapshot")]
        self.inner.end_peer_snapshot();
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = adoptPeerVersion)]
    pub fn adopt_peer_version(&mut self, version: &str) -> Result<(), JsValue> {
        self.inner
            .adopt_peer_version(version)
            .map_err(map_engine_error)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = peerHydrationJson)]
    pub fn peer_hydration_json(&self) -> Result<String, JsValue> {
        self.inner.peer_hydration_json().map_err(map_engine_error)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = openWithPeerHydrationJson)]
    pub fn open_with_peer_hydration_json(
        bytes: &[u8],
        hydration: &str,
    ) -> Result<XlsxDocument, JsValue> {
        #[cfg(feature = "peer-snapshot")]
        {
            Document::open_with_peer_hydration_json(bytes, hydration, wasm_host())
                .map(|inner| XlsxDocument { inner })
                .map_err(map_engine_error)
        }
        #[cfg(not(feature = "peer-snapshot"))]
        {
            let _ = (bytes, hydration);
            Err(peer_snapshot_unavailable())
        }
    }

    /// open a workbook from raw `.xlsx` bytes.
    pub fn open(bytes: &[u8]) -> Result<XlsxDocument, JsValue> {
        Document::open(bytes, wasm_host())
            .map(|inner| XlsxDocument { inner })
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = openWithCalculationJson)]
    pub fn open_with_calculation_json(
        bytes: &[u8],
        context: &str,
    ) -> Result<XlsxDocument, JsValue> {
        Document::open_with_calculation_json(bytes, context, wasm_host())
            .map(|inner| XlsxDocument { inner })
            .map_err(map_engine_error)
    }

    /// Open keeping cached formula results, recalculating only a file with an uncached formula
    /// or a `calcPr` full calculation request.
    #[wasm_bindgen(js_name = openRecalculatingStale)]
    pub fn open_recalculating_stale(
        bytes: &[u8],
        context: Option<String>,
    ) -> Result<XlsxDocument, JsValue> {
        Document::open_recalculating_stale(bytes, context.as_deref(), wasm_host())
            .map(|inner| XlsxDocument { inner })
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = setCalculationContextJson)]
    pub fn set_calculation_context_json(&mut self, context: &str) -> Result<(), JsValue> {
        self.inner
            .set_calculation_context_json(context)
            .map_err(map_engine_error)
    }

    /// Open a replica with a positive, safe-integer client ID.
    #[wasm_bindgen(js_name = openCollaborative)]
    pub fn open_collaborative(bytes: &[u8], client_id: f64) -> Result<XlsxDocument, JsValue> {
        Document::open_collaborative(bytes, client_id, wasm_host())
            .map(|inner| XlsxDocument { inner })
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(getter, js_name = clientId)]
    pub fn client_id(&self) -> f64 {
        self.inner.client_id()
    }

    #[wasm_bindgen(js_name = encodeStateVector)]
    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.inner.encode_state_vector()
    }

    #[wasm_bindgen(js_name = encodeStateAsUpdate)]
    pub fn encode_state_as_update(&self) -> Result<Vec<u8>, JsValue> {
        self.inner
            .encode_state_as_update()
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = encodeDiff)]
    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>, JsValue> {
        self.inner
            .encode_diff(remote_state_vector)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = applyUpdateJson)]
    pub fn apply_update_json(&mut self, update: &[u8]) -> Result<String, JsValue> {
        self.inner
            .apply_update_json(update)
            .map_err(map_engine_error)
    }

    /// Start queuing origin-prefixed Yrs update events for polling.
    #[wasm_bindgen(js_name = startUpdateObservation)]
    pub fn start_update_observation(&mut self) -> Result<(), JsValue> {
        self.inner
            .start_update_observation()
            .map_err(map_engine_error)
    }

    /// Stop observation and discard queued events.
    #[wasm_bindgen(js_name = clearUpdateObservation)]
    pub fn clear_update_observation(&mut self) {
        self.inner.clear_update_observation();
    }

    /// Poll one event: origin byte (`0` local, `1` remote), then update; empty means none.
    #[wasm_bindgen(js_name = drainUpdateEvent)]
    pub fn drain_update_event(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.drain_update_event().map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = printDisplayListJson)]
    pub fn print_display_list_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .print_display_list_json(args)
            .map_err(map_engine_error)
    }

    /// serialized `DisplayList` for a serialized `Viewport`.
    #[wasm_bindgen(js_name = displayListJson)]
    pub fn display_list_json(&self, viewport_json: &str) -> Result<String, JsValue> {
        self.inner
            .display_list_json(viewport_json)
            .map_err(map_engine_error)
    }

    /// @experimental
    #[wasm_bindgen(js_name = displayListForJson)]
    pub fn display_list_for_json(
        &self,
        sheet: u32,
        viewport_json: &str,
    ) -> Result<String, JsValue> {
        self.inner
            .display_list_for_json(sheet, viewport_json)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = displayListProfiledJson)]
    pub fn display_list_profiled_json(&self, viewport_json: &str) -> Result<String, JsValue> {
        self.inner
            .display_list_profiled_json(viewport_json)
            .map_err(map_engine_error)
    }

    /// the chart under a viewport-local point, or `null`.
    #[wasm_bindgen(js_name = chartAtPointJson)]
    pub fn chart_at_point_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .chart_at_point_json(args)
            .map_err(map_engine_error)
    }

    /// the encoded bytes of the image an `image` draw command names.
    #[wasm_bindgen(js_name = mediaBytes)]
    pub fn media_bytes(&self, asset_id: &str) -> Result<Vec<u8>, JsValue> {
        self.inner.media_bytes(asset_id).map_err(map_engine_error)
    }

    /// slide a chart by a pixel delta as one undo step.
    #[wasm_bindgen(js_name = moveChartJson)]
    pub fn move_chart_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.move_chart_json(args).map_err(map_engine_error)
    }

    /// move a chart's edges by pixel deltas as one undo step.
    #[wasm_bindgen(js_name = resizeChartJson)]
    pub fn resize_chart_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.resize_chart_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = picturesJson)]
    pub fn pictures_json(&self, sheet: u32) -> Result<String, JsValue> {
        self.inner.pictures_json(sheet).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = addPictureJson)]
    pub fn add_picture_json(&mut self, args: &str, bytes: &[u8]) -> Result<String, JsValue> {
        self.inner
            .add_picture_json(args, bytes)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = movePictureJson)]
    pub fn move_picture_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.move_picture_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = resizePictureJson)]
    pub fn resize_picture_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .resize_picture_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = removePictureJson)]
    pub fn remove_picture_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .remove_picture_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = pngDisplayListJson)]
    pub fn png_display_list_json(&self, viewport_json: &str) -> Result<String, JsValue> {
        self.inner
            .png_display_list_json(viewport_json)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = rangePngDisplayListJson)]
    pub fn range_png_display_list_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .range_png_display_list_json(args)
            .map_err(map_engine_error)
    }

    /// serialized `SheetInfo`: stable IDs, names, active index, content extent.
    #[wasm_bindgen(js_name = sheetInfoJson)]
    pub fn sheet_info_json(&self) -> Result<String, JsValue> {
        self.inner.sheet_info_json().map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = sheetCount)]
    pub fn sheet_count(&self) -> usize {
        self.inner.sheet_count()
    }

    #[wasm_bindgen(js_name = sheetInfoForJson)]
    pub fn sheet_info_for_json(&self, sheet: u32) -> Result<String, JsValue> {
        self.inner
            .sheet_info_for_json(sheet)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = readSheetLayoutJson)]
    pub fn read_sheet_layout_json(&self, sheet: u32, request: &str) -> Result<String, JsValue> {
        self.inner
            .read_sheet_layout_json(sheet, request)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = selectionDataJson)]
    pub fn selection_data_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .selection_data_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = cellRectJson)]
    pub fn cell_rect_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.cell_rect_json(args).map_err(map_engine_error)
    }

    /// Recalculate every formula; the next save writes the recalculated values.
    #[wasm_bindgen(js_name = recalculateJson)]
    pub fn recalculate_json(&mut self) -> Result<String, JsValue> {
        self.inner.recalculate_json().map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = calculationStatusJson)]
    pub fn calculation_status_json(&self) -> Result<String, JsValue> {
        self.inner
            .calculation_status_json()
            .map_err(map_engine_error)
    }

    /// switch the active sheet by index.
    #[wasm_bindgen(js_name = setActiveSheet)]
    pub fn set_active_sheet(&mut self, index: u32) -> Result<(), JsValue> {
        self.inner.set_active_sheet(index).map_err(map_engine_error)
    }

    /// enter one cell edit; returns updated `SheetInfo` json.
    #[wasm_bindgen(js_name = editCellJson)]
    pub fn edit_cell_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.edit_cell_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = editCellProfiledJson)]
    pub fn edit_cell_profiled_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .edit_cell_profiled_json(args)
            .map_err(map_engine_error)
    }

    /// enter a batch of cell edits as one undo step; returns `SheetInfo` json.
    #[wasm_bindgen(js_name = editCellsJson)]
    pub fn edit_cells_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.edit_cells_json(args).map_err(map_engine_error)
    }

    /// @internal
    #[wasm_bindgen(js_name = translateFormulasJson)]
    pub fn translate_formulas_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .translate_formulas_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = moveRangeJson)]
    pub fn move_range_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.move_range_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = fillRangeJson)]
    pub fn fill_range_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.fill_range_json(args).map_err(map_engine_error)
    }

    /// apply a raw op list as one user transaction; returns `SheetInfo` json.
    #[wasm_bindgen(js_name = applyOpsJson)]
    pub fn apply_ops_json(&mut self, transaction_json: &str) -> Result<String, JsValue> {
        self.inner
            .apply_ops_json(transaction_json)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = chartsJson)]
    pub fn charts_json(&self, sheet: u32) -> Result<String, JsValue> {
        self.inner.charts_json(sheet).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = editChartsJson)]
    pub fn edit_charts_json(&mut self, edits: &str) -> Result<String, JsValue> {
        self.inner.edit_charts_json(edits).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = conditionalFormatsJson)]
    pub fn conditional_formats_json(&self, sheet: u32) -> Result<String, JsValue> {
        self.inner
            .conditional_formats_json(sheet)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = dataValidationsJson)]
    pub fn data_validations_json(
        &self,
        sheet: u32,
        range: Option<String>,
    ) -> Result<String, JsValue> {
        self.inner
            .data_validations_json(sheet, range.as_deref())
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = applyOpsProfiledJson)]
    pub fn apply_ops_profiled_json(&mut self, transaction_json: &str) -> Result<String, JsValue> {
        self.inner
            .apply_ops_profiled_json(transaction_json)
            .map_err(map_engine_error)
    }

    /// undo the last transaction; returns `{"applied":bool,"sheetInfo":{...}}`.
    #[wasm_bindgen(js_name = undoJson)]
    pub fn undo_json(&mut self) -> Result<String, JsValue> {
        self.inner.undo_json().map_err(map_engine_error)
    }

    /// redo the last undone transaction; same shape as `undoJson`.
    #[wasm_bindgen(js_name = redoJson)]
    pub fn redo_json(&mut self) -> Result<String, JsValue> {
        self.inner.redo_json().map_err(map_engine_error)
    }

    /// the editable representation of one cell.
    #[wasm_bindgen(js_name = cellJson)]
    pub fn cell_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.cell_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = searchTextJson)]
    pub fn search_text_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.search_text_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = cellPositionJson)]
    pub fn cell_position_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .cell_position_json(args)
            .map_err(map_engine_error)
    }

    /// a rectangular block of cells for clipboard copy.
    #[wasm_bindgen(js_name = rangeCellsJson)]
    pub fn range_cells_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.range_cells_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = patchRangeStyleJson)]
    pub fn patch_range_style_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .patch_range_style_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = setRangeNumberFormatJson)]
    pub fn set_range_number_format_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .set_range_number_format_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = selectionFormattingJson)]
    pub fn selection_formatting_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .selection_formatting_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = captureFormatJson)]
    pub fn capture_format_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .capture_format_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = applyFormatJson)]
    pub fn apply_format_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.apply_format_json(args).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = mergedRangesJson)]
    pub fn merged_ranges_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner
            .merged_ranges_json(args)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = visibleMergedRangesJson)]
    pub fn visible_merged_ranges_json(
        &self,
        sheet: u32,
        viewport_json: &str,
    ) -> Result<String, JsValue> {
        self.inner
            .visible_merged_ranges_json(sheet, viewport_json)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = historyStateJson)]
    pub fn history_state_json(&self) -> Result<String, JsValue> {
        self.inner.history_state_json().map_err(map_engine_error)
    }

    /// register an agent proposal (preview only); returns the stored `Proposal` json.
    #[wasm_bindgen(js_name = proposeJson)]
    pub fn propose_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner.propose_json(args).map_err(map_engine_error)
    }

    /// the pending proposals: `{"proposals":[...]}`.
    #[wasm_bindgen(js_name = listProposalsJson)]
    pub fn list_proposals_json(&self) -> Result<String, JsValue> {
        self.inner.list_proposals_json().map_err(map_engine_error)
    }

    /// accept a proposal as one agent transaction; returns the edit envelope
    /// plus `proposalId`, or a `{"code":"staleProposal",...}` error when the base moved.
    #[wasm_bindgen(js_name = acceptProposalJson)]
    pub fn accept_proposal_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .accept_proposal_json(args)
            .map_err(map_engine_error)
    }

    /// reject a proposal by id; returns `{"removed":bool}`.
    #[wasm_bindgen(js_name = rejectProposalJson)]
    pub fn reject_proposal_json(&mut self, args: &str) -> Result<String, JsValue> {
        self.inner
            .reject_proposal_json(args)
            .map_err(map_engine_error)
    }

    /// The session-scoped version of the committed workbook state.
    #[wasm_bindgen(js_name = documentVersion)]
    pub fn document_version(&self) -> String {
        self.inner.document_version()
    }

    #[wasm_bindgen(js_name = readCellsJson)]
    pub fn read_cells_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner
            .read_cells_json(request)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = listDefinedNamesJson)]
    pub fn list_defined_names_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner
            .list_defined_names_json(request)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = findTextJson)]
    pub fn find_text_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.find_text_json(request).map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = validateEditsJson)]
    pub fn validate_edits_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner
            .validate_edits_json(request)
            .map_err(map_engine_error)
    }

    /// apply an edit batch all-or-nothing; volatile functions see only the request's clock.
    #[wasm_bindgen(js_name = applyEditsJson)]
    pub fn apply_edits_json(&mut self, request: &str) -> Result<String, JsValue> {
        self.inner
            .apply_edits_json(request)
            .map_err(map_engine_error)
    }

    /// Export the committed workbook with the version it was read at; nothing recalculates.
    #[wasm_bindgen(js_name = exportStructuredJson)]
    pub fn export_structured_json(&self, options: &str) -> Result<String, JsValue> {
        self.inner
            .export_structured_json(options)
            .map_err(map_engine_error)
    }

    #[wasm_bindgen(js_name = exportMarkdownJson)]
    pub fn export_markdown_json(
        &self,
        options: &str,
        markdown_options: &str,
    ) -> Result<String, JsValue> {
        self.inner
            .export_markdown_json(options, markdown_options)
            .map_err(map_engine_error)
    }

    /// serialize the current workbook back to `.xlsx` bytes.
    #[wasm_bindgen(js_name = saveBytes)]
    pub fn save_bytes(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.save_bytes().map_err(map_engine_error)
    }

    /// The warnings a save of the workbook as it is now carries, as a JSON
    /// array of `{ code, part, element?, sheet?, message }`; `[]` on an
    /// ordinary save.
    #[wasm_bindgen(js_name = saveWarningsJson)]
    pub fn save_warnings_json(&self) -> Result<String, JsValue> {
        self.inner.save_warnings_json().map_err(map_engine_error)
    }

    /// Prints the workbook to vector PDF. Options are the same JSON object as
    /// the native binding: `sheets`, `includeHidden`, `title`, `author`,
    /// `fileName`, `date`, `time`, `maxBytes`, `maxPages`.
    #[wasm_bindgen(js_name = exportPdf)]
    pub fn export_pdf(&self, options_json: &str) -> Result<JsValue, JsValue> {
        let options = pdf_options(options_json)
            .map_err(|message| JsValue::from_str(&format!("pdf-invalid: {message}")))?;
        let output = self.inner.export_pdf(&options).map_err(|error| {
            JsValue::from_str(&format!("{}: {error}", pdf_error_prefix(&error)))
        })?;
        let report = js_sys::Object::new();
        let set = |key: &str, value: JsValue| -> Result<(), JsValue> {
            js_sys::Reflect::set(&report, &key.into(), &value)
                .map(|_| ())
                .map_err(|_| JsValue::from_str("cannot build PDF export report"))
        };
        set(
            "bytes",
            js_sys::Uint8Array::from(output.bytes.as_slice()).into(),
        )?;
        let warnings = js_sys::Array::new();
        for warning in output.warnings {
            let item = js_sys::Object::new();
            let put = |key: &str, value: JsValue| {
                let _ = js_sys::Reflect::set(&item, &key.into(), &value);
            };
            put(
                "page",
                warning
                    .page
                    .map_or(JsValue::NULL, JsValue::from),
            );
            put(
                "kind",
                JsValue::from_str(xlsx_engine::pdf_warning_kind_name(&warning.kind)),
            );
            put(
                "name",
                match warning.kind {
                    xlsx_engine::PdfWarningKind::DestinationMissing { name } => {
                        JsValue::from_str(&name)
                    }
                    _ => JsValue::NULL,
                },
            );
            warnings.push(&item);
        }
        set("warnings", warnings.into())?;
        let page_sources = js_sys::Array::new();
        for (sheet, page) in output.page_sources {
            let item = js_sys::Object::new();
            let _ = js_sys::Reflect::set(&item, &"sheet".into(), &JsValue::from(sheet.0));
            let _ = js_sys::Reflect::set(&item, &"page".into(), &JsValue::from(page as u32));
            page_sources.push(&item);
        }
        set("pageSources", page_sources.into())?;
        Ok(report.into())
    }

    /// crate version string.
    pub fn version() -> String {
        xlsx_engine::Session::version().to_string()
    }
}

fn pdf_options(options_json: &str) -> Result<xlsx_engine::PdfOptions, String> {
    let value: serde_json::Value =
        serde_json::from_str(options_json).map_err(|error| error.to_string())?;
    let serde_json::Value::Object(fields) = value else {
        return Err("options must be an object".into());
    };
    let mut options = xlsx_engine::PdfOptions::default();
    for (field, value) in fields {
        let invalid = |error: serde_json::Error| format!("{field}: {error}");
        options = match field.as_str() {
            "sheets" => {
                let ids = serde_json::from_value::<Vec<u32>>(value).map_err(invalid)?;
                options.sheets(ids.into_iter().map(xlsx_engine::SheetId))
            }
            "includeHidden" => {
                options.include_hidden(serde_json::from_value(value).map_err(invalid)?)
            }
            "title" => options.title(serde_json::from_value::<String>(value).map_err(invalid)?),
            "author" => options.author(serde_json::from_value::<String>(value).map_err(invalid)?),
            "fileName" => {
                options.file_name(serde_json::from_value::<String>(value).map_err(invalid)?)
            }
            "date" => options.date(serde_json::from_value::<String>(value).map_err(invalid)?),
            "time" => options.time(serde_json::from_value::<String>(value).map_err(invalid)?),
            "maxBytes" => options.max_bytes(serde_json::from_value(value).map_err(invalid)?),
            "maxPages" => options.max_pages(serde_json::from_value(value).map_err(invalid)?),
            _ => return Err(format!("unknown option {field}")),
        };
    }
    Ok(options)
}

fn pdf_error_prefix(error: &xlsx_engine::WorkbookError) -> &'static str {
    use xlsx_engine::WorkbookError;
    match error {
        WorkbookError::InvalidRequest(_) | WorkbookError::SheetOutOfRange(_) => "pdf-invalid",
        WorkbookError::InvalidOperation(message) if message == "no printable pages" => {
            "pdf-invalid"
        }
        WorkbookError::InvalidOperation(message) | WorkbookError::Raster(message)
            if message.starts_with("print layout requires")
                || (message.starts_with("PDF ") && message.ends_with(" limit exceeded"))
                || matches!(
                    message.as_str(),
                    "PDF header or footer too long"
                        | "PDF paper size exceeds limit"
                        | "printed page number exceeds u32"
                ) =>
        {
            "pdf-resource-limit"
        }
        WorkbookError::DisplayTooLarge { .. } => "pdf-resource-limit",
        WorkbookError::Pdf(message) if message.starts_with("PDF ") => "pdf-resource-limit",
        WorkbookError::Pdf(message) if message.starts_with("font ") => "pdf-font",
        WorkbookError::FontSource(_) | WorkbookError::FontUnavailable { .. } => "pdf-font",
        _ => "pdf-render",
    }
}

#[wasm_bindgen(js_name = displayListCellLimit)]
pub fn display_list_cell_limit() -> f64 {
    xlsx_engine::display_list_cell_limit()
}

/// An English formula in the language of `locale`.
#[wasm_bindgen(js_name = localizeFormula)]
pub fn localize_formula(formula: &str, locale: &str) -> String {
    xlsx_engine::localize_formula(formula, locale)
}

/// A formula in the language of `locale` in English.
#[wasm_bindgen(js_name = delocalizeFormula)]
pub fn delocalize_formula(formula: &str, locale: &str) -> String {
    xlsx_engine::delocalize_formula(formula, locale)
}

/// Export `.xlsx` bytes as read: stored formula results, no clock.
#[wasm_bindgen(js_name = exportXlsxStructuredJson)]
pub fn export_xlsx_structured_json(bytes: &[u8], options: &str) -> Result<String, JsValue> {
    xlsx_engine::export_xlsx_structured_json(bytes, options).map_err(map_engine_error)
}

#[wasm_bindgen(js_name = exportXlsxMarkdownJson)]
pub fn export_xlsx_markdown_json(
    bytes: &[u8],
    options: &str,
    markdown_options: &str,
) -> Result<String, JsValue> {
    xlsx_engine::export_xlsx_markdown_json(bytes, options, markdown_options)
        .map_err(map_engine_error)
}

#[wasm_bindgen(js_name = renderXlsxMarkdownJson)]
pub fn render_xlsx_markdown_json(content: &str, options: &str) -> Result<String, JsValue> {
    #[cfg(feature = "structured-render")]
    {
        xlsx_engine::render_xlsx_markdown_json(content, options).map_err(map_engine_error)
    }
    #[cfg(not(feature = "structured-render"))]
    {
        let _ = (content, options);
        Err(JsValue::from_str(
            "rendering structured content not in this build",
        ))
    }
}
