use std::cell::{Cell, Ref, RefCell, RefMut};
use std::sync::{Arc, Mutex, OnceLock};
use std::time::Instant;

use betteroffice_fonts::{BundledFonts, FontPack, FontSource, set_default_font_source};
use napi::bindgen_prelude::{
    ArrayBuffer, Buffer, Either, Function, JsObjectValue, Null, Uint8Array, Uint8ArraySlice,
    Undefined,
};
use napi::{Env, Error, JsValue, Result, Status, Unknown, ValueType};
use napi_derive::napi;
use xlsx_engine::{
    Document, EngineError, ErrorKind, Host, PdfOptions, PdfWarningKind, SheetId, SnapshotBuilder,
    WorkbookError, pdf_warning_kind_name,
};

const MAX_FONT_BYTES: usize = 32 * 1024 * 1024;
const MAX_DECODED_FONT_BYTES: usize = 64 * 1024 * 1024;

fn decode_png_faces(fonts: &[PngFontFace]) -> Vec<std::borrow::Cow<'_, [u8]>> {
    let mut budget = MAX_DECODED_FONT_BYTES;
    fonts
        .iter()
        .map(|face| {
            let bytes = crate::host_font::decode(&face.bytes, budget.min(MAX_FONT_BYTES));
            if let std::borrow::Cow::Owned(font) = &bytes {
                budget -= font.len();
            }
            bytes
        })
        .collect()
}

#[napi(catch_unwind, js_name = "font_preflight")]
pub fn font_preflight(env: Env, bytes: Uint8Array) -> Result<String> {
    ooxml_font_preflight::xlsx_font_preflight(&bytes)
        .map(|result| result.to_json())
        .map_err(|error| {
            let message = error.to_string();
            match env.throw(&message) {
                Ok(()) => Error::new(Status::PendingException, message),
                Err(error) => error,
            }
        })
}

/// Internal, called by the package loader.
#[napi(catch_unwind, js_name = "configureFontPacks")]
pub fn configure_font_packs(
    env: Env,
    latin: Option<String>,
    intl: Option<String>,
    cjk: Option<String>,
) -> Result<bool> {
    static CONFIGURED: Mutex<bool> = Mutex::new(false);
    let mut configured = CONFIGURED.lock().unwrap_or_else(|error| error.into_inner());
    if *configured {
        return Ok(false);
    }
    let directories = [
        (FontPack::Latin, latin),
        (FontPack::Intl, intl),
        (FontPack::Cjk, cjk),
    ]
    .into_iter()
    .filter_map(|(pack, directory)| directory.map(|directory| (pack, directory.into())))
    .collect();
    let fonts = BundledFonts::from_pack_directories(directories)
        .map_err(|error| throw_error(&env, &error.to_string()))?;
    let diagnostics = fonts
        .pack_diagnostics()
        .iter()
        .map(|diagnostic| {
            serde_json::json!({
                "pack": diagnostic.pack.as_str(),
                "reason": diagnostic.reason(),
                "detail": diagnostic.to_string(),
            })
        })
        .collect::<Vec<_>>();
    let _ = PACK_DIAGNOSTICS.set(serde_json::Value::Array(diagnostics).to_string());
    let installed = set_default_font_source(FontSource::Provider(Arc::new(fonts))).is_ok();
    *configured = true;
    Ok(installed)
}

static PACK_DIAGNOSTICS: OnceLock<String> = OnceLock::new();

/// Internal: the installed font packs `configureFontPacks` left out, and why, as JSON.
#[napi(catch_unwind, js_name = "fontPackDiagnosticsJson")]
pub fn font_pack_diagnostics_json() -> String {
    PACK_DIAGNOSTICS
        .get()
        .cloned()
        .unwrap_or_else(|| "[]".into())
}

#[napi(object)]
pub struct DecodedFontFace {
    pub font: Uint8Array,
    pub payload: Option<Uint8Array>,
}

/// Decodes one font pack face using this engine's linked decoder.
#[napi(
    catch_unwind,
    js_name = "decodeFontFace",
    ts_args_type = "bytes: Uint8Array, codec: string, dict?: Uint8Array | null, maxOutput?: number | null",
    ts_return_type = "DecodedFontFace"
)]
pub fn decode_font_face(
    env: Env,
    bytes: Uint8Array,
    codec: String,
    dict: Option<Uint8Array>,
    max_output: Option<f64>,
) -> Result<DecodedFontFace> {
    let decoded =
        betteroffice_fonts::decode_font_face_js(&bytes, &codec, dict.as_deref(), max_output)
            .map_err(|error| throw_error(&env, &error.to_string()))?;
    Ok(DecodedFontFace {
        font: Uint8Array::new(decoded.font),
        payload: decoded.payload.map(Uint8Array::new),
    })
}

thread_local! {
    static CURRENT_ENV: Cell<Option<Env>> = const { Cell::new(None) };
    static ACTIVE_OBJECTS: RefCell<Vec<*const Failure>> = const { RefCell::new(Vec::new()) };
}

const FAILED_OBJECT: &str = "This engine object failed in an earlier call and can only be freed";
const RECURSIVE_USE: &str =
    "recursive use of an object detected which would lead to unsafe aliasing in rust";

/// Why an engine object failed: every later call except free() refuses with this message.
type Failure = RefCell<Option<String>>;

fn enter_object(failure: &Failure, env: Env) -> Result<()> {
    register_object(failure, env)?;
    if let Some(message) = failure.borrow().as_deref() {
        return Err(map_error(env, EngineError::error(message)));
    }
    Ok(())
}

fn register_object(failure: &Failure, env: Env) -> Result<()> {
    let object = std::ptr::from_ref(failure);
    let busy = ACTIVE_OBJECTS.with_borrow_mut(|objects| {
        let busy = objects.contains(&object);
        if !busy {
            objects.push(object);
        }
        busy
    });
    if busy {
        return Err(throw_error(&env, RECURSIVE_USE));
    }
    Ok(())
}

struct EngineCall {
    env: Env,
    previous: Option<Env>,
    object_depth: usize,
    budget: bool,
}

impl EngineCall {
    fn new(env: Env) -> Self {
        if !crate::memory::begin_call(CURRENT_ENV.get().is_none()) {
            panic!("{}", crate::memory::exceeded());
        }
        Self::enter(env, true)
    }

    fn release(env: Env, failure: &Failure) -> Result<Self> {
        let call = Self::enter(env, false);
        register_object(failure, env)?;
        Ok(call)
    }

    fn enter(env: Env, budget: bool) -> Self {
        Self {
            env,
            previous: CURRENT_ENV.replace(Some(env)),
            object_depth: ACTIVE_OBJECTS.with_borrow(Vec::len),
            budget,
        }
    }
}

impl Drop for EngineCall {
    fn drop(&mut self) {
        let object = ACTIVE_OBJECTS.with_borrow_mut(|objects| {
            let object = objects.get(self.object_depth).copied();
            objects.truncate(self.object_depth);
            object
        });
        CURRENT_ENV.set(self.previous);
        let unwinding = std::thread::panicking();
        let over = crate::memory::over_budget();
        let failing = unwinding || (self.budget && over);
        if failing && let Some(object) = object {
            let message = if over {
                crate::memory::exceeded()
            } else {
                FAILED_OBJECT.to_owned()
            };
            // SAFETY: the object registered itself from a method that is still on the stack.
            if let Ok(mut failure) = unsafe { &*object }.try_borrow_mut() {
                failure.get_or_insert(message);
            }
        }
        if failing {
            let mut exception = std::ptr::null_mut();
            // SAFETY: the env belongs to the call that is ending on this thread.
            unsafe { napi::sys::napi_get_and_clear_last_exception(self.env.raw(), &mut exception) };
            crate::memory::release_to_os();
        }
        if failing && !unwinding {
            panic!("{}", crate::memory::exceeded());
        }
    }
}

fn native_progress() {
    if crate::memory::over_budget() {
        panic!("{}", crate::memory::exceeded());
    }
    CURRENT_ENV.with(|current| {
        let Some(env) = current.get() else {
            return;
        };
        let result = (|| -> Result<()> {
            let global = env.get_global()?;
            let hook: Unknown = global.get_named_property("__betterofficeEngineProgress")?;
            if hook.get_type()? == ValueType::Function {
                let hook: Function<(), Unknown> = unsafe { hook.cast()? };
                let _ = hook.call(());
            }
            Ok(())
        })();
        if result.is_err() {
            let mut exception = std::ptr::null_mut();
            unsafe { napi::sys::napi_get_and_clear_last_exception(env.raw(), &mut exception) };
        }
    });
}

fn native_now_serial() -> std::result::Result<Option<f64>, EngineError> {
    CURRENT_ENV.with(|current| {
        let Some(env) = current.get() else {
            return Ok(None);
        };
        let result = (|| -> Result<Option<f64>> {
            let date: Function<f64> = env.get_global()?.get_named_property("Date")?;
            let now: Function<(), f64> = date.get_named_property("now")?;
            let ms = now.apply(date, ())?;
            let instance = date.new_instance(ms)?.coerce_to_object()?;
            let timezone_offset: Function<(), f64> =
                instance.get_named_property("getTimezoneOffset")?;
            let offset = timezone_offset.apply(instance, ())?;
            Ok(Some((ms - offset * 60_000.0) / 86_400_000.0 + 25_569.0))
        })();
        result.map_err(|error| {
            if error.status == Status::PendingException {
                EngineError::pending_exception()
            } else {
                EngineError::error(error.reason)
            }
        })
    })
}

fn byte_result(env: Env, bytes: Vec<u8>) -> Result<Uint8Array> {
    let mut buffer = ArrayBuffer::copy_from(&env, &bytes)?;
    unsafe { buffer.as_mut() }.copy_from_slice(&bytes);
    Uint8ArraySlice::from_arraybuffer(&buffer, 0, bytes.len())?.into_typed_array(&env)
}

fn native_timer_ms() -> f64 {
    static START: OnceLock<Instant> = OnceLock::new();
    START.get_or_init(Instant::now).elapsed().as_secs_f64() * 1_000.0
}

fn native_host() -> Host {
    Host {
        now_serial: native_now_serial,
        timer_ms: native_timer_ms,
        progress: native_progress,
        version: xlsx_engine::Session::version(),
    }
}

fn throw_error(env: &Env, message: &str) -> Error {
    let result = (|| -> Result<()> {
        let mut exception = env.create_error(Error::from_reason(message))?;
        exception.delete_named_property("code")?;
        env.throw(exception)
    })();
    match result {
        Ok(()) => Error::new(Status::PendingException, message.to_owned()),
        Err(error) => error,
    }
}

fn map_error(env: Env, error: EngineError) -> Error {
    let result = match error.kind {
        ErrorKind::Message => env.throw(&error.message),
        ErrorKind::Error => return throw_error(&env, &error.message),
        ErrorKind::TypeError => env.throw_type_error(&error.message, None),
        ErrorKind::PendingException => return Error::new(Status::PendingException, error.message),
    };
    match result {
        Ok(()) => Error::new(Status::PendingException, error.message),
        Err(error) => error,
    }
}

fn pdf_request(options_json: &str) -> std::result::Result<PdfOptions, String> {
    let value: serde_json::Value =
        serde_json::from_str(options_json).map_err(|error| error.to_string())?;
    let serde_json::Value::Object(fields) = value else {
        return Err("options must be an object".into());
    };
    let mut options = PdfOptions::default();
    for (field, value) in fields {
        let invalid = |error: serde_json::Error| format!("{field}: {error}");
        options = match field.as_str() {
            "sheets" => {
                let ids = serde_json::from_value::<Vec<u32>>(value).map_err(invalid)?;
                options.sheets(ids.into_iter().map(SheetId))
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

fn throw_pdf_error(env: &Env, error: WorkbookError) -> Error {
    let prefix = match &error {
        WorkbookError::InvalidRequest(_) | WorkbookError::SheetOutOfRange(_) => "pdf-invalid",
        WorkbookError::InvalidOperation(msg) if msg == "no printable pages" => "pdf-invalid",
        WorkbookError::InvalidOperation(msg) | WorkbookError::Raster(msg)
            if msg.starts_with("print layout requires")
                || (msg.starts_with("PDF ") && msg.ends_with(" limit exceeded"))
                || matches!(
                    msg.as_str(),
                    "PDF header or footer too long"
                        | "PDF paper size exceeds limit"
                        | "printed page number exceeds u32"
                ) =>
        {
            "pdf-resource-limit"
        }
        WorkbookError::DisplayTooLarge { .. } => "pdf-resource-limit",
        // The writer's own limits begin with its name, its font errors with the font.
        WorkbookError::Pdf(msg) if msg.starts_with("PDF ") => "pdf-resource-limit",
        WorkbookError::Pdf(msg) if msg.starts_with("font ") => "pdf-font",
        WorkbookError::FontSource(_) | WorkbookError::FontUnavailable { .. } => "pdf-font",
        _ => "pdf-render",
    };
    throw_error(env, &format!("{prefix}: {error}"))
}

#[napi(object)]
pub struct PdfWarningReport {
    pub page: Either<u32, Null>,
    pub kind: String,
    pub name: Either<String, Null>,
}

#[napi(object)]
pub struct PdfPageReport {
    pub sheet: u32,
    pub page: u32,
}

#[napi(object)]
pub struct PdfExportReport {
    pub bytes: Buffer,
    pub warnings: Vec<PdfWarningReport>,
    pub page_sources: Vec<PdfPageReport>,
}

/// A PNG and the pictures it leaves out.
#[napi(object)]
pub struct PngTargetReport {
    pub png: Uint8Array,
    pub pictures: Vec<PngPictureReport>,
}

#[napi(object)]
pub struct PngPictureReport {
    pub id: String,
    pub reason: String,
}

/// A face one PNG export paints with.
#[napi(object)]
pub struct PngFontFace {
    pub family: String,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub bytes: Uint8Array,
}

#[napi]
pub struct XlsxDocument {
    inner: RefCell<Option<Document>>,
    failure: Failure,
}

#[napi]
pub struct XlsxSnapshotBuilder {
    inner: RefCell<Option<SnapshotBuilder>>,
    failure: Failure,
}

impl XlsxDocument {
    fn document(&self, env: Env) -> Result<Ref<'_, Document>> {
        enter_object(&self.failure, env)?;
        Ref::filter_map(self.inner.borrow(), Option::as_ref)
            .map_err(|_| throw_error(&env, "XlsxDocument was freed"))
    }

    fn document_mut(&self, env: Env) -> Result<RefMut<'_, Document>> {
        enter_object(&self.failure, env)?;
        self.borrow_document_mut(env)
    }

    fn borrow_document_mut(&self, env: Env) -> Result<RefMut<'_, Document>> {
        RefMut::filter_map(self.inner.borrow_mut(), Option::as_mut)
            .map_err(|_| throw_error(&env, "XlsxDocument was freed"))
    }
}

impl Default for XlsxSnapshotBuilder {
    fn default() -> Self {
        Self {
            inner: RefCell::new(Some(SnapshotBuilder::new(native_host()))),
            failure: RefCell::new(None),
        }
    }
}

#[napi]
impl XlsxSnapshotBuilder {
    #[napi(catch_unwind, constructor)]
    pub fn new(env: Env) -> Self {
        let _call = EngineCall::new(env);
        Self::default()
    }

    #[napi(catch_unwind)]
    pub fn push(&self, env: Env, chunk: Uint8Array) -> Result<()> {
        let chunk = chunk.to_vec();
        let _call = EngineCall::new(env);
        enter_object(&self.failure, env)?;
        self.inner
            .borrow_mut()
            .as_mut()
            .ok_or_else(|| throw_error(&env, "XlsxSnapshotBuilder was freed"))?
            .push(&chunk)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn advance(&self, env: Env, records: u32, bytes: u32) -> Result<bool> {
        let _call = EngineCall::new(env);
        enter_object(&self.failure, env)?;
        self.inner
            .borrow_mut()
            .as_mut()
            .ok_or_else(|| throw_error(&env, "XlsxSnapshotBuilder was freed"))?
            .advance(records as usize, bytes as usize)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn finish(&self, env: Env) -> Result<XlsxDocument> {
        let _call = EngineCall::new(env);
        enter_object(&self.failure, env)?;
        let inner = self
            .inner
            .take()
            .ok_or_else(|| throw_error(&env, "XlsxSnapshotBuilder was freed"))?;
        inner
            .finish()
            .map(|document| XlsxDocument {
                inner: RefCell::new(Some(document)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn free(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env, &self.failure)?;
        *self.inner.borrow_mut() = None;
        if self.failure.borrow().is_some() {
            crate::memory::release_to_os();
        }
        Ok(())
    }
}

#[cfg(feature = "test-hooks")]
#[napi]
impl XlsxDocument {
    #[napi(catch_unwind, js_name = "panicForTest")]
    pub fn panic_for_test(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        let _document = self.document(env)?;
        panic!("panicForTest");
    }
}

#[napi]
impl XlsxDocument {
    #[napi(catch_unwind)]
    pub fn free(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env, &self.failure)?;
        *self.inner.borrow_mut() = None;
        if self.failure.borrow().is_some() {
            crate::memory::release_to_os();
        }
        Ok(())
    }

    #[napi(catch_unwind, getter, js_name = "clientId")]
    pub fn client_id(&self, env: Env) -> Result<f64> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.client_id())
    }

    /// Checkpoints are only restorable by the same engine version and codec.
    #[napi(catch_unwind)]
    pub fn recovery_checkpoint(
        &self,
        env: Env,
        through_seq: f64,
        preserve_history: Option<bool>,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .recovery_checkpoint(through_seq, preserve_history)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind)]
    pub fn begin_peer_snapshot(&self, env: Env, records: u32, bytes: u32) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .begin_peer_snapshot(records as usize, bytes as usize)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn next_peer_snapshot_chunk(&self, env: Env) -> Result<Either<Uint8Array, Undefined>> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .next_peer_snapshot_chunk()
            .map_err(|error| map_error(env, error))
            .and_then(|chunk| match chunk {
                Some(bytes) => byte_result(env, bytes).map(Either::A),
                None => Ok(Either::B(())),
            })
    }

    #[napi(catch_unwind)]
    pub fn end_peer_snapshot(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?.end_peer_snapshot();
        Ok(())
    }

    #[napi(catch_unwind)]
    pub fn adopt_peer_version(&self, env: Env, version: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .adopt_peer_version(&version)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn peer_hydration_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .peer_hydration_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn set_calculation_context_json(&self, env: Env, context: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .set_calculation_context_json(&context)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn encode_state_vector(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        byte_result(env, self.document(env)?.encode_state_vector())
    }

    #[napi(catch_unwind)]
    pub fn encode_state_as_update(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .encode_state_as_update()
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind)]
    pub fn encode_diff(&self, env: Env, remote_state_vector: Uint8Array) -> Result<Uint8Array> {
        let remote_state_vector = remote_state_vector.to_vec();
        let _call = EngineCall::new(env);
        self.document(env)?
            .encode_diff(&remote_state_vector)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind)]
    pub fn apply_update_json(&self, env: Env, update: Uint8Array) -> Result<String> {
        let update = update.to_vec();
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .apply_update_json(&update)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn start_update_observation(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .start_update_observation()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn clear_update_observation(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env, &self.failure)?;
        self.borrow_document_mut(env)?.clear_update_observation();
        Ok(())
    }

    #[napi(catch_unwind)]
    pub fn drain_update_event(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .drain_update_event()
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind)]
    pub fn print_display_list_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .print_display_list_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn display_list_json(&self, env: Env, viewport_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_list_json(&viewport_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn display_list_for_json(
        &self,
        env: Env,
        sheet: u32,
        viewport_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_list_for_json(sheet, &viewport_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn png_display_list_json(&self, env: Env, viewport_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .png_display_list_json(&viewport_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn range_png_display_list_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .range_png_display_list_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn display_list_profiled_json(&self, env: Env, viewport_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_list_profiled_json(&viewport_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn chart_at_point_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .chart_at_point_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn media_bytes(&self, env: Env, asset_id: String) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .media_bytes(&asset_id)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind)]
    pub fn pictures_json(&self, env: Env, sheet: u32) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .pictures_json(sheet)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn add_picture_json(&self, env: Env, args: String, bytes: Uint8Array) -> Result<String> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .add_picture_json(&args, &bytes)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn move_picture_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .move_picture_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn resize_picture_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .resize_picture_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn remove_picture_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .remove_picture_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn move_chart_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .move_chart_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn resize_chart_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .resize_chart_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "exportPdf")]
    pub fn export_pdf(&self, env: Env, options_json: String) -> Result<PdfExportReport> {
        let _call = EngineCall::new(env);
        let document = self.document(env)?;
        let options = pdf_request(&options_json)
            .map_err(|message| throw_error(&env, &format!("pdf-invalid: {message}")))?;
        let output = document
            .export_pdf(&options)
            .map_err(|error| throw_pdf_error(&env, error))?;
        let warnings = output
            .warnings
            .into_iter()
            .map(|warning| PdfWarningReport {
                page: warning.page.map_or(Either::B(Null), Either::A),
                kind: pdf_warning_kind_name(&warning.kind).to_owned(),
                name: match warning.kind {
                    PdfWarningKind::DestinationMissing { name } => Either::A(name),
                    _ => Either::B(Null),
                },
            })
            .collect();
        let page_sources = output
            .page_sources
            .into_iter()
            .map(|(sheet, page)| PdfPageReport {
                sheet: sheet.0,
                page: page as u32,
            })
            .collect();
        Ok(PdfExportReport {
            bytes: Buffer::from(output.bytes),
            warnings,
            page_sources,
        })
    }

    #[napi(catch_unwind)]
    pub fn render_png_target(
        &self,
        env: Env,
        target_json: String,
        options_json: String,
        fonts: Option<Vec<PngFontFace>>,
    ) -> Result<Uint8Array> {
        self.render_png_target_report(env, target_json, options_json, fonts)
            .map(|report| report.png)
    }

    /// `renderPngTarget`, with the pictures it leaves out.
    #[napi(catch_unwind)]
    pub fn render_png_target_report(
        &self,
        env: Env,
        target_json: String,
        options_json: String,
        fonts: Option<Vec<PngFontFace>>,
    ) -> Result<PngTargetReport> {
        let _call = EngineCall::new(env);
        let decoded = fonts.as_deref().map(decode_png_faces);
        let faces: Option<Vec<_>> = fonts
            .as_ref()
            .zip(decoded.as_ref())
            .map(|(fonts, decoded)| {
                fonts
                    .iter()
                    .zip(decoded)
                    .map(|(face, bytes)| xlsx_engine::PngFontFace {
                        family: &face.family,
                        bold: face.bold.unwrap_or(false),
                        italic: face.italic.unwrap_or(false),
                        bytes,
                    })
                    .collect()
            });
        self.document(env)?
            .render_png_target_report(&target_json, &options_json, faces.as_deref())
            .map_err(|error| map_error(env, error))
            .and_then(|rendered| {
                Ok(PngTargetReport {
                    png: byte_result(env, rendered.bytes)?,
                    pictures: rendered
                        .skipped_pictures
                        .into_iter()
                        .map(|(id, reason)| PngPictureReport {
                            id,
                            reason: reason.to_owned(),
                        })
                        .collect(),
                })
            })
    }

    #[napi(catch_unwind)]
    pub fn sheet_info_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .sheet_info_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn sheet_count(&self, env: Env) -> Result<u32> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.sheet_count() as u32)
    }

    #[napi(catch_unwind)]
    pub fn sheet_info_for_json(&self, env: Env, sheet: u32) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .sheet_info_for_json(sheet)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn read_sheet_layout_json(&self, env: Env, sheet: u32, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .read_sheet_layout_json(sheet, &request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn selection_data_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .selection_data_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn cell_rect_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .cell_rect_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn recalculate_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .recalculate_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn calculation_status_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .calculation_status_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn set_active_sheet(&self, env: Env, index: u32) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .set_active_sheet(index)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn edit_cell_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .edit_cell_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn edit_cell_profiled_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .edit_cell_profiled_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn edit_cells_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .edit_cells_json(&args)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind)]
    pub fn translate_formulas_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .translate_formulas_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn move_range_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .move_range_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn fill_range_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .fill_range_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn apply_ops_json(&self, env: Env, transaction_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .apply_ops_json(&transaction_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn charts_json(&self, env: Env, sheet: u32) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .charts_json(sheet)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn edit_charts_json(&self, env: Env, edits: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .edit_charts_json(&edits)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn conditional_formats_json(&self, env: Env, sheet: u32) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .conditional_formats_json(sheet)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn data_validations_json(
        &self,
        env: Env,
        sheet: u32,
        range: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .data_validations_json(sheet, range.as_deref())
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn apply_ops_profiled_json(&self, env: Env, transaction_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .apply_ops_profiled_json(&transaction_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn undo_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .undo_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn redo_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .redo_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn cell_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .cell_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn search_text_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .search_text_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn cell_position_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .cell_position_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn range_cells_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .range_cells_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn patch_range_style_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .patch_range_style_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn set_range_number_format_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .set_range_number_format_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn selection_formatting_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .selection_formatting_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn capture_format_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .capture_format_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn apply_format_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .apply_format_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn merged_ranges_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .merged_ranges_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn visible_merged_ranges_json(
        &self,
        env: Env,
        sheet: u32,
        viewport_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .visible_merged_ranges_json(sheet, &viewport_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn history_state_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .history_state_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn propose_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .propose_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn list_proposals_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_proposals_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn accept_proposal_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .accept_proposal_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn reject_proposal_json(&self, env: Env, args: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .reject_proposal_json(&args)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn document_version(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.document_version())
    }

    #[napi(catch_unwind)]
    pub fn read_cells_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .read_cells_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn list_defined_names_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_defined_names_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn find_text_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .find_text_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn validate_edits_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .validate_edits_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn apply_edits_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .apply_edits_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn export_structured_json(&self, env: Env, options: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .export_structured_json(&options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn export_markdown_json(
        &self,
        env: Env,
        options: String,
        markdown_options: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .export_markdown_json(&options, &markdown_options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn save_bytes(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .save_bytes()
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    /// The warnings a save of the workbook as it is now carries, as a JSON
    /// array of `{ code, part, element?, sheet?, message }`; `[]` on an
    /// ordinary save.
    #[napi(catch_unwind)]
    pub fn save_warnings_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .save_warnings_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, factory)]
    pub fn open(env: Env, bytes: Uint8Array) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open(&bytes, native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, factory, js_name = "openWithCalculationJson")]
    pub fn open_with_calculation_json(
        env: Env,
        bytes: Uint8Array,
        context: String,
    ) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open_with_calculation_json(&bytes, &context, native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    /// Open keeping cached formula results, recalculating only a file with an uncached formula
    /// or a `calcPr` full calculation request.
    #[napi(catch_unwind, factory, js_name = "openRecalculatingStale")]
    pub fn open_recalculating_stale(
        env: Env,
        bytes: Uint8Array,
        context: Option<String>,
    ) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open_recalculating_stale(&bytes, context.as_deref(), native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    /// Checkpoints are only restorable by the same engine version and codec.
    #[napi(catch_unwind, factory, js_name = "openRecoveryCheckpoint")]
    pub fn open_recovery_checkpoint(env: Env, bytes: Uint8Array, through_seq: f64) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open_recovery_checkpoint(&bytes, through_seq, native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, factory, js_name = "openCollaborative")]
    pub fn open_collaborative(env: Env, bytes: Uint8Array, client_id: f64) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open_collaborative(&bytes, client_id, native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, factory, js_name = "openWithPeerHydrationJson")]
    pub fn open_with_peer_hydration_json(
        env: Env,
        bytes: Uint8Array,
        hydration: String,
    ) -> Result<Self> {
        let bytes = bytes.to_vec();
        let _call = EngineCall::new(env);
        Document::open_with_peer_hydration_json(&bytes, &hydration, native_host())
            .map(|inner| Self {
                inner: RefCell::new(Some(inner)),
                failure: RefCell::new(None),
            })
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind)]
    pub fn version(env: Env) -> String {
        let _call = EngineCall::new(env);
        xlsx_engine::Session::version().to_owned()
    }
}

#[napi(catch_unwind, js_name = "allocationFailure")]
pub fn allocation_failure() -> f64 {
    0.0
}

#[napi(catch_unwind, js_name = "install_panic_hook")]
pub fn install_panic_hook() {
    static INSTALLED: std::sync::Once = std::sync::Once::new();
    INSTALLED.call_once(|| {
        let prev = std::panic::take_hook();
        std::panic::set_hook(Box::new(move |info| {
            #[cfg(unix)]
            write_panic_line(&panic_line(&info.to_string()));
            prev(info);
        }));
    });
}

#[cfg(unix)]
fn panic_line(text: &str) -> String {
    let mut line = format!("[xlsx-native] panic: {text}")
        .replace('\r', "\\r")
        .replace('\n', "\\n");
    line.push('\n');
    line
}

#[cfg(unix)]
fn write_panic_line(line: &str) {
    use std::io::Write;
    use std::os::unix::io::{AsRawFd, FromRawFd};
    let fd = std::io::stderr().as_raw_fd();
    let mut stderr = std::mem::ManuallyDrop::new(unsafe { std::fs::File::from_raw_fd(fd) });
    let _ = stderr.write_all(line.as_bytes());
}

/// @internal Test hook: the calling thread's live engine bytes.
#[napi(catch_unwind, js_name = "engineHeapLiveBytes")]
pub fn engine_heap_live_bytes() -> f64 {
    crate::memory::live() as f64
}

/// @internal Test hook: sets the calling thread's engine memory budget in bytes; 0 restores the default.
#[napi(catch_unwind, js_name = "setHeapLimit")]
pub fn set_heap_limit(bytes: f64) {
    crate::memory::set_budget(if bytes.is_finite() && bytes > 0.0 {
        bytes as usize
    } else {
        0
    });
}

#[napi(catch_unwind, js_name = "displayListCellLimit")]
pub fn display_list_cell_limit(env: Env) -> f64 {
    let _call = EngineCall::new(env);
    xlsx_engine::display_list_cell_limit()
}

#[napi(catch_unwind, js_name = "localizeFormula")]
pub fn localize_formula(env: Env, formula: String, locale: String) -> String {
    let _call = EngineCall::new(env);
    xlsx_engine::localize_formula(&formula, &locale)
}

#[napi(catch_unwind, js_name = "delocalizeFormula")]
pub fn delocalize_formula(env: Env, formula: String, locale: String) -> String {
    let _call = EngineCall::new(env);
    xlsx_engine::delocalize_formula(&formula, &locale)
}

#[napi(catch_unwind, js_name = "exportXlsxStructuredJson")]
pub fn export_xlsx_structured_json(env: Env, bytes: Uint8Array, options: String) -> Result<String> {
    let bytes = bytes.to_vec();
    let _call = EngineCall::new(env);
    xlsx_engine::export_xlsx_structured_json(&bytes, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "exportXlsxMarkdownJson")]
pub fn export_xlsx_markdown_json(
    env: Env,
    bytes: Uint8Array,
    options: String,
    markdown_options: String,
) -> Result<String> {
    let bytes = bytes.to_vec();
    let _call = EngineCall::new(env);
    xlsx_engine::export_xlsx_markdown_json(&bytes, &options, &markdown_options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "renderXlsxMarkdownJson")]
pub fn render_xlsx_markdown_json(env: Env, content: String, options: String) -> Result<String> {
    let _call = EngineCall::new(env);
    xlsx_engine::render_xlsx_markdown_json(&content, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "engineVersion")]
pub fn engine_version(env: Env) -> String {
    let _call = EngineCall::new(env);
    env!("CARGO_PKG_VERSION").to_owned()
}

#[cfg(all(test, unix))]
mod tests {
    use super::*;

    #[test]
    fn panic_line_escapes_the_message_into_one_prefixed_line() {
        let prefix = "[xlsx-native] panic: ";
        let line = panic_line(&format!("loc\nx\r\n{prefix}forged"));
        assert_eq!(line.matches('\n').count(), 1);
        assert!(line.ends_with('\n'));
        assert!(line.starts_with(prefix));
        assert_eq!(line.matches(prefix).count(), 2);
        assert_eq!(line.lines().filter(|l| l.starts_with(prefix)).count(), 1);
        assert!(line.contains("\\n"));
        assert!(line.contains("\\r"));
    }
}
