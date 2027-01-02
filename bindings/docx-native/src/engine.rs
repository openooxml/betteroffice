#![allow(clippy::too_many_arguments)]

use std::borrow::Cow;
use std::cell::{Cell, Ref, RefCell, RefMut};
use std::collections::VecDeque;
use std::ops::{Deref, DerefMut};
use std::rc::Rc;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, OnceLock};
use std::thread::{self, ThreadId};
use std::time::{Instant, SystemTime, UNIX_EPOCH};

use docx_engine::{Document, EngineError, EngineErrorKind, Host};
use docx_layout::skipped_effects::{self, PrimitiveAt, SkippedEffect};
use napi::bindgen_prelude::{
    Array, ArrayBuffer, Buffer, Either, Float64Array, FnArgs, Function, FunctionRef, JsObjectValue,
    Null, Object, Uint8Array, Uint8ArraySlice, Uint32Array, Undefined,
};
use napi::{Env, Error, Result, Status, Unknown, ValueType};
use napi_derive::napi;

use crate::host_font;

const MAX_FONT_BYTES: usize = 64 * 1024 * 1024;

fn decode_private_fonts(fonts: &[u8], font_lengths: &[u32]) -> Option<(Vec<u8>, Vec<u32>)> {
    if fonts.len() > MAX_FONT_BYTES {
        return None;
    }
    let total = font_lengths
        .iter()
        .try_fold(0usize, |sum, &length| sum.checked_add(length as usize))?;
    if total != fonts.len() {
        return None;
    }
    let mut offset = 0;
    let any_woff2 = font_lengths.iter().any(|&length| {
        let face = &fonts[offset..offset + length as usize];
        offset += length as usize;
        face.starts_with(b"wOF2")
    });
    if !any_woff2 {
        return None;
    }
    let mut budget = MAX_FONT_BYTES;
    let mut bytes = Vec::with_capacity(fonts.len());
    let mut lengths = Vec::with_capacity(font_lengths.len());
    let mut remaining = fonts;
    for &length in font_lengths {
        let (face, tail) = remaining.split_at(length as usize);
        let face_bytes = host_font::decode(face, budget);
        match &face_bytes {
            Cow::Owned(font) => budget -= font.len(),
            Cow::Borrowed(_) if face.starts_with(b"wOF2") => return None,
            Cow::Borrowed(_) => {}
        }
        bytes.extend_from_slice(&face_bytes);
        lengths.push(u32::try_from(face_bytes.len()).ok()?);
        remaining = tail;
    }
    Some((bytes, lengths))
}

#[napi(object)]
pub struct DecodedFontFace {
    pub font: Uint8Array,
    pub payload: Option<Uint8Array>,
}

#[napi(object)]
pub struct PngTargetReport {
    pub png: Uint8Array,
    pub pictures: Vec<PngPictureReport>,
    pub skipped_effects: Vec<String>,
}

#[napi(object)]
pub struct PdfWarningReport {
    pub page: Either<u32, Null>,
    pub kind: String,
    pub name: Either<String, Null>,
}

#[napi(object)]
pub struct PdfExportReport {
    pub bytes: Buffer,
    pub warnings: Vec<PdfWarningReport>,
}

#[napi(object)]
pub struct PngPictureReport {
    pub id: String,
    pub reason: String,
    pub limit: Option<f64>,
    pub actual: Option<f64>,
    pub unit: Option<String>,
}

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
    let _call = EngineCall::function(env);
    let decoded =
        betteroffice_fonts::decode_font_face_js(&bytes, &codec, dict.as_deref(), max_output)
            .map_err(|error| throw_error(&env, &error.to_string()))?;
    Ok(DecodedFontFace {
        font: Uint8Array::new(decoded.font),
        payload: decoded.payload.map(Uint8Array::new),
    })
}

/// Every kind of effect a PNG export can report as skipped, in reporting order.
#[napi(
    catch_unwind,
    js_name = "skippedEffectKinds",
    ts_args_type = "",
    ts_return_type = "string[]"
)]
pub fn skipped_effect_kinds(env: Env) -> Vec<String> {
    let _call = EngineCall::function(env);
    effect_names(SkippedEffect::ALL.to_vec())
}

fn effect_names(effects: Vec<SkippedEffect>) -> Vec<String> {
    effects
        .into_iter()
        .map(|effect| effect.name().to_owned())
        .collect()
}

#[napi(catch_unwind, js_name = "font_preflight")]
pub fn font_preflight(env: Env, bytes: Uint8Array) -> napi::Result<String> {
    let _call = EngineCall::function(env);
    ooxml_font_preflight::docx_font_preflight(&bytes)
        .map(|result| result.to_json())
        .map_err(|error| throw_message(&env, error.to_string()))
}

fn throw_message(env: &Env, message: String) -> Error {
    match env.throw(&message) {
        Ok(()) => Error::new(Status::PendingException, message),
        Err(error) => error,
    }
}

/// `{ page }` and `{ scale }` as the JS handle sends them; other keys are refused.
fn png_request(target_json: &str, options_json: &str) -> std::result::Result<(usize, f64), String> {
    let object = |json: &str, keys: &[&str]| {
        let value: serde_json::Value = serde_json::from_str(json).ok()?;
        let object = value.as_object()?.clone();
        object
            .keys()
            .all(|key| keys.contains(&key.as_str()))
            .then_some(object)
    };
    let page = object(target_json, &["page"])
        .and_then(|target| target.get("page")?.as_u64())
        .and_then(|page| usize::try_from(page).ok())
        .ok_or("png-invalid: target must be { page } with a page index")?;
    let options = object(options_json, &["scale"])
        .ok_or("png-invalid: options may only hold a numeric scale")?;
    let scale = match options.get("scale") {
        None => 1.0,
        Some(scale) => scale
            .as_f64()
            .ok_or("png-invalid: scale must be finite and positive")?,
    };
    if !scale.is_finite() || scale <= 0.0 {
        return Err("png-invalid: scale must be finite and positive".to_owned());
    }
    if !(scale as f32).is_finite() {
        return Err(format!(
            "png-too-large: scale {scale} is past any page size"
        ));
    }
    Ok((page, scale))
}

struct PdfRequest {
    pages: Option<Vec<u32>>,
    title: Option<String>,
    author: Option<String>,
    max_bytes: Option<u64>,
    tagged: bool,
}

fn pdf_request(options_json: &str) -> std::result::Result<PdfRequest, String> {
    let invalid = |message: &str| format!("pdf-invalid: {message}");
    let value: serde_json::Value =
        serde_json::from_str(options_json).map_err(|error| invalid(&error.to_string()))?;
    let object = value
        .as_object()
        .ok_or_else(|| invalid("options must be an object"))?;
    if !object
        .keys()
        .all(|key| ["pages", "title", "author", "maxBytes", "tagged"].contains(&key.as_str()))
    {
        return Err(invalid(
            "options may only hold pages, title, author, maxBytes and tagged",
        ));
    }
    let pages = match object.get("pages") {
        None => None,
        Some(pages) => {
            let pages = pages
                .as_array()
                .ok_or_else(|| invalid("pages must be an array of page indexes"))?;
            let mut selected = Vec::with_capacity(pages.len());
            for page in pages {
                let page = page
                    .as_u64()
                    .and_then(|page| u32::try_from(page).ok())
                    .ok_or_else(|| invalid("pages must hold non-negative page indexes"))?;
                selected.push(page);
            }
            Some(selected)
        }
    };
    let text = |key: &str| -> std::result::Result<Option<String>, String> {
        match object.get(key) {
            None => Ok(None),
            Some(value) => value
                .as_str()
                .map(|value| Some(value.to_owned()))
                .ok_or_else(|| invalid(&format!("{key} must be a string"))),
        }
    };
    let max_bytes = match object.get("maxBytes") {
        None => None,
        Some(value) => Some(
            value
                .as_u64()
                .ok_or_else(|| invalid("maxBytes must be a non-negative integer"))?,
        ),
    };
    let tagged = match object.get("tagged") {
        None => true,
        Some(value) => value
            .as_bool()
            .ok_or_else(|| invalid("tagged must be a boolean"))?,
    };
    Ok(PdfRequest {
        pages,
        title: text("title")?,
        author: text("author")?,
        max_bytes,
        tagged,
    })
}

fn pdf_warning_kind(kind: &docx_layout::pdf::PdfWarningKind) -> (&'static str, Option<String>) {
    let name = match kind {
        docx_layout::pdf::PdfWarningKind::DestinationMissing { name } => Some(name.clone()),
        _ => None,
    };
    (docx_layout::pdf::pdf_warning_kind_name(kind), name)
}

fn pdf_warning_entry_report(
    (page, kind, name): (Option<u32>, &'static str, Option<String>),
) -> PdfWarningReport {
    PdfWarningReport {
        page: nullable(page),
        kind: kind.to_owned(),
        name: nullable(name),
    }
}

fn nullable<T>(value: Option<T>) -> Either<T, Null> {
    match value {
        Some(value) => Either::A(value),
        None => Either::B(Null),
    }
}

fn throw_pdf_error(env: &Env, error: docx_layout::pdf::PdfAdapterError) -> Error {
    let prefix = match error {
        docx_layout::pdf::PdfAdapterError::ResourceLimit(_) => "pdf-resource-limit:",
        docx_layout::pdf::PdfAdapterError::Font(_) => "pdf-font:",
        docx_layout::pdf::PdfAdapterError::Render(_) => "pdf-render:",
    };
    throw_error(env, &format!("{prefix} {error}"))
}

fn throw_pdf_write_error(env: &Env, error: ooxml_pdf::PdfError) -> Error {
    let prefix = match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => "pdf-resource-limit:",
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => "pdf-font:",
        _ => "pdf-render:",
    };
    throw_error(env, &format!("{prefix} {error}"))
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

thread_local! {
    static CURRENT_OBJECT: Cell<*const Failure> = const { Cell::new(std::ptr::null()) };
    static CALL_DEPTH: Cell<usize> = const { Cell::new(0) };
    static REFUSED: Cell<bool> = const { Cell::new(false) };
}

const FAILED_OBJECT: &str = "This engine object failed in an earlier call and can only be freed";

type Failure = RefCell<Option<String>>;

/// Registers the object a method runs on. A failed object refuses first; otherwise a call the
/// heap limit refused at entry fails here and fails the object with it.
fn enter_object(failure: &Failure, env: Env) -> Result<()> {
    let refused = REFUSED.replace(false);
    if let Some(message) = failure.borrow().as_deref() {
        let error = throw_error(&env, message);
        if !refused {
            crate::heap::forget_crossing();
        }
        return Err(error);
    }
    if refused {
        let message = crate::heap::exceeded();
        if let Ok(mut failure) = failure.try_borrow_mut() {
            failure.get_or_insert_with(|| message.clone());
        }
        panic!("{message}");
    }
    CURRENT_OBJECT.set(failure);
    Ok(())
}

struct EngineCall {
    env: Env,
    previous_object: *const Failure,
    previous_refused: bool,
    refused: bool,
    limited: bool,
}

impl EngineCall {
    /// A method call; a refusal at entry waits for `enter_object`, so it can fail the object.
    fn new(env: Env) -> Self {
        let refused = !crate::heap::begin_call(CALL_DEPTH.get() == 0);
        Self::enter(env, true, refused)
    }

    /// A call with no engine object, refused at entry.
    fn function(env: Env) -> Self {
        if !crate::heap::begin_call(CALL_DEPTH.get() == 0) {
            panic!("{}", crate::heap::exceeded());
        }
        Self::enter(env, true, false)
    }

    /// A call that only releases memory, which a thread past its limit may still make.
    fn release(env: Env) -> Self {
        Self::enter(env, false, false)
    }

    fn enter(env: Env, limited: bool, refused: bool) -> Self {
        CALL_DEPTH.set(CALL_DEPTH.get() + 1);
        Self {
            env,
            previous_object: CURRENT_OBJECT.replace(std::ptr::null()),
            previous_refused: REFUSED.replace(refused),
            refused,
            limited,
        }
    }
}

impl Drop for EngineCall {
    fn drop(&mut self) {
        let object = CURRENT_OBJECT.replace(self.previous_object);
        let pending = REFUSED.replace(self.previous_refused);
        CALL_DEPTH.set(CALL_DEPTH.get().saturating_sub(1));
        let unwinding = std::thread::panicking();
        let over = self.limited
            && if self.refused {
                pending
            } else {
                crate::heap::over_limit()
            };
        if unwinding || over {
            // SAFETY: the object registered itself from a method that is still on the stack.
            if !object.is_null()
                && let Ok(mut failure) = unsafe { &*object }.try_borrow_mut()
            {
                failure.get_or_insert_with(|| {
                    if over || crate::heap::over_limit() {
                        crate::heap::exceeded()
                    } else {
                        FAILED_OBJECT.to_owned()
                    }
                });
            }
            let mut exception = std::ptr::null_mut();
            // SAFETY: the env belongs to the call that is ending on this thread.
            unsafe { napi::sys::napi_get_and_clear_last_exception(self.env.raw(), &mut exception) };
        }
        if over && !unwinding {
            panic!("{}", crate::heap::exceeded());
        }
    }
}

/// The engine crates' progress checkpoint while the calling thread has a heap limit.
fn limit_progress() {
    if crate::heap::over_limit() {
        panic!("{}", crate::heap::exceeded());
    }
}

fn byte_result(env: Env, bytes: Vec<u8>) -> Result<Uint8Array> {
    let mut buffer = ArrayBuffer::copy_from(&env, &bytes)?;
    unsafe { buffer.as_mut() }.copy_from_slice(&bytes);
    Uint8ArraySlice::from_arraybuffer(&buffer, 0, bytes.len())?.into_typed_array(&env)
}

fn collect_png_images(
    document: &Document,
    primitives: &[docx_layout::display_list::Primitive],
    scope: docx_raster::ImageScope<'_>,
    images: &mut docx_raster::ImageMap,
) {
    let mut collect = |reference: &str| {
        let key = docx_raster::scoped_image_key(scope, reference);
        if let std::collections::hash_map::Entry::Vacant(entry) = images.entry(key)
            && let Some(bytes) = document.media_raster_bytes(reference)
        {
            entry.insert(bytes);
        }
    };
    for primitive in primitives {
        match primitive {
            docx_layout::display_list::Primitive::Image(image) => collect(&image.rel_id),
            docx_layout::display_list::Primitive::Shape(shape) => {
                if let Some(reference) = shape
                    .attrs
                    .fill_paint
                    .as_ref()
                    .and_then(|paint| {
                        paint
                            .get("pictureSrc")
                            .or_else(|| paint.get("pictureRelId"))
                    })
                    .and_then(serde_json::Value::as_str)
                {
                    collect(reference);
                }
            }
            _ => {}
        }
    }
}

fn insert_pdf_picture(
    images: &mut docx_raster::ImageMap,
    collected: &mut u64,
    cap: u64,
    key: String,
    bytes: Vec<u8>,
) -> bool {
    let size = bytes.len() as u64;
    if size > docx_layout::pdf::MAX_IMAGE_BYTES {
        return false;
    }
    let Some(total) = collected.checked_add(size).filter(|total| *total <= cap) else {
        return false;
    };
    *collected = total;
    images.insert(key, bytes);
    true
}

fn collect_pdf_images(
    document: &Document,
    primitives: &[docx_layout::display_list::Primitive],
    scope: docx_raster::ImageScope<'_>,
    images: &mut docx_raster::ImageMap,
    skipped: &mut std::collections::HashSet<String>,
    collected: &mut u64,
    cap: u64,
) {
    let mut collect = |reference: &str| {
        let key = docx_raster::scoped_image_key(scope, reference);
        if images.contains_key(&key) || skipped.contains(reference) {
            return;
        }
        if let Some(bytes) = document.media_raster_bytes(reference)
            && !insert_pdf_picture(images, collected, cap, key, bytes)
        {
            skipped.insert(reference.to_owned());
        }
    };
    for primitive in primitives {
        match primitive {
            docx_layout::display_list::Primitive::Image(image) => collect(&image.rel_id),
            docx_layout::display_list::Primitive::Shape(shape) => {
                if let Some(reference) = shape
                    .attrs
                    .fill_paint
                    .as_ref()
                    .and_then(|paint| {
                        paint
                            .get("pictureSrc")
                            .or_else(|| paint.get("pictureRelId"))
                    })
                    .and_then(serde_json::Value::as_str)
                {
                    collect(reference);
                }
            }
            _ => {}
        }
    }
}

#[cfg(test)]
mod pdf_picture_tests {
    use super::*;

    fn header_key(part: &str) -> String {
        docx_raster::scoped_image_key(docx_raster::ImageScope::HeaderFooter(part), "media:0")
    }

    #[test]
    fn pdf_warning_report_writes_null_for_a_missing_page_and_name() {
        let (kind, name) = pdf_warning_kind(&docx_layout::pdf::PdfWarningKind::Other);
        let report = pdf_warning_entry_report((None, kind, name));
        assert!(matches!(report.page, Either::B(Null)));
        assert!(matches!(report.name, Either::B(Null)));
        assert_eq!(report.kind, "other");
    }

    #[test]
    fn collected_picture_copies_past_the_cap_are_skipped() {
        let mut images = docx_raster::ImageMap::new();
        let mut collected = 0u64;
        for index in 0..4 {
            let key = header_key(&format!("r{index}"));
            assert!(insert_pdf_picture(
                &mut images,
                &mut collected,
                64,
                key,
                vec![7u8; 16]
            ));
        }
        let key = header_key("r4");
        assert!(!insert_pdf_picture(
            &mut images,
            &mut collected,
            64,
            key,
            vec![7u8; 16]
        ));
        assert_eq!(collected, 64);
        assert_eq!(images.len(), 4);
    }
}

fn optional_result<T>(value: Option<T>) -> Either<T, Undefined> {
    match value {
        Some(value) => Either::A(value),
        None => Either::B(()),
    }
}

fn native_entropy() -> u64 {
    let mut bytes = [0; 8];
    if getrandom::fill(&mut bytes).is_ok() {
        return u64::from_le_bytes(bytes).max(1);
    }
    static NEXT: AtomicU64 = AtomicU64::new(1);
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos();
    let seed = (nanos as u64)
        ^ ((nanos >> 64) as u64).rotate_left(17)
        ^ u64::from(std::process::id()).rotate_left(32)
        ^ NEXT.fetch_add(1, Ordering::Relaxed);
    let seed = (seed ^ (seed >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    let seed = (seed ^ (seed >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    (seed ^ (seed >> 31)).max(1)
}

fn native_timer_ms() -> f64 {
    static START: OnceLock<Instant> = OnceLock::new();
    START.get_or_init(Instant::now).elapsed().as_secs_f64() * 1_000.0
}

fn native_clock_ms() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis() as u64
}

fn read_js_clock(env: Env) -> Option<u64> {
    let read = || -> Result<f64> {
        let date: Function<f64> = env.get_global()?.get_named_property("Date")?;
        let now: Function<(), f64> = date.get_named_property("now")?;
        now.apply(date, ())
    };
    match read() {
        Ok(ms) if ms.is_finite() && ms >= 0.0 => Some(ms as u64),
        Ok(_) => None,
        Err(_) => {
            let _ = take_pending_exception(env);
            None
        }
    }
}

struct JsClock {
    env: usize,
    thread: ThreadId,
    now: Arc<AtomicU64>,
}

impl JsClock {
    fn new(env: Env) -> Self {
        let clock = Self {
            env: env.raw() as usize,
            thread: thread::current().id(),
            now: Arc::new(AtomicU64::new(0)),
        };
        clock.refresh();
        clock
    }

    fn refresh(&self) {
        let now = if thread::current().id() == self.thread {
            read_js_clock(Env::from_raw(self.env as napi::sys::napi_env))
        } else {
            None
        };
        self.now
            .store(now.unwrap_or_else(native_clock_ms), Ordering::Relaxed);
    }

    fn host(&self) -> Host {
        let now = Arc::clone(&self.now);
        Host::new(
            Arc::new(move || now.load(Ordering::Relaxed)),
            Arc::new(native_entropy),
            Arc::new(native_timer_ms),
        )
    }
}

fn throw_nesting_depth(env: &Env, message: String) -> Error {
    let result = (|| -> Result<()> {
        let mut exception = env.create_error(Error::from_reason(message.clone()))?;
        exception.set_named_property("code", "nestingDepth")?;
        env.throw(exception)
    })();
    match result {
        Ok(()) => Error::new(Status::PendingException, message),
        Err(error) => error,
    }
}

fn map_error(env: Env, error: EngineError) -> Error {
    if error.kind == EngineErrorKind::Message
        && docx_parse::nesting::nesting_depth_part(&error.message).is_some()
    {
        return throw_nesting_depth(&env, error.message);
    }
    let result = (|| -> Result<()> {
        match error.kind {
            EngineErrorKind::Message => env.throw(&error.message),
            EngineErrorKind::PeerMetadata { code } => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "PeerMetadataError")?;
                exception.set_named_property("code", code)?;
                env.throw(exception)
            }
            EngineErrorKind::SuggestedFormattingOverContainer => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "SuggestedFormattingOverContainerError")?;
                exception.set_named_property("code", "suggested-formatting-over-container")?;
                env.throw(exception)
            }
            EngineErrorKind::TableUnavailable => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "TableUnavailableError")?;
                exception.set_named_property("code", "table-unavailable")?;
                env.throw(exception)
            }
            EngineErrorKind::CellHasNoStory => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "CellHasNoStoryError")?;
                exception.set_named_property("code", "cell-has-no-story")?;
                env.throw(exception)
            }
            EngineErrorKind::LockedContent => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "LockedContentError")?;
                exception.set_named_property("code", "locked-target")?;
                env.throw(exception)
            }
            EngineErrorKind::TableConversionRefused { reason } => {
                let mut exception = env.create_error(Error::from_reason(error.message.clone()))?;
                exception.set_named_property("name", "TableConversionRefusedError")?;
                exception.set_named_property("code", "table-conversion-refused")?;
                exception.set_named_property("reason", reason)?;
                env.throw(exception)
            }
        }
    })();
    match result {
        Ok(()) => Error::new(Status::PendingException, error.message),
        Err(error) => error,
    }
}

fn borrow_error(env: Env) -> Error {
    throw_error(
        &env,
        "recursive use of an object detected which would lead to unsafe aliasing in rust",
    )
}

type UpdateCallback = FunctionRef<FnArgs<(Uint8Array, u32)>, ()>;
type UpdateQueue = Rc<RefCell<VecDeque<(Vec<u8>, bool)>>>;

struct UpdateObserver {
    _subscription: docx_engine::UpdateSubscription,
    callback: Rc<UpdateCallback>,
    env: Env,
    pending: UpdateQueue,
}

struct PendingUpdate {
    callback: Rc<UpdateCallback>,
    env: Env,
    bytes: Vec<u8>,
    remote: bool,
}

fn take_pending_exception(env: Env) -> Option<napi::sys::napi_value> {
    let mut pending = false;
    let status = unsafe { napi::sys::napi_is_exception_pending(env.raw(), &mut pending) };
    if status != napi::sys::Status::napi_ok || !pending {
        return None;
    }
    let mut exception = std::ptr::null_mut();
    let status = unsafe { napi::sys::napi_get_and_clear_last_exception(env.raw(), &mut exception) };
    if status == napi::sys::Status::napi_ok && !exception.is_null() {
        Some(exception)
    } else {
        None
    }
}

fn is_panic_exception(env: Env, exception: napi::sys::napi_value) -> bool {
    let mut code = std::ptr::null_mut();
    let mut expected = std::ptr::null_mut();
    let mut equal = false;
    // SAFETY: the values belong to the handle scope of the call running on this thread.
    unsafe {
        napi::sys::napi_get_named_property(env.raw(), exception, c"code".as_ptr(), &mut code)
            == napi::sys::Status::napi_ok
            && napi::sys::napi_create_string_utf8(
                env.raw(),
                c"GenericFailure".as_ptr(),
                14,
                &mut expected,
            ) == napi::sys::Status::napi_ok
            && napi::sys::napi_strict_equals(env.raw(), code, expected, &mut equal)
                == napi::sys::Status::napi_ok
            && equal
    }
}

/// The error an outer call fails with after an update observer made its object fail: the panic
/// if the observer let it through, else the object's failure.
fn trap_exception(
    env: Env,
    thrown: Option<napi::sys::napi_value>,
    failure: &str,
) -> Option<napi::sys::napi_value> {
    if let Some(exception) = thrown.filter(|exception| is_panic_exception(env, *exception)) {
        return Some(exception);
    }
    let _ = take_pending_exception(env);
    let _ = throw_error(&env, failure);
    take_pending_exception(env)
}

struct DeliveringUpdates<'a> {
    running: &'a Cell<bool>,
    env: Env,
    exception: Option<napi::sys::napi_value>,
}

impl Drop for DeliveringUpdates<'_> {
    fn drop(&mut self) {
        self.running.set(false);
        if let Some(exception) = self.exception {
            unsafe { napi::sys::napi_throw(self.env.raw(), exception) };
        }
    }
}

struct UpdateDelivery<'a>(&'a EditSession);

impl Drop for UpdateDelivery<'_> {
    fn drop(&mut self) {
        if !std::thread::panicking() {
            self.0.deliver_updates();
        }
    }
}

struct DocumentGuard<'a, T> {
    core: T,
    _delivery: UpdateDelivery<'a>,
}

impl<T: Deref<Target = Document>> Deref for DocumentGuard<'_, T> {
    type Target = Document;

    fn deref(&self) -> &Self::Target {
        &self.core
    }
}

impl<T: DerefMut<Target = Document>> DerefMut for DocumentGuard<'_, T> {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.core
    }
}

#[napi(js_name = "EditSession")]
pub struct EditSession {
    update_observer: RefCell<Option<UpdateObserver>>,
    delivering: Cell<bool>,
    core: RefCell<Option<Document>>,
    clock: JsClock,
    failure: Failure,
    #[cfg(feature = "test-hooks")]
    panic_png: Cell<bool>,
}

impl EditSession {
    fn document(&self, env: Env) -> Result<DocumentGuard<'_, Ref<'_, Document>>> {
        enter_object(&self.failure, env)?;
        self.clock.refresh();
        self.document_unclocked(env)
    }

    fn document_unclocked(&self, env: Env) -> Result<DocumentGuard<'_, Ref<'_, Document>>> {
        enter_object(&self.failure, env)?;
        let core = self.core.try_borrow().map_err(|_| borrow_error(env))?;
        let core = Ref::filter_map(core, Option::as_ref)
            .map_err(|_| throw_error(&env, "EditSession was freed"))?;
        Ok(DocumentGuard {
            core,
            _delivery: UpdateDelivery(self),
        })
    }

    fn document_mut(&self, env: Env) -> Result<DocumentGuard<'_, RefMut<'_, Document>>> {
        enter_object(&self.failure, env)?;
        self.clock.refresh();
        self.document_mut_unclocked(env)
    }

    fn document_mut_unclocked(&self, env: Env) -> Result<DocumentGuard<'_, RefMut<'_, Document>>> {
        enter_object(&self.failure, env)?;
        Ok(DocumentGuard {
            core: self.borrow_document_mut(env)?,
            _delivery: UpdateDelivery(self),
        })
    }

    fn borrow_document_mut(&self, env: Env) -> Result<RefMut<'_, Document>> {
        let core = self.core.try_borrow_mut().map_err(|_| borrow_error(env))?;
        RefMut::filter_map(core, Option::as_mut)
            .map_err(|_| throw_error(&env, "EditSession was freed"))
    }

    fn render_png_target_page(
        &self,
        env: Env,
        display_list_json: String,
        target_json: String,
        options_json: String,
    ) -> Result<(docx_raster::RenderedPage, Vec<SkippedEffect>)> {
        let document = self.document(env)?;
        #[cfg(feature = "test-hooks")]
        if self.panic_png.replace(false) {
            panic!("renderPngTarget");
        }
        let (page, scale) = png_request(&target_json, &options_json)
            .map_err(|message| throw_error(&env, &message))?;
        let value: serde_json::Value = serde_json::from_str(&display_list_json)
            .map_err(|error| throw_error(&env, &format!("png-invalid: {error}")))?;
        let chains: std::collections::HashMap<String, Vec<u32>> = match value.get("fontChains") {
            Some(chains) => serde_json::from_value(chains.clone())
                .map_err(|error| throw_error(&env, &format!("png-invalid: {error}")))?,
            None => std::collections::HashMap::new(),
        };
        let list: docx_layout::display_list::DisplayList = serde_json::from_value(value)
            .map_err(|error| throw_error(&env, &format!("png-invalid: {error}")))?;
        let display_page = list
            .pages
            .get(page)
            .filter(|page| !page.unbuilt)
            .ok_or_else(|| throw_error(&env, "png-invalid: page is unavailable"))?;
        let dimension = |number: &serde_json::Number| -> Result<u32> {
            let value = number
                .as_f64()
                .filter(|value| value.is_finite() && *value > 0.0)
                .ok_or_else(|| {
                    throw_error(&env, "png-invalid: page dimensions must be positive")
                })?;
            let scaled = (value * scale).ceil();
            if !scaled.is_finite() || scaled > f64::from(docx_raster::MAX_PAGE_DIM) {
                return Err(throw_error(
                    &env,
                    "png-too-large: page exceeds the dimension limit",
                ));
            }
            Ok(scaled.max(1.0) as u32)
        };
        let width = dimension(&display_page.width)?;
        let height = dimension(&display_page.height)?;
        if u64::from(width) * u64::from(height) > docx_raster::MAX_PAGE_PIXELS {
            return Err(throw_error(
                &env,
                "png-too-large: page exceeds the pixel limit",
            ));
        }
        let chains = chains
            .into_iter()
            .map(|(key, ids)| {
                (
                    key,
                    ids.into_iter().map(ooxml_text::FontId::from_u32).collect(),
                )
            })
            .collect();
        let mut images = docx_raster::ImageMap::new();
        collect_png_images(
            &document,
            &display_page.primitives,
            docx_raster::ImageScope::Body,
            &mut images,
        );
        for region in [&display_page.header, &display_page.footer]
            .into_iter()
            .flatten()
        {
            collect_png_images(
                &document,
                &region.primitives,
                docx_raster::ImageScope::HeaderFooter(&region.r_id),
                &mut images,
            );
        }
        for area in &display_page.note_areas {
            let kind = if area.kind.as_deref() == Some("endnote") {
                docx_raster::NoteKind::Endnote
            } else {
                docx_raster::NoteKind::Footnote
            };
            let scope = docx_raster::ImageScope::Notes(kind);
            collect_png_images(&document, &area.separator_primitives, scope, &mut images);
            collect_png_images(&document, &area.primitives, scope, &mut images);
        }
        let rendered = document
            .with_measure_fonts_ref(|fonts| {
                let resources = docx_raster::RenderResources::new(fonts, &chains, &images);
                docx_raster::render_page_cached_scaled(
                    &list,
                    page,
                    &resources,
                    &mut docx_raster::GlyphCache::default(),
                    &mut docx_raster::ImageCache::default(),
                    scale as f32,
                )
            })
            .map_err(|error| {
                let prefix = if error.contains("unknown FontId")
                    || error.starts_with("missing font chain")
                    || (error.starts_with("font chain") && error.contains("empty"))
                {
                    "png-font-unavailable:"
                } else if error.contains("past the") || error.contains("budget") {
                    "png-too-large:"
                } else {
                    "png-invalid:"
                };
                throw_error(&env, &format!("{prefix} {error}"))
            })?;
        let missing: Vec<PrimitiveAt> = rendered
            .skipped_pictures
            .iter()
            .map(|picture| picture.at)
            .collect();
        let effects =
            skipped_effects::skipped_effects(display_page, &missing, &skipped_effects::NATIVE);
        Ok((rendered, effects))
    }

    fn export_pdf_report(
        &self,
        env: Env,
        display_list_json: String,
        options_json: String,
    ) -> Result<PdfExportReport> {
        let document = self.document(env)?;
        let request = pdf_request(&options_json).map_err(|message| throw_error(&env, &message))?;
        let value: serde_json::Value = serde_json::from_str(&display_list_json)
            .map_err(|error| throw_error(&env, &format!("pdf-invalid: {error}")))?;
        let chains: std::collections::HashMap<String, Vec<u32>> = match value.get("fontChains") {
            Some(chains) => serde_json::from_value(chains.clone())
                .map_err(|error| throw_error(&env, &format!("pdf-invalid: {error}")))?,
            None => std::collections::HashMap::new(),
        };
        let list: docx_layout::display_list::DisplayList = serde_json::from_value(value)
            .map_err(|error| throw_error(&env, &format!("pdf-invalid: {error}")))?;
        if list.pages.is_empty() {
            return Err(throw_error(&env, "pdf-invalid: document has no pages"));
        }
        let selected: Vec<u32> = match &request.pages {
            None => (0..list.pages.len() as u32).collect(),
            Some(pages) => {
                if pages.is_empty() {
                    return Err(throw_error(
                        &env,
                        "pdf-invalid: PDF page selection must contain at least one page",
                    ));
                }
                let mut selected: Vec<u32> = pages.clone();
                selected.sort_unstable();
                selected.dedup();
                selected
            }
        };
        for &index in &selected {
            let Some(page) = list.pages.get(index as usize) else {
                return Err(throw_error(
                    &env,
                    &format!(
                        "pdf-invalid: page {index} is out of range for {} pages",
                        list.pages.len()
                    ),
                ));
            };
            if page.unbuilt {
                return Err(throw_error(
                    &env,
                    &format!("pdf-invalid: page {index} is not laid out: page is unavailable"),
                ));
            }
            for (name, number) in [("width", &page.width), ("height", &page.height)] {
                if !number
                    .as_f64()
                    .is_some_and(|value| value.is_finite() && value > 0.0)
                {
                    return Err(throw_error(
                        &env,
                        &format!("pdf-invalid: page {index} has an invalid {name}"),
                    ));
                }
            }
        }
        let navigation = document.pdf_navigation(&list, &selected);
        let chains: docx_layout::text_placement::FontChains = chains
            .into_iter()
            .map(|(key, ids)| {
                (
                    key,
                    ids.into_iter().map(ooxml_text::FontId::from_u32).collect(),
                )
            })
            .collect();
        let mut images = docx_raster::ImageMap::new();
        let mut skipped = std::collections::HashSet::new();
        let mut collected = 0u64;
        let cap = docx_layout::pdf::MAX_IMAGE_CACHE_BYTES;
        for &index in &selected {
            let display_page = &list.pages[index as usize];
            collect_pdf_images(
                &document,
                &display_page.primitives,
                docx_raster::ImageScope::Body,
                &mut images,
                &mut skipped,
                &mut collected,
                cap,
            );
            for region in [&display_page.header, &display_page.footer]
                .into_iter()
                .flatten()
            {
                collect_pdf_images(
                    &document,
                    &region.primitives,
                    docx_raster::ImageScope::HeaderFooter(&region.r_id),
                    &mut images,
                    &mut skipped,
                    &mut collected,
                    cap,
                );
            }
            for area in &display_page.note_areas {
                let kind = if area.kind.as_deref() == Some("endnote") {
                    docx_raster::NoteKind::Endnote
                } else {
                    docx_raster::NoteKind::Footnote
                };
                let scope = docx_raster::ImageScope::Notes(kind);
                collect_pdf_images(
                    &document,
                    &area.separator_primitives,
                    scope,
                    &mut images,
                    &mut skipped,
                    &mut collected,
                    cap,
                );
                collect_pdf_images(
                    &document,
                    &area.primitives,
                    scope,
                    &mut images,
                    &mut skipped,
                    &mut collected,
                    cap,
                );
            }
        }
        let mut raster = docx_raster::PdfPictureRaster::new();
        let raster_ref: &mut dyn docx_layout::pdf::PictureRaster = &mut raster;
        let language = document.pdf_language();
        let painted = document.with_measure_fonts_ref(|fonts| {
            let mut painter =
                docx_layout::pdf::PdfPainter::new(language, Some(&images), Some(raster_ref));
            painter.set_navigation(navigation);
            if !request.tagged {
                painter = painter.untagged();
            }
            for &index in &selected {
                painter.paint_page(&list.pages[index as usize], index, fonts, &chains)?;
            }
            std::result::Result::Ok(painter.finish())
        });
        let (mut pdf_document, warnings) = painted.map_err(|error| throw_pdf_error(&env, error))?;
        if request.title.is_some() || request.author.is_some() {
            pdf_document.metadata = Some(ooxml_pdf::Metadata {
                title: request.title.clone(),
                author: request.author.clone(),
                subject: None,
                keywords: None,
                creator: None,
                creation_date: None,
            });
        }
        let write_options =
            ooxml_pdf::WriteOptions::default().max_memory(docx_layout::pdf::MAX_WRITER_MEMORY);
        let write_options = match request.max_bytes {
            Some(limit) => write_options.max_bytes(limit),
            None => write_options,
        };
        let output = ooxml_pdf::write(&pdf_document, &write_options)
            .map_err(|error| throw_pdf_write_error(&env, error))?;
        let mut entries: Vec<(Option<u32>, &'static str, Option<String>)> = warnings
            .iter()
            .map(|warning| {
                let (kind, name) = pdf_warning_kind(&warning.kind);
                (warning.page, kind, name)
            })
            .collect();
        // the writer has no word on these, of which there may be one for each picture
        let missing_text = docx_layout::pdf::pdf_warning_kind_name(
            &docx_layout::pdf::PdfWarningKind::AltTextMissing,
        );
        let missing: Vec<_> = entries
            .extract_if(.., |(_, kind, _)| *kind == missing_text)
            .collect();
        for warning in output.warnings {
            let (kind, name) =
                pdf_warning_kind(&docx_layout::pdf::PdfWarningKind::from_writer(warning.kind));
            let page = warning
                .page
                .and_then(|index| selected.get(index as usize))
                .copied();
            let entry = (page, kind, name);
            if !entries.contains(&entry) {
                entries.push(entry);
            }
        }
        entries.extend(missing);
        let reports: Vec<PdfWarningReport> =
            entries.into_iter().map(pdf_warning_entry_report).collect();
        Ok(PdfExportReport {
            bytes: Buffer::from(output.bytes),
            warnings: reports,
        })
    }

    fn clear_observer(&self, env: Env) -> Result<()> {
        let observer = self
            .update_observer
            .try_borrow_mut()
            .map_err(|_| borrow_error(env))?
            .take();
        drop(observer);
        Ok(())
    }

    fn next_update(&self) -> Option<PendingUpdate> {
        let observer = self.update_observer.try_borrow().ok()?;
        let observer = observer.as_ref()?;
        let (bytes, remote) = observer.pending.try_borrow_mut().ok()?.pop_front()?;
        Some(PendingUpdate {
            callback: Rc::clone(&observer.callback),
            env: observer.env,
            bytes,
            remote,
        })
    }

    fn deliver_updates(&self) {
        if self.delivering.get() || self.failure.borrow().is_some() {
            return;
        }
        let Ok(core) = self.core.try_borrow_mut() else {
            return;
        };
        if core.is_none() {
            return;
        }
        drop(core);
        let Some(update) = self.next_update() else {
            return;
        };
        self.delivering.set(true);
        let mut delivery = DeliveringUpdates {
            running: &self.delivering,
            env: update.env,
            exception: take_pending_exception(update.env),
        };
        let mut next = Some(update);
        while let Some(update) = next {
            let PendingUpdate {
                callback,
                env,
                bytes,
                remote,
            } = update;
            let _ = (|| -> Result<()> {
                let bytes = byte_result(env, bytes)?;
                callback
                    .borrow_back(&env)?
                    .apply(Null, (bytes, u32::from(remote)).into())
            })();
            let thrown = take_pending_exception(env);
            let failure = self.failure.borrow().clone();
            if let Some(failure) = failure {
                delivery.exception = trap_exception(env, thrown, &failure);
                return;
            }
            next = self.next_update();
        }
    }
}

#[cfg(feature = "test-hooks")]
#[napi]
impl EditSession {
    #[napi(catch_unwind, js_name = "panicNextPngForTest")]
    pub fn panic_next_png_for_test(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        let _document = self.document(env)?;
        self.panic_png.set(true);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "panicForTest")]
    pub fn panic_for_test(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        let _document = self.document(env)?;
        panic!("panicForTest");
    }

    #[napi(catch_unwind, js_name = "panicAfterInsertForTest")]
    pub fn panic_after_insert_for_test(
        &self,
        env: Env,
        story: String,
        para_id: String,
        text: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        let document = self.document(env)?;
        document
            .insert_text(&story, &para_id, 0, &text, None, None)
            .map_err(|error| map_error(env, error))?;
        panic!("panicAfterInsertForTest");
    }
}

#[napi]
impl EditSession {
    #[napi(catch_unwind, js_name = "free")]
    pub fn free(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env);
        let mut core = self.core.try_borrow_mut().map_err(|_| borrow_error(env))?;
        self.clear_observer(env)?;
        drop(core.take());
        Ok(())
    }

    #[napi(catch_unwind, js_name = "register_measure_font")]
    pub fn register_measure_font(&self, env: Env, bytes: Uint8Array) -> Result<u32> {
        let _call = EngineCall::new(env);
        let document = self.document_unclocked(env)?;
        let bytes = host_font::decode(&bytes, MAX_FONT_BYTES);
        document
            .register_measure_font(bytes)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "update_measure_font_outlines")]
    pub fn update_measure_font_outlines(
        &self,
        env: Env,
        font_id: u32,
        bytes: Uint8Array,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .update_measure_font_outlines(font_id, &bytes)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "decode_font")]
    pub fn decode_font(&self, env: Env, bytes: Uint8Array) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .decode_font(&bytes)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "take_base_latin_miss")]
    pub fn take_base_latin_miss(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.take_base_latin_miss())
    }

    #[napi(catch_unwind, js_name = "register_substitute_measure_font")]
    pub fn register_substitute_measure_font(
        &self,
        env: Env,
        base: u32,
        requested_family: String,
    ) -> Result<u32> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .register_substitute_measure_font(base, &requested_family)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "clear_measure_fonts")]
    pub fn clear_measure_fonts(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.clear_measure_fonts();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "measure_paragraph_json")]
    pub fn measure_paragraph_json(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .measure_paragraph_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_json")]
    pub fn layout_document_json(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_font_requirements_json")]
    pub fn layout_font_requirements_json(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_font_requirements_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_with_regions_json")]
    pub fn layout_document_with_regions_json(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_with_regions_retained_json")]
    pub fn layout_document_with_regions_retained_json(
        &self,
        env: Env,
        input: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_retained_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_with_regions_retained_meta")]
    pub fn layout_document_with_regions_retained_meta(
        &self,
        env: Env,
        input: String,
    ) -> Result<RetainedLayoutMeta> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_retained_meta(&input)
            .map_err(|error| map_error(env, error))
            .map(|inner| RetainedLayoutMeta {
                inner: Some(inner),
                failure: RefCell::new(None),
            })
    }

    #[napi(catch_unwind, js_name = "retained_layout_json")]
    pub fn retained_layout_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .retained_layout_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_with_regions_retained")]
    pub fn layout_document_with_regions_retained(&self, env: Env, input: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_retained(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "layout_document_with_regions_after_edit")]
    pub fn layout_document_with_regions_after_edit(&self, env: Env, input: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_after_edit(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "retained_headers_footers_json")]
    pub fn retained_headers_footers_json(&self, env: Env) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .retained_headers_footers_json()
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(
        catch_unwind,
        js_name = "layout_document_with_regions_prefix_retained_json"
    )]
    pub fn layout_document_with_regions_prefix_retained_json(
        &self,
        env: Env,
        input: String,
        pages: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_prefix_retained_json(&input, pages)
            .map_err(|error| map_error(env, error))
    }

    #[napi(
        catch_unwind,
        js_name = "layout_document_with_regions_exact_prefix_retained"
    )]
    pub fn layout_document_with_regions_exact_prefix_retained(
        &self,
        env: Env,
        input: String,
        pages: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .layout_document_with_regions_exact_prefix_retained(&input, pages)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "begin_region_layout")]
    pub fn begin_region_layout(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .begin_region_layout(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resume_region_layout")]
    pub fn resume_region_layout(&self, env: Env, blocks: u32) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resume_region_layout(blocks)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "retained_kernel_inputs_json")]
    pub fn retained_kernel_inputs_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .retained_kernel_inputs_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "reset_frame_base")]
    pub fn reset_frame_base(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.reset_frame_base();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "build_display_list_json")]
    pub fn build_display_list_json(&self, env: Env, input: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .build_display_list_json(&input)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "renderPngTarget")]
    pub fn render_png_target(
        &self,
        env: Env,
        display_list_json: String,
        target_json: String,
        options_json: String,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.render_png_target_page(env, display_list_json, target_json, options_json)
            .and_then(|(page, _)| byte_result(env, page.bytes))
    }

    #[napi(catch_unwind, js_name = "exportPdf")]
    pub fn export_pdf(
        &self,
        env: Env,
        display_list_json: String,
        options_json: String,
    ) -> Result<PdfExportReport> {
        let _call = EngineCall::new(env);
        self.export_pdf_report(env, display_list_json, options_json)
    }

    #[napi(catch_unwind, js_name = "renderPngTargetReport")]
    pub fn render_png_target_report(
        &self,
        env: Env,
        display_list_json: String,
        target_json: String,
        options_json: String,
    ) -> Result<PngTargetReport> {
        let _call = EngineCall::new(env);
        let (page, effects) =
            self.render_png_target_page(env, display_list_json, target_json, options_json)?;
        Ok(PngTargetReport {
            png: byte_result(env, page.bytes)?,
            pictures: page
                .skipped_pictures
                .into_iter()
                .map(|picture| PngPictureReport {
                    id: picture.id,
                    reason: picture.reason.as_str().to_owned(),
                    limit: picture.limit.map(|limit| limit as f64),
                    actual: picture.actual.map(|actual| actual as f64),
                    unit: picture.unit.map(str::to_owned),
                })
                .collect(),
            skipped_effects: effect_names(effects),
        })
    }

    #[napi(catch_unwind, js_name = "build_display_list_frame")]
    pub fn build_display_list_frame(
        &self,
        env: Env,
        input: String,
        expected_frame_epoch: f64,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .build_display_list_frame(&input, expected_frame_epoch)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "set_display_window")]
    pub fn set_display_window(&self, env: Env, start: u32, end: u32) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_display_window(start, end);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "set_display_retain_built_pages")]
    pub fn set_display_retain_built_pages(&self, env: Env, retain: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_display_retain_built_pages(retain);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "set_local_lowering")]
    pub fn set_local_lowering(&self, env: Env, enabled: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_local_lowering(enabled);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "set_direct_batches")]
    pub fn set_direct_batches(&self, env: Env, enabled: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_direct_batches(enabled);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "direct_batches_applied")]
    pub fn direct_batches_applied(&self, env: Env) -> Result<f64> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.direct_batches_applied())
    }

    #[napi(catch_unwind, js_name = "set_windowed_incremental_builds")]
    pub fn set_windowed_incremental_builds(&self, env: Env, enabled: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_windowed_incremental_builds(enabled);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "build_display_pages_frame")]
    pub fn build_display_pages_frame(
        &self,
        env: Env,
        pages: Uint32Array,
        expected_frame_epoch: f64,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .build_display_pages_frame(pages.to_vec(), expected_frame_epoch)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "page_texts_json")]
    pub fn page_texts_json(&self, env: Env, pages: Uint32Array) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .page_texts_json(pages.to_vec())
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "release_display_pages_frame")]
    pub fn release_display_pages_frame(
        &self,
        env: Env,
        pages: Uint32Array,
        expected_frame_epoch: f64,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .release_display_pages_frame(pages.to_vec(), expected_frame_epoch)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "resident_caret_snapshot_json")]
    pub fn resident_caret_snapshot_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resident_caret_snapshot_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_input")]
    pub fn apply_input(
        &self,
        env: Env,
        text: String,
        expected_frame_epoch: f64,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_input(&text, expected_frame_epoch)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "apply_input_profiled")]
    pub fn apply_input_profiled(
        &self,
        env: Env,
        text: String,
        expected_frame_epoch: f64,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_input_profiled(&text, expected_frame_epoch)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "apply_delete")]
    pub fn apply_delete(
        &self,
        env: Env,
        direction: String,
        expected_frame_epoch: f64,
        count: u32,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_delete(&direction, expected_frame_epoch, count)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "resident_deleted_units")]
    pub fn resident_deleted_units(&self, env: Env) -> Result<u32> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.resident_deleted_units())
    }

    #[napi(catch_unwind, js_name = "apply_delete_profiled")]
    pub fn apply_delete_profiled(
        &self,
        env: Env,
        direction: String,
        expected_frame_epoch: f64,
        count: u32,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_delete_profiled(&direction, expected_frame_epoch, count)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "apply_input_profile_json")]
    pub fn apply_input_profile_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.apply_input_profile_json())
    }

    /// The kinds of effect the web canvas backend leaves off resident display
    /// page `page_index`, as bits in `skippedEffectKinds()` order, the first
    /// kind the lowest bit. `unavailable` holds `(region, area, index)` triples
    /// for the pictures it could not draw: region 0 body, 1 header, 2 footer,
    /// 3 note separator, 4 note, with `area` the note area's index.
    #[napi(catch_unwind, js_name = "canvasSkippedEffects")]
    pub fn canvas_skipped_effects(
        &self,
        env: Env,
        page_index: u32,
        unavailable: Uint32Array,
    ) -> Result<u32> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_canvas_skipped_effects(page_index, &unavailable)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_hit_test_regions_json")]
    pub fn display_hit_test_regions_json(
        &self,
        env: Env,
        page_index: u32,
        x: f64,
        y: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_hit_test_regions_json(page_index, x, y)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_vertical_move_json")]
    pub fn display_vertical_move_json(
        &self,
        env: Env,
        position: f64,
        direction: String,
        goal_x: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_vertical_move_json(position, &direction, goal_x)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_range_rects_json")]
    pub fn display_range_rects_json(&self, env: Env, from: f64, to: f64) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_range_rects_json(from, to)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_range_rects_on_pages_json")]
    pub fn display_range_rects_on_pages_json(
        &self,
        env: Env,
        from: f64,
        to: f64,
        first_page: f64,
        last_page: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_range_rects_on_pages_json(from, to, first_page, last_page)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_range_rects_region_json")]
    pub fn display_range_rects_region_json(
        &self,
        env: Env,
        region: String,
        part_id: String,
        from: f64,
        to: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .display_range_rects_region_json(&region, &part_id, from, to)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "display_range_rects_batch")]
    pub fn display_range_rects_batch(
        &self,
        env: Env,
        region: String,
        part_id: String,
        ranges: Float64Array,
    ) -> Result<Float64Array> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .display_range_rects_batch(&region, &part_id, ranges.to_vec())
            .map_err(|error| map_error(env, error))
            .map(Float64Array::new)
    }

    #[napi(catch_unwind, js_name = "outline_glyph_json")]
    pub fn outline_glyph_json(
        &self,
        env: Env,
        font_id: u32,
        glyph_id: u32,
        synthetic_bold: Option<bool>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .outline_glyph_json_with_weight(font_id, glyph_id, synthetic_bold.unwrap_or(false))
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "echo_faces_json")]
    pub fn echo_faces_json(
        &self,
        env: Env,
        position: f64,
        alphabet: String,
        line_start: f64,
        line_end: f64,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        Ok(optional_result(self.document(env)?.echo_faces_json(
            position, &alphabet, line_start, line_end,
        )))
    }

    #[napi(catch_unwind, js_name = "echo_glyph_set_json")]
    pub fn echo_glyph_set_json(
        &self,
        env: Env,
        font_id: u32,
        size: f64,
        kern: bool,
        alphabet: String,
        language: Option<String>,
        known: Option<u32>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .echo_glyph_set_json(
                font_id,
                size as f32,
                kern,
                language.as_deref(),
                &alphabet,
                known.unwrap_or(0) as usize,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "accept_change")]
    pub fn accept_change(&self, env: Env, target_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .accept_change(&target_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "add_comment")]
    pub fn add_comment(
        &self,
        env: Env,
        ranges_json: String,
        author: String,
        date: String,
        body_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .add_comment(&ranges_json, &author, &date, &body_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "add_undo_boundary")]
    pub fn add_undo_boundary(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.add_undo_boundary();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "apply_edits_json")]
    pub fn apply_edits_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_edits_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "replace_places_json")]
    pub fn replace_places_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .replace_places_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_host_update")]
    pub fn apply_host_update(&self, env: Env, update: Uint8Array) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .apply_host_update(&update)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_local_update")]
    pub fn apply_local_update(&self, env: Env, update: Uint8Array) -> Result<()> {
        let _call = EngineCall::new(env);
        let update = update.to_vec();
        self.document(env)?
            .apply_local_update(&update)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "apply_local_update_with_provenance")]
    pub fn apply_local_update_with_provenance(
        &self,
        env: Env,
        update: Uint8Array,
        sidecar: Uint8Array,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        let update = update.to_vec();
        let sidecar = sidecar.to_vec();
        self.document(env)?
            .apply_local_update_with_provenance(&update, &sidecar)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_paragraph_style")]
    pub fn apply_paragraph_style(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        style_id: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_paragraph_style(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &style_id,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_raw_ops")]
    pub fn apply_raw_ops(&self, env: Env, story: String, ops_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_raw_ops(&story, &ops_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_seed_raw_ops")]
    pub fn apply_seed_raw_ops(&self, env: Env, story: String, ops_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .apply_seed_raw_ops(&story, &ops_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(
        catch_unwind,
        js_name = "apply_update_chunks",
        ts_args_type = "updates: Array<any>"
    )]
    pub fn apply_update_chunks(&self, env: Env, updates: Array<'_>) -> Result<()> {
        let _call = EngineCall::new(env);
        let core = self.document_unclocked(env)?;
        let mut chunks = Vec::with_capacity(updates.len() as usize);
        for index in 0..updates.len() {
            let bytes = updates
                .get::<Uint8ArraySlice<'_>>(index)
                .map_err(|_| {
                    map_error(
                        env,
                        EngineError::message("sync updates must be Uint8Arrays"),
                    )
                })?
                .ok_or_else(|| {
                    map_error(
                        env,
                        EngineError::message("sync updates must be Uint8Arrays"),
                    )
                })?;
            chunks.push(bytes.to_vec());
        }
        core.apply_update_chunks(&chunks)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_update")]
    pub fn apply_update(&self, env: Env, update: Uint8Array) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .apply_update(&update)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "apply_update_with_inference")]
    pub fn apply_update_with_inference(&self, env: Env, update: Uint8Array) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .apply_update_with_inference(&update)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "begin_opening")]
    pub fn begin_opening(&self, env: Env, generation: Option<String>) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.begin_opening(generation);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "begin_shared_reads")]
    pub fn begin_shared_reads(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.begin_shared_reads();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "bootstrap_peer")]
    pub fn bootstrap_peer(
        &self,
        env: Env,
        state: Uint8Array,
        metadata: Uint8Array,
        source: Option<Uint8Array>,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .bootstrap_peer(&state, &metadata, source.map(|bytes| bytes.to_vec()))
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "bootstrap_peer_with_provenance")]
    pub fn bootstrap_peer_with_provenance(
        &self,
        env: Env,
        state: Uint8Array,
        metadata: Uint8Array,
        source: Option<Uint8Array>,
        sidecar: Uint8Array,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .bootstrap_peer_with_provenance(
                &state,
                &metadata,
                source.map(|bytes| bytes.to_vec()),
                &sidecar,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "can_redo")]
    pub fn can_redo(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.can_redo())
    }

    #[napi(catch_unwind, js_name = "can_undo")]
    pub fn can_undo(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.can_undo())
    }

    #[napi(catch_unwind, js_name = "cell_selection")]
    pub fn cell_selection(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .cell_selection()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "clear_cell_selection")]
    pub fn clear_cell_selection(&self, env: Env) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        Ok(optional_result(self.document(env)?.clear_cell_selection()))
    }

    #[napi(catch_unwind, js_name = "clear_content_control_value")]
    pub fn clear_content_control_value(&self, env: Env, embed_id: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .clear_content_control_value(&embed_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "clear_formatting")]
    pub fn clear_formatting(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .clear_formatting(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "clear_undo_input_time")]
    pub fn clear_undo_input_time(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.clear_undo_input_time();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "clear_update_event_observation")]
    pub fn clear_update_event_observation(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env);
        self.borrow_document_mut(env)?
            .clear_update_event_observation();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "client_id")]
    pub fn client_id(&self, env: Env) -> Result<f64> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.client_id())
    }

    #[napi(catch_unwind, js_name = "comment_text_target_json")]
    pub fn comment_text_target_json(
        &self,
        env: Env,
        target_json: String,
        comment_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .comment_text_target_json(&target_json, &comment_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "compare_docx_json")]
    pub fn compare_docx_json(
        &self,
        env: Env,
        original: Uint8Array,
        revised: Uint8Array,
        options: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .compare_docx_json(&original, &revised, &options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "content_control_targets_json")]
    pub fn content_control_targets_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .content_control_targets_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "create_story")]
    pub fn create_story(
        &self,
        env: Env,
        story_id: String,
        initial_text: String,
        p_style: String,
        alignment: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .create_story(&story_id, &initial_text, &p_style, &alignment)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "delete_column")]
    pub fn delete_column(&self, env: Env, range_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .delete_column(&range_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "delete_range")]
    pub fn delete_range(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .delete_range(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "delete_row")]
    pub fn delete_row(
        &self,
        env: Env,
        range_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .delete_row(&range_json, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "delete_story")]
    pub fn delete_story(&self, env: Env, story_id: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .delete_story(&story_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "delete_table")]
    pub fn delete_table(
        &self,
        env: Env,
        table_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .delete_table(&table_json, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "document_properties_json")]
    pub fn document_properties_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.document_properties_json())
    }

    #[napi(catch_unwind, js_name = "drain_update_event")]
    pub fn drain_update_event(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        byte_result(env, self.document(env)?.drain_update_event())
    }

    #[napi(catch_unwind, js_name = "edit_text_resident")]
    pub fn edit_text_resident(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        text: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .edit_text_resident(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                text,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "edit_text_resident_marked")]
    #[allow(clippy::too_many_arguments)]
    pub fn edit_text_resident_marked(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        text: String,
        delta_json: String,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .edit_text_resident_marked(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &text,
                &delta_json,
            )
            .map(optional_result)
            .map_err(|error| map_error(env, error))
    }

    #[napi(
        catch_unwind,
        js_name = "encode_diff_chunks",
        ts_return_type = "Array<any>"
    )]
    pub fn encode_diff_chunks(
        &self,
        env: Env,
        remote_state_vector: Uint8Array,
        max_chunk_bytes: u32,
    ) -> Result<Array<'_>> {
        let _call = EngineCall::new(env);
        let chunks = self
            .document_unclocked(env)?
            .encode_diff_chunks(&remote_state_vector, max_chunk_bytes)
            .map_err(|error| map_error(env, error))?;
        let chunks = chunks
            .into_iter()
            .map(|bytes| byte_result(env, bytes))
            .collect::<Result<Vec<_>>>()?;
        Array::from_vec(&env, chunks)
    }

    #[napi(catch_unwind, js_name = "encode_diff")]
    pub fn encode_diff(&self, env: Env, remote_state_vector: Uint8Array) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .encode_diff(&remote_state_vector)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "encode_edit_provenance_for_transfer")]
    pub fn encode_edit_provenance_for_transfer(
        &self,
        env: Env,
        bytes: Uint8Array,
        base: Option<Uint8Array>,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        let core = self.document_unclocked(env)?;
        byte_result(
            env,
            core.encode_edit_provenance_for_transfer(&bytes, base.as_deref()),
        )
    }

    #[napi(catch_unwind, js_name = "encode_peer_metadata")]
    pub fn encode_peer_metadata(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .encode_peer_metadata()
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "encode_state")]
    pub fn encode_state(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        byte_result(env, self.document(env)?.encode_state())
    }

    #[napi(catch_unwind, js_name = "encode_state_vector")]
    pub fn encode_state_vector(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        byte_result(env, self.document(env)?.encode_state_vector())
    }

    #[napi(catch_unwind, js_name = "encode_sticky_position")]
    pub fn encode_sticky_position(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
    ) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .encode_sticky_position(&story, &para_id, offset)
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "encode_sticky_selection")]
    pub fn encode_sticky_selection(
        &self,
        env: Env,
        story: String,
        anchor_para: String,
        anchor_offset: u32,
        head_para: String,
        head_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .encode_sticky_selection(&story, &anchor_para, anchor_offset, &head_para, head_offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "encoded_selection")]
    pub fn encoded_selection(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .encoded_selection()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "end_shared_reads")]
    pub fn end_shared_reads(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.end_shared_reads();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "equal_row_heights")]
    pub fn equal_row_heights(
        &self,
        env: Env,
        table_json: String,
        first_row: u32,
        last_row: u32,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .equal_row_heights(&table_json, first_row, last_row)
            .map(optional_result)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "export_markdown_json")]
    pub fn export_markdown_json(
        &self,
        env: Env,
        options: String,
        markdown_options: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        let markdown_options = markdown_options.as_deref().unwrap_or("{}");
        self.document(env)?
            .export_markdown_json_with_options(&options, markdown_options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "export_snapshot_with_private_fonts_json")]
    pub fn export_snapshot_with_private_fonts_json(
        &self,
        env: Env,
        fonts: Uint8Array,
        font_lengths: Uint32Array,
        request: String,
        options: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        let document = self.document_unclocked(env)?;
        let decoded = decode_private_fonts(&fonts, &font_lengths);
        let (fonts, font_lengths) = match &decoded {
            Some((bytes, lengths)) => (bytes.as_slice(), lengths.as_slice()),
            None => (&fonts[..], &font_lengths[..]),
        };
        document
            .export_snapshot_with_private_fonts_json(fonts, font_lengths, &request, &options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "export_structured_json")]
    pub fn export_structured_json(&self, env: Env, options: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .export_structured_json(&options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "export_structured_with_pages_json")]
    pub fn export_structured_with_pages_json(
        &self,
        env: Env,
        options: String,
        current_request: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .export_structured_with_pages_json(&options, current_request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "fail_compared_docx_json")]
    pub fn fail_compared_docx_json(&self, env: Env, message: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .fail_compared_docx_json(&message)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "find_content_controls_json")]
    pub fn find_content_controls_json(
        &self,
        env: Env,
        query: String,
        options: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .find_content_controls_json(&query, &options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "find_text_json")]
    pub fn find_text_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .find_text_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "finish_compared_docx_json")]
    pub fn finish_compared_docx_json(&self, env: Env, bytes: Uint8Array) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .finish_compared_docx_json(&bytes)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "fit_table_columns")]
    pub fn fit_table_columns(
        &self,
        env: Env,
        table_json: String,
        widths: Float64Array,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .fit_table_columns(&table_json, &widths)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "fitted_column_widths")]
    pub fn fitted_column_widths(
        &self,
        env: Env,
        table_json: String,
    ) -> Result<Either<Float64Array, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .fitted_column_widths(&table_json)
            .map(|widths| optional_result(widths.map(Float64Array::new)))
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "format_range")]
    pub fn format_range(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        delta_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .format_range(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &delta_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "format_text_target_json")]
    pub fn format_text_target_json(
        &self,
        env: Env,
        target_json: String,
        delta_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .format_text_target_json(&target_json, &delta_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "geometry_position_outline_json")]
    pub fn geometry_position_outline_json(&self, env: Env, root: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .geometry_position_outline_json(&root)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "has_live_comment_anchor")]
    pub fn has_live_comment_anchor(&self, env: Env, comment_id: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .has_live_comment_anchor(&comment_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "has_pending_update")]
    pub fn has_pending_update(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.has_pending_update())
    }

    #[napi(catch_unwind, js_name = "has_story")]
    pub fn has_story(&self, env: Env, story: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.has_story(&story))
    }

    #[napi(catch_unwind, js_name = "content_locked")]
    pub fn content_locked(&self, env: Env, story: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.content_locked(&story))
    }

    #[napi(catch_unwind, js_name = "paragraph_parts")]
    pub fn paragraph_parts(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_parts_json(&story, (&start_para, start_offset), (&end_para, end_offset))
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "open_parts")]
    pub fn open_parts(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .open_parts_json(&story, (&start_para, start_offset), (&end_para, end_offset))
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "header_footer_aliases_json")]
    pub fn header_footer_aliases_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.header_footer_aliases_json())
    }

    #[napi(catch_unwind, js_name = "headings_json")]
    pub fn headings_json(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .headings_json(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "history_stories", ts_return_type = "string[]")]
    pub fn history_stories(&self, env: Env) -> Result<Vec<String>> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.history_stories())
    }

    #[napi(catch_unwind, js_name = "insert_column")]
    pub fn insert_column(&self, env: Env, at_json: String, after: bool) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_column(&at_json, after)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_image")]
    pub fn insert_image(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        payload_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_image(
                &story,
                &para_id,
                offset,
                &payload_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_equation")]
    #[allow(clippy::too_many_arguments)]
    pub fn insert_equation(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        omml: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_equation(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &omml,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_line_break")]
    pub fn insert_line_break(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_line_break(&story, &para_id, offset, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_page_break")]
    pub fn insert_page_break(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_page_break(&story, &para_id, offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_row")]
    pub fn insert_row(
        &self,
        env: Env,
        at_json: String,
        after: bool,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_row(&at_json, after, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_section_break")]
    pub fn insert_section_break(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        break_type: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_section_break(&story, &para_id, offset, &break_type)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_shape")]
    #[allow(clippy::too_many_arguments)]
    pub fn insert_shape(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        shape_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_shape(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &shape_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_table")]
    pub fn insert_table(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        rows: u32,
        columns: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_table(
                &story,
                &para_id,
                offset,
                rows,
                columns,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_table_fragment")]
    pub fn insert_table_fragment(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        fragment_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_table_fragment(
                &story,
                &para_id,
                offset,
                &fragment_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_text")]
    pub fn insert_text(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        text: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_text(&story, &para_id, offset, &text, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "insert_watermark")]
    pub fn insert_watermark(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        watermark_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .insert_watermark(&story, &para_id, offset, &watermark_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "list_comments")]
    pub fn list_comments(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_comments()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "list_content_controls_json")]
    pub fn list_content_controls_json(&self, env: Env, options: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_content_controls_json(&options)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "list_revisions")]
    pub fn list_revisions(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_revisions()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "list_sections_json")]
    pub fn list_sections_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_sections_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "list_stories_json")]
    pub fn list_stories_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .list_stories_json()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "load")]
    pub fn load(&self, env: Env, update: Uint8Array) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .load(&update)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "load_json")]
    pub fn load_json(&self, env: Env, stories_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .load_json(&stories_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "rebuild_media_sources")]
    pub fn rebuild_media_sources(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.rebuild_media_sources())
    }

    #[napi(catch_unwind, js_name = "load_media_sources")]
    pub fn load_media_sources(&self, env: Env, json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .load_media_sources(&json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "load_note_separators")]
    pub fn load_note_separators(&self, env: Env, state: Uint8Array) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .load_note_separators(&state)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "locate_paragraph")]
    pub fn locate_paragraph(&self, env: Env, story: String, para_id: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .locate_paragraph(&story, &para_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "materialize_docx")]
    pub fn materialize_docx(&self, env: Env) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .materialize_docx()
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "media_bytes")]
    pub fn media_bytes(&self, env: Env, token: String) -> Result<Either<Uint8Array, Undefined>> {
        let _call = EngineCall::new(env);
        match self.document(env)?.media_bytes(&token) {
            Some(bytes) => byte_result(env, bytes).map(Either::A),
            None => Ok(Either::B(())),
        }
    }

    #[napi(catch_unwind, js_name = "media_data_url")]
    pub fn media_data_url(&self, env: Env, token: String) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        Ok(optional_result(self.document(env)?.media_data_url(&token)))
    }

    #[napi(catch_unwind, js_name = "media_sources_json")]
    pub fn media_sources_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.media_sources_json())
    }

    #[napi(catch_unwind, js_name = "media_type")]
    pub fn media_type(&self, env: Env, token: String) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        Ok(optional_result(self.document(env)?.media_type(&token)))
    }

    #[napi(catch_unwind, js_name = "merge_cells")]
    pub fn merge_cells(&self, env: Env, range_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .merge_cells(&range_json)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "mark_selection_emptied")]
    pub fn mark_selection_emptied(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.mark_selection_emptied();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "merge_paragraphs")]
    pub fn merge_paragraphs(
        &self,
        env: Env,
        story: String,
        para_id: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .merge_paragraphs(&story, &para_id, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "move_embed")]
    pub fn move_embed(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        to_story: String,
        to_para_id: String,
        to_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .move_embed(&story, &para_id, offset, &to_story, &to_para_id, to_offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, constructor, js_name = "new")]
    pub fn new(env: Env, client_id: f64) -> Result<Self> {
        let _call = EngineCall::new(env);
        const MAX_SAFE_INTEGER: f64 = 9_007_199_254_740_991.0;
        if !(client_id.is_finite()
            && client_id >= 0.0
            && client_id.fract() == 0.0
            && client_id <= MAX_SAFE_INTEGER)
        {
            return Err(map_error(
                env,
                EngineError::message("client_id must be a non-negative safe integer"),
            ));
        }
        let clock = JsClock::new(env);
        Ok(Self {
            update_observer: RefCell::new(None),
            delivering: Cell::new(false),
            core: RefCell::new(Some(Document::new(client_id as u64, clock.host()))),
            clock,
            failure: RefCell::new(None),
            #[cfg(feature = "test-hooks")]
            panic_png: Cell::new(false),
        })
    }

    #[napi(catch_unwind, js_name = "next_paragraph_style")]
    pub fn next_paragraph_style(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .next_paragraph_style(&story, &para_id, offset)
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "note_separators_state")]
    pub fn note_separators_state(&self, env: Env) -> Result<Uint8Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .note_separators_state()
            .map_err(|error| map_error(env, error))
            .and_then(|bytes| byte_result(env, bytes))
    }

    #[napi(catch_unwind, js_name = "open_docx")]
    pub fn open_docx_owned(
        &self,
        env: Env,
        bytes: Uint8Array,
        seed_stories: bool,
        generation: Option<String>,
        digest: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .open_docx_owned(bytes.to_vec(), seed_stories, generation, digest)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "open_docx_preview")]
    pub fn open_docx_preview_owned(
        &self,
        env: Env,
        bytes: Uint8Array,
        blocks: u32,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .open_docx_preview_owned(bytes.to_vec(), blocks)
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "open_docx_preview_with_budget")]
    pub fn open_docx_preview_with_budget_owned(
        &self,
        env: Env,
        bytes: Uint8Array,
        blocks: u32,
        paragraph_budget: Option<u32>,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .open_docx_preview_with_budget_owned(bytes.to_vec(), blocks, paragraph_budget)
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "paragraph_id_count")]
    pub fn paragraph_id_count(&self, env: Env, story: String, para_id: String) -> Result<u32> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_id_count(&story, &para_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "paragraph_identities")]
    pub fn paragraph_identities(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_identities()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "prime_save_seed_states")]
    pub fn prime_save_seed_states(&self, env: Env, paragraphs: u32, inflated: u32) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self
            .document(env)?
            .prime_save_seed_states(paragraphs, inflated))
    }

    #[napi(catch_unwind, js_name = "prime_save_seed_states_slice")]
    pub fn prime_save_seed_states_slice(
        &self,
        env: Env,
        paragraphs: u32,
        inflated: u32,
        max_bytes: u32,
    ) -> Result<u32> {
        let _call = EngineCall::new(env);
        Ok(self
            .document(env)?
            .prime_save_seed_states_slice(paragraphs, inflated, max_bytes))
    }

    #[napi(catch_unwind, js_name = "prime_last_slice_cost")]
    pub fn prime_last_slice_cost(&self, env: Env) -> Result<f64> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.prime_last_slice_cost() as f64)
    }

    #[napi(catch_unwind, js_name = "paragraph_save_plan")]
    pub fn paragraph_save_plan(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_save_plan_with_local_provenance(false)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "paragraph_save_plan_with_local_provenance")]
    pub fn paragraph_save_plan_with_local_provenance(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_save_plan_with_local_provenance(true)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "paragraph_spans")]
    pub fn paragraph_spans(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_spans(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "paragraph_unit")]
    pub fn paragraph_unit(&self, env: Env, story: String, para_id: String) -> Result<i32> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_unit(&story, &para_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "paragraphs")]
    pub fn paragraphs(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraphs(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "part_metadata_json")]
    pub fn part_metadata_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.part_metadata_json())
    }

    /// @internal
    #[napi(catch_unwind, js_name = "refreshPageNumbers")]
    pub fn refresh_page_numbers(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.refresh_page_numbers())
    }

    /// @internal
    #[napi(catch_unwind, js_name = "isInContents")]
    pub fn is_in_contents(&self, env: Env, story: String, paragraph_id: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.is_in_contents(&story, &paragraph_id))
    }

    #[napi(catch_unwind, js_name = "persist_paragraph_ids")]
    pub fn persist_paragraph_ids(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .persist_paragraph_ids()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "proposal_revision_ranges_json")]
    pub fn proposal_revision_ranges_json(&self, env: Env, ids_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .proposal_revision_ranges_json(&ids_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "read_paragraphs_json")]
    pub fn read_paragraphs_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .read_paragraphs_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "read_stories_json")]
    pub fn read_stories_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .read_stories_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "record_saved_paragraph_ids")]
    pub fn record_saved_paragraph_ids(&self, env: Env, saved_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .record_saved_paragraph_ids(&saved_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "redo")]
    pub fn redo(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.redo())
    }

    #[napi(catch_unwind, js_name = "reject_change")]
    pub fn reject_change(&self, env: Env, target_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .reject_change(&target_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "repeat_content_control_at")]
    pub fn repeat_content_control_at(
        &self,
        env: Env,
        story: String,
        index: u32,
        remove: bool,
    ) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .repeat_content_control_at(&story, index, remove)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "replace_range")]
    pub fn replace_range(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        text: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .replace_range(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &text,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resident_geometry_json")]
    pub fn resident_geometry_json(
        &self,
        env: Env,
        root: String,
        request: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resident_geometry_json(&root, &request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resident_section_revision")]
    pub fn resident_section_revision(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.resident_section_revision())
    }

    #[napi(catch_unwind, js_name = "resolve_comment")]
    pub fn resolve_comment(&self, env: Env, comment_id: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resolve_comment(&comment_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resolve_encoded_selection")]
    pub fn resolve_encoded_selection(
        &self,
        env: Env,
        story: String,
        anchor: Uint8Array,
        head: Uint8Array,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .resolve_encoded_selection(&story, &anchor, &head)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resolve_paragraph_anchor")]
    pub fn resolve_paragraph_anchor(&self, env: Env, anchor_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resolve_paragraph_anchor(&anchor_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resolve_raw_marks")]
    pub fn resolve_raw_marks(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resolve_raw_marks()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "resolve_sticky_position")]
    pub fn resolve_sticky_position(
        &self,
        env: Env,
        story: String,
        position: Uint8Array,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .resolve_sticky_position(&story, &position)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "resolve_sticky_selection")]
    pub fn resolve_sticky_selection(
        &self,
        env: Env,
        story: String,
        anchor: Uint8Array,
        head: Uint8Array,
        age: u32,
        clock: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .resolve_sticky_selection(&story, &anchor, &head, age, clock)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "revision_ids_at")]
    pub fn revision_ids_at(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .revision_ids_at(&story, &para_id, offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "revision_stamps_json")]
    pub fn revision_stamps_json(&self, env: Env, ids_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .revision_stamps_json(&ids_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "run_inheritance")]
    pub fn run_inheritance(&self, env: Env, styles_json: String) -> Result<RunInheritance> {
        let _call = EngineCall::new(env);
        let _core = self.document(env)?;
        let styles = serde_json::from_str(&styles_json)
            .map_err(|error| map_error(env, EngineError::message(error)))?;
        Ok(RunInheritance {
            inner: Some(docx_engine::RunInheritance::new(Some(&styles))),
            failure: RefCell::new(None),
        })
    }

    #[napi(catch_unwind, js_name = "search_text")]
    pub fn search_text(
        &self,
        env: Env,
        query: String,
        case_sensitive: bool,
        limit: Option<u32>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .search_text(&query, case_sensitive, limit)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "section_margins_json")]
    pub fn section_margins_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.section_margins_json())
    }

    #[napi(catch_unwind, js_name = "seed_comment_metadata_json")]
    pub fn seed_comment_metadata_json(
        &self,
        env: Env,
        comment_id: String,
        patch_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .seed_comment_metadata_json(&comment_id, &patch_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "seed_from_docx")]
    pub fn seed_from_docx_owned(
        &self,
        env: Env,
        bytes: Uint8Array,
        generation: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .seed_from_docx_owned(bytes.to_vec(), generation)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "seed_opaque_sequences")]
    pub fn seed_opaque_sequences(&self, env: Env, names_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .seed_opaque_sequences(&names_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "select_story")]
    pub fn select_story(&self, env: Env, story: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.select_story(&story);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "selection_context")]
    pub fn selection_context(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .selection_context(&story, &start_para, start_offset, &end_para, end_offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "selection")]
    pub fn selection(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .selection()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "selection_text_json")]
    pub fn selection_text_json(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .selection_text_json(&story, &start_para, start_offset, &end_para, end_offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_cell_borders")]
    pub fn set_cell_borders(
        &self,
        env: Env,
        range_json: String,
        borders_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_cell_borders(&range_json, &borders_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_cell_selection")]
    pub fn set_cell_selection(&self, env: Env, range_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_cell_selection(&range_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_cell_shading")]
    pub fn set_cell_shading(
        &self,
        env: Env,
        range_json: String,
        color: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_cell_shading(&range_json, color)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_cell_text_format")]
    pub fn set_cell_text_format(
        &self,
        env: Env,
        range_json: String,
        patch_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_cell_text_format(&range_json, &patch_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "style_no_wrap")]
    pub fn style_no_wrap(&self, env: Env, at_json: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .style_no_wrap(&at_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_column_width")]
    pub fn set_column_width(&self, env: Env, at_json: String, width_twips: f64) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_column_width(&at_json, width_twips)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_column_widths")]
    pub fn set_column_widths(
        &self,
        env: Env,
        table_json: String,
        widths_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_column_widths(&table_json, &widths_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_row_formats")]
    pub fn set_row_formats(
        &self,
        env: Env,
        table_json: String,
        formats_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_row_formats(&table_json, &formats_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_row_height")]
    pub fn set_row_height(
        &self,
        env: Env,
        at_json: String,
        height_twips: f64,
        rule: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_row_height(&at_json, height_twips, &rule)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_comment_ranges")]
    pub fn set_comment_ranges(
        &self,
        env: Env,
        comment_id: String,
        ranges_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_comment_ranges(&comment_id, &ranges_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_content_control_value_at")]
    pub fn set_content_control_value_at(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        value_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_content_control_value_at(&story, &para_id, offset, &value_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_content_control_value")]
    pub fn set_content_control_value(
        &self,
        env: Env,
        embed_id: String,
        value_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_content_control_value(&embed_id, &value_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_content_control_value_index")]
    pub fn set_content_control_value_index(
        &self,
        env: Env,
        story: String,
        index: u32,
        json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_content_control_value_index(&story, index, &json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "style_languages_json")]
    pub fn style_languages_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.style_languages_json())
    }

    #[napi(catch_unwind, js_name = "set_style_language")]
    pub fn set_style_language(
        &self,
        env: Env,
        style_id: Option<String>,
        slots_json: String,
    ) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_style_language(style_id.as_deref(), &slots_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "patch_style_languages_xml")]
    pub fn patch_style_languages_xml(&self, env: Env, source: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .patch_style_languages_xml(&source)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "ensure_list_definition")]
    pub fn ensure_list_definition(
        &self,
        env: Env,
        story: String,
        para_id: String,
        kind: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .ensure_list_definition(&story, &para_id, &kind)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "ensure_list_definition_after")]
    pub fn ensure_list_definition_after(
        &self,
        env: Env,
        story: String,
        para_id: String,
        kind: String,
        lead: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .ensure_list_definition_after(&story, &para_id, &kind, lead.as_deref())
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "paragraph_style_numbers")]
    pub fn paragraph_style_numbers(
        &self,
        env: Env,
        story: String,
        para_id: String,
    ) -> Result<Either<bool, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_style_numbers(&story, &para_id)
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "created_list_definitions_json")]
    pub fn created_list_definitions_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.created_list_definitions_json())
    }

    #[napi(catch_unwind, js_name = "list_definition_keys_in_use_json")]
    pub fn list_definition_keys_in_use_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.list_definition_keys_in_use_json())
    }

    #[napi(catch_unwind, js_name = "set_document_property")]
    pub fn set_document_property(&self, env: Env, key: String, json: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_document_property(&key, &json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_header_footer_aliases")]
    pub fn set_header_footer_aliases(&self, env: Env, json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_header_footer_aliases(&json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_hyperlink")]
    pub fn set_hyperlink(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        hyperlink_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_hyperlink(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &hyperlink_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_image_geometry_at")]
    pub fn set_image_geometry_at(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        geometry_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_image_geometry_at(&story, &para_id, offset, &geometry_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_image_geometry")]
    pub fn set_image_geometry(
        &self,
        env: Env,
        embed_id: String,
        geometry_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_image_geometry(&embed_id, &geometry_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_shape")]
    pub fn set_shape(&self, env: Env, shape_id: String, change_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_shape(&shape_id, &change_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_shape_at")]
    pub fn set_shape_at(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        change_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_shape_at(&story, &para_id, offset, &change_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "shape_properties")]
    pub fn shape_properties(&self, env: Env, shape_id: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .shape_properties(&shape_id)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "shape_properties_at")]
    pub fn shape_properties_at(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .shape_properties_at(&story, &para_id, offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_media_tokens")]
    pub fn set_media_tokens(&self, env: Env, enabled: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_media_tokens(enabled);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "set_paragraph_attr")]
    pub fn set_paragraph_attr(
        &self,
        env: Env,
        para_id: String,
        key: String,
        value_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_paragraph_attr(&para_id, &key, &value_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_paragraph_attrs")]
    pub fn set_paragraph_attrs(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        attrs_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_paragraph_attrs(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &attrs_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_part_metadata")]
    pub fn set_part_metadata(&self, env: Env, json: String, remove_json: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_part_metadata(&json, &remove_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_partial_document")]
    pub fn set_partial_document(&self, env: Env, partial: bool) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_partial_document(partial);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "set_section_margins")]
    pub fn set_section_margins(&self, env: Env, section: String, json: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_section_margins(&section, &json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_selection")]
    pub fn set_selection(
        &self,
        env: Env,
        story: String,
        anchor_para: String,
        anchor_offset: u32,
        head_para: String,
        head_offset: u32,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_selection(&story, &anchor_para, anchor_offset, &head_para, head_offset)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_table_properties")]
    pub fn set_table_properties(
        &self,
        env: Env,
        table_json: String,
        patch_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_table_properties(&table_json, &patch_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_table_header_rows")]
    pub fn set_table_header_rows(
        &self,
        env: Env,
        table_json: String,
        count: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_table_header_rows(&table_json, count)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "table_has_header_row")]
    pub fn table_has_header_row(&self, env: Env, table_json: String) -> Result<bool> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .table_has_header_row(&table_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "table_rows_sharing_ranges")]
    pub fn table_rows_sharing_ranges(&self, env: Env, table_json: String) -> Result<Uint32Array> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .table_rows_sharing_ranges(&table_json)
            .map(Uint32Array::new)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "reorder_rows")]
    pub fn reorder_rows(&self, env: Env, table_json: String, order: Uint32Array) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .reorder_rows(&table_json, &order)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_table_width")]
    pub fn set_table_width(
        &self,
        env: Env,
        table_json: String,
        width_twips: f64,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_table_width(&table_json, width_twips)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_undo_capture_mode")]
    pub fn set_undo_capture_mode(&self, env: Env, mode: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .set_undo_capture_mode(&mode)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "set_undo_input_time")]
    pub fn set_undo_input_time(&self, env: Env, first: f64, last: f64) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.set_undo_input_time(first, last);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "settle_revisions_json")]
    pub fn settle_revisions_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .settle_revisions_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "shown_column_widths")]
    pub fn shown_column_widths(
        &self,
        env: Env,
        table_json: String,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .shown_column_widths(&table_json)
            .map(optional_result)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "split_cell")]
    pub fn split_cell(
        &self,
        env: Env,
        at_json: String,
        rows: Option<u32>,
        columns: Option<u32>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .split_cell(&at_json, rows, columns)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "split_paragraph")]
    pub fn split_paragraph(
        &self,
        env: Env,
        story: String,
        para_id: String,
        offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .split_paragraph(&story, &para_id, offset, author_name, author_date)
            .map_err(|error| map_error(env, error))
    }

    /// Runs callbacks before each call returns, after its transactions commit, allowing session reads and edits.
    /// For calls with multiple commits, every callback sees the state after the call.
    #[napi(
        catch_unwind,
        js_name = "set_update_observer",
        ts_args_type = "callback: Function"
    )]
    pub fn set_update_observer(
        &self,
        env: Env,
        callback: Function<'_, FnArgs<(Uint8Array, u32)>, ()>,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        let core = self.document_mut_unclocked(env)?;
        let callback = Rc::new(callback.create_ref()?);
        let pending = Rc::new(RefCell::new(VecDeque::new()));
        let observed = Rc::clone(&pending);
        let subscription = core
            .observe_updates(move |update, remote| {
                if let Ok(mut pending) = observed.try_borrow_mut() {
                    pending.push_back((update.to_vec(), remote));
                }
            })
            .map_err(|error| map_error(env, error))?;
        let observer = UpdateObserver {
            _subscription: subscription,
            callback,
            env,
            pending,
        };
        let previous = self
            .update_observer
            .try_borrow_mut()
            .map_err(|_| borrow_error(env))?
            .replace(observer);
        drop(previous);
        Ok(())
    }

    #[napi(catch_unwind, js_name = "clear_update_observer")]
    pub fn clear_update_observer(&self, env: Env) -> Result<()> {
        let _call = EngineCall::release(env);
        let _core = self.borrow_document_mut(env)?;
        self.clear_observer(env)
    }

    #[napi(catch_unwind, js_name = "start_update_event_observation")]
    pub fn start_update_event_observation(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document_mut(env)?
            .start_update_event_observation()
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "stories_changed_since")]
    pub fn stories_changed_since(&self, env: Env, since: f64) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.stories_changed_since(since))
    }

    #[napi(catch_unwind, js_name = "story_checksum")]
    pub fn story_checksum(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .story_checksum(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_ids", ts_return_type = "string[]")]
    pub fn story_ids(&self, env: Env) -> Result<Vec<String>> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.story_ids())
    }

    #[napi(catch_unwind, js_name = "unavailable_tables_from")]
    pub fn unavailable_tables_from(&self, env: Env, roots_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .unavailable_tables_from(&roots_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_len")]
    pub fn story_len(&self, env: Env, story: String) -> Result<u32> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .story_len(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_paragraph_ids")]
    pub fn story_paragraph_ids(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .story_paragraph_ids(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_segment_unit_digests")]
    pub fn story_segment_unit_digests(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .story_segment_unit_digests(&story)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_segment_units")]
    pub fn story_segment_units(
        &self,
        env: Env,
        story: String,
        units: Uint32Array,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .story_segment_units(&story, units.to_vec())
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "story_segments")]
    pub fn story_segments(&self, env: Env, story: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .story_segments(&story)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "paragraph_segments")]
    pub fn paragraph_segments(&self, env: Env, story: String, para_id: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .paragraph_segments(&story, &para_id)
            .map_err(|error| map_error(env, error))
    }

    /// @internal
    #[napi(catch_unwind, js_name = "work_counts")]
    pub fn work_counts(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document_unclocked(env)?.work_counts())
    }

    #[napi(catch_unwind, js_name = "style_cant_split")]
    pub fn style_cant_split(
        &self,
        env: Env,
        table_json: String,
        first_row: u32,
        last_row: u32,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .style_cant_split(&table_json, first_row, last_row)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "table_payload")]
    pub fn table_payload(
        &self,
        env: Env,
        story: String,
        table_index: u32,
    ) -> Result<Either<String, Undefined>> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .table_payload(&story, table_index)
            .map_err(|error| map_error(env, error))
            .map(optional_result)
    }

    #[napi(catch_unwind, js_name = "table_to_text")]
    pub fn table_to_text(
        &self,
        env: Env,
        table_json: String,
        separator: String,
        nested_tables: bool,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .table_to_text(&table_json, &separator, nested_tables)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "text_to_table")]
    pub fn text_to_table(
        &self,
        env: Env,
        story: String,
        first_para_id: String,
        last_para_id: String,
        separator: String,
        columns: Option<u32>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .text_to_table(&story, &first_para_id, &last_para_id, &separator, columns)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "toggle_mark")]
    pub fn toggle_mark(
        &self,
        env: Env,
        story: String,
        start_para: String,
        start_offset: u32,
        end_para: String,
        end_offset: u32,
        mark_json: String,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .toggle_mark(
                &story,
                &start_para,
                start_offset,
                &end_para,
                end_offset,
                &mark_json,
                author_name,
                author_date,
            )
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "track_undo")]
    pub fn track_undo(&self, env: Env) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?.track_undo();
        Ok(())
    }

    #[napi(catch_unwind, js_name = "undo_capture_mode")]
    pub fn undo_capture_mode(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.undo_capture_mode())
    }

    #[napi(catch_unwind, js_name = "undo_steps")]
    pub fn undo_steps(&self, env: Env) -> Result<u32> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.undo_steps())
    }

    #[napi(catch_unwind, js_name = "undo")]
    pub fn undo(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.undo())
    }

    #[napi(catch_unwind, js_name = "update_comment_metadata_json")]
    pub fn update_comment_metadata_json(
        &self,
        env: Env,
        comment_id: String,
        patch_json: String,
    ) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .update_comment_metadata_json(&comment_id, &patch_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "validate_edits_json")]
    pub fn validate_edits_json(&self, env: Env, request: String) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .validate_edits_json(&request)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "validate_table_fragment")]
    pub fn validate_table_fragment(&self, env: Env, fragment_json: String) -> Result<()> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .validate_table_fragment(&fragment_json)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "version")]
    pub fn version(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.document(env)?.version())
    }

    #[napi(catch_unwind, js_name = "written_paragraph_ids")]
    pub fn written_paragraph_ids(&self, env: Env, bytes: Uint8Array) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document_unclocked(env)?
            .written_paragraph_ids(&bytes)
            .map_err(|error| map_error(env, error))
    }

    #[napi(catch_unwind, js_name = "yrs_blocks_for_story")]
    pub fn yrs_blocks_for_story(
        &self,
        env: Env,
        story: String,
        env_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        self.document(env)?
            .yrs_blocks_for_story(&story, &env_json)
            .map_err(|error| map_error(env, error))
    }
}

#[napi(js_name = "RetainedLayoutMeta")]
pub struct RetainedLayoutMeta {
    inner: Option<docx_engine::RetainedLayoutMeta>,
    failure: Failure,
}

impl RetainedLayoutMeta {
    fn meta(&self, env: Env) -> Result<&docx_engine::RetainedLayoutMeta> {
        enter_object(&self.failure, env)?;
        self.inner
            .as_ref()
            .ok_or_else(|| throw_error(&env, "RetainedLayoutMeta was freed"))
    }
}

#[napi]
impl RetainedLayoutMeta {
    #[napi(catch_unwind, js_name = "free")]
    pub fn free(&mut self, env: Env) {
        let _call = EngineCall::release(env);
        self.inner = None;
    }

    #[napi(catch_unwind, getter, js_name = "page_count")]
    pub fn page_count(&self, env: Env) -> Result<u32> {
        let _call = EngineCall::new(env);
        Ok(self.meta(env)?.page_count as u32)
    }

    #[napi(catch_unwind, getter, js_name = "partial")]
    pub fn partial(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.meta(env)?.partial)
    }

    #[napi(catch_unwind, getter, js_name = "provisional")]
    pub fn provisional(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.meta(env)?.provisional)
    }

    #[napi(catch_unwind, getter, js_name = "notes_converged")]
    pub fn notes_converged(&self, env: Env) -> Result<bool> {
        let _call = EngineCall::new(env);
        Ok(self.meta(env)?.notes_converged)
    }

    #[napi(catch_unwind, js_name = "page_sizes")]
    pub fn page_sizes(&self, env: Env) -> Result<Float64Array> {
        let _call = EngineCall::new(env);
        Ok(Float64Array::new(self.meta(env)?.page_sizes.clone()))
    }

    #[napi(catch_unwind, js_name = "layout_shell_json")]
    pub fn layout_shell_json(&self, env: Env) -> Result<String> {
        let _call = EngineCall::new(env);
        Ok(self.meta(env)?.layout_shell_json.clone())
    }
}

#[napi(js_name = "RunInheritance")]
pub struct RunInheritance {
    inner: Option<docx_engine::RunInheritance>,
    failure: Failure,
}

impl RunInheritance {
    fn inheritance(&self, env: Env) -> Result<&docx_engine::RunInheritance> {
        enter_object(&self.failure, env)?;
        self.inner
            .as_ref()
            .ok_or_else(|| throw_error(&env, "RunInheritance was freed"))
    }

    fn inheritance_mut(&mut self, env: Env) -> Result<&mut docx_engine::RunInheritance> {
        enter_object(&self.failure, env)?;
        self.inner
            .as_mut()
            .ok_or_else(|| throw_error(&env, "RunInheritance was freed"))
    }
}

#[napi]
impl RunInheritance {
    #[napi(catch_unwind, js_name = "free")]
    pub fn free(&mut self, env: Env) {
        let _call = EngineCall::release(env);
        self.inner = None;
    }

    #[napi(catch_unwind, js_name = "attributes")]
    pub fn attributes(
        &mut self,
        env: Env,
        paragraph_style: Option<String>,
        run_style: Option<String>,
        table_run_json: Option<String>,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        let inheritance = self.inheritance_mut(env)?;
        let attrs = if let Some(table_run_json) = table_run_json {
            let table_run = serde_json::from_str(&table_run_json)
                .map_err(|error| map_error(env, EngineError::message(error)))?;
            inheritance.table_run_attrs(paragraph_style.as_deref(), run_style.as_deref(), table_run)
        } else {
            inheritance.run_attrs(paragraph_style.as_deref(), run_style.as_deref())
        };
        serde_json::to_string(&attrs).map_err(|error| map_error(env, EngineError::message(error)))
    }

    #[napi(
        catch_unwind,
        js_name = "paragraph_formatting",
        ts_args_type = "paragraph_style: string | null | undefined, table_formatting_json: string"
    )]
    pub fn paragraph_formatting(
        &mut self,
        env: Env,
        paragraph_style: Option<String>,
        table_formatting_json: String,
    ) -> Result<String> {
        let _call = EngineCall::new(env);
        let inheritance = self.inheritance_mut(env)?;
        let table_formatting = serde_json::from_str(&table_formatting_json)
            .map_err(|error| map_error(env, EngineError::message(error)))?;
        let formatting =
            inheritance.paragraph_formatting(paragraph_style.as_deref(), table_formatting);
        serde_json::to_string(&formatting)
            .map_err(|error| map_error(env, EngineError::message(error)))
    }

    #[napi(catch_unwind, js_name = "table_attributes")]
    pub fn table_attributes(&self, env: Env, table_json: String) -> Result<String> {
        let _call = EngineCall::new(env);
        let inheritance = self.inheritance(env)?;
        let table = serde_json::from_str(&table_json)
            .map_err(|error| map_error(env, EngineError::message(error)))?;
        serde_json::to_string(&inheritance.table_attrs(&table))
            .map_err(|error| map_error(env, EngineError::message(error)))
    }
}

#[napi(catch_unwind, js_name = "export_docx_structured_json")]
pub fn export_docx_structured_json(env: Env, bytes: Uint8Array, options: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::export_docx_structured_json(&bytes, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "export_docx_markdown_json")]
pub fn export_docx_markdown_json(
    env: Env,
    bytes: Uint8Array,
    options: String,
    markdown_options: Option<String>,
) -> Result<String> {
    let _call = EngineCall::function(env);
    let markdown_options = markdown_options.as_deref().unwrap_or("{}");
    docx_engine::export_docx_markdown_json_with_options(&bytes, &options, markdown_options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "list_docx_content_controls_json")]
pub fn list_docx_content_controls_json(
    env: Env,
    bytes: Uint8Array,
    options: String,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::list_docx_content_controls_json(&bytes, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "find_docx_content_controls_json")]
pub fn find_docx_content_controls_json(
    env: Env,
    bytes: Uint8Array,
    query: String,
    options: String,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::find_docx_content_controls_json(&bytes, &query, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "render_docx_markdown_json")]
pub fn render_docx_markdown_json(env: Env, content: String, options: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::render_docx_markdown_json(&content, &options)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "render_docx_markdown_with_pages_json")]
pub fn render_docx_markdown_with_pages_json(
    env: Env,
    content: String,
    options: String,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::render_docx_markdown_with_pages_json(&content, &options)
        .map_err(|error| map_error(env, error))
}

/// The digest the writer compares a complex field's `sourceRunDigest` with, or `undefined` when
/// `field_json` is not a complex field.
#[napi(catch_unwind, js_name = "field_run_digest")]
pub fn field_run_digest(env: Env, field_json: String) -> Result<Either<String, Undefined>> {
    let _call = EngineCall::function(env);
    Ok(optional_result(docx_engine::field_run_digest(&field_json)))
}

#[napi(catch_unwind, js_name = "build_display_list_json")]
pub fn build_display_list_json(env: Env, input: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::build_display_list_json(&input).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "layout_document_json")]
pub fn layout_document_json(env: Env, input: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::layout_document_json(&input).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "measure_paragraph_json")]
pub fn measure_paragraph_json(env: Env, input: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::measure_paragraph_json(&input).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "register_measure_font")]
pub fn register_measure_font(env: Env, bytes: Uint8Array) -> Result<u32> {
    let _call = EngineCall::function(env);
    let bytes = host_font::decode(&bytes, MAX_FONT_BYTES);
    docx_engine::register_measure_font(&bytes).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "register_substitute_measure_font")]
pub fn register_substitute_measure_font(
    env: Env,
    base: u32,
    requested_family: String,
) -> Result<u32> {
    let _call = EngineCall::function(env);
    docx_engine::register_substitute_measure_font(base, &requested_family)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "clear_measure_fonts")]
pub fn clear_measure_fonts(env: Env) -> Result<()> {
    let _call = EngineCall::function(env);
    docx_engine::clear_measure_fonts().map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "outline_glyph_json")]
pub fn outline_glyph_json(
    env: Env,
    font_id: u32,
    glyph_id: u32,
    synthetic_bold: Option<bool>,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::outline_glyph_json_with_weight(font_id, glyph_id, synthetic_bold.unwrap_or(false))
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "open_display_list")]
pub fn open_display_list(env: Env, display_list: String) -> Result<u32> {
    let _call = EngineCall::function(env);
    docx_engine::open_display_list(&display_list).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "close_display_list")]
pub fn close_display_list(handle: u32) {
    docx_engine::close_display_list(handle)
}

#[napi(catch_unwind, js_name = "update_display_list")]
pub fn update_display_list(env: Env, handle: u32, update: String) -> Result<()> {
    let _call = EngineCall::function(env);
    docx_engine::update_display_list(handle, &update).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "hit_test_json")]
pub fn hit_test_json(
    env: Env,
    display_list: String,
    page_index: u32,
    x: f64,
    y: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::hit_test_json(&display_list, page_index, x, y)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "hit_test_regions_json")]
pub fn hit_test_regions_json(
    env: Env,
    display_list: String,
    page_index: u32,
    x: f64,
    y: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::hit_test_regions_json(&display_list, page_index, x, y)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "hit_test_regions_by_handle")]
pub fn hit_test_regions_by_handle(
    env: Env,
    handle: u32,
    page_index: u32,
    x: f64,
    y: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::hit_test_regions_by_handle(handle, page_index, x, y)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_json")]
pub fn range_rects_json(env: Env, display_list: String, from: f64, to: f64) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_json(&display_list, from, to).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_by_handle")]
pub fn range_rects_by_handle(env: Env, handle: u32, from: f64, to: f64) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_by_handle(handle, from, to).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_on_pages_json")]
pub fn range_rects_on_pages_json(
    env: Env,
    display_list: String,
    from: f64,
    to: f64,
    first_page: f64,
    last_page: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_on_pages_json(&display_list, from, to, first_page, last_page)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_on_pages_by_handle")]
pub fn range_rects_on_pages_by_handle(
    env: Env,
    handle: u32,
    from: f64,
    to: f64,
    first_page: f64,
    last_page: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_on_pages_by_handle(handle, from, to, first_page, last_page)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_region_json")]
pub fn range_rects_region_json(
    env: Env,
    display_list: String,
    region: String,
    part_id: String,
    from: f64,
    to: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_region_json(&display_list, &region, &part_id, from, to)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "range_rects_region_by_handle")]
pub fn range_rects_region_by_handle(
    env: Env,
    handle: u32,
    region: String,
    part_id: String,
    from: f64,
    to: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::range_rects_region_by_handle(handle, &region, &part_id, from, to)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "vertical_move_json")]
pub fn vertical_move_json(
    env: Env,
    display_list: String,
    position: f64,
    direction: String,
    goal_x: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::vertical_move_json(&display_list, position, &direction, goal_x)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "vertical_move_by_handle")]
pub fn vertical_move_by_handle(
    env: Env,
    handle: u32,
    position: f64,
    direction: String,
    goal_x: f64,
) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::vertical_move_by_handle(handle, position, &direction, goal_x)
        .map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_relationships")]
pub fn parse_docx_relationships(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_relationships(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s2")]
pub fn parse_docx_s2(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s2(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s3")]
pub fn parse_docx_s3(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s3(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s4")]
pub fn parse_docx_s4(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s4(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s5")]
pub fn parse_docx_s5(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s5(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s6")]
pub fn parse_docx_s6(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s6(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s7")]
pub fn parse_docx_s7(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s7(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s8")]
pub fn parse_docx_s8(env: Env, data: Uint8Array) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s8(&data).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_docx_s9")]
pub fn parse_docx_s9(env: Env, data: Uint8Array, options_json: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_docx_s9(&data, &options_json).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "parse_relationships_xml")]
pub fn parse_relationships_xml(env: Env, xml: Uint8Array, part_path: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::parse_relationships_xml(&xml, &part_path).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "serialize_docx_s10")]
pub fn serialize_docx_s10(env: Env, request_json: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::serialize_docx_s10(&request_json).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "serialize_docx_s11")]
pub fn serialize_docx_s11(env: Env, request_json: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::serialize_docx_s11(&request_json).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "serialize_docx_s12")]
pub fn serialize_docx_s12(env: Env, request_json: String) -> Result<String> {
    let _call = EngineCall::function(env);
    docx_engine::serialize_docx_s12(&request_json).map_err(|error| map_error(env, error))
}

#[napi(catch_unwind, js_name = "paragraphPatchWriterVersion")]
pub fn paragraph_patch_writer_version() -> u32 {
    docx_engine::paragraph_patch_writer_version()
}

#[napi(catch_unwind, js_name = "write_docx_s13_wasm")]
pub fn write_docx_s13_wasm(
    env: Env,
    request_json: String,
    original_docx: Uint8Array,
) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    docx_engine::write_docx_s13_wasm(&request_json, &original_docx)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

#[napi(catch_unwind, js_name = "write_docx_s13_wasm_with_warnings")]
pub fn write_docx_s13_wasm_with_warnings(
    env: Env,
    request_json: String,
    original_docx: Uint8Array,
) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    docx_engine::write_docx_s13_wasm_with_warnings(&request_json, &original_docx)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

#[napi(catch_unwind, js_name = "write_docx_s13_message")]
pub fn write_docx_s13_message(
    env: Env,
    message: Uint8Array,
    original_docx: Uint8Array,
) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    docx_engine::write_docx_s13_message(&message, &original_docx)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

#[napi(catch_unwind, js_name = "decodeTiffPng")]
pub fn decode_tiff_png(env: Env, data: Uint8Array) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    docx_engine::decode_tiff_png(&data)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

#[napi(catch_unwind, js_name = "sanitizeOoxml")]
pub fn sanitize_ooxml(env: Env, data: Uint8Array, expected_format: String) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    docx_engine::sanitize_ooxml(&data, &expected_format)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

#[napi(catch_unwind, js_name = "unzip_docx", ts_return_type = "any")]
pub fn unzip_docx<'env>(env: Env, data: Uint8Array) -> Result<Object<'env>> {
    let _call = EngineCall::function(env);
    let parts = docx_engine::unzip_docx(&data).map_err(|error| map_error(env, error))?;
    let mut output = Object::new(&env)?;
    for (name, bytes) in parts {
        output.set(name, byte_result(env, bytes)?)?;
    }
    Ok(output)
}

#[napi(catch_unwind, js_name = "rezip_docx", ts_args_type = "entries: any")]
pub fn rezip_docx(env: Env, entries: Unknown<'_>) -> Result<Uint8Array> {
    let _call = EngineCall::function(env);
    if !matches!(entries.get_type()?, ValueType::Object | ValueType::Function) {
        return Err(map_error(
            env,
            EngineError::message("rezip_docx: expected an object"),
        ));
    }
    let object: Object<'_> = unsafe { entries.cast()? };
    let global = env.get_global()?;
    let constructor: Function<'_, (), ()> = global.get_named_property("Object")?;
    let keys: Function<'_, Unknown<'_>, Array<'_>> = constructor.get_named_property("keys")?;
    let keys = keys.call(entries)?;
    let array: Function<'_, Unknown<'_>, ()> = global.get_named_property("Uint8Array")?;
    let mut collected = Vec::with_capacity(keys.len() as usize);
    for index in 0..keys.len() {
        let key = keys
            .get::<Unknown<'_>>(index)?
            .ok_or_else(|| map_error(env, EngineError::message("rezip_docx: non-string key")))?;
        if key.get_type()? != ValueType::String {
            return Err(map_error(
                env,
                EngineError::message("rezip_docx: non-string key"),
            ));
        }
        let name: String = unsafe { key.cast()? };
        let value: Unknown<'_> = object.get_property(key)?;
        let bytes: Uint8Array = unsafe { array.new_instance(value)?.cast()? };
        collected.push((name, bytes.to_vec()));
    }
    docx_engine::rezip_docx(collected)
        .map_err(|error| map_error(env, error))
        .and_then(|bytes| byte_result(env, bytes))
}

/// Whether the counters below see the allocations of this thread's engine: true from
/// `set_wasm_heap_counting(true)` on, and while any thread has a heap limit.
#[napi(catch_unwind, js_name = "wasm_heap_counted")]
pub fn wasm_heap_counted() -> bool {
    crate::heap::enabled()
}

/// Starts counting heap bytes on every thread when `on` is true; counting starts at zero and
/// cannot be stopped again, so `false` changes nothing. Returns whether counting is on.
#[napi(catch_unwind, js_name = "set_wasm_heap_counting")]
pub fn set_wasm_heap_counting(on: bool) -> bool {
    if on {
        crate::heap::enable()
    } else {
        crate::heap::enabled()
    }
}

/// Bytes the calling thread currently holds on the engine's heap.
#[napi(catch_unwind, js_name = "wasm_live_bytes")]
pub fn wasm_live_bytes() -> f64 {
    crate::heap::live() as f64
}

/// The most bytes the calling thread held at once since it started or the last reset.
#[napi(catch_unwind, js_name = "wasm_peak_bytes")]
pub fn wasm_peak_bytes() -> f64 {
    crate::heap::peak() as f64
}

/// Size of the calling thread's last allocation that failed, or 0. It keeps that size after the
/// thread recovers, until a later failure replaces it.
#[napi(catch_unwind, js_name = "wasm_failed_allocation_bytes")]
pub fn wasm_failed_allocation_bytes() -> f64 {
    crate::heap::failed_bytes() as f64
}

/// Starts a new peak window at the calling thread's live bytes.
#[napi(catch_unwind, js_name = "reset_wasm_peak_bytes")]
pub fn reset_wasm_peak_bytes() {
    crate::heap::reset_peak();
}

/// Caps the bytes the calling thread's engine may hold at once; a non-finite or negative value
/// removes the cap. The engine call that crosses it fails at its next checkpoint (call entry or
/// exit, or a progress tick) and its object then refuses every call but `free()`. While any thread
/// has a cap, heap counting is on.
#[napi(catch_unwind, js_name = "set_wasm_heap_limit")]
pub fn set_wasm_heap_limit(bytes: f64) {
    let limit = (bytes.is_finite() && bytes >= 0.0).then_some(bytes as usize);
    crate::heap::set_limit(limit);
    let hook = limit.map(|_| limit_progress as fn());
    ooxml_opc::progress::set_hook(hook);
    docx_layout::progress::set_hook(hook);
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
    let mut line = format!("[docx-native] panic: {text}")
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn heap_limit_crossed_mid_call_fails_at_the_next_progress_tick_and_the_thread_recovers() {
        let _limits = crate::heap::tests::limits();
        std::thread::spawn(|| {
            set_wasm_heap_limit((1u64 << 40) as f64);
            let cap = crate::heap::live() + (1 << 20);
            set_wasm_heap_limit(cap as f64);
            assert_eq!(crate::heap::limit(), Some(cap));
            assert!(crate::heap::begin_call(true));
            ooxml_opc::progress::pulse();
            docx_layout::progress::pulse();

            let block = vec![1u8; 2 << 20];
            assert!(crate::heap::over_limit());
            assert_eq!(crate::heap::failed_bytes(), 2 << 20);
            let tick = std::panic::catch_unwind(ooxml_opc::progress::pulse).unwrap_err();
            assert_eq!(
                tick.downcast_ref::<String>(),
                Some(&format!(
                    "{} ({} bytes over a {cap}-byte budget)",
                    crate::heap::EXCEEDED,
                    2 << 20
                ))
            );
            assert!(std::panic::catch_unwind(docx_layout::progress::pulse).is_err());
            assert!(!crate::heap::begin_call(false));

            drop(block);
            assert!(crate::heap::begin_call(true));
            assert!(!crate::heap::over_limit());
            ooxml_opc::progress::pulse();

            set_wasm_heap_limit(f64::INFINITY);
            assert_eq!(crate::heap::limit(), None);
            let unlimited = vec![1u8; 4 << 20];
            ooxml_opc::progress::pulse();
            docx_layout::progress::pulse();
            drop(unlimited);
        })
        .join()
        .unwrap();
    }

    #[test]
    fn heap_limit_of_zero_is_a_limit() {
        let _limits = crate::heap::tests::limits();
        std::thread::spawn(|| {
            set_wasm_heap_limit(0.0);
            assert_eq!(crate::heap::limit(), Some(0));
            assert!(crate::heap::begin_call(true));
            let block = vec![1u8; 16];
            assert!(crate::heap::over_limit());
            drop(block);
            set_wasm_heap_limit(f64::NAN);
            assert_eq!(crate::heap::limit(), None);
        })
        .join()
        .unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn panic_line_escapes_the_message_into_one_prefixed_line() {
        let prefix = "[docx-native] panic: ";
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
