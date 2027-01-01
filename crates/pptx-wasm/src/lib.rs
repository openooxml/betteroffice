//! PPTX display-list wasm boundary.

use pptx_render::RenderError;
use pptx_render::pdf::{
    PdfExportError, PdfOptions, PdfWarningKind, export_session_pdf, pdf_warning_kind_name,
};
use wasm_bindgen::prelude::*;

pub use pptx_edit::wasm::PptxDocument;

#[cfg(all(target_arch = "wasm32", not(feature = "oneshot")))]
#[used]
#[unsafe(link_section = "betteroffice.pptx.editor-core")]
static EDITOR_CORE: [u8; 1] = [1];

#[wasm_bindgen(typescript_custom_section)]
const DECODED_FONT_FACE: &str =
    r#"export interface DecodedFontFace { font: Uint8Array; payload?: Uint8Array; }"#;

#[wasm_bindgen(typescript_custom_section)]
const SHAPE_RECT_PREVIEW_REQUEST: &str = r#"export interface ShapeRectPreviewRequest {
    slideId: string;
    shapeId: string;
    x: number;
    y: number;
    width: number;
    height: number;
}"#;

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

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_namespace = performance, js_name = now)]
    fn performance_now() -> f64;
}

#[wasm_bindgen]
pub struct PptxRenderer {
    inner: pptx_engine::Renderer,
}

#[wasm_bindgen]
impl PptxRenderer {
    #[wasm_bindgen(constructor)]
    pub fn new() -> PptxRenderer {
        Self {
            inner: pptx_engine::Renderer::new(),
        }
    }

    #[wasm_bindgen(js_name = registerFont)]
    pub fn register_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: Vec<u8>,
    ) -> Result<u32, JsValue> {
        self.inner
            .register_font(family, bold, italic, bytes)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = registerFallbackFont)]
    pub fn register_fallback_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: Vec<u8>,
    ) -> Result<u32, JsValue> {
        self.inner
            .register_fallback_font(family, bold, italic, bytes)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = saveBytes)]
    pub fn save_bytes(&self, document: &PptxDocument) -> Result<Vec<u8>, JsValue> {
        self.inner.save_bytes(document.session()).map_err(js_error)
    }

    #[wasm_bindgen(js_name = layoutSlideJson)]
    pub fn layout_slide_json(
        &mut self,
        document: &PptxDocument,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .layout_slide_json(document.session(), slide_index)
            .map_err(js_error)
    }

    /// `layoutSlideJson` for an export: hit testing keeps the slide it had.
    #[wasm_bindgen(js_name = exportSlideJson)]
    pub fn export_slide_json(
        &mut self,
        document: &PptxDocument,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .export_slide_json(document.session(), slide_index)
            .map_err(js_error)
    }

    /// Enables browser metrics for uncovered characters. Off by default.
    #[wasm_bindgen(js_name = setBrowserCoverageFallback)]
    pub fn set_browser_coverage_fallback(&mut self, enabled: bool) {
        self.inner.set_browser_coverage_fallback(enabled);
    }

    /// Requested faces with optional script coverage buckets, before layout.
    #[wasm_bindgen(js_name = requestedFontFacesJson)]
    pub fn requested_font_faces_json(
        &self,
        document: &PptxDocument,
        slide_id: Option<String>,
    ) -> Result<String, JsValue> {
        self.inner
            .requested_font_faces_json(document.session(), slide_id.as_deref())
            .map_err(js_error)
    }

    /// `layoutSlideJson` with its stages timed, returned as
    /// `{"layout": ..., "profile": {"scopeMs", "layoutMs", "serializeMs"}}`.
    #[wasm_bindgen(js_name = layoutSlideProfiledJson)]
    pub fn layout_slide_profiled_json(
        &mut self,
        document: &PptxDocument,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .layout_slide_profiled_json(document.session(), slide_index, &mut performance_now)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = hitTestJson)]
    pub fn hit_test_json(&self, x: f32, y: f32) -> Result<String, JsValue> {
        self.inner.hit_test_json(x, y).map_err(js_error)
    }

    #[wasm_bindgen(js_name = setActiveSlide)]
    pub fn set_active_slide(&mut self, document: &PptxDocument, id: &str, key: &str) -> bool {
        self.inner.set_active_slide(document.session(), id, key)
    }

    #[wasm_bindgen(js_name = snapshotWithLayoutKeysJson)]
    pub fn snapshot_with_layout_keys_json(
        &mut self,
        document: &PptxDocument,
    ) -> Result<String, JsValue> {
        self.inner
            .snapshot_with_layout_keys_json(document.session())
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = slideLayoutKey)]
    pub fn slide_layout_key(
        &mut self,
        document: &PptxDocument,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .slide_layout_key(document.session(), slide_index)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = hitTestSlideJson)]
    pub fn hit_test_slide_json(
        &mut self,
        document: &PptxDocument,
        id: &str,
        x: f32,
        y: f32,
    ) -> Result<String, JsValue> {
        self.inner
            .hit_test_slide_json(document.session(), id, x, y)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = layoutProposalSlideJson)]
    pub fn layout_proposal_slide_json(
        &self,
        document: &PptxDocument,
        id: &str,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .layout_proposal_slide_json(document.session(), id, slide_index)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = layoutProposalDiffSlideByIdJson)]
    pub fn layout_proposal_diff_slide_by_id_json(
        &self,
        document: &PptxDocument,
        id: &str,
        slide_id: &str,
    ) -> Result<String, JsValue> {
        self.inner
            .layout_proposal_diff_slide_by_id_json(document.session(), id, slide_id)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = layoutProposalDiffSlideJson)]
    pub fn layout_proposal_diff_slide_json(
        &self,
        document: &PptxDocument,
        id: &str,
        slide_index: u32,
    ) -> Result<String, JsValue> {
        self.inner
            .layout_proposal_diff_slide_json(document.session(), id, slide_index)
            .map_err(js_error)
    }

    #[wasm_bindgen(js_name = previewShapeRectJson)]
    pub fn preview_shape_rect_json(
        &self,
        document: &PptxDocument,
        #[wasm_bindgen(unchecked_param_type = "ShapeRectPreviewRequest")] request: &JsValue,
    ) -> Result<String, JsValue> {
        let field = |name: &str| {
            js_sys::Reflect::get(request, &JsValue::from_str(name)).map_err(|_| {
                JsValue::from(JsError::new("shape rectangle preview request is invalid"))
            })
        };
        let text = |name: &str| {
            field(name)?.as_string().ok_or_else(|| {
                JsValue::from(JsError::new("shape rectangle preview request is invalid"))
            })
        };
        let coordinate = |value: f64| -> Result<i64, JsValue> {
            if value.is_finite()
                && value.fract() == 0.0
                && value >= i64::MIN as f64
                && value <= i64::MAX as f64
            {
                Ok(value as i64)
            } else {
                Err(JsError::new("shape rectangle coordinates must be integers").into())
            }
        };
        let number = |name: &str| {
            field(name)?
                .as_f64()
                .ok_or_else(|| {
                    JsValue::from(JsError::new("shape rectangle coordinates must be integers"))
                })
                .and_then(coordinate)
        };
        let slide_id = text("slideId")?;
        let shape_id = text("shapeId")?;
        let rect = pptx_edit::ShapeRect {
            x: number("x")?,
            y: number("y")?,
            width: number("width")?,
            height: number("height")?,
        };
        self.inner
            .preview_shape_rect_json(document.session(), &slide_id, &shape_id, rect)
            .map_err(js_error)
    }

    /// Writes the deck as vector PDF pages: `{ bytes, warnings }`.
    #[wasm_bindgen(js_name = exportPdf)]
    pub fn export_pdf(
        &mut self,
        document: &PptxDocument,
        options_json: &str,
    ) -> Result<JsValue, JsValue> {
        let options = pdf_request(options_json)
            .map_err(|message| JsValue::from_str(&format!("pdf-invalid: {message}")))?;
        let session = document.session();
        let renderer = &mut self.inner;
        let output = export_session_pdf(session, &options, None, |index, paint| {
            let (rendered, faces) = renderer
                .layout_for_export(session, index as u32)
                .map_err(|error| pdf_engine_error(error, RenderError::Font))?;
            if rendered.display_list.has_glyphs() && faces.fonts().font_count() == 0 {
                return Err(RenderError::NoFont.into());
            }
            paint(rendered, faces)
        })
        .map_err(map_pdf_error)?;
        let warnings = js_sys::Array::new();
        for warning in &output.warnings {
            let page = match warning.page {
                Some(page) => JsValue::from_f64(page as f64),
                None => JsValue::NULL,
            };
            let name = match &warning.kind {
                PdfWarningKind::DestinationMissing { name } => JsValue::from_str(name),
                _ => JsValue::NULL,
            };
            let entry = js_sys::Object::new();
            js_sys::Reflect::set(&entry, &"page".into(), &page)?;
            js_sys::Reflect::set(
                &entry,
                &"kind".into(),
                &JsValue::from_str(pdf_warning_kind_name(&warning.kind)),
            )?;
            js_sys::Reflect::set(&entry, &"name".into(), &name)?;
            warnings.push(&entry);
        }
        let object = js_sys::Object::new();
        js_sys::Reflect::set(
            &object,
            &"bytes".into(),
            &js_sys::Uint8Array::from(output.bytes.as_slice()),
        )?;
        js_sys::Reflect::set(&object, &"warnings".into(), &warnings)?;
        Ok(object.into())
    }
}

impl Default for PptxRenderer {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen(js_name = parsePptxJson)]
pub fn parse_pptx_json(data: &[u8]) -> Result<String, JsValue> {
    pptx_engine::parse_pptx_json(data).map_err(js_error)
}

#[wasm_bindgen(js_name = parsePptxJsonWithoutMedia)]
pub fn parse_pptx_json_without_media(data: &[u8]) -> Result<String, JsValue> {
    pptx_engine::parse_pptx_json_without_media(data).map_err(js_error)
}

/// Structured export of PPTX bytes as a snapshot, with the options of
/// `PptxDocument.exportStructuredJson`: `{"ok":true,"content"}` or `{"ok":false,"failure"}`.
/// Bytes that are not a readable PPTX throw.
#[wasm_bindgen(js_name = exportPptxStructuredJson)]
pub fn export_pptx_structured_json(data: &[u8], options: &str) -> Result<String, JsValue> {
    pptx_engine::export_pptx_structured_json(data, options).map_err(js_error)
}

/// Exports PPTX bytes as Markdown with snapshot anchors.
#[wasm_bindgen(js_name = exportPptxMarkdownJson)]
pub fn export_pptx_markdown_json(
    data: &[u8],
    options: &str,
    markdown_options: Option<String>,
) -> Result<String, JsValue> {
    let markdown_options = markdown_options.as_deref().unwrap_or("{}");
    pptx_engine::export_pptx_markdown_json(data, options, markdown_options).map_err(js_error)
}

/// Renders schema-version-1 structured content as Markdown.
#[wasm_bindgen(js_name = renderPptxMarkdownJson)]
pub fn render_pptx_markdown_json(content: &str, options: &str) -> Result<String, JsValue> {
    #[cfg(feature = "oneshot")]
    {
        pptx_engine::render_pptx_markdown_json(content, options).map_err(js_error)
    }
    #[cfg(not(feature = "oneshot"))]
    {
        let _ = (content, options);
        Err(JsValue::from_str(EDITOR_CORE_UNAVAILABLE))
    }
}

#[wasm_bindgen(js_name = compileSlideJson)]
pub fn compile_slide_json(slide_json: &str) -> Result<String, JsValue> {
    #[cfg(feature = "oneshot")]
    {
        pptx_engine::compile_slide_json(slide_json).map_err(js_error)
    }
    #[cfg(not(feature = "oneshot"))]
    {
        let _ = slide_json;
        Err(JsValue::from_str(EDITOR_CORE_UNAVAILABLE))
    }
}

#[wasm_bindgen(js_name = rendererVersion)]
pub fn renderer_version() -> String {
    pptx_engine::renderer_version().to_owned()
}

#[wasm_bindgen(js_name = decodeTiffPng)]
pub fn decode_tiff_png(data: &[u8]) -> Result<Vec<u8>, JsValue> {
    pptx_engine::decode_tiff_png(data).map_err(js_error)
}

#[cfg(not(feature = "oneshot"))]
const EDITOR_CORE_UNAVAILABLE: &str = "not available in the editor core";

fn js_error(error: pptx_engine::EngineError) -> JsValue {
    pptx_edit::wasm::to_js(error)
}

fn pdf_request(options_json: &str) -> Result<PdfOptions, String> {
    let value: serde_json::Value =
        serde_json::from_str(options_json).map_err(|error| error.to_string())?;
    let serde_json::Value::Object(fields) = value else {
        return Err("options must be an object".into());
    };
    let mut options = PdfOptions::default();
    for (field, value) in fields {
        let invalid = |error: serde_json::Error| format!("{field}: {error}");
        options = match field.as_str() {
            "slides" => options.slides(serde_json::from_value::<Vec<u32>>(value).map_err(invalid)?),
            "includeHidden" => {
                options.include_hidden(serde_json::from_value(value).map_err(invalid)?)
            }
            "title" => options.title(serde_json::from_value::<String>(value).map_err(invalid)?),
            "author" => options.author(serde_json::from_value::<String>(value).map_err(invalid)?),
            "maxBytes" => options.max_bytes(serde_json::from_value(value).map_err(invalid)?),
            _ => return Err(format!("unknown option {field}")),
        };
    }
    Ok(options)
}

/// The engine hands on the limits of layout as text.
fn pdf_engine_error(
    error: pptx_engine::EngineError,
    fallback: impl FnOnce(String) -> RenderError,
) -> RenderError {
    let limit = RenderError::ResourceLimit(String::new()).to_string();
    match error.message.strip_prefix(&limit) {
        Some(message) => RenderError::ResourceLimit(message.to_owned()),
        None if error.kind == pptx_engine::ErrorKind::ResourceLimit => {
            RenderError::ResourceLimit(error.message)
        }
        None => fallback(error.message),
    }
}

fn map_pdf_error(error: PdfExportError) -> JsValue {
    let prefix = match &error {
        PdfExportError::InvalidOptions(_) => "pdf-invalid",
        PdfExportError::Render(RenderError::ResourceLimit(_)) => "pdf-resource-limit",
        PdfExportError::Render(RenderError::Font(_) | RenderError::NoFont) => "pdf-font",
        _ => "pdf-render",
    };
    let name = match &error {
        PdfExportError::InvalidOptions(message) | PdfExportError::Pdf(message) => message.clone(),
        PdfExportError::Edit(error) => error.to_string(),
        PdfExportError::Render(error) => error.to_string(),
    };
    JsValue::from_str(&format!("{prefix}: {name}"))
}
