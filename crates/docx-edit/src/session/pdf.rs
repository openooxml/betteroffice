//! Display-list → vector PDF export, shared by the native and wasm sessions.
//!
//! Like `docx-native`'s `exportPdf`, this paints the display list the host
//! already built with the session's resident measurement fonts, the document's
//! images and navigation. Wasm has no picture rasterizer, so pictures that need
//! one come out with warnings instead of rasterized fallbacks.

use super::EditSessionCore;
use std::collections::{HashMap, HashSet};

use docx_layout::display_list::{DisplayList, Primitive};
use docx_layout::pdf::{MAX_IMAGE_BYTES, MAX_IMAGE_CACHE_BYTES, MAX_WRITER_MEMORY};

/// One PDF warning as the JS report carries it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PdfWarningEntry {
    pub page: Option<u32>,
    pub kind: &'static str,
    pub name: Option<String>,
}

/// The result of [`EditSessionCore::export_pdf`].
pub struct PdfExport {
    pub bytes: Vec<u8>,
    pub warnings: Vec<PdfWarningEntry>,
}

struct PdfRequest {
    pages: Option<Vec<u32>>,
    title: Option<String>,
    author: Option<String>,
    max_bytes: Option<u64>,
}

#[derive(Clone, Copy)]
enum ImageScope<'a> {
    Body,
    HeaderFooter(&'a str),
    Notes(bool),
}

fn scoped_image_key(scope: ImageScope<'_>, rel_id: &str) -> String {
    const SEP: char = '\u{1f}';
    match scope {
        ImageScope::Body => format!("{SEP}{rel_id}"),
        ImageScope::HeaderFooter(part) => format!("hf:{part}{SEP}{rel_id}"),
        ImageScope::Notes(false) => format!("footnotes{SEP}{rel_id}"),
        ImageScope::Notes(true) => format!("endnotes{SEP}{rel_id}"),
    }
}

fn pdf_request(options_json: &str) -> Result<PdfRequest, String> {
    let invalid = |message: &str| format!("pdf-invalid: {message}");
    let value: serde_json::Value =
        serde_json::from_str(options_json).map_err(|error| invalid(&error.to_string()))?;
    let object = value
        .as_object()
        .ok_or_else(|| invalid("options must be an object"))?;
    if !object
        .keys()
        .all(|key| ["pages", "title", "author", "maxBytes"].contains(&key.as_str()))
    {
        return Err(invalid(
            "options may only hold pages, title, author and maxBytes",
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
    let text = |key: &str| -> Result<Option<String>, String> {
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
    Ok(PdfRequest {
        pages,
        title: text("title")?,
        author: text("author")?,
        max_bytes,
    })
}

fn insert_pdf_picture(
    images: &mut HashMap<String, Vec<u8>>,
    collected: &mut u64,
    cap: u64,
    key: String,
    bytes: Vec<u8>,
) -> bool {
    let size = bytes.len() as u64;
    if size > MAX_IMAGE_BYTES {
        return false;
    }
    let Some(total) = collected.checked_add(size).filter(|total| *total <= cap) else {
        return false;
    };
    *collected = total;
    images.insert(key, bytes);
    true
}

/// The bytes the PDF painter decodes for a `media:{n}` source. Native sessions
/// take the metafile part itself; the browser session only has the display
/// copy, since it carries no picture rasterizer to replay a metafile.
fn pdf_media_bytes(core: &EditSessionCore, reference: &str) -> Option<Vec<u8>> {
    #[cfg(not(target_arch = "wasm32"))]
    {
        core.media_raster_bytes(reference)
    }
    #[cfg(target_arch = "wasm32")]
    {
        core.media_bytes(reference)
    }
}

fn collect_pdf_images(
    core: &EditSessionCore,
    primitives: &[Primitive],
    scope: ImageScope<'_>,
    images: &mut HashMap<String, Vec<u8>>,
    skipped: &mut HashSet<String>,
    collected: &mut u64,
    cap: u64,
) {
    let mut collect = |reference: &str| {
        let key = scoped_image_key(scope, reference);
        if images.contains_key(&key) || skipped.contains(reference) {
            return;
        }
        if let Some(bytes) = pdf_media_bytes(core, reference)
            && !insert_pdf_picture(images, collected, cap, key, bytes)
        {
            skipped.insert(reference.to_owned());
        }
    };
    for primitive in primitives {
        match primitive {
            Primitive::Image(image) => collect(&image.rel_id),
            Primitive::Shape(shape) => {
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

fn adapter_error_prefix(error: &docx_layout::pdf::PdfAdapterError) -> &'static str {
    use docx_layout::pdf::PdfAdapterError;
    match error {
        PdfAdapterError::ResourceLimit(_) => "pdf-resource-limit:",
        PdfAdapterError::Font(_) => "pdf-font:",
        PdfAdapterError::Render(_) => "pdf-render:",
    }
}

fn writer_error_prefix(error: &ooxml_pdf::PdfError) -> &'static str {
    match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => "pdf-resource-limit:",
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => "pdf-font:",
        _ => "pdf-render:",
    }
}

impl EditSessionCore {
    /// Paints `display_list_json` (pages selected by `options_json`) as vector
    /// PDF bytes with the session's measurement fonts and document images.
    ///
    /// Errors carry the `docx-native` prefixes (`pdf-invalid:`, `pdf-font:`,
    /// `pdf-resource-limit:`, `pdf-render:`).
    #[doc(hidden)]
    pub fn export_pdf(
        &self,
        display_list_json: &str,
        options_json: &str,
    ) -> Result<PdfExport, String> {
        let request = pdf_request(options_json)?;
        let value: serde_json::Value = serde_json::from_str(display_list_json)
            .map_err(|error| format!("pdf-invalid: {error}"))?;
        let chains: HashMap<String, Vec<u32>> = match value.get("fontChains") {
            Some(chains) => serde_json::from_value(chains.clone())
                .map_err(|error| format!("pdf-invalid: {error}"))?,
            None => HashMap::new(),
        };
        let list: DisplayList =
            serde_json::from_value(value).map_err(|error| format!("pdf-invalid: {error}"))?;
        if list.pages.is_empty() {
            return Err("pdf-invalid: document has no pages".into());
        }
        let selected: Vec<u32> = match &request.pages {
            None => (0..list.pages.len() as u32).collect(),
            Some(pages) => {
                if pages.is_empty() {
                    return Err(
                        "pdf-invalid: PDF page selection must contain at least one page".into(),
                    );
                }
                let mut selected = pages.clone();
                selected.sort_unstable();
                selected.dedup();
                selected
            }
        };
        for &index in &selected {
            let Some(page) = list.pages.get(index as usize) else {
                return Err(format!(
                    "pdf-invalid: page {index} is out of range for {} pages",
                    list.pages.len()
                ));
            };
            if page.unbuilt {
                return Err(format!(
                    "pdf-invalid: page {index} is not laid out: page is unavailable"
                ));
            }
            for (name, number) in [("width", &page.width), ("height", &page.height)] {
                if !number
                    .as_f64()
                    .is_some_and(|value| value.is_finite() && value > 0.0)
                {
                    return Err(format!("pdf-invalid: page {index} has an invalid {name}"));
                }
            }
        }
        let navigation = self.pdf_navigation(&list, &selected);
        let chains: docx_layout::text_placement::FontChains = chains
            .into_iter()
            .map(|(key, ids)| {
                (
                    key,
                    ids.into_iter().map(ooxml_text::FontId::from_u32).collect(),
                )
            })
            .collect();
        let mut images: HashMap<String, Vec<u8>> = HashMap::new();
        let mut skipped = HashSet::new();
        let mut collected = 0u64;
        for &index in &selected {
            let display_page = &list.pages[index as usize];
            collect_pdf_images(
                self,
                &display_page.primitives,
                ImageScope::Body,
                &mut images,
                &mut skipped,
                &mut collected,
                MAX_IMAGE_CACHE_BYTES,
            );
            for region in [&display_page.header, &display_page.footer]
                .into_iter()
                .flatten()
            {
                collect_pdf_images(
                    self,
                    &region.primitives,
                    ImageScope::HeaderFooter(&region.r_id),
                    &mut images,
                    &mut skipped,
                    &mut collected,
                    MAX_IMAGE_CACHE_BYTES,
                );
            }
            for area in &display_page.note_areas {
                let endnote = area.kind.as_deref() == Some("endnote");
                for primitives in [&area.separator_primitives, &area.primitives] {
                    collect_pdf_images(
                        self,
                        primitives,
                        ImageScope::Notes(endnote),
                        &mut images,
                        &mut skipped,
                        &mut collected,
                        MAX_IMAGE_CACHE_BYTES,
                    );
                }
            }
        }
        let language = self.pdf_language();
        let painted: Result<_, docx_layout::pdf::PdfAdapterError> =
            self.with_measure_fonts_ref(|fonts| {
                let mut painter = docx_layout::pdf::PdfPainter::new(language, Some(&images), None);
                painter.set_navigation(navigation);
                for &index in &selected {
                    painter.paint_page(&list.pages[index as usize], index, fonts, &chains)?;
                }
                Ok(painter.finish())
            });
        let (mut pdf_document, warnings) =
            painted.map_err(|error| format!("{} {error}", adapter_error_prefix(&error)))?;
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
        let write_options = ooxml_pdf::WriteOptions::default().max_memory(MAX_WRITER_MEMORY);
        let write_options = match request.max_bytes {
            Some(limit) => write_options.max_bytes(limit),
            None => write_options,
        };
        let output = ooxml_pdf::write(&pdf_document, &write_options)
            .map_err(|error| format!("{} {error}", writer_error_prefix(&error)))?;
        let mut entries: Vec<PdfWarningEntry> = warnings
            .iter()
            .map(|warning| {
                let name = match &warning.kind {
                    docx_layout::pdf::PdfWarningKind::DestinationMissing { name } => {
                        Some(name.clone())
                    }
                    _ => None,
                };
                PdfWarningEntry {
                    page: warning.page,
                    kind: docx_layout::pdf::pdf_warning_kind_name(&warning.kind),
                    name,
                }
            })
            .collect();
        for warning in output.warnings {
            let kind = docx_layout::pdf::PdfWarningKind::from_writer(warning.kind);
            let name = match &kind {
                docx_layout::pdf::PdfWarningKind::DestinationMissing { name } => Some(name.clone()),
                _ => None,
            };
            let entry = PdfWarningEntry {
                page: warning
                    .page
                    .and_then(|index| selected.get(index as usize))
                    .copied(),
                kind: docx_layout::pdf::pdf_warning_kind_name(&kind),
                name,
            };
            if !entries.contains(&entry) {
                entries.push(entry);
            }
        }
        Ok(PdfExport {
            bytes: output.bytes,
            warnings: entries,
        })
    }
}
