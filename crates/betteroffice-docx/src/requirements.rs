//! The fonts a document's layout asks for.

use docx_parse::notes::Note;
use docx_parse::s9::S9SectionWire;
use docx_parse::vml::Watermark;
use serde_json::{Value, json};

use betteroffice_fonts::FontNeed;

use crate::{Document, DocumentModel, Error, ParseLimits, Result};

pub(crate) fn json_error(error: serde_json::Error) -> Error {
    Error::Render(error.to_string())
}

pub(crate) fn render_error(message: String) -> Error {
    if let Some(part) = docx_parse::nesting::nesting_depth_part(&message) {
        docx_parse::ParseError::ResourceLimit {
            kind: "nestingDepth",
            part: part.to_owned(),
        }
        .into()
    } else {
        Error::Render(message)
    }
}

/// The package fields a region layout request reads, serialized as in the parsed package.
pub(crate) fn layout_package(model: &DocumentModel) -> Result<Value> {
    let notes = |notes: &[Note]| -> Vec<Value> {
        notes
            .iter()
            .map(|note| json!({"id": note.id, "noteType": note.note_type}))
            .collect()
    };
    let mut document = serde_json::Map::new();
    if let Some(sections) = &model.body.sections {
        let sections: Vec<S9SectionWire> = sections
            .iter()
            .map(|section| S9SectionWire {
                id: section.id.clone(),
                properties: section.properties.clone(),
                content_start: 0,
                content_end: 0,
            })
            .collect();
        let sections = serde_json::to_value(sections).map_err(json_error)?;
        document.insert("sections".to_owned(), sections);
    }
    if let Some(properties) = &model.body.final_section_properties {
        let properties = serde_json::to_value(properties).map_err(json_error)?;
        document.insert("finalSectionProperties".to_owned(), properties);
    }
    let theme = serde_json::to_value(&model.theme).map_err(json_error)?;
    let settings = serde_json::to_value(&model.settings).map_err(json_error)?;
    let mut package = json!({
        "document": document,
        "theme": theme,
        "settings": settings,
        "footnotes": notes(&model.footnotes),
        "endnotes": notes(&model.endnotes),
    });
    if let Some(styles) = &model.styles {
        package["styles"] = serde_json::to_value(styles).map_err(json_error)?;
    }
    let mut headers = Vec::new();
    for (id, header) in &model.headers {
        let Some(watermark) = &header.watermark else {
            continue;
        };
        let mut shape_box = serde_json::to_value(&header.watermark_box).map_err(json_error)?;
        let part = if let Some(paint) = shape_box.get_mut("paint") {
            if paint["watermark"]["kind"] != "text" {
                continue;
            }
            paint.take()
        } else {
            if !matches!(watermark, Watermark::Text { .. }) {
                continue;
            }
            let mut part = json!({"watermark": watermark});
            if !shape_box.is_null() {
                part["watermarkBox"] = shape_box;
            }
            part
        };
        headers.push(Value::Array(vec![Value::String(id.clone()), part]));
    }
    if !headers.is_empty() {
        package["headerEntries"] = Value::Array(headers);
    }
    Ok(package)
}

pub(crate) fn engine_requirements(
    engine: &docx_edit::EngineSession,
    request: &Value,
) -> Result<Vec<docx_layout::measure_blocks::FontRequirement>> {
    let requirements = engine
        .layout_font_requirements_json(&request.to_string())
        .map_err(Error::Render)?;
    let requirements: Vec<Value> =
        serde_json::from_str(&requirements).map_err(|error| Error::Render(error.to_string()))?;
    Ok(requirements
        .iter()
        .map(|value| docx_layout::measure_blocks::FontRequirement {
            key: value["key"].as_str().unwrap_or_default().to_owned(),
            family: value["family"].as_str().unwrap_or("Calibri").to_owned(),
            bold: value["bold"].as_bool().unwrap_or(false),
            italic: value["italic"].as_bool().unwrap_or(false),
            scripts: value["scripts"]
                .as_array()
                .into_iter()
                .flatten()
                .filter_map(|script| script.as_str().map(str::to_owned))
                .collect(),
            characters: Default::default(),
            runs: value["runs"]
                .as_u64()
                .map_or(0, |runs| runs.min(u64::from(u32::MAX)) as u32),
            alternates: value["alternates"]
                .as_array()
                .into_iter()
                .flatten()
                .filter_map(|family| family.as_str().map(str::to_owned))
                .collect(),
            exact_alternates: value["exactAlternates"].as_bool().unwrap_or(false),
        })
        .collect())
}

impl Document {
    /// Every family the document references, with the scripts its text uses,
    /// so a host can register faces before rendering.
    pub fn fonts_used(&self) -> Result<Vec<FontNeed>> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let engine = docx_edit::EngineSession::new(1);
            let package = if self.renders_from_model() {
                docx_edit::seed_from_parsed_docx(
                    engine.doc(),
                    self.envelope(),
                    self.original_parts.to_vec(),
                    self.source_bytes(),
                    self.source_depth,
                )
                .map_err(render_error)?;
                layout_package(self.model())?
            } else {
                let bytes = self.save()?;
                let (parsed, parts, depth, _) =
                    docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
                        &bytes,
                        docx_parse::S9ParseOptions {
                            detect_variables: false,
                            source_ordinals: true,
                            ..Default::default()
                        },
                        &ParseLimits::default(),
                        |_| None,
                    )?;
                let package = serde_json::to_value(&parsed.document.package).map_err(json_error)?;
                docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                    .map_err(render_error)?;
                package
            };
            let request = docx_edit::layout_request::region_layout_request(&package, 24.0);
            let mut request = request;
            request["measurement"] = docx_edit::layout_request::measurement(&package);
            let needs = engine_requirements(&engine, &request)?
                .into_iter()
                .map(|need| {
                    let family = if need.family.trim().is_empty() {
                        "Calibri".to_owned()
                    } else {
                        need.family
                    };
                    (family, need.scripts)
                });
            let needs = FontNeed::merge(needs);
            Ok(needs)
        })
    }
}
