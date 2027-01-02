use docx_parse::equation::Equation;
use docx_parse::serializer::shape_edit::{
    change_shape, parse_shape_change, shape_from_json, shape_properties,
};
use docx_parse::shape_draft::parse_shape_draft;
use serde_json::Value;
use yrs::{Any, Assoc, Transact};

use super::args::{
    edit_ctx, image_geometry_entries, loc_index, parse_payload, text_receipt_json, writable_story,
};
use super::{EditSessionCore, EngineError, EngineResult};
use crate::batch::outcome_json;
use crate::content_controls::{ContentControlQuery, ContentControlsOptions};
use crate::policy::{Ownership, content_locked_around};
use crate::presence::encode_sticky;
use crate::{EditCtx, EditingDoc, Position, StoryRange};

/// Refuses a shape where the nearest content control locks its contents.
fn unlocked_story(doc: &EditingDoc, story: &str) -> EngineResult<()> {
    let txn = doc.yrs_doc().transact();
    if let Err((_, reason)) = Ownership::build(doc, &txn).chain(story) {
        return Err(EngineError::message(format!("invalid shape: {reason}")));
    }
    if content_locked_around(doc, &txn, story) {
        return Err(EngineError::message(
            "invalid shape: the content control around it is locked",
        ));
    }
    Ok(())
}

impl EditSessionCore {
    pub fn insert_image(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        payload_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let Any::Map(payload) = Any::from_json(payload_json).map_err(EngineError::message)? else {
            return Err(EngineError::message("insert_image expects a JSON object"));
        };
        let mut entries: Vec<_> = payload
            .iter()
            .map(|(key, value)| {
                let plain = match value {
                    Any::String(url) if key == "src" => docx_parse::data_url::plain(url),
                    _ => None,
                };
                (key.clone(), plain.map_or_else(|| value.clone(), Any::from))
            })
            .collect();
        if !payload.contains_key("noChangeAspect") {
            entries.push(("noChangeAspect".to_owned(), Any::Bool(true)));
        }
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .insert_embed(&ctx, Position::new(story, index), "image", entries)
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    /// Puts a shape, given as [`parse_shape_draft`] reads it, in place of a range. Refused before
    /// anything changes when it is not valid.
    #[allow(clippy::too_many_arguments)]
    pub fn insert_shape(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        shape_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        let shape = parse_shape_draft(shape_json).map_err(EngineError::message)?;
        // Word allows no shapes there.
        if story.starts_with("fn:") || story.starts_with("en:") {
            return Err(EngineError::message(
                "invalid shape: a footnote or endnote takes no shape",
            ));
        }
        writable_story(self.engine.doc(), story)?;
        unlocked_story(self.engine.doc(), story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let shape = serde_json::to_string(&shape).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .insert_embed_over(
                &ctx,
                StoryRange::new(story, start, end),
                "shape",
                vec![("shapeJson".to_owned(), Any::from(shape))],
            )
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    /// Puts an equation, given as OMML, in place of a range. Refused before anything changes
    /// when the OMML is not valid.
    #[allow(clippy::too_many_arguments)]
    pub fn insert_equation(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        omml: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        let equation = Equation::parse(omml).map_err(EngineError::message)?;
        writable_story(self.engine.doc(), story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .insert_equation(&ctx, StoryRange::new(story, start, end), &equation)
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    pub fn move_embed(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        to_story: &str,
        to_para_id: &str,
        to_offset: u32,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        writable_story(self.engine.doc(), to_story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let to_index = loc_index(self.engine.doc(), to_story, to_para_id, to_offset)?;
        let ctx = EditCtx::local(String::new(), String::new());
        let receipt = self
            .engine
            .doc()
            .move_embed(
                &ctx,
                Position::new(story, index),
                Position::new(to_story, to_index),
            )
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    pub fn set_content_control_value(&self, embed_id: &str, value_json: &str) -> EngineResult<()> {
        let value = Any::from_json(value_json).map_err(EngineError::message)?;
        self.select_embed_story(embed_id)?;
        let (story, index) = self
            .engine
            .doc()
            .embed_position(embed_id)
            .map_err(EngineError::message)?;
        if self.fill_text_control(&story, index, &value)? {
            return Ok(());
        }
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .set_embed_attrs_by_id(&ctx, embed_id, vec![("value".to_owned(), value)])
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn set_content_control_value_at(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        value_json: &str,
    ) -> EngineResult<()> {
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let value = Any::from_json(value_json).map_err(EngineError::message)?;
        if self.fill_text_control(story, index, &value)? {
            return Ok(());
        }
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .set_embed_attrs(
                &ctx,
                Position::new(story, index),
                vec![("value".to_owned(), value)],
            )
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn clear_content_control_value(&self, embed_id: &str) -> EngineResult<()> {
        self.select_embed_story(embed_id)?;
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .set_embed_attrs_by_id(&ctx, embed_id, vec![("value".to_owned(), Any::Null)])
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn set_image_geometry(&self, embed_id: &str, geometry_json: &str) -> EngineResult<()> {
        let entries = image_geometry_entries(geometry_json)?;
        let doc = self.engine.doc();
        let (story, _) = doc.embed_position(embed_id).map_err(EngineError::message)?;
        writable_story(doc, &story)?;
        self.select_embed_story(embed_id)?;
        let ctx = EditCtx::local(String::new(), String::new());
        doc.set_embed_attrs_by_id(&ctx, embed_id, entries)
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn set_image_geometry_at(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        geometry_json: &str,
    ) -> EngineResult<()> {
        let entries = image_geometry_entries(geometry_json)?;
        let doc = self.engine.doc();
        writable_story(doc, story)?;
        let at = Position::new(story, loc_index(doc, story, para_id, offset)?);
        if doc
            .embed_kind(&at)
            .map_err(EngineError::message)?
            .as_deref()
            != Some("image")
        {
            return Err(EngineError::message(format!(
                "offset {offset} of paragraph {para_id:?} holds no image"
            )));
        }
        let ctx = EditCtx::local(String::new(), String::new());
        doc.set_embed_attrs(&ctx, at, entries)
            .map(|_| ())
            .map_err(EngineError::message)
    }

    /// Changes the shape with a drawing ID; see [`Self::set_shape_at`].
    pub fn set_shape(&self, shape_id: &str, change_json: &str) -> EngineResult<()> {
        let at = self.shape_by_id(shape_id)?;
        self.undo.select_story(&at.story);
        self.change_shape_at(at, change_json)
    }

    /// Changes any of the `width`, `height`, `position`, `wrap`, `fill` and `outline` of the shape
    /// at an offset, in one local step. Like a picture's frame, the change is never a suggestion.
    /// Refused before anything changes when it is not valid or cannot be saved whole.
    pub fn set_shape_at(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        change_json: &str,
    ) -> EngineResult<()> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        self.change_shape_at(Position::new(story, index), change_json)
    }

    /// The current values of what [`Self::set_shape`] changes, as JSON.
    pub fn shape_properties(&self, shape_id: &str) -> EngineResult<String> {
        self.shape_value(&self.shape_by_id(shape_id)?)
            .and_then(|shape| self.read_shape_properties(shape))
    }

    pub fn shape_properties_at(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
    ) -> EngineResult<String> {
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        self.shape_value(&Position::new(story, index))
            .and_then(|shape| self.read_shape_properties(shape))
    }

    fn read_shape_properties(&self, shape: Value) -> EngineResult<String> {
        let shape = shape_from_json(&shape).map_err(EngineError::message)?;
        Ok(shape_properties(&shape).to_string())
    }

    fn change_shape_at(&self, at: Position, change_json: &str) -> EngineResult<()> {
        let change = parse_shape_change(change_json).map_err(EngineError::message)?;
        let doc = self.engine.doc();
        writable_story(doc, &at.story)?;
        let shape = self.shape_value(&at)?;
        unlocked_story(doc, &at.story)?;
        let refuse = |reason: &str| EngineError::message(format!("invalid shape: {reason}"));
        let mut source = None;
        // A shape that was read from a file has an ID and a name; a new one has neither yet.
        let from_file = shape["id"].is_string() || shape["name"].is_string();
        if from_file && shape["drawingModel"]["shapeSource"].is_null() {
            let index = doc
                .source_index()
                .ok_or_else(|| refuse("the file it came from is not available"))?;
            let model = shape_from_json(&shape).map_err(EngineError::message)?;
            let key = doc
                .paragraph_index(&at.story)
                .map_err(EngineError::message)?
                .para_at(at.index)
                .map(|para| para.para_id.to_string())
                .unwrap_or_default();
            source = Some(
                index
                    .shape_source(&at.story, &key, &model)
                    .map_err(refuse)?,
            );
        }
        let Some(changed) =
            change_shape(&shape, source.as_deref(), &change).map_err(EngineError::message)?
        else {
            return Ok(());
        };
        let ctx = EditCtx::local(String::new(), String::new());
        let entry = ("shapeJson".to_owned(), Any::from(changed.to_string()));
        doc.set_embed_attrs(&ctx, at, vec![entry])
            .map(|_| ())
            .map_err(EngineError::message)
    }

    fn shape_value(&self, at: &Position) -> EngineResult<Value> {
        let doc = self.engine.doc();
        let json = doc
            .shape_json(at)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("invalid shape: there is no shape there"))?;
        docx_parse::json::reparse_scanned_model(&json, doc.package_depth.get())
            .map_err(EngineError::message)
    }

    fn shape_by_id(&self, shape_id: &str) -> EngineResult<Position> {
        let doc = self.engine.doc();
        let depth = doc.package_depth.get();
        let mut found = doc.shapes().into_iter().filter(|(_, json)| {
            docx_parse::json::reparse_scanned_model::<Value>(json, depth).is_ok_and(|shape| {
                match shape["id"].as_str() {
                    Some(id) => id == shape_id,
                    None => shape_id.is_empty() && shape["name"].is_string(),
                }
            })
        });
        match (found.next(), found.next()) {
            (Some((at, _)), None) => Ok(at),
            (None, _) => Err(EngineError::message(format!(
                "invalid shape: no shape has the id {shape_id:?}"
            ))),
            _ => Err(EngineError::message(format!(
                "invalid shape: more than one shape has the id {shape_id:?}"
            ))),
        }
    }

    pub fn insert_page_break(&self, story: &str, para_id: &str, offset: u32) -> EngineResult<()> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .insert_embed(&ctx, Position::new(story, index), "pageBreak", vec![])
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn insert_section_break(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        break_type: &str,
    ) -> EngineResult<()> {
        writable_story(self.engine.doc(), story)?;
        if !matches!(
            break_type,
            "nextPage" | "continuous" | "oddPage" | "evenPage"
        ) {
            return Err(EngineError::message(format!(
                "unknown section break type {break_type:?}"
            )));
        }
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .insert_embed(
                &ctx,
                Position::new(story, index),
                "sectionBreak",
                vec![("type".to_owned(), Any::from(break_type))],
            )
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn insert_watermark(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        watermark_json: &str,
    ) -> EngineResult<()> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let value: Value = serde_json::from_str(watermark_json).map_err(EngineError::message)?;
        if !value.is_object() {
            return Err(EngineError::message(
                "insert_watermark expects a JSON object",
            ));
        }
        let payload = parse_payload(Some(&value))?;
        let ctx = EditCtx::local(String::new(), String::new());
        self.engine
            .doc()
            .insert_embed(&ctx, Position::new(story, index), "watermark", payload)
            .map(|_| ())
            .map_err(EngineError::message)
    }

    pub fn set_paragraph_attr(
        &self,
        para_id: &str,
        key: &str,
        value_json: &str,
    ) -> EngineResult<()> {
        let value = Any::from_json(value_json).map_err(EngineError::message)?;
        self.engine
            .doc()
            .set_paragraph_attr(para_id, key, value)
            .map_err(EngineError::from)
    }

    fn select_embed_story(&self, embed_id: &str) -> EngineResult<()> {
        let story = self
            .engine
            .doc()
            .embed_story(embed_id)
            .map_err(EngineError::message)?;
        self.undo.select_story(&story);
        Ok(())
    }

    /// Fills the text control at `index` of `story` with a string value; `false` when the embed
    /// there is not a text control.
    pub(crate) fn fill_text_control(
        &self,
        story: &str,
        index: u32,
        value: &Any,
    ) -> EngineResult<bool> {
        let doc = self.engine.doc();
        if !doc
            .text_control_at(story, index)
            .map_err(EngineError::message)?
        {
            return Ok(false);
        }
        let Any::String(text) = value else {
            return Err(EngineError::message(
                "a plain- or rich-text content control takes a string value",
            ));
        };
        match doc
            .fill_text_control_at(story, index, text, &self.undo)
            .map_err(EngineError::message)?
        {
            Ok(_) => Ok(true),
            Err(refusal) => Err(EngineError::message(format!(
                "{}: {}",
                serde_json::to_value(refusal.failure.code)
                    .ok()
                    .and_then(|code| code.as_str().map(str::to_owned))
                    .unwrap_or_default(),
                refusal.failure.message
            ))),
        }
    }

    pub fn content_control_targets_json(&self) -> EngineResult<String> {
        let doc = self.engine.doc();
        let txn = doc.yrs_doc().transact();
        // Read under `txn`, which holds commits off: what the answer is built from.
        let (revision, structure) = {
            let revisions = doc.story_revisions.lock().unwrap();
            (revisions.current, revisions.structure)
        };
        let source = doc.source_metadata();
        if let Some(cached) = self.control_targets.borrow_mut().as_mut()
            && cached.structure == structure
            && same_source(&cached.source, &source)
            && doc
                .stories_changed_since(cached.revision)
                .1
                .iter()
                .all(|story| !cached.reads.contains(story))
        {
            cached.revision = revision;
            return Ok(cached.json.clone());
        }
        self.control_targets.replace(None);
        let inventory = crate::content_controls::Inventory::build(doc, &txn)
            .map_err(|failure| EngineError::message(failure.message))?;
        drop(txn);
        let mut values = Vec::new();
        for record in inventory
            .records
            .into_iter()
            .filter(|record| record.listed && !record.alias)
        {
            let raw = match record.site {
                crate::content_controls::Site::Inline { raw, .. }
                | crate::content_controls::Site::Block { raw, .. } => raw,
                _ => continue,
            };
            let position = self
                .engine
                .doc()
                .cached_sticky_index(&record.story, raw, Assoc::After)
                .map_err(EngineError::message)?
                .ok_or_else(|| EngineError::message("control could not be made sticky"))?;
            values.push(serde_json::json!({"control":record.control,"at":{"story":record.story,"index":raw,"encoded":encode_sticky(&position)}}));
        }
        let json = serde_json::to_string(&values).map_err(EngineError::message)?;
        self.control_targets.replace(Some(ControlTargets {
            revision,
            structure,
            source,
            reads: inventory.reads,
            json: json.clone(),
        }));
        Ok(json)
    }

    pub fn repeat_content_control_at(
        &self,
        story: &str,
        index: u32,
        remove: bool,
    ) -> EngineResult<bool> {
        self.engine
            .doc()
            .repeat_control_at(&EditCtx::local("", ""), story, index, remove)
            .map_err(EngineError::message)
    }

    pub fn set_content_control_value_index(
        &self,
        story: &str,
        index: u32,
        json: &str,
    ) -> EngineResult<()> {
        let value = Any::from_json(json).map_err(EngineError::message)?;
        if self.fill_text_control(story, index, &value)? {
            return Ok(());
        }
        if !matches!(
            self.engine
                .doc()
                .embed_kind(&Position::new(story, index))
                .map_err(EngineError::message)?
                .as_deref(),
            Some("sdt" | "blockSdt")
        ) {
            return Err(EngineError::message("unknown-control"));
        }
        self.engine
            .doc()
            .set_embed_attrs(
                &EditCtx::local("", ""),
                Position::new(story, index),
                vec![("value".to_owned(), value)],
            )
            .map(|_| ())
            .map_err(EngineError::message)
    }

    /// The content controls of the committed state:
    /// `{"stories"?,"maxControls"?,"maxBytes"?}` -> `{"ok":true,"version","content"}` or
    /// `{"ok":false,"version","failure"}`. Control ids and anchors are scoped to the returned
    /// version. Reads only.
    pub fn list_content_controls_json(&self, options: &str) -> EngineResult<String> {
        let options: ContentControlsOptions =
            serde_json::from_str(options).map_err(EngineError::message)?;
        outcome_json(&self.engine.doc().list_content_controls(&options))
            .map_err(EngineError::message)
    }

    /// [`EditSessionCore::list_content_controls_json`] keeping the controls that match `query`
    /// (`{"kind":"id","controlId"}`, `{"kind":"tag","tag"}`, `{"kind":"ooxmlId","ooxmlId"}` or
    /// `{"kind":"alias","alias"}`) exactly.
    pub fn find_content_controls_json(&self, query: &str, options: &str) -> EngineResult<String> {
        let query: ContentControlQuery =
            serde_json::from_str(query).map_err(EngineError::message)?;
        let options: ContentControlsOptions =
            serde_json::from_str(options).map_err(EngineError::message)?;
        outcome_json(&self.engine.doc().find_content_controls(&query, &options))
            .map_err(EngineError::message)
    }
}

/// A [`EditSessionCore::content_control_targets_json`] answer and what it read:
/// it holds while the story structure and source are unchanged and no story
/// its controls read was stamped since `revision`.
pub(crate) struct ControlTargets {
    revision: u64,
    structure: u64,
    source: Option<std::sync::Arc<crate::seed::SourceMetadata>>,
    reads: std::collections::HashSet<String>,
    json: String,
}

fn same_source(
    left: &Option<std::sync::Arc<crate::seed::SourceMetadata>>,
    right: &Option<std::sync::Arc<crate::seed::SourceMetadata>>,
) -> bool {
    match (left, right) {
        (Some(left), Some(right)) => std::sync::Arc::ptr_eq(left, right),
        (left, right) => left.is_none() && right.is_none(),
    }
}
