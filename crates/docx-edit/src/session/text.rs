use serde_json::{Value, json};
use yrs::Any;

use super::args::{
    apply_mark, edit_ctx, find_para_span, json_to_any, loc_index, parse_inline_format_delta,
    parse_para_attr_delta, text_receipt_json, writable_story,
};
use super::{EditSessionCore, EngineError, EngineResult};
use crate::ops::text::edit_text;
use crate::{FormatPolicy, MergeDirection, ParaAttrDelta, ParaSelector, Position, StoryRange};

/// `{reason: count}` for the paragraphs a formatting edit kept unchanged.
pub(super) fn kept_counts(kept: &crate::KeptUnchanged) -> serde_json::Map<String, Value> {
    kept.iter()
        .map(|(reason, count)| (reason.as_str().to_owned(), json!(count)))
        .collect()
}

/// `{"keptUnchanged": {reason: count}}` for the paragraphs a formatting edit kept unchanged.
fn kept_json(kept: &crate::KeptUnchanged) -> String {
    json!({ "keptUnchanged": kept_counts(kept) }).to_string()
}

impl EditSessionCore {
    pub fn insert_text(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        text: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        self.on_stack(|| {
            writable_story(self.engine.doc(), story)?;
            let at = loc_index(self.engine.doc(), story, para_id, offset)?;
            let ctx = edit_ctx(author_name, author_date)?;
            let text = &*edit_text(text);
            let doc = self.engine.doc();
            let before = doc.committed_epoch();
            let indexed = doc
                .paragraph_index(story)
                .map_err(EngineError::message)?
                .para_at(at)
                .is_some_and(|paragraph| paragraph.node_start <= at && at <= paragraph.pilcrow);
            let mut attrs = None;
            let receipt = self
                .engine
                .doc()
                .insert_text_observed(
                    &ctx,
                    Position::new(story, at),
                    text,
                    FormatPolicy::Inherit,
                    |effective| attrs = Some(effective.clone()),
                )
                .map_err(EngineError::message)?;
            if indexed {
                if let Some(attrs) = attrs.as_ref() {
                    doc.advance_indexes_after_formatted_text_insert(
                        story,
                        before,
                        doc.committed_epoch(),
                        at,
                        text,
                        Some(attrs),
                    );
                } else {
                    doc.advance_indexes_after_text_insert(
                        story,
                        before,
                        doc.committed_epoch(),
                        at,
                        text,
                    );
                }
            }
            Ok(text_receipt_json(receipt))
        })
    }

    pub fn edit_text_resident(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        text: Option<String>,
    ) -> EngineResult<String> {
        self.on_stack(|| {
            writable_story(self.engine.doc(), story)?;
            let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
            let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
            let range = StoryRange::new(story, start, end);
            let text = text
                .as_deref()
                .map(|text| self.engine.doc().replacement_text(&range, text));
            if !self
                .engine
                .takes_resident_text_edit(story, start_para, end_para, text.as_deref())
            {
                self.resident_text_edit.replace(None);
                return match text {
                    Some(text) if start != end => self.replace_range(
                        story,
                        start_para,
                        start_offset,
                        end_para,
                        end_offset,
                        &text,
                        None,
                        None,
                    ),
                    Some(text) => {
                        self.insert_text(story, start_para, start_offset, &text, None, None)
                    }
                    None => self.delete_range(
                        story,
                        start_para,
                        start_offset,
                        end_para,
                        end_offset,
                        None,
                        None,
                    ),
                };
            }
            let receipt = self
                .engine
                .edit_resident_text(range, text.as_deref(), true)
                .map_err(EngineError::message)?;
            self.resident_text_edit
                .replace(Some((story.to_owned(), self.engine.doc_epoch())));
            Ok(text_receipt_json(receipt))
        })
    }

    /// [`Self::edit_text_resident`] of `text` typed at the cursor over the
    /// collapsed or one-paragraph range with the cursor formatting
    /// `delta_json` (a [`Self::format_range`] delta): one edit that leaves
    /// what typing it and then formatting it with the delta would. `None`,
    /// changing nothing, where the edit cannot go so: the text is empty, the
    /// delta sets nothing or is refused, or the edit does not take the
    /// resident path. The caller then types and formats it as two edits.
    #[allow(clippy::too_many_arguments)]
    pub fn edit_text_resident_marked(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        text: &str,
        delta_json: &str,
    ) -> EngineResult<Option<String>> {
        self.on_stack(|| {
            writable_story(self.engine.doc(), story)?;
            let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
            let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
            let range = StoryRange::new(story, start, end);
            let text = &*self.engine.doc().replacement_text(&range, text);
            let Some(marks) = parse_inline_format_delta(delta_json)
                .ok()
                .and_then(|delta| crate::format::CaretMarks::new(&delta))
            else {
                return Ok(None);
            };
            if !self
                .engine
                .takes_resident_text_edit(story, start_para, end_para, Some(text))
            {
                return Ok(None);
            }
            let receipt = self
                .engine
                .edit_resident_text_marked(range, Some(text), true, Some(&marks))
                .map_err(EngineError::message)?;
            self.resident_text_edit
                .replace(Some((story.to_owned(), self.engine.doc_epoch())));
            Ok(Some(text_receipt_json(receipt)))
        })
    }

    #[allow(clippy::too_many_arguments)]
    pub fn delete_range(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let doc = self.engine.doc();
        let before = doc.committed_epoch();
        let indexed = !ctx.is_suggesting()
            && doc
                .segment_index(story)
                .map_err(EngineError::message)?
                .is_text_range(start, end)
            && doc
                .paragraph_index(story)
                .map_err(EngineError::message)?
                .para_at(start)
                .is_some_and(|paragraph| paragraph.node_start <= start && end <= paragraph.pilcrow);
        let receipt = self
            .engine
            .doc()
            .delete_range(&ctx, StoryRange::new(story, start, end))
            .map_err(EngineError::message)?;
        if indexed {
            doc.advance_indexes_after_text_delete(story, before, doc.committed_epoch(), start, end);
        }
        Ok(text_receipt_json(receipt))
    }

    #[allow(clippy::too_many_arguments)]
    pub fn replace_range(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        text: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let doc = self.engine.doc();
        let before = doc.committed_epoch();
        // Typing over text in a cell (an IME composition step) leaves the tables as they were.
        // Only nested stories hold cells, so a root story skips the read.
        let in_paragraph = !ctx.is_suggesting()
            && crate::structured::source::story_root(story) != story
            && doc.holds_only_text(story, start, end);
        let receipt = doc
            .replace_range(&ctx, StoryRange::new(story, start, end), text)
            .map_err(EngineError::message)?;
        if in_paragraph {
            doc.keep_table_structure(story, before, doc.committed_epoch(), end - start);
        }
        Ok(text_receipt_json(receipt))
    }

    pub fn insert_line_break(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let at = loc_index(self.engine.doc(), story, para_id, offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .insert_hard_break(&ctx, Position::new(story, at))
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    pub fn split_paragraph(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let at = loc_index(self.engine.doc(), story, para_id, offset)?;
        let receipt = if author_name.is_none() && author_date.is_none() {
            let receipt = self
                .engine
                .split_resident_paragraph(Position::new(story, at))
                .map_err(EngineError::message)?;
            self.resident_text_edit
                .replace(Some((story.to_owned(), self.engine.doc_epoch())));
            receipt
        } else {
            let ctx = edit_ctx(author_name, author_date)?;
            self.engine
                .doc()
                .split_paragraph(&ctx, Position::new(story, at), None)
                .map_err(EngineError::message)?
        };
        Ok(json!({
            "firstParaId": receipt.first_para_id,
            "secondParaId": receipt.second_para_id,
            "revisionId": receipt.revision_ids.into_iter().next(),
        })
        .to_string())
    }

    pub fn merge_paragraphs(
        &self,
        story: &str,
        para_id: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        // Validate story membership (story-scoped "not found") before merging.
        find_para_span(self.engine.doc(), story, para_id)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .merge_paragraphs(&ctx, para_id, MergeDirection::Forward)
            .map_err(EngineError::message)?;
        Ok(json!({ "revisionId": receipt.revision_ids.into_iter().next() }).to_string())
    }

    pub fn toggle_mark(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        mark_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        self.engine.doc().refuse_cell_write(story)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        apply_mark(
            self.engine.doc(),
            &ctx,
            StoryRange::new(story, start, end),
            mark_json,
        )
        .map(|kept| kept_json(&kept))
    }

    pub fn format_range(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        delta_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        self.engine.doc().refuse_cell_write(story)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let delta = parse_inline_format_delta(delta_json)?;
        self.engine
            .doc()
            .format_range_keeping(&ctx, StoryRange::new(story, start, end), &delta)
            .map(|(_, kept)| kept_json(&kept))
            .map_err(EngineError::from)
    }

    pub fn set_hyperlink(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        hyperlink_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<()> {
        writable_story(self.engine.doc(), story)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let value: Value = serde_json::from_str(hyperlink_json).map_err(EngineError::message)?;
        let hyperlink = if value.is_null() {
            None
        } else if value.is_object() {
            Some(json_to_any(&value)?)
        } else {
            return Err(EngineError::message(
                "set_hyperlink expects an object or null",
            ));
        };
        self.engine
            .doc()
            .set_hyperlink(&ctx, StoryRange::new(story, start, end), hyperlink)
            .map(|_| ())
            .map_err(EngineError::from)
    }

    pub fn clear_formatting(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        self.engine.doc().refuse_cell_write(story)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        self.engine
            .doc()
            .clear_formatting_keeping(&ctx, StoryRange::new(story, start, end))
            .map(|(_, kept)| kept_json(&kept))
            .map_err(EngineError::from)
    }

    pub fn next_paragraph_style(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
    ) -> EngineResult<Option<String>> {
        let span = find_para_span(self.engine.doc(), story, para_id)?;
        if offset != span.pilcrow - span.start {
            return Ok(None);
        }
        let styles = self.paragraph_style_resolver()?;
        let Some(styles) = styles.as_ref() else {
            return Ok(None);
        };
        let current = self
            .engine
            .doc()
            .selection_context(&StoryRange::new(story, span.pilcrow, span.pilcrow))
            .map_err(EngineError::message)?
            .style_id;
        Ok(styles.next_paragraph_style(current.as_deref()))
    }

    /// Whether the style the paragraph has now, or the default paragraph style when it names none,
    /// numbers it. `None` for a session without a source package, which holds no styles.
    pub fn paragraph_style_numbers(
        &self,
        story: &str,
        para_id: &str,
    ) -> EngineResult<Option<bool>> {
        let span = find_para_span(self.engine.doc(), story, para_id)?;
        let styles = self.paragraph_style_resolver()?;
        let Some(styles) = styles.as_ref() else {
            return Ok(None);
        };
        let current = self
            .engine
            .doc()
            .selection_context(&StoryRange::new(story, span.pilcrow, span.pilcrow))
            .map_err(EngineError::message)?
            .style_id;
        Ok(Some(styles.paragraph_style_numbers(current.as_deref())))
    }

    /// Whether the list the paragraph is on defines `level`: a list the editor created defines
    /// every level, a source list the levels its numbering holds. `None` for a paragraph on no
    /// list, or on a source list in a session without a source package.
    pub fn list_level_defined(
        &self,
        story: &str,
        para_id: &str,
        level: u32,
    ) -> EngineResult<Option<bool>> {
        let doc = self.engine.doc();
        let span = find_para_span(doc, story, para_id)?;
        let properties = doc
            .selection_context(&StoryRange::new(story, span.pilcrow, span.pilcrow))
            .map_err(EngineError::message)?
            .paragraph_properties;
        Ok(crate::list_definitions::list_defines_level(
            &properties,
            doc.source_metadata().as_deref(),
            level,
        ))
    }

    #[allow(clippy::too_many_arguments)]
    pub fn apply_paragraph_style(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        style_id: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<()> {
        self.engine.doc().refuse_cell_write(story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let selector = ParaSelector::Range(StoryRange::new(story, start, end));
        let ctx = edit_ctx(author_name, author_date)?;
        let styles = self.paragraph_style_resolver()?;
        if let Some(styles) = styles.as_ref() {
            self.engine
                .doc()
                .restyle_paragraphs(&ctx, &selector, style_id, styles)
                .map(|_| ())
                .map_err(EngineError::message)
        } else {
            let mut delta = ParaAttrDelta::default();
            delta
                .other
                .insert("pStyle".to_owned(), Some(Any::from(style_id)));
            self.engine
                .doc()
                .set_paragraph_attrs(&ctx, &selector, &delta)
                .map(|_| ())
                .map_err(EngineError::message)
        }
    }

    #[allow(clippy::too_many_arguments)]
    pub fn set_paragraph_attrs(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
        attrs_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<()> {
        self.engine.doc().refuse_cell_write(story)?;
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let selector = ParaSelector::Range(StoryRange::new(story, start, end));
        let delta = parse_para_attr_delta(attrs_json)?;
        let ctx = edit_ctx(author_name, author_date)?;
        self.engine
            .doc()
            .set_paragraph_attrs(&ctx, &selector, &delta)
            .map(|_| ())
            .map_err(EngineError::message)
    }
}
