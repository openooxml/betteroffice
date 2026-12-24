use std::cell::RefMut;
use std::collections::HashSet;
use std::sync::Arc;

use serde_json::{Value, json};

use super::{EngineSession, RelayoutTrigger};
use crate::identity::SourceIndex;
use crate::page_references::Contents;

impl EngineSession {
    fn contents(&self, source: &Arc<SourceIndex>) -> RefMut<'_, Contents> {
        let mut cache = self.contents.borrow_mut();
        if cache
            .as_ref()
            .is_none_or(|contents| !contents.matches(source))
        {
            *cache = Some(Contents::new(source));
        }
        let mut contents = RefMut::map(cache, |value| value.as_mut().unwrap());
        contents.sync(&self.doc, self.doc_epoch());
        contents
    }

    pub(crate) fn is_in_contents(&self, story: &str, paragraph_id: &str) -> bool {
        self.doc
            .source_index()
            .is_some_and(|source| self.contents(&source).contains(story, paragraph_id))
    }

    /// Updates the page numbers in contents fields in one local edit.
    pub(crate) fn refresh_page_numbers(&self) -> Value {
        match self.refresh() {
            Ok((changed, skipped)) if skipped.is_empty() => json!({"ok": true, "changed": changed}),
            Ok((changed, skipped)) => {
                json!({"ok": true, "changed": changed, "skipped": skipped})
            }
            Err(reason) => json!({"ok": false, "reason": reason}),
        }
    }

    fn refresh(&self) -> Result<(usize, Vec<String>), &'static str> {
        if self.partial_document.get() {
            return Err("read-only");
        }
        let source = self.doc.source_index().ok_or("no-source")?;
        let mut request = self.contents_request().ok_or("no-layout")?;
        if let Some(env) = request.get_mut("renderEnv").and_then(Value::as_object_mut) {
            env.remove("reservations");
            env.remove("revisionPreview");
        }
        let request = request.to_string();
        let epoch = self.doc_epoch();
        let mut refs = self
            .contents(&source)
            .references(&self.doc)
            .ok_or("unsettled")?;
        let changes = loop {
            let copy = Self::from_doc(self.doc.number_copy().ok_or("no-source")?);
            let changes = refs
                .settle(&copy.doc, |refs, current| {
                    let pass = copy
                        .layout_regions_for_trigger(&request, None, RelayoutTrigger::Open)
                        .ok()?;
                    if !pass.notes_converged || pass.provisional {
                        return None;
                    }
                    let pages = copy.pagination.borrow();
                    Some(refs.resolve(
                        pages.layout.as_ref()?,
                        &pages.input.as_ref()?.measured,
                        current,
                    ))
                })
                .ok_or("unsettled")?;
            let unplaced = if changes.is_empty() {
                HashSet::new()
            } else {
                copy.doc.unplaced_page_numbers(&source)
            };
            if !refs.skip(&changes, &unplaced) {
                break changes;
            }
        };
        if self.doc_epoch() != epoch {
            return Err("unsettled");
        }
        if changes.is_empty() {
            return Ok((0, refs.skipped()));
        }
        Ok((self.doc.write_page_numbers(&changes), refs.skipped()))
    }

    fn contents_request(&self) -> Option<Value> {
        let regions = self.regions.borrow();
        let request: Value = serde_json::from_str(&regions.as_ref()?.request_json).ok()?;
        (request["bodyStory"] == "body").then_some(request)
    }
}

#[cfg(test)]
mod tests;
