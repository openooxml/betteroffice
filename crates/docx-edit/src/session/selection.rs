use serde_json::json;
use yrs::updates::decoder::Decode;
use yrs::{Assoc, ReadTxn, StateVector, StickyIndex, Transact, Transaction};

use super::args::{IndexedLoc, attrs_value, index_loc, loc_index, tri_state_value};
use super::{
    EditSessionCore, EngineError, EngineResult, LocalCellPoint, LocalCellSelection, LocalSelection,
    RangeEnds, Since,
};
use crate::presence::{encode_sticky, resolve_sticky_selection};
use crate::sticky_positions::Later;
use crate::{EditTextView, Loc, LocRange, StoryRange, TableRange};

fn state_vector(doc: &yrs::Doc) -> EngineResult<StateVector> {
    let txn = doc.try_transact().map_err(EngineError::message)?;
    Ok(txn.state_vector())
}

impl EditSessionCore {
    /// Stores this peer's anchor and head as sticky positions, replacing any
    /// previous selection. Both endpoints must lie in `story`. The positions
    /// live outside the yrs document, so they are never serialized as content
    /// or carried in an update. `Assoc::After` makes a collapsed caret advance
    /// with text inserted at it.
    #[allow(clippy::too_many_arguments)]
    pub fn set_selection(
        &self,
        story: &str,
        anchor_para: &str,
        anchor_offset: u32,
        head_para: &str,
        head_offset: u32,
    ) -> EngineResult<()> {
        let anchor_index = loc_index(self.engine.doc(), story, anchor_para, anchor_offset)?;
        let head_index = loc_index(self.engine.doc(), story, head_para, head_offset)?;
        self.select_indexes(story, anchor_index, head_index)
    }

    /// Typing with the caret inside a surrogate pair lands before the pair,
    /// while the sticky head stays inside it: collapse the selection after the
    /// inserted text instead.
    pub(crate) fn settle_snapped_input(
        &self,
        story: &str,
        requested: &IndexedLoc,
        receipt: &crate::Receipt,
    ) -> EngineResult<()> {
        self.forget_emptied();
        let Some(range) = receipt.range.as_ref() else {
            return Ok(());
        };
        if range.start.para == requested.para_id && range.start.offset == requested.offset {
            return Ok(());
        }
        let end = self
            .engine
            .doc()
            .locate_range(range)
            .map_err(EngineError::message)?
            .end;
        self.select_indexes(story, end, end)
    }

    /// Marks the selected caret as all that is left of a range that other peers
    /// deleted, where the range was kept outside this session.
    pub fn mark_selection_emptied(&self) {
        if let Some(selection) = self.selection.borrow_mut().as_mut() {
            selection.emptied = selection.since.is_none();
        }
    }

    /// Only [`Self::merge_remote`] marks a selection as emptied, and every act of one's own ends
    /// that. What a program writes through this session is none.
    pub(crate) fn forget_emptied(&self) {
        if let Some(selection) = self.selection.borrow_mut().as_mut() {
            selection.emptied = false;
        }
    }

    fn select_indexes(&self, story: &str, anchor_index: u32, head_index: u32) -> EngineResult<()> {
        let (anchor, head, since) = self.sticky_ends(story, anchor_index, head_index)?;
        self.engine.set_resident_caret_head(
            (story == "body" || story.starts_with("body:"))
                .then(|| (story.to_owned(), head.clone())),
        );
        *self.selection.borrow_mut() = Some(LocalSelection {
            story: story.to_owned(),
            anchor,
            origin: head.clone(),
            head,
            since,
            emptied: false,
        });
        self.undo.select_story(story);
        Ok(())
    }

    /// The sticky anchor and head of a selection, each on the unit after it, and
    /// for a range what tells the units that came later.
    fn sticky_ends(
        &self,
        story: &str,
        anchor_index: u32,
        head_index: u32,
    ) -> EngineResult<(StickyIndex, StickyIndex, Option<Since>)> {
        let doc = self.engine.doc();
        let anchor = doc
            .cached_sticky_index(story, anchor_index, Assoc::After)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("selection anchor could not be made sticky"))?;
        if anchor_index == head_index {
            return Ok((anchor.clone(), anchor, None));
        }
        let head = doc
            .cached_sticky_index(story, head_index, Assoc::After)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("selection head could not be made sticky"))?;
        let doc = doc.yrs_doc();
        let since = Since {
            age: self.arrivals.borrow_mut().next(),
            clock: state_vector(doc)?.get(&doc.client_id()),
        };
        Ok((anchor, head, Some(since)))
    }

    /// Where a range stands that was chosen before all that came `since`, as
    /// [`EditingDoc::range_left`](crate::EditingDoc::range_left) tells. Where no update came since,
    /// what is missing was deleted here: that is not told.
    fn range_ends(
        &self,
        story: &str,
        anchor: &StickyIndex,
        head: &StickyIndex,
        since: Since,
    ) -> Result<RangeEnds, String> {
        let doc = self.engine.doc();
        let (at_anchor, at_head) = doc.resolve_cached_sticky_selection(story, anchor, head)?;
        let arrivals = self.arrivals.borrow();
        let range = (at_anchor.min(at_head), at_anchor.max(at_head));
        let others = anchor != head && arrivals.any_since(since.age);
        let (from, to) = if others && range.0 < range.1 {
            let own = doc.yrs_doc().client_id();
            let known = |txn: &Transaction| {
                let now = txn.state_vector();
                now.iter()
                    .map(|(client, clock)| {
                        let before = match *client == own {
                            true => Some(since.clock),
                            false => arrivals.since(since.age, *client),
                        };
                        (*client, before.unwrap_or(*clock))
                    })
                    .collect()
            };
            doc.range_left(story, range, known, |id| {
                if id.client == own {
                    return (id.clock >= since.clock).then_some(Later::Here);
                }
                let came = arrivals.since(since.age, id.client)?;
                (id.clock >= came).then_some(Later::Elsewhere)
            })?
        } else {
            range
        };
        let (anchor, head) = match (from == to, at_anchor < at_head) {
            (true, _) => (at_head, at_head),
            (_, true) => (from, to),
            (_, false) => (to, from),
        };
        Ok(RangeEnds {
            anchor,
            head,
            emptied: others && from == to,
            cut: (from, to) != range,
        })
    }

    /// Where `selection` stands now.
    fn standing(&self, selection: &LocalSelection) -> EngineResult<RangeEnds> {
        let LocalSelection {
            story,
            anchor,
            head,
            ..
        } = selection;
        match selection.since {
            Some(since) => self.range_ends(story, anchor, head, since),
            None => self
                .engine
                .doc()
                .resolve_cached_sticky_selection(story, anchor, head)
                .map(|(anchor, head)| RangeEnds {
                    anchor,
                    head,
                    emptied: false,
                    cut: false,
                }),
        }
        .map_err(EngineError::message)
    }

    /// Where the anchor and head of `selection` stand now.
    pub(crate) fn selection_ends(&self, selection: &LocalSelection) -> EngineResult<(u32, u32)> {
        self.standing(selection)
            .map(|ends| (ends.anchor, ends.head))
    }

    /// Runs `merge`, which applies an update of another peer, and keeps what came with it. A range
    /// keeps its two positions, but for one that others wrote at an edge of: that is set anew.
    /// Where nothing is left of it, it becomes a caret that is marked as `emptied`, where the head
    /// stood that it was made with.
    pub(crate) fn merge_remote<T>(
        &self,
        merge: impl FnOnce() -> EngineResult<T>,
    ) -> EngineResult<T> {
        let doc = self.engine.doc();
        let before = (state_vector(doc.yrs_doc())?, doc.committed_epoch());
        let held = self.selection.borrow().as_ref().is_some_and(|selection| {
            selection.since.is_some()
                && self
                    .selection_ends(selection)
                    .is_ok_and(|(anchor, head)| anchor != head)
        });
        let merged = merge();
        if doc.committed_epoch() == before.1 {
            return merged;
        }
        self.arrivals
            .borrow_mut()
            .add(&before.0, &state_vector(doc.yrs_doc())?);
        if held
            && let Some(selection) = self.selection.borrow_mut().as_mut()
            && let Ok(mut ends) = self.standing(selection)
            && (ends.emptied || ends.cut)
        {
            if ends.emptied {
                let made = doc.cached_sticky_offset(&selection.story, &selection.origin);
                ends.head = made.ok().flatten().unwrap_or(ends.head);
                ends.anchor = ends.head;
                (selection.since, selection.emptied) = (None, true);
            }
            if let Ok((anchor, head)) = self.sticky_range(&selection.story, ends) {
                (selection.anchor, selection.head) = (anchor, head);
            }
        }
        merged
    }

    fn sticky_range(
        &self,
        story: &str,
        ends: RangeEnds,
    ) -> EngineResult<(StickyIndex, StickyIndex)> {
        let at = |index| {
            self.engine
                .doc()
                .cached_sticky_index(story, index, Assoc::After)
                .map_err(EngineError::message)?
                .ok_or_else(|| EngineError::message("selection end could not be made sticky"))
        };
        Ok((at(ends.anchor)?, at(ends.head)?))
    }

    /// The selection from anchor to head as [`EditSessionCore::encoded_selection`]
    /// gives this peer's own, without selecting it, and for a range with two
    /// numbers `since` that tell what came later. Resolve it with
    /// [`EditSessionCore::resolve_sticky_selection`] of this session.
    pub fn encode_sticky_selection(
        &self,
        story: &str,
        anchor_para: &str,
        anchor_offset: u32,
        head_para: &str,
        head_offset: u32,
    ) -> EngineResult<String> {
        let anchor_index = loc_index(self.engine.doc(), story, anchor_para, anchor_offset)?;
        let head_index = loc_index(self.engine.doc(), story, head_para, head_offset)?;
        let (anchor, head, since) = self.sticky_ends(story, anchor_index, head_index)?;
        Ok(json!({
            "story": story,
            "anchor": encode_sticky(&anchor),
            "head": encode_sticky(&head),
            "since": since.map(|since| [since.age, since.clock]),
        })
        .to_string())
    }

    /// Where the range that [`EditSessionCore::encode_sticky_selection`] gave
    /// stands now: `{"anchor":{"story","paraId","offset"},"head":{…},"emptied","cut"}`.
    /// What other peers put at its edges since then is not part of it.
    /// `emptied`: nothing of it is left, and both ends are the caret. `cut`: its
    /// two positions stand for more than is left. Errors on malformed bytes or
    /// an end that no longer resolves.
    pub fn resolve_sticky_selection(
        &self,
        story: &str,
        anchor: &[u8],
        head: &[u8],
        age: u32,
        clock: u32,
    ) -> EngineResult<String> {
        let decode = |bytes| StickyIndex::decode_v1(bytes).map_err(EngineError::message);
        let ends = self
            .range_ends(
                story,
                &decode(anchor)?,
                &decode(head)?,
                Since { age, clock },
            )
            .map_err(EngineError::message)?;
        let anchor = index_loc(self.engine.doc(), story, ends.anchor)?;
        let head = index_loc(self.engine.doc(), story, ends.head)?;
        Ok(json!({
            "anchor": { "story": story, "paraId": anchor.para_id, "offset": anchor.offset },
            "head": { "story": story, "paraId": head.para_id, "offset": head.offset },
            "emptied": ends.emptied,
            "cut": ends.cut,
        })
        .to_string())
    }

    /// Encodes one Loc as opaque sticky-position bytes that keep pointing at
    /// the same content as the story is edited. Publish them over an awareness
    /// transport and resolve them with
    /// [`EditSessionCore::resolve_sticky_position`].
    pub fn encode_sticky_position(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
    ) -> EngineResult<Vec<u8>> {
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let position = self
            .engine
            .doc()
            .cached_sticky_index(story, index, Assoc::After)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("position could not be made sticky"))?;
        Ok(encode_sticky(&position))
    }

    /// Resolves sticky bytes from [`EditSessionCore::encode_sticky_position`] back
    /// to `{"story","paraId","offset"}`. Errors when the bytes are malformed
    /// or the position no longer resolves in `story`.
    pub fn resolve_sticky_position(&self, story: &str, position: &[u8]) -> EngineResult<String> {
        let index = self
            .engine
            .doc()
            .resolve_cached_sticky_position(story, position)
            .map_err(EngineError::message)?;
        let loc = index_loc(self.engine.doc(), story, index)?;
        Ok(json!({
            "story": story,
            "paraId": loc.para_id,
            "offset": loc.offset,
        })
        .to_string())
    }

    /// This peer's current selection as `{"anchor":{"story","paraId","offset"},
    /// "head":{…}}`, or `"null"` before [`EditSessionCore::set_selection`] is
    /// called. `"emptied":true` where another peer deleted all of a range. Errors
    /// when an endpoint no longer resolves.
    pub fn selection(&self) -> EngineResult<String> {
        let selection = self.selection.borrow();
        let Some(selection) = selection.as_ref() else {
            return Ok("null".to_owned());
        };
        let (anchor_index, head_index) = self.selection_ends(selection)?;
        let anchor = index_loc(self.engine.doc(), &selection.story, anchor_index)?;
        let head = index_loc(self.engine.doc(), &selection.story, head_index)?;
        let mut ends = json!({
            "anchor": {
                "story": selection.story,
                "paraId": anchor.para_id,
                "offset": anchor.offset,
            },
            "head": {
                "story": selection.story,
                "paraId": head.para_id,
                "offset": head.offset,
            }
        });
        if selection.emptied {
            ends["emptied"] = json!(true);
        }
        Ok(ends.to_string())
    }

    /// This peer's selection in transportable form:
    /// `{"story","anchor":[byte, …],"head":[byte, …]}` with sticky-encoded
    /// endpoints, or `"null"` before a selection is set. A peer resolves it
    /// with [`EditSessionCore::resolve_encoded_selection`].
    pub fn encoded_selection(&self) -> EngineResult<String> {
        let selection = self.selection.borrow();
        let Some(selection) = selection.as_ref() else {
            return Ok("null".to_owned());
        };
        let ends = self.standing(selection).ok().filter(|ends| ends.cut);
        let left = ends.and_then(|ends| self.sticky_range(&selection.story, ends).ok());
        let (anchor, head) = match &left {
            Some((anchor, head)) => (anchor, head),
            None => (&selection.anchor, &selection.head),
        };
        Ok(json!({
            "story": selection.story,
            "anchor": encode_sticky(anchor),
            "head": encode_sticky(head),
        })
        .to_string())
    }

    /// Resolves another peer's encoded selection against this replica's
    /// current state: `{"anchor":{"story","paraId","offset"},"head":{…}}`.
    /// Errors on malformed bytes or an endpoint that no longer resolves.
    pub fn resolve_encoded_selection(
        &self,
        story: &str,
        anchor: &[u8],
        head: &[u8],
    ) -> EngineResult<String> {
        let (anchor_index, head_index) =
            resolve_sticky_selection(self.engine.doc(), story, anchor, head)
                .map_err(EngineError::message)?;
        let anchor = index_loc(self.engine.doc(), story, anchor_index)?;
        let head = index_loc(self.engine.doc(), story, head_index)?;
        Ok(json!({
            "anchor": {
                "story": story,
                "paraId": anchor.para_id,
                "offset": anchor.offset,
            },
            "head": {
                "story": story,
                "paraId": head.para_id,
                "offset": head.offset,
            }
        })
        .to_string())
    }

    /// Stores a rectangular anchor-cell to head-cell selection outside the yrs
    /// document. `range_json` is a [`TableRange`]:
    /// `{"anchor":{"story","tableIndex","row","column"},"head":{…}}`. The table
    /// embed is held by a sticky index and each endpoint by its cell story's
    /// stable identity, so the selection survives unrelated edits and follows
    /// inserted or deleted rows and columns. Errors when the two endpoints are
    /// not in the same table, or when either cell does not resolve.
    pub fn set_cell_selection(&self, range_json: &str) -> EngineResult<()> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        if range.anchor.story != range.head.story
            || range.anchor.table_index != range.head.table_index
        {
            return Err(EngineError::message(
                "a cell selection must stay inside one table",
            ));
        }
        let (anchor, anchor_story) = self
            .engine
            .doc()
            .resolve_cell_identity(&range.anchor)
            .map_err(EngineError::message)?;
        let (head, head_story) = self
            .engine
            .doc()
            .resolve_cell_identity(&range.head)
            .map_err(EngineError::message)?;
        let locator = anchor.table();
        let table_index = self
            .engine
            .doc()
            .table_embed_index(&locator)
            .map_err(EngineError::message)?;
        let table = self
            .engine
            .doc()
            .cached_sticky_index(&locator.story, table_index, Assoc::Before)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("table selection could not be made sticky"))?;
        *self.cell_selection.borrow_mut() = Some(LocalCellSelection {
            parent_story: locator.story,
            table,
            anchor: LocalCellPoint {
                cell_story: anchor_story,
                row: anchor.row,
                column: anchor.column,
            },
            head: LocalCellPoint {
                cell_story: head_story,
                row: head.row,
                column: head.column,
            },
        });
        Ok(())
    }

    /// The current local cell selection as a [`TableRange`], or `"null"`
    /// before one is set. An endpoint whose cell was deleted clamps to a
    /// surviving nearby cell. Errors when the table itself no longer resolves.
    pub fn cell_selection(&self) -> EngineResult<String> {
        let selection = self.cell_selection.borrow();
        let Some(selection) = selection.as_ref() else {
            return Ok("null".to_owned());
        };
        let table_index = self
            .engine
            .doc()
            .cached_sticky_offset(&selection.parent_story, &selection.table)
            .map_err(EngineError::message)?
            .ok_or_else(|| EngineError::message("cell selection table no longer resolves"))?;
        let locator = self
            .engine
            .doc()
            .table_locator_at_index(&selection.parent_story, table_index)
            .map_err(EngineError::message)?;
        let anchor = self
            .engine
            .doc()
            .cell_loc_for_story(
                &locator,
                &selection.anchor.cell_story,
                selection.anchor.row,
                selection.anchor.column,
            )
            .map_err(EngineError::message)?;
        let head = self
            .engine
            .doc()
            .cell_loc_for_story(
                &locator,
                &selection.head.cell_story,
                selection.head.row,
                selection.head.column,
            )
            .map_err(EngineError::message)?;
        serde_json::to_string(&TableRange { anchor, head }).map_err(EngineError::message)
    }

    pub fn clear_cell_selection(&self) -> Option<String> {
        let selection = self.cell_selection.borrow_mut().take()?;
        let index = self
            .engine
            .doc()
            .cached_sticky_offset(&selection.parent_story, &selection.table)
            .ok()??;
        let paragraphs = self
            .engine
            .doc()
            .paragraph_index(&selection.parent_story)
            .ok()?;
        let paragraph = paragraphs.para_at(index)?;
        Some(
            json!({ "story": selection.parent_story, "paraId": paragraph.para_id,
                "offset": index.saturating_sub(paragraph.start).min(paragraph.pilcrow - paragraph.start) }).to_string(),
        )
    }

    /// Accepted-view texts around a paragraph-keyed selection:
    /// `{"paraId","selectedText","paragraphText","before","after"}`, with
    /// `\n` between paragraphs and U+FFFC for each inline atom.
    #[allow(clippy::too_many_arguments)]
    pub fn selection_text_json(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
    ) -> EngineResult<String> {
        let range = LocRange::new(
            Loc::new(story, start_para, start_offset),
            Loc::new(story, end_para, end_offset),
        );
        let info = self
            .engine
            .doc()
            .selection_text(&range, EditTextView::Accepted)
            .map_err(EngineError::message)?;
        Ok(json!({
            "paraId": info.para_id,
            "selectedText": info.selected_text,
            "paragraphText": info.paragraph_text,
            "before": info.before,
            "after": info.after,
        })
        .to_string())
    }

    /// Aggregated toolbar and accessibility state over `[start, end)`:
    ///
    /// ```json
    /// {
    ///   "bold": true | false | "mixed", "italic": …, "underline": …, "strike": …,
    ///   "superscript": …, "subscript": …,
    ///   "fontFamily": string|null, "fontSize": number|null, "color": string|null,
    ///   "highlight": string|null,
    ///   "paraId": string, "styleId": string|null, "alignment": string|null,
    ///   "paragraphProperties": {…},
    ///   "hasSelection": bool, "isMultiParagraph": bool, "inTable": bool,
    ///   "isSingleEmbed": bool, "embedKind": string|null, "isImage": bool,
    ///   "inInsertion": bool, "inDeletion": bool
    /// }
    /// ```
    ///
    /// A toggle mark is `"mixed"` when the range disagrees about it; a value
    /// mark is `null` when it is absent OR not uniform, so the two cases are
    /// not distinguished. `isImage` is `embedKind == "image"`, and
    /// `inInsertion`/`inDeletion` report whether the range sits inside a
    /// pending tracked change.
    #[allow(clippy::too_many_arguments)]
    pub fn selection_context(
        &self,
        story: &str,
        start_para: &str,
        start_offset: u32,
        end_para: &str,
        end_offset: u32,
    ) -> Result<String, EngineError> {
        let start = loc_index(self.engine.doc(), story, start_para, start_offset)?;
        let end = loc_index(self.engine.doc(), story, end_para, end_offset)?;
        let context = self
            .engine
            .doc()
            .selection_context(&StoryRange::new(story, start, end))
            .map_err(EngineError::message)?;
        let is_single_embed = context.embed_kind.is_some();
        let is_image = context.embed_kind.as_deref() == Some("image");
        Ok(json!({
            "bold": tri_state_value(context.bold),
            "italic": tri_state_value(context.italic),
            "underline": tri_state_value(context.underline),
            "strike": tri_state_value(context.strike),
            "superscript": tri_state_value(context.superscript),
            "subscript": tri_state_value(context.subscript),
            "fontFamily": context.font_family,
            "fontSize": context.font_size,
            "color": context.color,
            "highlight": context.highlight,
            "paraId": context.para_id,
            "styleId": context.style_id,
            "alignment": context.alignment,
            "paragraphProperties": attrs_value(&context.paragraph_properties)?,
            "hasSelection": context.has_selection,
            "isMultiParagraph": context.is_multi_paragraph,
            "inTable": context.in_table,
            "isSingleEmbed": is_single_embed,
            "embedKind": context.embed_kind,
            "isImage": is_image,
            "inInsertion": context.in_insertion,
            "inDeletion": context.in_deletion,
        })
        .to_string())
    }
}
