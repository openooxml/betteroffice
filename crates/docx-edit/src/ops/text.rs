//! Text editing operations.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::sync::Arc;

use yrs::types::Attrs;
use yrs::{Any, Map, MapPrelim, MapRef, Out, ReadTxn, Text, TextRef, Transact, TransactionMut};

use crate::content_controls::lock_state;
use crate::format::{CaretMarks, FormatPolicy, HYPERLINK, PROTECTED_ATTRS, STRUCTURAL_ATTRS};
use crate::op::{LocRange, OpError, OpResult, Receipt, loc_in_bounds, loc_range_in_txn};
use crate::ops::bookmarks::{Carry, Change};
use crate::ops::{
    After, Chunk, ChunkKind, IndexedStory, SuggestionEnds, adjacent_paragraph_change_revision_id,
    adjacent_revision_id, adopt_pilcrow, block_embed_at, capture_pilcrow, last_pilcrow,
    needs_mark_before, paragraph_content_before, past_leading_blocks, past_leading_blocks_indexed,
    position_chunks, position_chunks_indexed, range_chunks, range_chunks_observed_indexed,
    remove_units, snapshot_range, snapshot_range_through_embeds, utf16_len,
};
use crate::provenance::PendingSplice;
use crate::segments::{ParagraphIndex, SegmentIndex, utf16_byte_offset};
use crate::structured::symbols::Symbols;
use crate::{
    BREAK_KIND, DEL, EditCtx, EditingDoc, INS, KIND_KEY, Position, StoryRange, StoryTextChange,
    check_position, check_range, revision_value, story_ref,
};

const FORBIDDEN_TEXT_CHARS: [char; 5] = ['\n', '\r', '\u{000B}', '\u{2028}', '\u{2029}'];

pub(crate) fn xml_character(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r' | ' '..='\u{fffd}' | '\u{10000}'..)
}

pub(crate) fn xml_text(text: &str) -> Cow<'_, str> {
    if text.chars().all(xml_character) {
        Cow::Borrowed(text)
    } else {
        Cow::Owned(text.chars().filter(|&ch| xml_character(ch)).collect())
    }
}

pub(crate) fn edit_text(text: &str) -> Cow<'_, str> {
    if text.contains('\u{b}') {
        return Cow::Borrowed(text);
    }
    xml_text(text)
}

pub(crate) struct IndexedReplacement {
    pub(crate) start: u32,
    pub(crate) removed: u32,
    pub(crate) inserted: u32,
    splices: Vec<IndexedSplice>,
}

struct IndexedSplice {
    start: u32,
    end: u32,
    text: String,
    attrs: Attrs,
}

impl IndexedReplacement {
    pub(crate) fn advance(
        self,
        paragraphs: &mut ParagraphIndex,
        segments: &mut SegmentIndex,
        resident: bool,
    ) -> bool {
        let (slot, paragraph_start) = paragraphs.unit_at(self.start);
        if !paragraphs.shift_for_text_replace(self.start, self.start + self.removed, self.inserted)
        {
            return false;
        }
        if resident && !segments.geometry_stale {
            return self.splices.into_iter().all(|splice| {
                if splice.text.is_empty() {
                    segments.shift_for_text_delete(splice.start, splice.end)
                } else {
                    segments.shift_for_text_insert_formatted(
                        splice.start,
                        &splice.text,
                        Some(&splice.attrs),
                    )
                }
            });
        }
        segments.geometry_stale = true;
        self.splices.into_iter().all(|splice| {
            segments.splice_indexed_unit(
                slot,
                paragraph_start,
                splice.start,
                splice.end,
                &splice.text,
                Some(&splice.attrs),
            )
        })
    }

    fn delete(&mut self, start: u32, end: u32) {
        self.splices.push(IndexedSplice {
            start,
            end,
            text: String::new(),
            attrs: Attrs::new(),
        });
    }

    fn mark_deleted(&mut self, chunk: &Chunk, start: u32, end: u32, stamp: &Any) {
        let ChunkKind::Text(text) = &chunk.kind else {
            return;
        };
        let from = utf16_byte_offset(text, start - chunk.start).expect("text boundary");
        let to = utf16_byte_offset(text, end - chunk.start).expect("text boundary");
        let mut attrs: Attrs = chunk
            .attrs
            .iter()
            .map(|(key, value)| (Arc::from(key.as_str()), value.clone()))
            .collect();
        attrs.insert(Arc::from(DEL), stamp.clone());
        self.splices.push(IndexedSplice {
            start,
            end,
            text: text[from..to].to_owned(),
            attrs,
        });
    }
}

pub(crate) fn validate_text(text: &str) -> OpResult<()> {
    if text.contains(FORBIDDEN_TEXT_CHARS) {
        return Err(OpError::TextContainsBreak);
    }
    Ok(())
}

fn text_edit_range<T: ReadTxn>(
    story_id: &str,
    story: &TextRef,
    txn: &T,
    start: u32,
    end: u32,
    bounds: Option<crate::op::ParaBounds>,
) -> OpResult<LocRange> {
    if let Some(bounds) = bounds {
        let bounds = [bounds];
        return Ok(LocRange {
            start: loc_in_bounds(story_id, &bounds, start)?,
            end: loc_in_bounds(story_id, &bounds, end)?,
        });
    }
    loc_range_in_txn(story_id, story, txn, start, end)
}

/// One explicitly formatted run for [`EditingDoc::replace_range_rich`].
#[derive(Clone, Debug, Default, PartialEq)]
pub struct RichRun {
    pub text: String,
    /// Formatting attributes in the story vocabulary (`bold`, `textColor`, ...). Tracked-change
    /// keys are ignored — the op stamps its own.
    pub attrs: BTreeMap<String, Any>,
}

/// One run of inserted text and the formatting written over the insertion point's;
/// `Any::Null` removes a key.
#[derive(Clone, Copy, Debug)]
pub(crate) struct RunSlice<'a> {
    pub text: &'a str,
    pub overlay: &'a [(String, Any)],
}

impl<'a> RunSlice<'a> {
    pub(crate) fn plain(text: &'a str) -> Self {
        Self { text, overlay: &[] }
    }
}

/// An owned [`RunSlice`].
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct OverlayRun {
    pub text: String,
    pub overlay: Vec<(String, Any)>,
}

impl OverlayRun {
    pub(crate) fn plain(text: &str) -> Self {
        Self {
            text: text.to_owned(),
            overlay: Vec::new(),
        }
    }

    pub(crate) fn slice(&self) -> RunSlice<'_> {
        RunSlice {
            text: &self.text,
            overlay: &self.overlay,
        }
    }
}

pub(crate) fn overlaid(base: &[(String, Any)], run: RunSlice<'_>) -> Vec<(String, Any)> {
    let mut attrs: Vec<_> = base
        .iter()
        .filter(|(key, _)| !run.overlay.iter().any(|(other, _)| other == key))
        .cloned()
        .collect();
    for (key, value) in run.overlay {
        let value = if key == "fontFamily" {
            let previous = |name: &str| {
                base.iter()
                    .find_map(|(key, value)| (key == name).then_some(value))
            };
            crate::format::merge_font_family(
                previous("fontFamily"),
                value,
                previous("complexScript"),
                run.text,
                (0, utf16_len(run.text)),
            )
        } else {
            value.clone()
        };
        attrs.push((key.clone(), value));
    }
    attrs
}

impl EditingDoc {
    /// What typed text with `formatting` takes from the cursor's `marks`, as
    /// [`EditingDoc::format_range`] of it with the marks' delta writes it (see
    /// [`CaretMarks::over`]): the attributes to format the typed text with and the formatting it
    /// ends with. `None` where nothing would change, or where format_range keeps the paragraph
    /// `key` names unchanged because rewriting it would lose a field. `key` runs only when the
    /// marks change the formatting.
    pub(crate) fn caret_marked(
        &self,
        formatting: &[(String, Any)],
        marks: &CaretMarks,
        text: &str,
        key: impl FnOnce() -> Option<String>,
    ) -> Option<(Attrs, Vec<(String, Any)>)> {
        let marked = marks.over(formatting, text)?;
        match key().filter(|key| !key.is_empty()) {
            Some(key) if self.formatting_keeps_field_paragraph(&key) => None,
            _ => Some(marked),
        }
    }
}

/// Resolves inherited, explicit, or plain insertion attributes.
fn policy_attrs<T: ReadTxn>(
    chunks: &[Chunk],
    at: u32,
    policy: &FormatPolicy,
    txn: &T,
) -> Vec<(String, Any)> {
    match policy {
        FormatPolicy::Plain => Vec::new(),
        FormatPolicy::Explicit(map) => map
            .iter()
            .filter(|(key, _)| !matches!(key.as_str(), INS | DEL | crate::format::RPR_CHANGE))
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect(),
        FormatPolicy::Inherit => {
            let unit_at = |index: u32| -> Option<&Chunk> {
                chunks
                    .iter()
                    .find(|chunk| chunk.start <= index && index < chunk.end())
            };
            let formatting_of = |chunk: &Chunk| -> Vec<(String, Any)> {
                chunk
                    .attrs
                    .iter()
                    .filter(|(key, value)| {
                        !matches!(key.as_str(), INS | DEL | crate::format::RPR_CHANGE)
                            && **value != Any::Null
                    })
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect()
            };
            let left = at
                .checked_sub(1)
                .and_then(unit_at)
                .filter(|chunk| !matches!(chunk.kind, ChunkKind::Pilcrow(_)));
            let right = unit_at(at).filter(|chunk| !matches!(chunk.kind, ChunkKind::Pilcrow(_)));
            let (source, other) = match (left, right) {
                (Some(left), right) => (left, right),
                (None, Some(right)) => (right, None),
                (None, None) => return Vec::new(),
            };
            let mut attrs = formatting_of(source);
            // Behind a table, a control or a break the look is that of the paragraph, unless that
            // starts hidden or in a symbol font, which shows letters as pictures. Whether the text
            // belongs to a link, a field or a direction is still up to the unit in front.
            if source.is_block_embed(txn)
                && let Some(right) = right
                && right.attrs.get("hidden") != Some(&Any::Bool(true))
                && Symbols::from_attrs(|key| right.attrs.get(key)).is_none()
            {
                let belongs = |(key, _): &(String, Any)| {
                    PROTECTED_ATTRS.contains(&key.as_str())
                        || STRUCTURAL_ATTRS.contains(&key.as_str())
                };
                attrs.retain(belongs);
                attrs.extend(
                    formatting_of(right)
                        .into_iter()
                        .filter(|attr| !belongs(attr)),
                );
            }
            if let Some(index) = attrs.iter().position(|(key, _)| key == HYPERLINK) {
                let same_on_other =
                    other.is_some_and(|other| other.attrs.get(HYPERLINK) == Some(&attrs[index].1));
                if !same_on_other {
                    attrs.remove(index);
                }
            }
            attrs
        }
    }
}

/// [`policy_attrs`], except that inheriting into a paragraph without content takes its mark's run
/// formatting, as Word types into an empty paragraph.
fn insertion_attrs<T: ReadTxn>(
    chunks: &[Chunk],
    at: u32,
    policy: &FormatPolicy,
    txn: &T,
) -> Vec<(String, Any)> {
    if matches!(policy, FormatPolicy::Inherit) {
        let unit_at = |index: u32| {
            chunks
                .iter()
                .find(|chunk| chunk.start <= index && index < chunk.end())
        };
        let opens_paragraph = at
            .checked_sub(1)
            .and_then(unit_at)
            .is_none_or(|chunk| match &chunk.kind {
                ChunkKind::Pilcrow(_) => true,
                ChunkKind::Embed(Some(map)) => crate::map_string(map, txn, KIND_KEY)
                    .is_some_and(|kind| crate::segments::is_block_embed(&kind)),
                _ => false,
            });
        if opens_paragraph
            && let Some(ChunkKind::Pilcrow(mark)) = unit_at(at).map(|chunk| &chunk.kind)
            && let Some(Out::Any(defaults)) = mark.get(txn, "defaultTextFormatting")
        {
            return crate::seed::mark_run_attrs(&defaults);
        }
    }
    policy_attrs(chunks, at, policy, txn)
}

fn stamped_attrs(formatting: Vec<(String, Any)>, ins: Option<Any>) -> Attrs {
    let mut attrs: Attrs = formatting
        .into_iter()
        .map(|(key, value)| (Arc::from(key.as_str()), value))
        .collect();
    attrs.insert(Arc::from(INS), ins.unwrap_or(Any::Null));
    attrs.insert(Arc::from(DEL), Any::Null);
    attrs
}

/// Outcome of the shared delete engine.
pub(crate) struct DeleteOutcome {
    /// Units physically removed from the story (all of them in plain mode; only own pending
    /// insertions in suggesting mode).
    pub removed: u32,
    /// The physical removals, in the order they ran.
    pub changes: Vec<Change>,
}

/// Where a suggested replacement of `range` inserts, before its deletion runs:
/// after the text it strikes out, as Word places it, and at most before the
/// story's final unit. None in plain mode, and where that unit is a block embed,
/// which only a paragraph boundary may precede: the text then goes at the start.
/// `chunks` cover `range` and the unit after it.
fn after_struck_text(
    story: &TextRef,
    txn: &TransactionMut<'_>,
    ctx: &EditCtx,
    range: &StoryRange,
    len: u32,
    chunks: &[Chunk],
) -> Option<u32> {
    if !ctx.is_suggesting() || len == 0 {
        return None;
    }
    let at = range.end.min(story.len(txn) - 1);
    let block = chunks.iter().any(|chunk| {
        chunk.start == at
            && matches!(&chunk.kind, ChunkKind::Embed(Some(map))
                if crate::map_string(map, txn, KIND_KEY)
                    .is_some_and(|kind| crate::segments::is_block_embed(&kind)))
    });
    (!block).then_some(at)
}

/// Whether a content control's `w:lock` forbids deleting it: `sdtLocked` or `sdtContentLocked`
/// (ECMA-376 Part 1, 17.5.2.23), on the control or on one nested in its content. A deletion that
/// covers such a control leaves it in place.
fn locked_against_deletion<T: ReadTxn>(control: &MapRef, txn: &T) -> bool {
    lock_state(crate::map_string(control, txn, "lock").as_deref()).1
        || matches!(control.get(txn, "content"), Some(Out::Any(content)) if holds_locked_control(&content))
}

/// Whether an inline control's frozen content holds a control locked against deletion.
fn holds_locked_control(content: &Any) -> bool {
    let Any::Array(items) = content else {
        return false;
    };
    items.iter().any(|item| {
        let Any::Map(item) = item else {
            return false;
        };
        let Some(Any::Map(payload)) = item.get("payload") else {
            return false;
        };
        item.get("kind") == Some(&Any::from("sdt"))
            && (matches!(payload.get("lock"), Some(Any::String(lock)) if lock_state(Some(lock)).1)
                || payload.get("content").is_some_and(holds_locked_control))
    })
}

fn undeletable_control<T: ReadTxn>(chunk: &Chunk, txn: &T) -> bool {
    let ChunkKind::Embed(Some(map)) = &chunk.kind else {
        return false;
    };
    matches!(
        crate::map_string(map, txn, KIND_KEY).as_deref(),
        Some("sdt" | "blockSdt")
    ) && locked_against_deletion(map, txn)
}

/// Removes owned insertions and reports whether it stamped retained content.
#[allow(clippy::too_many_arguments)]
fn suggest_delete(
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    ctx: &EditCtx,
    revision: &Any,
    range: &StoryRange,
    chunks: &[Chunk],
    indexed: Option<&IndexedStory>,
    mut projection: Option<&mut IndexedReplacement>,
) -> (DeleteOutcome, bool) {
    let (start, end) = (range.start, range.end);
    let ends = SuggestionEnds::behind(story, txn, DEL, end, chunks, indexed);
    let final_pilcrow = chunks
        .iter()
        .any(|chunk| {
            matches!(chunk.kind, ChunkKind::Pilcrow(_))
                && chunk.end().min(end) > chunk.start.max(start)
        })
        .then(|| last_pilcrow(story, txn).map(|(index, _)| index))
        .flatten();
    let mut stamped = false;
    let mut removed = 0;
    let mut changes = Vec::new();
    for chunk in chunks.iter().rev() {
        let overlap_start = chunk.start.max(start);
        let overlap_end = chunk.end().min(end);
        if overlap_end <= overlap_start {
            continue;
        }
        let overlap = overlap_end - overlap_start;
        if undeletable_control(chunk, txn) {
            continue;
        }
        match &chunk.kind {
            ChunkKind::Pilcrow(map) => {
                if Some(chunk.start) == final_pilcrow
                    || chunk.attr_active(DEL)
                    || matches!(map.get(txn, crate::PPR_DEL), Some(Out::Any(value)) if value != Any::Null)
                {
                    continue;
                }
                story.format(
                    txn,
                    chunk.start,
                    1,
                    Attrs::from([(Arc::from(DEL), revision.clone())]),
                );
                map.insert(txn, crate::PPR_DEL, revision.clone());
                stamped = true;
            }
            ChunkKind::Text(_) | ChunkKind::Embed(_) => {
                if chunk.attr_active(INS)
                    && chunk.revision_author(INS).as_deref() == Some(ctx.author.as_str())
                {
                    let after = if overlap_end == end {
                        After::Known
                    } else {
                        After::Changed
                    };
                    remove_units(txn, story, overlap_start, overlap, chunks, after);
                    if let Some(projection) = projection.as_deref_mut() {
                        projection.delete(overlap_start, overlap_end);
                    }
                    changes.push(Change::Remove {
                        from: overlap_start,
                        to: overlap_end,
                    });
                    removed += overlap;
                } else if !chunk.attr_active(DEL) {
                    story.format(
                        txn,
                        overlap_start,
                        overlap,
                        Attrs::from([(Arc::from(DEL), revision.clone())]),
                    );
                    stamped = true;
                    if let Some(projection) = projection.as_deref_mut() {
                        projection.mark_deleted(chunk, overlap_start, overlap_end, revision);
                    }
                }
            }
        }
    }
    if stamped {
        ends.write(txn, story, end - removed);
    }
    (DeleteOutcome { removed, changes }, stamped)
}

/// Plain-mode delete with the R6 survival rule: when the range removes pilcrows, the surviving
/// paragraph adopts the FIRST affected paragraph's pPr + paraId. The story's final pilcrow is
/// never removed (Word keeps the last paragraph mark); content around it still is. A content
/// control locked against deletion stays, as in Word; the spans around it go, the last first.
/// When only the survivor closes a section, it keeps its section and paraId.
pub(crate) fn plain_delete(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    start: u32,
    end: u32,
    chunks: &[Chunk],
    replacement_has_content: bool,
) -> DeleteOutcome {
    let kept: Vec<u32> = chunks
        .iter()
        .filter(|chunk| chunk.start >= start && chunk.start < end)
        .filter(|chunk| undeletable_control(chunk, &*txn))
        .map(|chunk| chunk.start)
        .collect();
    if kept.is_empty() {
        return plain_delete_span(doc, txn, story, start, end, chunks, replacement_has_content);
    }
    let mut spans = Vec::new();
    let mut from = start;
    for at in kept {
        if at > from {
            spans.push((from, at));
        }
        from = at + 1;
    }
    if end > from {
        spans.push((from, end));
    }
    let replacement_span = if replacement_has_content {
        let content_start = chunks
            .iter()
            .skip_while(|chunk| chunk.end() <= start)
            .take_while(|chunk| chunk.is_block_embed(txn))
            .last()
            .map_or(start, Chunk::end);
        spans.iter().find(|(_, to)| *to > content_start).copied()
    } else {
        None
    };
    let mut outcome = DeleteOutcome {
        removed: 0,
        changes: Vec::new(),
    };
    for (from, to) in spans.into_iter().rev() {
        let chunks =
            snapshot_range_through_embeds(story, txn, from.saturating_sub(1), to.saturating_add(1));
        let replaced = replacement_span == Some((from, to));
        let span = plain_delete_span(doc, txn, story, from, to, &chunks, replaced);
        outcome.removed += span.removed;
        outcome.changes.extend(span.changes);
    }
    outcome
}

/// Where text typed over a range goes once a plain delete kept a block control at its start:
/// after the leading blocks, since text cannot come before a block in its paragraph.
fn past_kept_blocks<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    chunks: &[Chunk],
    at: u32,
    end: u32,
) -> u32 {
    if chunks.iter().any(|chunk| {
        chunk.start >= at
            && chunk.start < end
            && chunk.is_block_embed(txn)
            && undeletable_control(chunk, txn)
    }) {
        at + snapshot_range_through_embeds(story, txn, at, at.saturating_add(1))
            .iter()
            .take_while(|chunk| chunk.is_block_embed(txn))
            .count() as u32
    } else {
        at
    }
}

fn plain_delete_span(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    start: u32,
    end: u32,
    chunks: &[Chunk],
    replacement_has_content: bool,
) -> DeleteOutcome {
    let pilcrows_in_range: Vec<(u32, yrs::MapRef)> = chunks
        .iter()
        .filter_map(|chunk| match &chunk.kind {
            ChunkKind::Pilcrow(map) if chunk.start >= start && chunk.start < end => {
                Some((chunk.start, map.clone()))
            }
            _ => None,
        })
        .collect();
    let final_pilcrow = if pilcrows_in_range.is_empty() {
        None
    } else {
        last_pilcrow(story, txn)
    };
    let donor = pilcrows_in_range
        .first()
        .map(|(_, map)| capture_pilcrow(map, txn));

    let protected_pilcrow = final_pilcrow
        .as_ref()
        .filter(|(index, _)| *index >= start && *index < end)
        .cloned()
        .or_else(|| {
            pilcrows_in_range
                .last()
                .filter(|_| {
                    block_embed_at(story, txn, end)
                        && (replacement_has_content || paragraph_content_before(story, txn, start))
                        && needs_mark_before(story, txn, end)
                })
                .cloned()
        });
    let mut changes = Vec::new();
    let (removed, survivor) = if let Some((index, map)) = protected_pilcrow {
        if end > index + 1 {
            remove_units(txn, story, index + 1, end - index - 1, chunks, After::Known);
            changes.push(Change::Remove {
                from: index + 1,
                to: end,
            });
        }
        if index > start {
            remove_units(txn, story, start, index - start, chunks, After::Changed);
            changes.push(Change::Remove {
                from: start,
                to: index,
            });
        }
        ((end - start) - 1, Some(map))
    } else {
        remove_units(txn, story, start, end - start, chunks, After::Known);
        changes.push(Change::Remove {
            from: start,
            to: end,
        });
        let survivor = if pilcrows_in_range.is_empty() {
            None
        } else {
            crate::next_pilcrow(story, txn, start).map(|(_, map)| map)
        };
        (end - start, survivor)
    };

    if let (Some((donor_id, donor_props)), Some(survivor)) = (donor, survivor) {
        let survivor_id = crate::map_string(&survivor, txn, crate::PARA_ID);
        if survivor_id.as_deref() != Some(donor_id.as_str()) {
            adopt_pilcrow(doc, txn, &survivor, &donor_id, &donor_props, &[]);
        }
    }
    DeleteOutcome { removed, changes }
}

impl EditingDoc {
    /// Inserts break-free text with explicit stamps and formatting policy.
    pub fn insert_text(
        &self,
        ctx: &EditCtx,
        at: Position,
        text: &str,
        policy: FormatPolicy,
    ) -> OpResult<Receipt> {
        self.insert_text_observed(ctx, at, &edit_text(text), policy, |_| {})
    }

    pub(crate) fn insert_text_observed(
        &self,
        ctx: &EditCtx,
        at: Position,
        text: &str,
        policy: FormatPolicy,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<Receipt> {
        self.refuse_content_write(&at.story)?;
        validate_text(text)?;
        let mut txn = self.transact_for(ctx);
        self.insert_text_observed_in(&mut txn, ctx, at, text, policy, observe)
    }

    /// [`Self::insert_text`] with one run per slice; see [`Self::insert_runs_observed_in`].
    pub(crate) fn insert_runs(
        &self,
        ctx: &EditCtx,
        at: Position,
        runs: &[RunSlice<'_>],
        policy: FormatPolicy,
    ) -> OpResult<Receipt> {
        let mut txn = self.transact_for(ctx);
        self.insert_runs_observed_in(&mut txn, ctx, at, runs, policy, None, |_| {})
    }

    pub(crate) fn insert_text_observed_in(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        at: Position,
        text: &str,
        policy: FormatPolicy,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<Receipt> {
        self.insert_runs_observed_in(
            txn,
            ctx,
            at,
            &[RunSlice::plain(text)],
            policy,
            None,
            observe,
        )
    }

    /// [`Self::insert_text_observed`] of text typed at the cursor with `marks`, as one edit that
    /// leaves what inserting it and then [`Self::format_range`] of it with the marks' delta
    /// would.
    pub(crate) fn insert_text_marked_observed(
        &self,
        ctx: &EditCtx,
        at: Position,
        text: &str,
        marks: &CaretMarks,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<Receipt> {
        self.refuse_content_write(&at.story)?;
        validate_text(text)?;
        let mut txn = self.transact_for(ctx);
        self.insert_runs_observed_in(
            &mut txn,
            ctx,
            at,
            &[RunSlice::plain(text)],
            FormatPolicy::Inherit,
            Some(marks),
            observe,
        )
    }

    /// [`Self::insert_text_observed_in`] with one run per slice, each taking the insertion
    /// point's formatting with its overlay written over it, and that formatting first taking
    /// `marks` (see [`Self::caret_marked`]). `observe` sees the first run's attributes.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn insert_runs_observed_in(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        mut at: Position,
        runs: &[RunSlice<'_>],
        policy: FormatPolicy,
        marks: Option<&CaretMarks>,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<Receipt> {
        for run in runs {
            validate_text(run.text)?;
        }
        let total: u32 = runs.iter().map(|run| utf16_len(run.text)).sum();
        let story = story_ref(txn, &at.story)?;
        check_position(&story, txn, at.index)?;
        let indexed = IndexedStory::in_txn(self, &at.story, txn);
        if total == 0 {
            let range = text_edit_range(
                &at.story,
                &story,
                txn,
                at.index,
                at.index,
                indexed
                    .as_ref()
                    .and_then(|index| index.bounds_at(txn, at.index)),
            )?;
            return Ok(Receipt {
                range: Some(range),
                ..Receipt::default()
            });
        }
        at.index = past_leading_blocks_indexed(&story, txn, at.index, indexed.as_ref());
        crate::identity::promote_at(self, txn, &at.story, &story, at.index);
        let chunks = position_chunks_indexed(&story, txn, &mut at.index, indexed.as_ref());
        let bounds = indexed
            .as_ref()
            .and_then(|index| index.bounds_at(txn, at.index));
        let revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, at.index, INS, &ctx.author)
                .or_else(|| {
                    adjacent_paragraph_change_revision_id(&chunks, at.index, txn, &ctx.author)
                })
                .unwrap_or_else(|| self.next_id(txn))
        });
        let formatting = insertion_attrs(&chunks, at.index, &policy, txn);
        // Typed with cursor marks, the text goes in with `formatting` and is then formatted as
        // format_range would, in this transaction.
        let marked = marks.and_then(|marks| {
            let run = runs.iter().find(|run| !run.text.is_empty())?;
            self.caret_marked(&formatting, marks, run.text, || {
                match bounds
                    .as_ref()
                    .filter(|bounds| bounds.start <= at.index && at.index <= bounds.pilcrow)
                {
                    Some(bounds) => Some(bounds.para_id.clone()),
                    None => crate::format::paragraph_key_at(&story, txn, at.index),
                }
            })
        });
        let ins = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let pending = PendingSplice::capture(
            self,
            txn,
            &at.story,
            &story,
            at.index,
            at.index,
            &chunks,
            indexed.as_ref(),
            !ctx.is_suggesting() && matches!(policy, FormatPolicy::Inherit),
        );
        let mut observe = Some(observe);
        let carry = Carry::capture(&story, txn, at.index, at.index, indexed.as_ref());
        let ends = SuggestionEnds::around(
            &story,
            txn,
            at.index..at.index,
            &chunks,
            ins.as_ref(),
            indexed.as_ref(),
        );
        let mut end = at.index;
        for run in runs.iter().filter(|run| !run.text.is_empty()) {
            let attrs = stamped_attrs(overlaid(&formatting, *run), ins.clone());
            if let Some(observe) = observe.take() {
                match &marked {
                    Some((_, ends)) => observe(&stamped_attrs(overlaid(ends, *run), ins.clone())),
                    None => observe(&attrs),
                }
            }
            story.insert_with_attributes(txn, end, run.text, attrs);
            end += utf16_len(run.text);
        }
        if let Some(carry) = carry {
            carry.inserted(txn, at.index, end - at.index);
        }
        if let Some((written, _)) = marked
            && end > at.index
        {
            story.format(txn, at.index, end - at.index, written);
        }
        ends.write(txn, &story, end);
        if let Some(pending) = pending {
            pending.finish(self, txn, &story, at.index, end);
        }
        let bounds = bounds.map(|mut bounds| {
            if at.index <= bounds.pilcrow {
                bounds.pilcrow += total;
            }
            bounds
        });
        let range = text_edit_range(&at.story, &story, txn, at.index, end, bounds)?;
        Ok(Receipt {
            new_para_ids: Vec::new(),
            revision_ids: revision_id.into_iter().collect(),
            range: Some(range),
        })
    }

    /// Deletes a range while preserving surviving paragraph properties.
    pub fn delete_range(&self, ctx: &EditCtx, range: StoryRange) -> OpResult<Receipt> {
        self.delete_range_observed(ctx, range, |_| {})
    }

    pub(crate) fn delete_range_observed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        observe: impl FnOnce(bool),
    ) -> OpResult<Receipt> {
        self.refuse_content_write(&range.story)?;
        let len = crate::format::range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let mut txn = self.transact_for(ctx);
        self.delete_range_in_observed(&mut txn, ctx, range, observe)
    }

    /// Whether a deletion from `start` to `end` leaves a content control in place.
    pub(crate) fn keeps_control_in(&self, story: &str, start: u32, end: u32) -> bool {
        let txn = self.yrs_doc().transact();
        let Ok(story) = story_ref(&txn, story) else {
            return false;
        };
        start < end
            && snapshot_range_through_embeds(&story, &txn, start, end)
                .iter()
                .filter(|chunk| chunk.start >= start && chunk.start < end)
                .any(|chunk| undeletable_control(chunk, &txn))
    }

    pub(crate) fn delete_range_in(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        range: StoryRange,
    ) -> OpResult<Receipt> {
        self.delete_range_in_observed(txn, ctx, range, |_| {})
    }

    fn delete_range_in_observed(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        mut range: StoryRange,
        observe: impl FnOnce(bool),
    ) -> OpResult<Receipt> {
        let len = crate::format::range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let story = story_ref(txn, &range.story)?;
        check_range(&story, txn, range.start, len)?;
        let indexed = IndexedStory::in_txn(self, &range.story, txn);
        let (chunks, single) =
            range_chunks_observed_indexed(&story, txn, &mut range, indexed.as_ref());
        let bounds = indexed
            .as_ref()
            .and_then(|index| index.bounds_at(txn, range.start))
            .filter(|bounds| range.start >= bounds.start && range.end <= bounds.pilcrow);
        let before_len = story.len(txn);
        observe(single);
        let mut fresh = false;
        let mut revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, range.start, DEL, &ctx.author)
                .or_else(|| adjacent_revision_id(&chunks, range.end, DEL, &ctx.author))
                .unwrap_or_else(|| {
                    fresh = true;
                    self.next_id(txn)
                })
        });
        let pending = PendingSplice::capture(
            self,
            txn,
            &range.story,
            &story,
            range.start,
            range.end,
            &chunks,
            indexed.as_ref(),
            !ctx.is_suggesting(),
        );
        let carry = Carry::capture(&story, txn, range.start, range.end, indexed.as_ref());
        let (result_end, outcome) = if let Some(id) = revision_id.as_ref() {
            let revision = revision_value(id, &ctx.revision_author());
            let (outcome, stamped) = suggest_delete(
                txn,
                &story,
                ctx,
                &revision,
                &range,
                &chunks,
                indexed.as_ref(),
                None,
            );
            if fresh && !stamped {
                revision_id = None;
            }
            (range.end - outcome.removed, outcome)
        } else {
            let outcome = plain_delete(self, txn, &story, range.start, range.end, &chunks, false);
            (range.start, outcome)
        };
        if let Some(carry) = carry {
            carry.apply(txn, &outcome.changes, &[]);
        }
        if let Some(pending) = pending {
            pending.finish(self, txn, &story, range.start, range.start);
        }
        let bounds = bounds.map(|mut bounds| {
            bounds.pilcrow -= before_len - story.len(txn);
            bounds
        });
        let loc_range =
            text_edit_range(&range.story, &story, txn, range.start, result_end, bounds)?;
        Ok(Receipt {
            new_para_ids: Vec::new(),
            revision_ids: revision_id.into_iter().collect(),
            range: Some(loc_range),
        })
    }

    /// Replaces a range with plain text in ONE transaction — the primitive behind
    /// type-over-selection, paste, find-replace, and agent proposeChange. In suggesting mode the
    /// delete and insert stamps share one revision ID; insertion follows the struck-out text,
    /// as Word places it. The inserted text adopts the formatting of the first replaced text
    /// unit (type-over keeps formatting); for a collapsed range it
    /// inherits like typing.
    pub fn replace_range(&self, ctx: &EditCtx, range: StoryRange, text: &str) -> OpResult<Receipt> {
        let text = self.replacement_text(&range, text);
        if range.start == range.end && matches!(text, Cow::Owned(_)) && text.is_empty() {
            let at = Position::new(range.story, range.start);
            return self.insert_text(ctx, at, "", FormatPolicy::Plain);
        }
        self.replace_range_placed(ctx, range, &text)
            .map(|(receipt, _)| receipt)
    }

    /// [`EditingDoc::replace_range`], with the story index the text was inserted at.
    pub(crate) fn replace_range_placed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        text: &str,
    ) -> OpResult<(Receipt, u32)> {
        self.replace_range_projected(ctx, range, text, None::<(_, fn(&Attrs))>)
    }

    /// [`Self::replace_range_placed`], showing `observe` the inserted attributes.
    pub(crate) fn replace_range_placed_observed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        text: &str,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<(Receipt, u32)> {
        self.replace_range_projected(ctx, range, text, Some((None, observe)))
    }

    /// Types over `range` with the cursor's marks in one edit.
    pub(crate) fn replace_range_marked_observed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        text: &str,
        marks: &CaretMarks,
        observe: impl FnOnce(&Attrs),
    ) -> OpResult<(Receipt, u32)> {
        self.replace_range_projected(ctx, range, text, Some((Some(marks), observe)))
    }

    fn replaces_forbidden_text(&self, range: &StoryRange) -> bool {
        if range.start >= range.end {
            return false;
        }
        let txn = self.yrs_doc().transact();
        let Ok(story) = story_ref(&txn, &range.story) else {
            return false;
        };
        snapshot_range(&story, &txn, range.start, range.end)
            .iter()
            .any(|chunk| {
                let ChunkKind::Text(text) = &chunk.kind else {
                    return false;
                };
                let mut at = chunk.start;
                text.chars().any(|ch| {
                    let selected = (range.start..range.end).contains(&at);
                    at += ch.len_utf16() as u32;
                    selected && !xml_character(ch)
                })
            })
    }

    pub(crate) fn replacement_text<'a>(&self, range: &StoryRange, text: &'a str) -> Cow<'a, str> {
        match edit_text(text) {
            Cow::Owned(_) if self.replaces_forbidden_text(range) => Cow::Borrowed(text),
            filtered => filtered,
        }
    }

    fn replace_range_projected(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        text: &str,
        observed: Option<(Option<&CaretMarks>, impl FnOnce(&Attrs))>,
    ) -> OpResult<(Receipt, u32)> {
        self.refuse_content_write(&range.story)?;
        validate_text(text)?;
        let len = crate::format::range_len(&range)?;
        if len == 0 && text.is_empty() {
            return Err(OpError::EmptyRange);
        }
        let story = range.story.clone();
        let mut txn = self.transact_for(ctx);
        let before = self.committed_epoch();
        let resident = observed.is_some() && !ctx.is_suggesting();
        self.formatted_story_indexes_in(&story, &txn)?;
        let ((receipt, at), projection) = self.replace_runs_projected(
            &mut txn,
            ctx,
            range,
            &[RunSlice::plain(text)],
            true,
            observed,
        )?;
        if let Some(projection) = &projection
            && !projection.splices.is_empty()
        {
            self.story_revisions.lock().unwrap().replacement = Some((
                story.clone(),
                StoryTextChange {
                    inserted_or_removed: projection.inserted > 0 || projection.removed > 0,
                    removed_units: projection.removed,
                    plain_insertion: projection.removed == 0 && !ctx.is_suggesting(),
                },
            ));
        }
        drop(txn);
        if let Some(projection) = projection {
            self.advance_indexes_after_replacement(
                &story,
                before,
                self.committed_epoch(),
                projection,
                resident,
            );
        }
        Ok((receipt, at))
    }

    /// [`Self::replace_range_placed`] with one run per slice; see
    /// [`Self::replace_runs_placed_in`].
    pub(crate) fn replace_runs_placed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        runs: &[RunSlice<'_>],
    ) -> OpResult<(Receipt, u32)> {
        let mut txn = self.transact_for(ctx);
        self.replace_runs_placed_in(&mut txn, ctx, range, runs)
    }

    /// Replaces text with one run per slice, applying its overlay to inherited formatting.
    pub(crate) fn replace_runs_placed_in(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        range: StoryRange,
        runs: &[RunSlice<'_>],
    ) -> OpResult<(Receipt, u32)> {
        self.replace_runs_projected(txn, ctx, range, runs, false, None::<(_, fn(&Attrs))>)
            .map(|(receipt, _)| receipt)
    }

    fn replace_runs_projected(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        mut range: StoryRange,
        runs: &[RunSlice<'_>],
        project: bool,
        observed: Option<(Option<&CaretMarks>, impl FnOnce(&Attrs))>,
    ) -> OpResult<((Receipt, u32), Option<IndexedReplacement>)> {
        for run in runs {
            validate_text(run.text)?;
        }
        let total: u32 = runs.iter().map(|run| utf16_len(run.text)).sum();
        let len = crate::format::range_len(&range)?;
        if len == 0 && total == 0 {
            return Err(OpError::EmptyRange);
        }
        let story = story_ref(txn, &range.story)?;
        check_range(&story, txn, range.start, len)?;
        let indexed = IndexedStory::in_txn(self, &range.story, txn);
        if len == 0 {
            range.start = past_leading_blocks_indexed(&story, txn, range.start, indexed.as_ref());
            range.end = range.start;
        }
        let (chunks, _) = range_chunks_observed_indexed(&story, txn, &mut range, indexed.as_ref());
        let len = range.end - range.start;
        let after = after_struck_text(&story, txn, ctx, &range, len, &chunks);
        let mut at = after.unwrap_or(range.start);
        if total > 0 {
            crate::identity::promote_at(self, txn, &range.story, &story, at);
        }
        let bounds = indexed
            .as_ref()
            .and_then(|index| index.bounds_at(txn, range.start))
            .filter(|bounds| range.start >= bounds.start && range.end <= bounds.pilcrow);
        let before_len = story.len(txn);
        let mut fresh = false;
        let mut revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, range.start, INS, &ctx.author)
                .or_else(|| adjacent_revision_id(&chunks, range.start, DEL, &ctx.author))
                .or_else(|| adjacent_revision_id(&chunks, range.end, INS, &ctx.author))
                .or_else(|| adjacent_revision_id(&chunks, range.end, DEL, &ctx.author))
                .unwrap_or_else(|| {
                    fresh = true;
                    self.next_id(txn)
                })
        });
        let formatting = chunks
            .iter()
            .find(|chunk| {
                chunk.is_run_text(txn) && chunk.end() > range.start && chunk.start < range.end
            })
            .map(|chunk| {
                chunk
                    .attrs
                    .iter()
                    .filter(|(key, value)| {
                        !matches!(key.as_str(), INS | DEL | crate::format::RPR_CHANGE)
                            && **value != Any::Null
                    })
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect()
            })
            .unwrap_or_else(|| insertion_attrs(&chunks, range.start, &FormatPolicy::Inherit, txn));
        let marks = observed.as_ref().and_then(|(marks, _)| *marks);
        let mut observe = observed.map(|(_, observe)| observe);
        let marked = marks.and_then(|marks| {
            let run = runs.iter().find(|run| !run.text.is_empty())?;
            self.caret_marked(&formatting, marks, run.text, || match bounds.as_ref() {
                Some(bounds) => Some(bounds.para_id.clone()),
                None => crate::format::paragraph_key_at(&story, txn, range.start),
            })
        });

        let revision = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let pending = PendingSplice::capture(
            self,
            txn,
            &range.story,
            &story,
            range.start,
            range.end,
            &chunks,
            indexed.as_ref(),
            !ctx.is_suggesting(),
        );
        let carry = Carry::capture(&story, txn, range.start, range.end, indexed.as_ref());
        let mut projection = bounds
            .as_ref()
            .filter(|_| project)
            .filter(|bounds| {
                let content_start =
                    past_leading_blocks_indexed(&story, txn, bounds.start, indexed.as_ref());
                let makes_block_leading = range.start == content_start
                    && chunks
                        .iter()
                        .any(|chunk| chunk.start == range.end && chunk.is_block_embed(txn));
                range.start >= content_start
                    && !makes_block_leading
                    && chunks.iter().all(|chunk| {
                        chunk.end() <= range.start
                            || chunk.start >= range.end
                            || matches!(chunk.kind, ChunkKind::Text(_))
                    })
            })
            .map(|_| IndexedReplacement {
                start: range.start,
                removed: 0,
                inserted: total,
                splices: Vec::new(),
            });
        let ends = SuggestionEnds::around(
            &story,
            txn,
            at..range.end.max(at),
            &chunks,
            revision.as_ref(),
            indexed.as_ref(),
        );
        let mut changes = Vec::new();
        if len > 0 {
            if let Some(revision) = revision.as_ref() {
                let (outcome, stamped) = suggest_delete(
                    txn,
                    &story,
                    ctx,
                    revision,
                    &range,
                    &chunks,
                    indexed.as_ref(),
                    projection.as_mut(),
                );
                if fresh && !stamped && total == 0 {
                    revision_id = None;
                }
                if after.is_some() {
                    at -= outcome.removed;
                }
                changes = outcome.changes;
            } else {
                changes = plain_delete(
                    self,
                    txn,
                    &story,
                    range.start,
                    range.end,
                    &chunks,
                    total > 0,
                )
                .changes;
                if total > 0 {
                    at = past_kept_blocks(&story, txn, &chunks, at, range.end);
                }
            }
        }
        let removed = before_len - story.len(txn);
        if let Some(projection) = &mut projection {
            projection.removed = removed;
            if !ctx.is_suggesting() && len > 0 {
                projection.delete(range.start, range.end);
            }
        }
        let mut end = at;
        for run in runs.iter().filter(|run| !run.text.is_empty()) {
            let attrs = stamped_attrs(overlaid(&formatting, *run), revision.clone());
            let marked_attrs = marked
                .as_ref()
                .map(|(_, ends)| stamped_attrs(overlaid(ends, *run), revision.clone()));
            let effective = marked_attrs.as_ref().unwrap_or(&attrs);
            if let Some(observe) = observe.take() {
                observe(effective);
            }
            if let Some(projection) = &mut projection {
                projection.splices.push(IndexedSplice {
                    start: end,
                    end,
                    text: run.text.to_owned(),
                    attrs: effective.clone(),
                });
            }
            story.insert_with_attributes(txn, end, run.text, attrs);
            end += utf16_len(run.text);
        }
        if let Some(carry) = carry {
            changes.push(Change::Insert { at, len: end - at });
            carry.apply(txn, &changes, &[]);
        }
        if let Some((written, _)) = marked
            && end > at
        {
            story.format(txn, at, end - at, written);
        }
        if total > 0 {
            ends.write(txn, &story, end);
        }
        if let Some(pending) = pending {
            pending.finish(self, txn, &story, at, end);
        }
        let bounds = bounds.map(|mut bounds| {
            bounds.pilcrow = bounds.pilcrow - removed + total;
            bounds
        });
        let loc_range = text_edit_range(&range.story, &story, txn, at, end, bounds)?;
        Ok((
            (
                Receipt {
                    new_para_ids: Vec::new(),
                    revision_ids: revision_id.into_iter().collect(),
                    range: Some(loc_range),
                },
                at,
            ),
            projection,
        ))
    }

    /// [`EditingDoc::replace_range`] with explicitly formatted runs (rich paste / proposeChange
    /// with formatting). All runs and the delete share one revision ID in suggesting mode;
    /// insertion follows the struck-out text, as Word places it.
    pub fn replace_range_rich(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        runs: &[RichRun],
    ) -> OpResult<Receipt> {
        let mut filtered = Cow::Borrowed(runs);
        for (index, run) in runs.iter().enumerate() {
            if let Cow::Owned(text) = edit_text(&run.text) {
                if matches!(filtered, Cow::Borrowed(_)) && self.replaces_forbidden_text(&range) {
                    break;
                }
                filtered.to_mut()[index].text = text;
            }
        }
        if range.start == range.end
            && matches!(filtered, Cow::Owned(_))
            && filtered.iter().all(|run| run.text.is_empty())
        {
            let at = Position::new(range.story, range.start);
            return self.insert_text(ctx, at, "", FormatPolicy::Plain);
        }
        self.replace_range_rich_placed(ctx, range, &filtered)
            .map(|(receipt, _)| receipt)
    }

    /// [`EditingDoc::replace_range_rich`], with the story index the runs were inserted at.
    pub(crate) fn replace_range_rich_placed(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        runs: &[RichRun],
    ) -> OpResult<(Receipt, u32)> {
        self.refuse_content_write(&range.story)?;
        let mut txn = self.transact_for(ctx);
        self.replace_range_rich_placed_in(&mut txn, ctx, range, runs)
    }

    pub(crate) fn replace_range_rich_placed_in(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        mut range: StoryRange,
        runs: &[RichRun],
    ) -> OpResult<(Receipt, u32)> {
        for run in runs {
            validate_text(&run.text)?;
        }
        let len = crate::format::range_len(&range)?;
        let total: u32 = runs.iter().map(|run| utf16_len(&run.text)).sum();
        if len == 0 && total == 0 {
            return Err(OpError::EmptyRange);
        }
        let story = story_ref(txn, &range.story)?;
        check_range(&story, txn, range.start, len)?;
        if len == 0 {
            range.start = past_leading_blocks(&story, txn, range.start);
            range.end = range.start;
        }
        let chunks = range_chunks(&story, txn, &mut range);
        let len = range.end - range.start;
        let after = after_struck_text(&story, txn, ctx, &range, len, &chunks);
        let mut at = after.unwrap_or(range.start);
        if total > 0 {
            crate::identity::promote_at(self, txn, &range.story, &story, at);
        }
        let mut fresh = false;
        let mut revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, range.start, INS, &ctx.author)
                .or_else(|| adjacent_revision_id(&chunks, range.start, DEL, &ctx.author))
                .or_else(|| adjacent_revision_id(&chunks, range.end, INS, &ctx.author))
                .or_else(|| adjacent_revision_id(&chunks, range.end, DEL, &ctx.author))
                .unwrap_or_else(|| {
                    fresh = true;
                    self.next_id(txn)
                })
        });
        let revision = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let pending = PendingSplice::capture(
            self,
            txn,
            &range.story,
            &story,
            range.start,
            range.end,
            &chunks,
            None,
            !ctx.is_suggesting(),
        );
        let carry = Carry::capture(&story, txn, range.start, range.end, None);
        let ends = SuggestionEnds::around(
            &story,
            txn,
            at..range.end.max(at),
            &chunks,
            revision.as_ref(),
            None,
        );
        let mut changes = Vec::new();
        if len > 0 {
            if let Some(revision) = revision.as_ref() {
                let (outcome, stamped) =
                    suggest_delete(txn, &story, ctx, revision, &range, &chunks, None, None);
                if fresh && !stamped && total == 0 {
                    revision_id = None;
                }
                if after.is_some() {
                    at -= outcome.removed;
                }
                changes = outcome.changes;
            } else {
                changes = plain_delete(
                    self,
                    txn,
                    &story,
                    range.start,
                    range.end,
                    &chunks,
                    runs.iter().any(|run| !run.text.is_empty()),
                )
                .changes;
                if total > 0 {
                    at = past_kept_blocks(&story, txn, &chunks, at, range.end);
                }
            }
        }
        let mut cursor = at;
        for run in runs {
            if run.text.is_empty() {
                continue;
            }
            let formatting: Vec<(String, Any)> = run
                .attrs
                .iter()
                .filter(|(key, _)| !PROTECTED_ATTRS.contains(&key.as_str()))
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect();
            story.insert_with_attributes(
                txn,
                cursor,
                &run.text,
                stamped_attrs(formatting, revision.clone()),
            );
            cursor += utf16_len(&run.text);
        }
        if total > 0 {
            ends.write(txn, &story, cursor);
        }
        if let Some(carry) = carry {
            changes.push(Change::Insert {
                at,
                len: cursor - at,
            });
            carry.apply(txn, &changes, &[]);
        }
        if let Some(pending) = pending {
            pending.finish(self, txn, &story, at, cursor);
        }
        let loc_range = loc_range_in_txn(&range.story, &story, txn, at, cursor)?;
        Ok((
            Receipt {
                new_para_ids: Vec::new(),
                revision_ids: revision_id.into_iter().collect(),
                range: Some(loc_range),
            },
            at,
        ))
    }

    /// Inserts a one-unit hard-break embed (`_kind: "break"`), inheriting run formatting like
    /// typing.
    pub fn insert_hard_break(&self, ctx: &EditCtx, mut at: Position) -> OpResult<Receipt> {
        self.refuse_content_write(&at.story)?;
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &at.story)?;
        check_position(&story, &txn, at.index)?;
        at.index = past_leading_blocks(&story, &txn, at.index);
        crate::identity::promote_at(self, &mut txn, &at.story, &story, at.index);
        let chunks = position_chunks(&story, &txn, &mut at.index);
        let revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, at.index, INS, &ctx.author)
                .unwrap_or_else(|| self.next_id(&txn))
        });
        let formatting = policy_attrs(&chunks, at.index, &FormatPolicy::Inherit, &txn);
        let ins = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        self.mark_provenance_range(&txn, &story, at.index, at.index);
        let carry = Carry::capture(&story, &txn, at.index, at.index, None);
        let ends = SuggestionEnds::around(
            &story,
            &txn,
            at.index..at.index,
            &chunks,
            ins.as_ref(),
            None,
        );
        let embed = story.insert_embed_with_attributes(
            &mut txn,
            at.index,
            MapPrelim::default(),
            stamped_attrs(formatting, ins),
        );
        embed.insert(&mut txn, KIND_KEY, BREAK_KIND);
        ends.write(&mut txn, &story, at.index + 1);
        if let Some(carry) = carry {
            carry.inserted(&mut txn, at.index, 1);
        }
        let range = loc_range_in_txn(&at.story, &story, &txn, at.index, at.index + 1)?;
        Ok(Receipt {
            new_para_ids: Vec::new(),
            revision_ids: revision_id.into_iter().collect(),
            range: Some(range),
        })
    }

    /// Inserts a one-unit tab. Tabs are the `\t` character in the story vocabulary (the render
    /// bridge splits text runs at `\t`), inheriting run formatting like typing.
    pub fn insert_tab(&self, ctx: &EditCtx, mut at: Position) -> OpResult<Receipt> {
        self.refuse_content_write(&at.story)?;
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &at.story)?;
        check_position(&story, &txn, at.index)?;
        at.index = past_leading_blocks(&story, &txn, at.index);
        crate::identity::promote_at(self, &mut txn, &at.story, &story, at.index);
        let chunks = position_chunks(&story, &txn, &mut at.index);
        let revision_id = ctx.is_suggesting().then(|| {
            adjacent_revision_id(&chunks, at.index, INS, &ctx.author)
                .unwrap_or_else(|| self.next_id(&txn))
        });
        let formatting = policy_attrs(&chunks, at.index, &FormatPolicy::Inherit, &txn);
        let ins = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        self.mark_provenance_range(&txn, &story, at.index, at.index);
        let carry = Carry::capture(&story, &txn, at.index, at.index, None);
        let ends = SuggestionEnds::around(
            &story,
            &txn,
            at.index..at.index,
            &chunks,
            ins.as_ref(),
            None,
        );
        story.insert_with_attributes(&mut txn, at.index, "\t", stamped_attrs(formatting, ins));
        ends.write(&mut txn, &story, at.index + 1);
        if let Some(carry) = carry {
            carry.inserted(&mut txn, at.index, 1);
        }
        let range = loc_range_in_txn(&at.story, &story, &txn, at.index, at.index + 1)?;
        Ok(Receipt {
            new_para_ids: Vec::new(),
            revision_ids: revision_id.into_iter().collect(),
            range: Some(range),
        })
    }
}
