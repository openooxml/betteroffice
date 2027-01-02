//! Raw story mutations using UTF-16 story indices.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use crate::reading_order::StoryText as _;
use yrs::types::text::YChange;
use yrs::types::{Attrs, Delta};
use yrs::{
    Any, Assoc, ClientID, ID, In, IndexScope, Map, MapPrelim, MapRef, Out, ReadTxn, StickyIndex,
    TextRef, TransactionMut,
};

use docx_parse::paragraph_identity::parse_paragraph_id;

use crate::control_values::{guard_embed_insert, guard_embed_write};
use crate::identity::{OOXML_PARA_ID, PARA_ORIGIN, SOURCE_PARA_ID, SYNTHETIC};
use crate::op::{OpError, OpResult};
use crate::ops::{
    SUGGESTIONS, SuggestionEnds, code_point_boundary, range_chunks, snapshot_range, utf16_len,
};
use crate::seed::SeedAttrs;
use crate::sticky_positions::sticky_index;
use crate::{
    COMMENTS, EditCtx, EditingDoc, KIND_KEY, PARA_ID, PILCROW_KIND, RAW_INLINES, StoryRange,
    anchor_value, is_pilcrow, map_string, out_len, raw_mark_value, story_ref,
};

/// One low-level story mutation. Indices are UTF-16 story units (every embed = 1).
#[derive(Clone, Debug, PartialEq)]
pub enum RawOp {
    /// Inserts text with explicit attributes.
    Insert {
        index: u32,
        text: String,
        attrs: Attrs,
    },
    /// Remove `len` units starting at `index` (text, embeds, or pilcrows alike).
    Delete { index: u32, len: u32 },
    /// Re-format `len` units at `index`; `Any::Null` values clear an attribute.
    Format { index: u32, len: u32, attrs: Attrs },
    /// Insert a map-backed embed at `index` with discriminator `kind` (`pilcrow`,
    /// `break`, `opaque`, …) and `payload` map entries. `attrs` are the embed's
    /// text-level formatting (usually just tracked-change stamps, if any). A
    /// pilcrow's `ooxmlParaId` binds its Word paragraph ID and is dropped when
    /// it is not one; its source identity and origin are seeding's to record.
    InsertEmbed {
        index: u32,
        kind: String,
        payload: Vec<(String, Any)>,
        attrs: Attrs,
    },
    /// Sets one key on the map-backed embed at the index. A pilcrow's Word
    /// paragraph ID, source identity and origin are schema-managed.
    SetEmbedAttr { index: u32, key: String, value: Any },
    /// Upserts a side-map comment with sticky UTF-16 ranges.
    SetComment {
        id: String,
        ranges: Vec<(u32, u32)>,
        author: String,
        date: String,
        body: Any,
    },
    /// Remove the side-map comment keyed by `id`. Errors when it does not exist.
    RemoveComment { id: String },
    /// Keeps an empty inline element of the source at `at` by one sticky anchor in the side map:
    /// `Assoc::After` sticks to the unit after it, `Assoc::Before` to the unit before it.
    /// `ordinal` is its source order among the story's kept elements.
    SetRawMark {
        id: String,
        at: u32,
        assoc: Assoc,
        ordinal: u32,
        xml: String,
    },
}

pub(crate) struct SeedRange {
    pub client: ClientID,
    pub clock: u32,
    pub len: u32,
}

fn valid_paragraph_id(value: &Any) -> bool {
    matches!(value, Any::String(id) if parse_paragraph_id(id).is_some())
}

/// Finds the map-backed embed sitting exactly at story `index`.
fn embed_at<T: ReadTxn>(story: &yrs::TextRef, txn: &T, index: u32) -> OpResult<MapRef> {
    let mut offset = 0u32;
    for diff in story.diff(txn, YChange::identity) {
        if offset == index {
            if let Out::YMap(map) = diff.insert {
                return Ok(map);
            }
            break;
        }
        offset += out_len(&diff.insert);
        if offset > index {
            break;
        }
    }
    Err(OpError::OutOfBounds {
        index,
        len: story.len(txn),
    })
}

/// Refuses inserting a text content control that carries an authored value.
fn guard_inserted_values(ops: &[RawOp]) -> OpResult<()> {
    for op in ops {
        if let RawOp::InsertEmbed { kind, payload, .. } = op {
            guard_embed_insert(
                kind,
                payload.iter().map(|(key, value)| (key.as_str(), value)),
            )?;
        }
    }
    Ok(())
}

impl EditingDoc {
    /// Applies raw story operations in one transaction. A pilcrow they insert
    /// or re-key is a new paragraph, never the one whose identity it carries:
    /// in the same transaction it takes a fresh key for a key any paragraph,
    /// present or deleted, held before, and a fresh Word paragraph ID for an
    /// ID another paragraph owns or a deleted one reserves. Ops that author
    /// into an editor-only paragraph promote it, as typed edits do; content
    /// they insert into it and delete again does not.
    pub fn apply_raw_ops(&self, story_id: &str, ops: Vec<RawOp>, ctx: &EditCtx) -> OpResult<()> {
        guard_inserted_values(&ops)?;
        let rekeys = ops.iter().any(|op| match op {
            RawOp::InsertEmbed { kind, .. } => kind == PILCROW_KIND,
            RawOp::SetEmbedAttr { key, .. } => key == PARA_ID,
            _ => false,
        });
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let since = txn.before_state().get(&ClientID::new(self.client_id()));
        if rekeys {
            self.with_seen(&txn, |_| ());
        }
        let authors_last = story_ref(&txn, story_id)
            .is_ok_and(|story| authors_last_paragraph(&ops, story.len(&txn)));
        let comments = txn
            .get_map(COMMENTS)
            .expect("comments root is declared by EditingDoc::new");
        let reanchored: BTreeSet<String> = ops
            .iter()
            .filter_map(|op| match op {
                RawOp::SetComment { id, .. } if comments.get(&txn, id).is_some() => {
                    Some(id.clone())
                }
                _ => None,
            })
            .collect();
        let mut rekeyed = Vec::new();
        let _ = apply_raw_ops_to_story(
            &mut txn,
            story_id,
            ops,
            false,
            &mut rekeyed,
            &mut SeedAttrs::default(),
        )?;
        if !reanchored.is_empty() {
            crate::comment_references::reconcile(&mut txn, &reanchored, true);
        }
        if authors_last {
            crate::identity::promote_story(self, &mut txn, story_id);
        }
        if rekeys {
            self.repair_copies(&mut txn, since, &rekeyed);
        }
        Ok(())
    }

    pub(crate) fn apply_raw_story_batches(
        &self,
        batches: Vec<(String, Vec<RawOp>)>,
        ctx: &EditCtx,
    ) -> OpResult<()> {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        self.apply_raw_seed_batches(batches, ctx).map(|_| ())
    }

    pub(crate) fn apply_raw_seed_batches(
        &self,
        batches: Vec<(String, Vec<RawOp>)>,
        ctx: &EditCtx,
    ) -> OpResult<HashMap<String, SeedRange>> {
        for (_, ops) in &batches {
            guard_inserted_values(ops)?;
        }
        let mut ranges = HashMap::new();
        {
            let mut txn = self.transact_for(ctx);
            let mut shared = SeedAttrs::for_seed();
            for (story_id, ops) in batches {
                let range = apply_raw_ops_to_story(
                    &mut txn,
                    &story_id,
                    ops,
                    true,
                    &mut Vec::new(),
                    &mut shared,
                )?;
                ranges
                    .entry(story_id)
                    .and_modify(|range| *range = None)
                    .or_insert(range);
            }
        }
        self.forget_seen();
        Ok(ranges
            .into_iter()
            .filter_map(|(story, range)| range.map(|range| (story, range)))
            .collect())
    }
}

struct InsertRun {
    deltas: Vec<Delta<In>>,
    deterministic: bool,
    /// Whether the text may land in a suggestion.
    suggestions: bool,
    embeds: Vec<InsertedEmbed>,
    formats: BTreeMap<Arc<str>, Vec<FormatSpan>>,
    trailing_attr_count: usize,
    cursor: Option<u32>,
    seed_candidate: bool,
    seed_range: Option<SeedRange>,
}

struct InsertedEmbed {
    index: u32,
    kind: String,
    payload: Vec<(String, Any)>,
}

struct FormatSpan {
    index: u32,
    len: u32,
    value: Any,
}

impl InsertRun {
    fn new(deterministic: bool, suggestions: bool) -> Self {
        Self {
            deltas: Vec::new(),
            deterministic,
            suggestions,
            embeds: Vec::new(),
            formats: BTreeMap::new(),
            trailing_attr_count: 0,
            cursor: None,
            seed_candidate: deterministic,
            seed_range: None,
        }
    }

    fn is_active(&self) -> bool {
        self.cursor.is_some()
    }

    fn is_contiguous(&self, index: u32) -> bool {
        self.cursor.is_none_or(|cursor| cursor == index)
    }

    fn attrs_match(trailing: &Option<Box<Attrs>>, attrs: &Attrs) -> bool {
        if attrs.is_empty() {
            trailing.is_none()
        } else {
            trailing.as_deref() == Some(attrs)
        }
    }

    fn trailing_text_attrs_match(&self, attrs: &Attrs) -> bool {
        match self.deltas.last() {
            Some(Delta::Inserted(In::Any(Any::String(_)), trailing)) => {
                Self::attrs_match(trailing, attrs)
            }
            _ => true,
        }
    }

    fn flush(
        &mut self,
        story: &TextRef,
        txn: &mut TransactionMut<'_>,
        shared: &mut SeedAttrs,
    ) -> OpResult<()> {
        if !self.deltas.is_empty() {
            let range = if self.seed_candidate && story.len(txn) == 0 {
                let len = self.deltas.iter().try_fold(0u32, |len, delta| {
                    let inserted = match delta {
                        Delta::Inserted(In::Any(Any::String(text)), None) => {
                            u32::try_from(text.encode_utf16().count()).ok()?
                        }
                        Delta::Inserted(In::Map(map), None) if map.is_empty() => 1,
                        _ => return None,
                    };
                    len.checked_add(inserted)
                });
                len.filter(|len| self.cursor == Some(*len))
                    .map(|len| SeedRange {
                        client: txn.doc().client_id(),
                        clock: ReadTxn::store(txn).get_local_state(),
                        len,
                    })
            } else {
                None
            };
            let ends = match (self.deltas.first(), self.cursor) {
                (Some(Delta::Retain(start, None)), Some(end)) if self.suggestions => {
                    let block = matches!(self.deltas.get(1), Some(Delta::Inserted(value, _))
                        if crate::reading_order::names_block(value));
                    Some((SuggestionEnds::at(story, txn, *start, None, block), end))
                }
                _ => None,
            };
            story.apply_delta(txn, std::mem::take(&mut self.deltas));
            if let Some((ends, end)) = ends {
                ends.write(txn, story, end);
            }
            self.seed_range = range.filter(|range| {
                ReadTxn::store(txn)
                    .get_local_state()
                    .checked_sub(range.clock)
                    == Some(range.len)
                    && story.len(txn) == range.len
            });
            self.seed_candidate = false;
        }
        if self.deterministic {
            self.hydrate_embeds(story, txn, shared)?;
            self.apply_formats(story, txn);
        }
        self.cursor = None;
        Ok(())
    }

    fn start_delta(&mut self, index: u32) {
        if self.deltas.is_empty() && index > 0 {
            self.deltas.push(Delta::Retain(index, None));
        }
    }

    fn insert(&mut self, index: u32, text: String, attrs: Attrs) {
        let len = text.encode_utf16().count() as u32;
        self.cursor = Some(index + len);
        if len == 0 {
            return;
        }
        self.start_delta(index);
        if !self.deterministic {
            let attrs = (!attrs.is_empty()).then_some(Box::new(attrs));
            if let Some(Delta::Inserted(In::Any(Any::String(trailing)), trailing_attrs)) =
                self.deltas.last_mut()
            {
                if trailing_attrs == &attrs {
                    let mut combined = String::with_capacity(trailing.len() + text.len());
                    combined.push_str(trailing);
                    combined.push_str(&text);
                    *trailing = Arc::from(combined);
                    return;
                }
            }
            self.deltas.push(Delta::Inserted(
                In::Any(Any::String(Arc::from(text))),
                attrs,
            ));
            return;
        }
        let same_attrs = self.record_formats(index, len, attrs);
        // After a retain, yrs can clear and restore active formats around each insert.
        if (same_attrs || matches!(self.deltas.first(), Some(Delta::Retain(..))))
            && let Some(Delta::Inserted(In::Any(Any::String(trailing)), None)) =
                self.deltas.last_mut()
        {
            let mut combined = String::with_capacity(trailing.len() + text.len());
            combined.push_str(trailing);
            combined.push_str(&text);
            *trailing = Arc::from(combined);
            return;
        }
        self.deltas
            .push(Delta::Inserted(In::Any(Any::String(Arc::from(text))), None));
    }

    fn insert_embed(
        &mut self,
        index: u32,
        kind: String,
        payload: Vec<(String, Any)>,
        attrs: Attrs,
    ) {
        self.cursor = Some(index + 1);
        self.start_delta(index);
        if !self.deterministic {
            let entries = std::iter::once((KIND_KEY.to_owned(), Any::from(kind))).chain(payload);
            self.deltas.push(Delta::Inserted(
                In::Map(MapPrelim::from_iter(entries)),
                (!attrs.is_empty()).then_some(Box::new(attrs)),
            ));
            return;
        }
        self.record_formats(index, 1, attrs);
        self.embeds.push(InsertedEmbed {
            index,
            kind,
            payload,
        });
        self.deltas
            .push(Delta::Inserted(In::Map(MapPrelim::default()), None));
    }

    fn record_formats(&mut self, index: u32, len: u32, attrs: Attrs) -> bool {
        let mut same_attrs = self.trailing_attr_count == attrs.len();
        self.trailing_attr_count = attrs.len();
        for (key, value) in attrs {
            let spans = self.formats.entry(key).or_default();
            if let Some(previous) = spans.last_mut()
                && previous.index + previous.len == index
                && previous.value == value
            {
                previous.len += len;
            } else {
                same_attrs = false;
                spans.push(FormatSpan { index, len, value });
            }
        }
        same_attrs
    }

    fn hydrate_embeds(
        &mut self,
        story: &TextRef,
        txn: &mut TransactionMut<'_>,
        shared: &mut SeedAttrs,
    ) -> OpResult<()> {
        if self.embeds.is_empty() {
            return Ok(());
        }
        let embeds = std::mem::take(&mut self.embeds);
        let mut targets = Vec::with_capacity(embeds.len());
        let mut next = 0;
        let mut offset = 0;
        for diff in story.diff(txn, YChange::identity) {
            let len = out_len(&diff.insert);
            if next < embeds.len() && offset == embeds[next].index {
                let Out::YMap(map) = diff.insert else {
                    return Err(OpError::OutOfBounds {
                        index: offset,
                        len: story.len(txn),
                    });
                };
                targets.push(map);
                next += 1;
            }
            offset += len;
        }
        if targets.len() != embeds.len() {
            return Err(OpError::OutOfBounds {
                index: embeds[targets.len()].index,
                len: story.len(txn),
            });
        }
        for (map, embed) in targets.into_iter().zip(embeds) {
            map.insert(
                txn,
                shared.text(KIND_KEY.to_owned()),
                Any::String(shared.text(embed.kind)),
            );
            for (key, value) in embed.payload {
                map.insert(txn, shared.text(key), value);
            }
        }
        Ok(())
    }

    fn apply_formats(&mut self, story: &TextRef, txn: &mut TransactionMut<'_>) {
        for (key, spans) in std::mem::take(&mut self.formats) {
            let mut cursor = 0;
            let mut deltas: Vec<Delta<In>> = Vec::with_capacity(spans.len() * 2);
            for span in spans {
                if span.index > cursor {
                    deltas.push(Delta::Retain(span.index - cursor, None));
                }
                deltas.push(Delta::Retain(
                    span.len,
                    Some(Box::new(Attrs::from([(key.clone(), span.value)]))),
                ));
                cursor = span.index + span.len;
            }
            story.apply_delta(txn, deltas);
        }
    }
}

/// Whether the ops set a property of the mark that ends a story `len` units
/// long, or leave content they insert directly before it. Content they
/// insert there and delete again does not author into the paragraph.
fn authors_last_paragraph(ops: &[RawOp], mut len: u32) -> bool {
    let mut kept = 0u32;
    for op in ops {
        let (index, grows) = match op {
            RawOp::Insert { index, text, .. } => (*index, text.encode_utf16().count() as u32),
            RawOp::InsertEmbed { index, .. } => (*index, 1),
            RawOp::SetEmbedAttr { index, key, .. } => {
                if key != PARA_ID && index + 1 == len {
                    return true;
                }
                continue;
            }
            RawOp::Delete {
                index,
                len: removed,
            } => {
                let mark = len.saturating_sub(1);
                let start = (*index).max(mark.saturating_sub(kept));
                kept = kept.saturating_sub(
                    index
                        .saturating_add(*removed)
                        .min(mark)
                        .saturating_sub(start),
                );
                len = len.saturating_sub(*removed);
                continue;
            }
            RawOp::Format { .. }
            | RawOp::SetComment { .. }
            | RawOp::RemoveComment { .. }
            | RawOp::SetRawMark { .. } => {
                continue;
            }
        };
        if (len.saturating_sub(kept + 1)..len).contains(&index) {
            kept += grows;
        }
        len += grows;
    }
    kept > 0
}

/// Applies `ops` to one story, collecting into `rekeyed` the pilcrows whose
/// `paraId` they set.
fn apply_raw_ops_to_story(
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    ops: Vec<RawOp>,
    deterministic: bool,
    rekeyed: &mut Vec<MapRef>,
    shared: &mut SeedAttrs,
) -> OpResult<Option<SeedRange>> {
    let story = story_ref(txn, story_id).map_err(OpError::from)?;
    // A document that is being seeded has nobody else in it yet.
    let suggestions = !deterministic && holds_suggestion(&story, txn, &ops);
    let pairs = !deterministic && holds_surrogate_pair(&story, txn, &ops);
    let mut run = InsertRun::new(deterministic, suggestions);
    for mut op in ops {
        ooxml_opc::progress::tick();
        if let RawOp::InsertEmbed { kind, payload, .. } = &mut op
            && kind == PILCROW_KIND
        {
            payload.retain(|(key, value)| match key.as_str() {
                OOXML_PARA_ID => valid_paragraph_id(value),
                SOURCE_PARA_ID => deterministic && valid_paragraph_id(value),
                PARA_ORIGIN => deterministic && *value == Any::from(SYNTHETIC),
                _ => true,
            });
        }
        match op {
            RawOp::Insert { index, text, attrs }
                if run.is_contiguous(index)
                    && (deterministic
                        || text.is_empty()
                        || run.trailing_text_attrs_match(&attrs))
                    && (run.is_active() || is_utf16_boundary(&story, txn, index)) =>
            {
                if !run.is_active() {
                    guard_index(&story, txn, index)?;
                }
                run.insert(index, text, attrs);
            }
            RawOp::InsertEmbed {
                index,
                kind,
                payload,
                attrs,
            } if run.is_contiguous(index)
                && (deterministic || attrs.is_empty())
                && (run.is_active() || is_utf16_boundary(&story, txn, index)) =>
            {
                if !run.is_active() {
                    guard_index(&story, txn, index)?;
                }
                run.insert_embed(index, kind, payload, attrs);
            }
            mut op => {
                run.flush(&story, txn, shared)?;
                if pairs {
                    keep_pairs_whole(&story, txn, &mut op);
                }
                match &op {
                    RawOp::SetComment { .. }
                    | RawOp::RemoveComment { .. }
                    | RawOp::SetRawMark { .. } => {}
                    RawOp::Insert { .. } | RawOp::InsertEmbed { .. } => {
                        run.seed_candidate = false;
                        run.seed_range = None;
                    }
                    _ => run.seed_range = None,
                }
                let inserted = match &op {
                    RawOp::Insert { index, text, attrs } => {
                        Some((*index, utf16_len(text), attrs, false))
                    }
                    RawOp::InsertEmbed {
                        index, kind, attrs, ..
                    } => Some((*index, 1, attrs, crate::segments::is_block_embed(kind))),
                    _ => None,
                };
                let inserted = inserted.filter(|_| suggestions);
                let ends = inserted.map(|(index, len, attrs, block)| {
                    let ins = attrs.get(crate::INS);
                    (
                        SuggestionEnds::at(&story, txn, index, ins, block),
                        index.saturating_add(len),
                    )
                });
                apply_raw_op_absolute(
                    txn,
                    &story,
                    story_id,
                    op,
                    deterministic,
                    run.seed_range.as_ref(),
                    rekeyed,
                )?;
                if let Some((ends, end)) = ends {
                    ends.write(txn, &story, end);
                }
            }
        }
    }
    run.flush(&story, txn, shared)?;
    Ok(run.seed_range)
}

/// Moves the places of `op` off the middle of a surrogate pair: a position behind the pair, a range
/// out to whole code points.
fn keep_pairs_whole<T: ReadTxn>(story: &TextRef, txn: &T, op: &mut RawOp) {
    let story_len = story.len(txn);
    let position = |index: &mut u32| {
        if *index <= story_len {
            let chunks = snapshot_range(story, txn, index.saturating_sub(1), *index + 1);
            *index = code_point_boundary(&chunks, *index, true).0;
        }
    };
    let range = |start: u32, end: u32| {
        let mut range = StoryRange::new("", start, end);
        if start < end && end <= story_len {
            range_chunks(story, txn, &mut range);
        }
        (range.start, range.end)
    };
    match op {
        RawOp::Insert { index, .. } | RawOp::InsertEmbed { index, .. } => position(index),
        RawOp::SetRawMark { at, .. } => position(at),
        RawOp::Delete { index, len } | RawOp::Format { index, len, .. } => {
            let (start, end) = range(*index, index.saturating_add(*len));
            (*index, *len) = (start, end - start);
        }
        RawOp::SetComment { ranges, .. } => {
            for (start, end) in ranges {
                (*start, *end) = range(*start, *end);
            }
        }
        RawOp::SetEmbedAttr { .. } | RawOp::RemoveComment { .. } => {}
    }
}

/// Whether the story holds a code point of two UTF-16 units or gets one from the ops.
fn holds_surrogate_pair<T: ReadTxn>(story: &TextRef, txn: &T, ops: &[RawOp]) -> bool {
    let wide = |text: &str| text.bytes().any(|byte| byte >= 0xf0);
    ops.iter()
        .any(|op| matches!(op, RawOp::Insert { text, .. } if wide(text)))
        || story
            .diff(txn, YChange::identity)
            .iter()
            .any(|diff| matches!(&diff.insert, Out::Any(Any::String(text)) if wide(text)))
}

/// Whether the story holds a suggestion or gets one from the ops.
fn holds_suggestion<T: ReadTxn>(story: &TextRef, txn: &T, ops: &[RawOp]) -> bool {
    let suggests = |attrs: &Attrs| {
        SUGGESTIONS
            .iter()
            .any(|key| attrs.get(*key).is_some_and(|value| *value != Any::Null))
    };
    ops.iter().any(|op| match op {
        RawOp::Insert { attrs, .. }
        | RawOp::InsertEmbed { attrs, .. }
        | RawOp::Format { attrs, .. } => suggests(attrs),
        _ => false,
    }) || story
        .diff(txn, YChange::identity)
        .iter()
        .any(|diff| diff.attributes.as_deref().is_some_and(suggests))
}

fn is_utf16_boundary<T: ReadTxn>(story: &TextRef, txn: &T, index: u32) -> bool {
    let mut offset = 0;
    for diff in story.diff(txn, YChange::identity) {
        if index == offset {
            return true;
        }
        if let Out::Any(Any::String(text)) = &diff.insert {
            for ch in text.chars() {
                offset += ch.len_utf16() as u32;
                if index == offset {
                    return true;
                }
                if index < offset {
                    return false;
                }
            }
        } else {
            offset += out_len(&diff.insert);
            if index < offset {
                return false;
            }
        }
    }
    index == offset
}

fn apply_raw_op_absolute(
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    story_id: &str,
    op: RawOp,
    seeding: bool,
    seed_range: Option<&SeedRange>,
    rekeyed: &mut Vec<MapRef>,
) -> OpResult<()> {
    match op {
        RawOp::Insert { index, text, attrs } => {
            guard_index(story, txn, index)?;
            story.insert_with_attributes(txn, index, &text, attrs);
        }
        RawOp::Delete { index, len } => {
            guard_range(story, txn, index, len)?;
            story.remove_range(txn, index, len);
        }
        RawOp::Format { index, len, attrs } => {
            guard_range(story, txn, index, len)?;
            if len > 0 {
                story.format(txn, index, len, attrs);
            }
        }
        RawOp::InsertEmbed {
            index,
            kind,
            payload,
            attrs,
        } => {
            guard_index(story, txn, index)?;
            let embed = story.insert_kind(txn, index, &kind, attrs);
            for (key, value) in payload {
                embed.insert(txn, key, value);
            }
        }
        RawOp::SetEmbedAttr { index, key, value } => {
            let embed = embed_at(story, txn, index)?;
            if is_pilcrow(&embed, txn) {
                if matches!(key.as_str(), OOXML_PARA_ID | SOURCE_PARA_ID | PARA_ORIGIN) {
                    return Err(OpError::ReservedKey(key));
                }
                if key == PARA_ID
                    && map_string(&embed, txn, PARA_ID).map(Any::from) != Some(value.clone())
                {
                    rekeyed.push(embed.clone());
                }
            }
            let retyped = guard_embed_write(&embed, txn, [(key.as_str(), &value)])?;
            embed.insert(txn, key, value);
            if retyped {
                embed.remove(txn, "value");
            }
        }
        RawOp::SetComment {
            id,
            ranges,
            author,
            date,
            body,
        } => {
            if ranges.is_empty() {
                return Err(OpError::InvalidComment(
                    "at least one anchored range is required".into(),
                ));
            }
            let mut anchors = Vec::with_capacity(ranges.len());
            for (start, end) in ranges {
                let len = end
                    .checked_sub(start)
                    .filter(|len| *len > 0)
                    .ok_or(OpError::InvalidRange { start, end })?;
                guard_range(story, txn, start, len)?;
                let (start_anchor, end_anchor) = if let Some(range) = seed_range
                    && end <= range.len
                {
                    let anchors = (
                        StickyIndex::new(
                            IndexScope::Relative(ID::new(range.client, range.clock + start)),
                            Assoc::After,
                        ),
                        StickyIndex::new(
                            IndexScope::Relative(ID::new(range.client, range.clock + end - 1)),
                            Assoc::Before,
                        ),
                    );
                    debug_assert_eq!(
                        (Some(&anchors.0), Some(&anchors.1)),
                        (
                            sticky_index(story, txn, start, Assoc::After).as_ref(),
                            sticky_index(story, txn, end, Assoc::Before).as_ref()
                        )
                    );
                    anchors
                } else {
                    let start_anchor =
                        sticky_index(story, txn, start, Assoc::After).ok_or_else(|| {
                            OpError::InvalidComment("start anchor could not be made".into())
                        })?;
                    let end_anchor =
                        sticky_index(story, txn, end, Assoc::Before).ok_or_else(|| {
                            OpError::InvalidComment("end anchor could not be made".into())
                        })?;
                    (start_anchor, end_anchor)
                };
                anchors.push(anchor_value(story_id, &start_anchor, &end_anchor));
            }
            let comments = txn
                .get_map(COMMENTS)
                .expect("comments root is declared by EditingDoc::new");
            if seeding
                && let Some(seeded) = comments
                    .get(txn, id.as_str())
                    .and_then(|value| value.cast::<MapRef>().ok())
            {
                if let Some(Out::Any(Any::Array(earlier))) = seeded.get(txn, "anchors") {
                    anchors.splice(0..0, earlier.iter().cloned());
                }
                seeded.insert(txn, "anchors", Any::Array(Arc::from(anchors)));
                return Ok(());
            }
            let comment = comments.insert(txn, id.as_str(), MapPrelim::default());
            comment.insert(txn, "author", author.as_str());
            comment.insert(txn, "date", date.as_str());
            comment.insert(txn, "parentId", Any::Null);
            comment.insert(txn, "done", false);
            comment.insert(txn, "body", body);
            comment.insert(txn, "anchors", Any::Array(Arc::from(anchors)));
        }
        RawOp::RemoveComment { id } => {
            let comments = txn
                .get_map(COMMENTS)
                .expect("comments root is declared by EditingDoc::new");
            if comments.remove(txn, &id).is_none() {
                return Err(OpError::UnknownComment(id));
            }
        }
        RawOp::SetRawMark {
            id,
            at,
            assoc,
            ordinal,
            xml,
        } => {
            guard_index(story, txn, at)?;
            let seeded = seed_range.and_then(|range| {
                let clock = match assoc {
                    Assoc::After if at < range.len => range.clock + at,
                    Assoc::Before if at > 0 && at <= range.len => range.clock + at - 1,
                    _ => return None,
                };
                Some(StickyIndex::new(
                    IndexScope::Relative(ID::new(range.client, clock)),
                    assoc,
                ))
            });
            debug_assert!(seeded.is_none() || seeded == sticky_index(story, txn, at, assoc));
            let anchor = match seeded {
                Some(anchor) => Some(anchor),
                None => sticky_index(story, txn, at, assoc),
            };
            let Some(anchor) = anchor else {
                return Err(OpError::OutOfBounds {
                    index: at,
                    len: story.len(txn),
                });
            };
            let marks = txn
                .get_map(RAW_INLINES)
                .expect("raw inlines root is declared by EditingDoc::new");
            marks.insert(
                txn,
                id.as_str(),
                raw_mark_value(story_id, &anchor, ordinal, &xml),
            );
        }
    }
    Ok(())
}

fn guard_index<T: ReadTxn>(story: &yrs::TextRef, txn: &T, index: u32) -> OpResult<()> {
    if index <= story.len(txn) {
        Ok(())
    } else {
        Err(OpError::OutOfBounds {
            index,
            len: story.len(txn),
        })
    }
}

fn guard_range<T: ReadTxn>(story: &yrs::TextRef, txn: &T, index: u32, len: u32) -> OpResult<()> {
    let story_len = story.len(txn);
    if index.checked_add(len).is_some_and(|end| end <= story_len) {
        Ok(())
    } else {
        Err(OpError::OutOfBounds {
            index: index.saturating_add(len),
            len: story_len,
        })
    }
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use yrs::Transact;
    use yrs::updates::encoder::Encode;

    use super::*;
    use crate::canonical::project_story;
    use crate::{EditCtx, EditingDoc, PILCROW_KIND, seed_from_docx};

    fn attrs(pairs: &[(&str, Any)]) -> Attrs {
        pairs
            .iter()
            .map(|(key, value)| (Arc::from(*key), value.clone()))
            .collect()
    }

    fn apply_raw_ops_legacy_to_doc(
        doc: &EditingDoc,
        story_id: &str,
        ops: Vec<RawOp>,
        ctx: &EditCtx,
    ) -> OpResult<()> {
        let mut txn = doc.transact_for(ctx);
        apply_raw_ops_legacy(&mut txn, story_id, ops)
    }

    /// Legacy absolute-index oracle.
    fn apply_raw_ops_legacy(
        txn: &mut TransactionMut<'_>,
        story_id: &str,
        ops: Vec<RawOp>,
    ) -> OpResult<()> {
        let story = story_ref(txn, story_id).map_err(OpError::from)?;
        let guard_index = |txn: &TransactionMut<'_>, index: u32| -> OpResult<()> {
            if index <= story.len(txn) {
                Ok(())
            } else {
                Err(OpError::OutOfBounds {
                    index,
                    len: story.len(txn),
                })
            }
        };
        let guard_range = |txn: &TransactionMut<'_>, index: u32, len: u32| -> OpResult<()> {
            let story_len = story.len(txn);
            if index.checked_add(len).is_some_and(|end| end <= story_len) {
                Ok(())
            } else {
                Err(OpError::OutOfBounds {
                    index: index.saturating_add(len),
                    len: story_len,
                })
            }
        };
        for mut op in ops {
            keep_pairs_whole(&story, txn, &mut op);
            match op {
                RawOp::Insert { index, text, attrs } => {
                    guard_index(txn, index)?;
                    story.insert_with_attributes(txn, index, &text, attrs);
                }
                RawOp::Delete { index, len } => {
                    guard_range(txn, index, len)?;
                    story.remove_range(txn, index, len);
                }
                RawOp::Format { index, len, attrs } => {
                    guard_range(txn, index, len)?;
                    if len > 0 {
                        story.format(txn, index, len, attrs);
                    }
                }
                RawOp::InsertEmbed {
                    index,
                    kind,
                    payload,
                    attrs,
                } => {
                    guard_index(txn, index)?;
                    let embed = story.insert_kind(txn, index, &kind, attrs);
                    for (key, value) in payload {
                        embed.insert(txn, key, value);
                    }
                }
                RawOp::SetEmbedAttr { index, key, value } => {
                    let embed = embed_at(&story, txn, index)?;
                    embed.insert(txn, key, value);
                }
                RawOp::SetComment {
                    id,
                    ranges,
                    author,
                    date,
                    body,
                } => {
                    if ranges.is_empty() {
                        return Err(OpError::InvalidComment(
                            "at least one anchored range is required".into(),
                        ));
                    }
                    let mut anchors = Vec::with_capacity(ranges.len());
                    for (start, end) in ranges {
                        let len = end
                            .checked_sub(start)
                            .filter(|len| *len > 0)
                            .ok_or(OpError::InvalidRange { start, end })?;
                        guard_range(txn, start, len)?;
                        let start_anchor = sticky_index(&story, txn, start, Assoc::After)
                            .ok_or_else(|| {
                                OpError::InvalidComment("start anchor could not be made".into())
                            })?;
                        let end_anchor =
                            sticky_index(&story, txn, end, Assoc::Before).ok_or_else(|| {
                                OpError::InvalidComment("end anchor could not be made".into())
                            })?;
                        anchors.push(anchor_value(story_id, &start_anchor, &end_anchor));
                    }
                    let comments = txn
                        .get_map(COMMENTS)
                        .expect("comments root is declared by EditingDoc::new");
                    let comment = comments.insert(txn, id.as_str(), MapPrelim::default());
                    comment.insert(txn, "author", author.as_str());
                    comment.insert(txn, "date", date.as_str());
                    comment.insert(txn, "parentId", Any::Null);
                    comment.insert(txn, "done", false);
                    comment.insert(txn, "body", body);
                    comment.insert(txn, "anchors", Any::Array(Arc::from(anchors)));
                }
                RawOp::RemoveComment { id } => {
                    let comments = txn
                        .get_map(COMMENTS)
                        .expect("comments root is declared by EditingDoc::new");
                    if comments.remove(txn, &id).is_none() {
                        return Err(OpError::UnknownComment(id));
                    }
                }
                RawOp::SetRawMark {
                    id,
                    at,
                    assoc,
                    ordinal,
                    xml,
                } => {
                    guard_index(txn, at)?;
                    let Some(anchor) = sticky_index(&story, txn, at, assoc) else {
                        return Err(OpError::OutOfBounds {
                            index: at,
                            len: story.len(txn),
                        });
                    };
                    let marks = txn
                        .get_map(RAW_INLINES)
                        .expect("raw inlines root is declared by EditingDoc::new");
                    let mark = raw_mark_value(story_id, &anchor, ordinal, &xml);
                    marks.insert(txn, id.as_str(), mark);
                }
            }
        }
        Ok(())
    }

    fn assert_stories_equivalent(left: &EditingDoc, right: &EditingDoc, story_id: &str) {
        assert_eq!(
            project_story(left, story_id).unwrap(),
            project_story(right, story_id).unwrap()
        );
        assert_eq!(
            left.story_segments(story_id).unwrap(),
            right.story_segments(story_id).unwrap()
        );
    }

    fn pilcrow_payload(para_id: &str) -> Vec<(String, Any)> {
        vec![
            ("paraId".into(), Any::from(para_id)),
            ("pStyle".into(), Any::from("Normal")),
            ("alignment".into(), Any::from("left")),
        ]
    }

    fn assert_raw_ops_equivalent(
        initial_text: &str,
        ops: Vec<RawOp>,
    ) -> (EditingDoc, EditingDoc, OpResult<()>) {
        let ctx = EditCtx::local(String::new(), String::new());
        let legacy = EditingDoc::new(7);
        legacy
            .create_story("body", initial_text, "Normal", "left")
            .unwrap();
        let legacy_result = apply_raw_ops_legacy_to_doc(&legacy, "body", ops.clone(), &ctx);

        let batched = EditingDoc::new(7);
        batched
            .create_story("body", initial_text, "Normal", "left")
            .unwrap();
        let batched_result = batched.apply_raw_ops("body", ops.clone(), &ctx);

        assert_eq!(legacy_result, batched_result, "ops: {ops:?}");
        assert_stories_equivalent(&legacy, &batched, "body");
        (legacy, batched, batched_result)
    }

    fn exhaustive_op_variants() -> Vec<RawOp> {
        let mut ops = Vec::new();
        for index in [0, 1, 4] {
            ops.push(RawOp::Insert {
                index,
                text: "x".into(),
                attrs: Attrs::new(),
            });
            ops.push(RawOp::Insert {
                index,
                text: "𝔘".into(),
                attrs: attrs(&[("bold", Any::Bool(true))]),
            });
            ops.push(RawOp::Delete { index, len: 1 });
            ops.push(RawOp::Format {
                index,
                len: 1,
                attrs: Attrs::new(),
            });
            ops.push(RawOp::Format {
                index,
                len: 1,
                attrs: attrs(&[("italic", Any::Bool(true))]),
            });
            ops.push(RawOp::InsertEmbed {
                index,
                kind: "break".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            });
        }
        ops
    }

    /// What `seed_parsed_docx` emits: placeholder delete, appending inserts, trailing comment.
    fn seed_shaped_ops() -> Vec<RawOp> {
        let font = attrs(&[(
            "fontFamily",
            Any::from_json(r#"{"ascii":"Calibri","hAnsi":"Calibri"}"#).unwrap(),
        )]);
        let mut bold = font.clone();
        bold.insert("bold".into(), Any::Bool(true));
        struct Builder {
            ops: Vec<RawOp>,
            index: u32,
        }
        impl Builder {
            fn text(&mut self, value: &str, attrs: &Attrs) {
                self.ops.push(RawOp::Insert {
                    index: self.index,
                    text: value.into(),
                    attrs: attrs.clone(),
                });
                self.index += value.encode_utf16().count() as u32;
            }
            fn embed(&mut self, kind: &str, payload: Vec<(String, Any)>) {
                self.ops.push(RawOp::InsertEmbed {
                    index: self.index,
                    kind: kind.into(),
                    payload,
                    attrs: Attrs::new(),
                });
                self.index += 1;
            }
        }
        let mut builder = Builder {
            ops: vec![RawOp::Delete { index: 0, len: 1 }],
            index: 0,
        };
        builder.text("Heading with stars ★★", &bold);
        builder.embed(PILCROW_KIND, pilcrow_payload("7:p0"));
        builder.text("Body ", &font);
        builder.text("bold span", &bold);
        builder.text(" and surrogate pairs 𝔘𝔫𝔦", &font);
        builder.embed("break", Vec::new());
        builder.text("after the break", &font);
        builder.embed(PILCROW_KIND, pilcrow_payload("7:p1"));
        builder.embed(PILCROW_KIND, pilcrow_payload("7:p2"));
        builder.text("tail paragraph", &font);
        builder.embed(PILCROW_KIND, pilcrow_payload("7:p3"));
        let mut ops = builder.ops;
        ops.push(RawOp::SetComment {
            id: "9".into(),
            ranges: vec![(22, 30), (40, 45)],
            author: String::new(),
            date: String::new(),
            body: Any::Null,
        });
        ops
    }

    fn comment_seed_batches() -> Vec<(String, Vec<RawOp>)> {
        let mut body = seed_shaped_ops();
        body.push(RawOp::SetComment {
            id: "whole".into(),
            ranges: vec![(0, 96)],
            author: "Ada".into(),
            date: String::new(),
            body: Any::from("whole story"),
        });
        body.push(RawOp::SetComment {
            id: "edges".into(),
            ranges: vec![(0, 22), (22, 59), (59, 64), (64, 96)],
            author: "Ada".into(),
            date: String::new(),
            body: Any::from("adjacent ranges"),
        });
        let header = vec![
            RawOp::Delete { index: 0, len: 1 },
            RawOp::Insert {
                index: 0,
                text: "😀".into(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 2,
                text: "AB".into(),
                attrs: attrs(&[("italic", Any::Bool(true))]),
            },
            RawOp::InsertEmbed {
                index: 4,
                kind: PILCROW_KIND.into(),
                payload: pilcrow_payload("7:h0"),
                attrs: Attrs::new(),
            },
            RawOp::SetComment {
                id: "9".into(),
                ranges: vec![(0, 2), (2, 5)],
                author: "Ada".into(),
                date: String::new(),
                body: Any::from("shared across stories"),
            },
        ];
        vec![("body".into(), body), ("header:1".into(), header)]
    }

    #[test]
    fn seeded_text_splits_at_format_changes_and_preserves_update_bytes() {
        let bold = attrs(&[("bold", Any::Bool(true))]);
        let italic = attrs(&[("italic", Any::Bool(true))]);
        let both = attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]);
        let cleared = attrs(&[("bold", Any::Null), ("italic", Any::Bool(true))]);
        let runs = [
            (0, "A", &bold),
            (1, "", &italic),
            (1, "𝔘", &bold),
            (3, "B", &both),
            (4, "C", &italic),
            (5, "D", &cleared),
            (6, "E", &both),
        ];
        let mut run = InsertRun::new(true, false);
        for (index, text, attrs) in runs {
            run.insert(index, text.into(), attrs.clone());
        }
        assert_eq!(run.deltas, ["A𝔘", "B", "C", "D", "E"].map(Delta::insert));

        let ctx = EditCtx::local("", "");
        let seeded = EditingDoc::new(7);
        let reference = EditingDoc::new(7);
        for doc in [&seeded, &reference] {
            doc.create_empty_stories(&["body".into()]).unwrap();
        }
        let insert = |index, text: &str, attrs: &Attrs| RawOp::Insert {
            index,
            text: text.into(),
            attrs: attrs.clone(),
        };
        let paragraphs = [0, 8, 16];
        let mut ops = vec![RawOp::Delete { index: 0, len: 1 }];
        for start in paragraphs {
            for (offset, text, attrs) in runs {
                ops.push(insert(start + offset, text, attrs));
            }
            ops.push(RawOp::InsertEmbed {
                index: start + 7,
                kind: PILCROW_KIND.into(),
                payload: pilcrow_payload(&format!("7:p{start}")),
                attrs: Attrs::new(),
            });
        }
        let middle = vec![insert(1, "X", &Attrs::new()), insert(2, "Y", &bold)];
        let ranges = seeded
            .apply_raw_seed_batches(vec![("body".into(), ops), ("body".into(), middle)], &ctx)
            .unwrap();
        assert!(ranges.is_empty());

        {
            let mut txn = reference.transact_for(&ctx);
            let story = story_ref(&txn, "body").unwrap();
            story.remove_range(&mut txn, 0, 1);
            let whole = paragraphs
                .into_iter()
                .flat_map(|_| [Delta::insert("A𝔘BCDE"), Delta::insert(MapPrelim::default())]);
            story.apply_delta(&mut txn, whole);
            for start in paragraphs {
                let map = embed_at(&story, &txn, start + 7).unwrap();
                map.insert(&mut txn, KIND_KEY, PILCROW_KIND);
                for (key, value) in pilcrow_payload(&format!("7:p{start}")) {
                    map.insert(&mut txn, key, value);
                }
            }
            let format = |len, attrs: Attrs| Delta::<In>::Retain(len, Some(Box::new(attrs)));
            let mut bold_pass = Vec::new();
            let mut italic_pass = Vec::new();
            for start in paragraphs {
                if start > 0 {
                    bold_pass.push(Delta::retain(1));
                }
                bold_pass.push(format(4, bold.clone()));
                bold_pass.push(Delta::retain(1));
                bold_pass.push(format(1, attrs(&[("bold", Any::Null)])));
                bold_pass.push(format(1, bold.clone()));
                italic_pass.push(Delta::retain(if start == 0 { 3 } else { 4 }));
                italic_pass.push(format(4, italic.clone()));
            }
            story.apply_delta(&mut txn, bold_pass);
            story.apply_delta(&mut txn, italic_pass);
            story.apply_delta(&mut txn, [Delta::retain(1), Delta::insert("XY")]);
            story.apply_delta(&mut txn, [Delta::retain(2), format(1, bold)]);
        }
        assert_eq!(
            seeded.encode_state_as_update_v1(),
            reference.encode_state_as_update_v1()
        );
    }

    #[test]
    fn seeded_comment_anchors_match_sticky_indices_and_resolve() {
        let doc = EditingDoc::new(7);
        doc.create_empty_stories(&["body".into(), "header:1".into()])
            .unwrap();
        let batches = comment_seed_batches();
        let mut expected = BTreeMap::<String, Vec<(String, u32, u32)>>::new();
        for (story, ops) in &batches {
            for op in ops {
                if let RawOp::SetComment { id, ranges, .. } = op {
                    expected.entry(id.clone()).or_default().extend(
                        ranges
                            .iter()
                            .map(|&(start, end)| (story.clone(), start, end)),
                    );
                }
            }
        }
        doc.apply_raw_seed_batches(batches, &EditCtx::local("", ""))
            .unwrap();
        assert_eq!(doc.story_len("body").unwrap(), 96);
        assert_eq!(doc.story_len("header:1").unwrap(), 5);
        let txn = doc.yrs_doc().transact();
        let comments = txn.get_map(COMMENTS).unwrap();
        assert_eq!(comments.len(&txn) as usize, expected.len());
        for (id, ranges) in expected {
            let comment = comments.get(&txn, &id).unwrap().cast::<MapRef>().unwrap();
            let Some(Out::Any(Any::Array(anchors))) = comment.get(&txn, "anchors") else {
                panic!("comment {id} has no anchors");
            };
            assert_eq!(anchors.len(), ranges.len(), "comment {id}");
            for (anchor, (story_id, start, end)) in anchors.iter().zip(&ranges) {
                let Any::Map(anchor) = anchor else {
                    panic!("comment {id} has an invalid anchor");
                };
                let story = story_ref(&txn, story_id).unwrap();
                assert_eq!(anchor.get("story"), Some(&Any::from(story_id.as_str())));
                assert_eq!(
                    anchor.get("start"),
                    Some(&Any::from(
                        story
                            .sticky_index(&txn, *start, Assoc::After)
                            .unwrap()
                            .encode_v1()
                    )),
                    "comment {id}, {story_id}:{start}..{end}"
                );
                assert_eq!(
                    anchor.get("end"),
                    Some(&Any::from(
                        story
                            .sticky_index(&txn, *end, Assoc::Before)
                            .unwrap()
                            .encode_v1()
                    )),
                    "comment {id}, {story_id}:{start}..{end}"
                );
            }
            assert_eq!(
                doc.resolve_comment(&id)
                    .unwrap()
                    .into_iter()
                    .map(|anchor| (anchor.story, anchor.start, anchor.end))
                    .collect::<Vec<_>>(),
                ranges,
                "comment {id}"
            );
        }
    }

    #[test]
    fn seeded_comment_anchors_preserve_update_and_state_vector_bytes() {
        let ctx = EditCtx::local("", "");
        let seeded = EditingDoc::new(7);
        seeded
            .create_empty_stories(&["body".into(), "header:1".into()])
            .unwrap();
        seeded
            .apply_raw_seed_batches(comment_seed_batches(), &ctx)
            .unwrap();

        let reference = EditingDoc::new(7);
        reference
            .create_empty_stories(&["body".into(), "header:1".into()])
            .unwrap();
        for (story, mut ops) in comment_seed_batches() {
            let first_comment = ops
                .iter()
                .position(|op| matches!(op, RawOp::SetComment { .. }))
                .unwrap();
            let comments = ops.split_off(first_comment);
            reference
                .apply_raw_seed_batches(vec![(story.clone(), ops)], &ctx)
                .unwrap();
            reference
                .apply_raw_seed_batches(vec![(story, comments)], &ctx)
                .unwrap();
        }

        assert_eq!(
            seeded.encode_state_as_update_v1(),
            reference.encode_state_as_update_v1()
        );
        assert_eq!(
            seeded.encode_state_vector_v1(),
            reference.encode_state_vector_v1()
        );
    }

    #[test]
    fn seeded_comments_preserve_range_errors() {
        let cases = [
            (
                Vec::new(),
                OpError::InvalidComment("at least one anchored range is required".into()),
            ),
            (vec![(96, 96)], OpError::InvalidRange { start: 96, end: 96 }),
            (vec![(98, 97)], OpError::InvalidRange { start: 98, end: 97 }),
            (vec![(0, 97)], OpError::OutOfBounds { index: 97, len: 96 }),
        ];
        for (ranges, expected) in cases {
            let doc = EditingDoc::new(7);
            doc.create_empty_stories(&["body".into()]).unwrap();
            let mut ops = seed_shaped_ops();
            ops.retain(|op| !matches!(op, RawOp::SetComment { .. }));
            ops.push(RawOp::SetComment {
                id: "invalid".into(),
                ranges,
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            });
            let result =
                doc.apply_raw_seed_batches(vec![("body".into(), ops)], &EditCtx::local("", ""));
            assert_eq!(result.err(), Some(expected));
            assert_eq!(doc.story_len("body").unwrap(), 96);
            assert!(doc.resolve_comment("invalid").is_err());
        }
    }

    #[test]
    fn exhaustive_three_op_vectors_match_legacy() {
        let variants = exhaustive_op_variants();
        let ctx = EditCtx::local(String::new(), String::new());
        let mut vector_count = 0;
        for first in &variants {
            for second in &variants {
                for third in &variants {
                    vector_count += 1;
                    let ops = vec![first.clone(), second.clone(), third.clone()];
                    let comment = vec![RawOp::SetComment {
                        id: "anchor".into(),
                        ranges: vec![(1, 3)],
                        author: String::new(),
                        date: String::new(),
                        body: Any::Null,
                    }];

                    let legacy = EditingDoc::new(7);
                    legacy
                        .create_story("body", "A𝔘B", "Normal", "left")
                        .unwrap();
                    apply_raw_ops_legacy_to_doc(&legacy, "body", comment.clone(), &ctx).unwrap();
                    let legacy_result =
                        apply_raw_ops_legacy_to_doc(&legacy, "body", ops.clone(), &ctx);

                    let batched = EditingDoc::new(7);
                    batched
                        .create_story("body", "A𝔘B", "Normal", "left")
                        .unwrap();
                    apply_raw_ops_legacy_to_doc(&batched, "body", comment.clone(), &ctx).unwrap();
                    let batched_result = batched.apply_raw_ops("body", ops.clone(), &ctx);

                    assert_eq!(legacy_result, batched_result, "ops: {ops:?}");
                    assert_eq!(
                        project_story(&legacy, "body").unwrap(),
                        project_story(&batched, "body").unwrap(),
                        "ops: {ops:?}"
                    );
                    assert_eq!(
                        legacy.story_segments("body").unwrap(),
                        batched.story_segments("body").unwrap(),
                        "ops: {ops:?}"
                    );
                    assert_eq!(
                        legacy.resolve_comment("anchor"),
                        batched.resolve_comment("anchor"),
                        "ops: {ops:?}"
                    );
                }
            }
        }
        assert_eq!(vector_count, 5_832);
    }

    #[test]
    fn formats_and_deletes_do_not_leak_into_inserts() {
        let (_, doc, result) = assert_raw_ops_equivalent(
            "AB",
            vec![
                RawOp::Format {
                    index: 0,
                    len: 2,
                    attrs: attrs(&[("bold", Any::Bool(true))]),
                },
                RawOp::Delete { index: 1, len: 1 },
                RawOp::Insert {
                    index: 1,
                    text: "Y".into(),
                    attrs: attrs(&[("italic", Any::Bool(true))]),
                },
            ],
        );
        result.unwrap();
        let segments = doc.story_segments("body").unwrap();
        let y = segments
            .iter()
            .find(|segment| matches!(&segment.content, crate::SegmentContent::Text(text) if text == "Y"))
            .unwrap();
        assert_eq!(y.attributes.get("italic"), Some(&Any::Bool(true)));
        assert!(!y.attributes.contains_key("bold"));

        let (_, doc, result) = assert_raw_ops_equivalent(
            "ABC",
            vec![
                RawOp::Format {
                    index: 1,
                    len: 2,
                    attrs: attrs(&[("italic", Any::Bool(true))]),
                },
                RawOp::Delete { index: 0, len: 1 },
                RawOp::Delete { index: 0, len: 1 },
            ],
        );
        result.unwrap();
        let segments = doc.story_segments("body").unwrap();
        let c = segments
            .iter()
            .find(|segment| matches!(&segment.content, crate::SegmentContent::Text(text) if text == "C"))
            .unwrap();
        assert_eq!(c.attributes.get("italic"), Some(&Any::Bool(true)));
    }

    #[test]
    fn contiguous_indices_count_utf16_units() {
        let (_, doc, result) = assert_raw_ops_equivalent(
            "ABC",
            vec![
                RawOp::Insert {
                    index: 2,
                    text: "𝔘".into(),
                    attrs: Attrs::new(),
                },
                RawOp::Format {
                    index: 1,
                    len: 2,
                    attrs: attrs(&[("bold", Any::Bool(true))]),
                },
                RawOp::Insert {
                    index: 4,
                    text: "Z".into(),
                    attrs: Attrs::new(),
                },
            ],
        );
        result.unwrap();
        assert_eq!(doc.paragraphs("body").unwrap()[0].text, "AB𝔘ZC");
    }

    #[test]
    fn insert_run_starting_inside_a_surrogate_matches_legacy() {
        let (_, _, result) = assert_raw_ops_equivalent(
            "A𝔘B",
            vec![
                RawOp::Format {
                    index: 0,
                    len: 1,
                    attrs: Attrs::new(),
                },
                RawOp::Insert {
                    index: 2,
                    text: "𝔘".into(),
                    attrs: attrs(&[("bold", Any::Bool(true))]),
                },
                RawOp::Insert {
                    index: 4,
                    text: "x".into(),
                    attrs: Attrs::new(),
                },
            ],
        );
        result.unwrap();
    }

    #[test]
    fn an_edit_with_a_place_inside_an_emoji_leaves_it_whole() {
        let bold = || attrs(&[("bold", Any::Bool(true))]);
        let comment = |ranges| RawOp::SetComment {
            id: "1".into(),
            ranges,
            author: "Ada".into(),
            date: "2026-01-01T00:00:00Z".into(),
            body: Any::from("Why?"),
        };
        // The emoji stands at 1..3 of "A😀B". Each edit lies inside it, its twin behind or around it.
        let cases = [
            (
                RawOp::Insert {
                    index: 2,
                    text: "x".into(),
                    attrs: Attrs::new(),
                },
                RawOp::Insert {
                    index: 3,
                    text: "x".into(),
                    attrs: Attrs::new(),
                },
            ),
            (
                RawOp::InsertEmbed {
                    index: 2,
                    kind: "break".into(),
                    payload: vec![],
                    attrs: Attrs::new(),
                },
                RawOp::InsertEmbed {
                    index: 3,
                    kind: "break".into(),
                    payload: vec![],
                    attrs: Attrs::new(),
                },
            ),
            (
                RawOp::Delete { index: 1, len: 1 },
                RawOp::Delete { index: 1, len: 2 },
            ),
            (
                RawOp::Delete { index: 2, len: 1 },
                RawOp::Delete { index: 1, len: 2 },
            ),
            (
                RawOp::Delete { index: 0, len: 2 },
                RawOp::Delete { index: 0, len: 3 },
            ),
            (
                RawOp::Delete { index: 2, len: 2 },
                RawOp::Delete { index: 1, len: 3 },
            ),
            (
                RawOp::Format {
                    index: 2,
                    len: 1,
                    attrs: bold(),
                },
                RawOp::Format {
                    index: 1,
                    len: 2,
                    attrs: bold(),
                },
            ),
            (comment(vec![(2, 3)]), comment(vec![(1, 3)])),
            (comment(vec![(0, 2)]), comment(vec![(0, 3)])),
            (
                RawOp::SetRawMark {
                    id: "m".into(),
                    at: 2,
                    assoc: Assoc::After,
                    ordinal: 0,
                    xml: "<w:x/>".into(),
                },
                RawOp::SetRawMark {
                    id: "m".into(),
                    at: 3,
                    assoc: Assoc::After,
                    ordinal: 0,
                    xml: "<w:x/>".into(),
                },
            ),
        ];
        for (inside, around) in cases {
            let [inside, around] = [inside, around].map(|op| {
                let doc = EditingDoc::new(7);
                doc.create_story("body", "A😀B", "Normal", "left").unwrap();
                let ctx = EditCtx::local(String::new(), String::new());
                let said = format!("{op:?}");
                doc.apply_raw_ops("body", vec![op], &ctx).unwrap();
                (said, doc.encode_state_as_update_v1())
            });
            assert_eq!(inside.1, around.1, "{} and {}", inside.0, around.0);
        }
    }

    #[test]
    fn surrogate_delete_flushes_before_live_bounds_check() {
        let (_, doc, result) = assert_raw_ops_equivalent(
            "A𝔘B",
            vec![
                RawOp::Delete { index: 1, len: 1 },
                RawOp::Insert {
                    index: 4,
                    text: "X".into(),
                    attrs: Attrs::new(),
                },
            ],
        );
        assert_eq!(result, Err(OpError::OutOfBounds { index: 4, len: 3 }));
        assert_eq!(doc.paragraphs("body").unwrap()[0].text, "AB");
        assert_eq!(doc.story_len("body").unwrap(), 3);
    }

    #[test]
    fn insert_runs_preserve_maximal_text_segments() {
        let bold = attrs(&[("bold", Any::Bool(true))]);
        let (_, doc, result) = assert_raw_ops_equivalent(
            "",
            vec![
                RawOp::Insert {
                    index: 0,
                    text: "X".into(),
                    attrs: bold.clone(),
                },
                RawOp::Insert {
                    index: 1,
                    text: "Y".into(),
                    attrs: bold.clone(),
                },
                RawOp::Insert {
                    index: 2,
                    text: "Z".into(),
                    attrs: bold,
                },
            ],
        );
        result.unwrap();
        let text = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                crate::SegmentContent::Text(text) => Some(text),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(text, ["XYZ"]);

        let (_, doc, result) = assert_raw_ops_equivalent(
            "",
            vec![
                RawOp::Insert {
                    index: 0,
                    text: "AB".into(),
                    attrs: attrs(&[("bold", Any::Bool(true))]),
                },
                RawOp::Insert {
                    index: 2,
                    text: "CDE".into(),
                    attrs: attrs(&[("italic", Any::Bool(true))]),
                },
                RawOp::Insert {
                    index: 2,
                    text: "x".into(),
                    attrs: Attrs::new(),
                },
                RawOp::Delete { index: 2, len: 1 },
            ],
        );
        result.unwrap();
        let text = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                crate::SegmentContent::Text(text) => Some(text),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(text, ["AB", "CDE"]);
    }

    #[test]
    fn insert_batch_matches_legacy_for_seed_shaped_ops() {
        let ctx = EditCtx::local(String::new(), String::new());
        let legacy = EditingDoc::new(7);
        legacy.create_empty_stories(&["body".into()]).unwrap();
        apply_raw_ops_legacy_to_doc(&legacy, "body", seed_shaped_ops(), &ctx).unwrap();

        let batched = EditingDoc::new(7);
        batched.create_empty_stories(&["body".into()]).unwrap();
        batched
            .apply_raw_ops("body", seed_shaped_ops(), &ctx)
            .unwrap();

        assert_stories_equivalent(&legacy, &batched, "body");
        assert_eq!(
            legacy.paragraphs("body").unwrap().len(),
            batched.paragraphs("body").unwrap().len()
        );
        let legacy_anchor = legacy.resolve_comment("9").unwrap();
        let batched_anchor = batched.resolve_comment("9").unwrap();
        assert_eq!(
            legacy_anchor
                .iter()
                .map(|anchor| (anchor.start, anchor.end))
                .collect::<Vec<_>>(),
            batched_anchor
                .iter()
                .map(|anchor| (anchor.start, anchor.end))
                .collect::<Vec<_>>()
        );
    }

    #[test]
    fn fallback_path_matches_legacy_for_backward_jumps() {
        let ops = vec![
            RawOp::Insert {
                index: 4,
                text: " tail".into(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 2,
                text: "XY".into(),
                attrs: attrs(&[("bold", Any::Bool(true))]),
            },
            RawOp::Format {
                index: 1,
                len: 5,
                attrs: attrs(&[("italic", Any::Bool(true))]),
            },
            RawOp::Delete { index: 3, len: 2 },
            RawOp::InsertEmbed {
                index: 0,
                kind: "break".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 10,
                text: "end".into(),
                attrs: Attrs::new(),
            },
            RawOp::SetEmbedAttr {
                index: 0,
                key: "cleared".into(),
                value: Any::Bool(true),
            },
        ];
        let ctx = EditCtx::local(String::new(), String::new());
        let legacy = EditingDoc::new(7);
        legacy
            .create_story("body", "seed", "Normal", "left")
            .unwrap();
        apply_raw_ops_legacy_to_doc(&legacy, "body", ops.clone(), &ctx).unwrap();

        let batched = EditingDoc::new(7);
        batched
            .create_story("body", "seed", "Normal", "left")
            .unwrap();
        batched.apply_raw_ops("body", ops, &ctx).unwrap();

        assert_stories_equivalent(&legacy, &batched, "body");
    }

    #[test]
    fn a_failing_op_leaves_the_same_applied_prefix_as_legacy() {
        let ops = vec![
            RawOp::Insert {
                index: 2,
                text: "one".into(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 0,
                text: "two".into(),
                attrs: attrs(&[("bold", Any::Bool(true))]),
            },
            RawOp::Delete { index: 90, len: 5 },
            RawOp::Insert {
                index: 0,
                text: "never applied".into(),
                attrs: Attrs::new(),
            },
        ];
        let ctx = EditCtx::local(String::new(), String::new());
        let legacy = EditingDoc::new(7);
        legacy.create_story("body", "AB", "Normal", "left").unwrap();
        let legacy_err =
            apply_raw_ops_legacy_to_doc(&legacy, "body", ops.clone(), &ctx).unwrap_err();

        let batched = EditingDoc::new(7);
        batched
            .create_story("body", "AB", "Normal", "left")
            .unwrap();
        let batched_err = batched.apply_raw_ops("body", ops, &ctx).unwrap_err();

        assert_eq!(legacy_err, batched_err);
        assert_stories_equivalent(&legacy, &batched, "body");
    }

    #[test]
    fn every_fallback_error_keeps_the_legacy_prefix() {
        let failures = vec![
            RawOp::Insert {
                index: 99,
                text: "x".into(),
                attrs: Attrs::new(),
            },
            RawOp::Delete { index: 99, len: 1 },
            RawOp::Format {
                index: 99,
                len: 1,
                attrs: Attrs::new(),
            },
            RawOp::InsertEmbed {
                index: 99,
                kind: "break".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            },
            RawOp::SetEmbedAttr {
                index: 0,
                key: "value".into(),
                value: Any::Bool(true),
            },
            RawOp::SetComment {
                id: "comment".into(),
                ranges: vec![(0, 99)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            },
            RawOp::RemoveComment {
                id: "missing".into(),
            },
        ];
        for failure in failures {
            let (_, doc, result) = assert_raw_ops_equivalent(
                "AB",
                vec![
                    RawOp::Insert {
                        index: 0,
                        text: "prefix".into(),
                        attrs: Attrs::new(),
                    },
                    failure,
                    RawOp::Insert {
                        index: 0,
                        text: "unreachable".into(),
                        attrs: Attrs::new(),
                    },
                ],
            );
            assert!(result.is_err());
            assert_eq!(doc.paragraphs("body").unwrap()[0].text, "prefixAB");
        }
    }

    #[test]
    fn comment_and_embed_fallbacks_match_legacy() {
        let ops = vec![
            RawOp::InsertEmbed {
                index: 0,
                kind: "break".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 1,
                text: "x".into(),
                attrs: Attrs::new(),
            },
            RawOp::SetEmbedAttr {
                index: 0,
                key: "value".into(),
                value: Any::Bool(true),
            },
            RawOp::SetComment {
                id: "comment".into(),
                ranges: vec![(1, 2)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            },
            RawOp::RemoveComment {
                id: "comment".into(),
            },
        ];
        let (_, doc, result) = assert_raw_ops_equivalent("AB", ops);
        result.unwrap();
        assert!(doc.resolve_comment("comment").is_err());
    }

    #[test]
    fn deleting_an_attributed_embed_preserves_its_neighbor_attributes() {
        let ops = vec![
            RawOp::InsertEmbed {
                index: 0,
                kind: "break".into(),
                payload: vec![("audit".into(), Any::from(0_i64))],
                attrs: attrs(&[("bold", Any::Bool(true))]),
            },
            RawOp::InsertEmbed {
                index: 1,
                kind: "break".into(),
                payload: vec![("audit".into(), Any::from(1_i64))],
                attrs: attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]),
            },
            RawOp::Insert {
                index: 0,
                text: "yz".into(),
                attrs: attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]),
            },
            RawOp::Delete { index: 2, len: 1 },
        ];
        let (_, doc, result) = assert_raw_ops_equivalent("A𝔘BC", ops);
        result.unwrap();
        let segments = doc.story_segments("body").unwrap();
        assert_eq!(segments[1].attributes.get("bold"), Some(&Any::Bool(true)));
    }

    #[test]
    fn formatting_adjacent_insertions_to_equal_attributes_preserves_layout() {
        let ops = vec![
            RawOp::Insert {
                index: 0,
                text: "yz".into(),
                attrs: attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]),
            },
            RawOp::Insert {
                index: 2,
                text: "x".into(),
                attrs: attrs(&[("italic", Any::Bool(true))]),
            },
            RawOp::Format {
                index: 2,
                len: 1,
                attrs: attrs(&[("bold", Any::Bool(true))]),
            },
        ];
        let (_, doc, result) = assert_raw_ops_equivalent("", ops);
        result.unwrap();
        assert!(matches!(
            &doc.story_segments("body").unwrap()[0].content,
            crate::SegmentContent::Text(text) if text == "yzx"
        ));
    }

    #[test]
    fn deleting_an_embed_between_differently_formatted_text_preserves_layout() {
        let ops = vec![
            RawOp::Insert {
                index: 0,
                text: "A".into(),
                attrs: attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]),
            },
            RawOp::InsertEmbed {
                index: 1,
                kind: "break".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            },
            RawOp::Insert {
                index: 2,
                text: "B".into(),
                attrs: attrs(&[("italic", Any::Bool(true))]),
            },
            RawOp::Delete { index: 1, len: 1 },
            RawOp::Format {
                index: 1,
                len: 1,
                attrs: attrs(&[("bold", Any::Bool(true))]),
            },
        ];
        let (_, doc, result) = assert_raw_ops_equivalent("", ops);
        result.unwrap();
        assert!(matches!(
            &doc.story_segments("body").unwrap()[0].content,
            crate::SegmentContent::Text(text) if text == "AB"
        ));
    }

    #[test]
    fn attributed_embed_after_text_matches_the_absolute_layout() {
        let ops = vec![
            RawOp::Insert {
                index: 6,
                text: "x".into(),
                attrs: attrs(&[("italic", Any::Bool(true))]),
            },
            RawOp::InsertEmbed {
                index: 7,
                kind: "break".into(),
                payload: vec![("audit".into(), Any::from(0_i64))],
                attrs: attrs(&[("bold", Any::Bool(true)), ("italic", Any::Bool(true))]),
            },
            RawOp::Delete { index: 7, len: 0 },
        ];
        let (_, _, result) = assert_raw_ops_equivalent("A𝔘BC", ops);
        result.unwrap();
    }

    #[test]
    fn legacy_seeded_state_loads_and_merges_under_the_batched_applier() {
        let ctx = EditCtx::local(String::new(), String::new());
        let original = EditingDoc::new(1);
        original.create_empty_stories(&["body".into()]).unwrap();
        apply_raw_ops_legacy_to_doc(&original, "body", seed_shaped_ops(), &ctx).unwrap();

        let restored = EditingDoc::new(2);
        restored
            .apply_update_v1(&original.encode_state_as_update_v1())
            .unwrap();
        assert_stories_equivalent(&original, &restored, "body");

        restored
            .apply_raw_ops(
                "body",
                vec![RawOp::Insert {
                    index: 5,
                    text: "restored edit ".into(),
                    attrs: attrs(&[("italic", Any::Bool(true))]),
                }],
                &ctx,
            )
            .unwrap();
        original
            .apply_update_v1(&restored.encode_state_as_update_v1())
            .unwrap();
        restored
            .apply_update_v1(&original.encode_state_as_update_v1())
            .unwrap();
        assert_stories_equivalent(&original, &restored, "body");
        assert!(
            original
                .story_segments("body")
                .unwrap()
                .iter()
                .any(|segment| matches!(
                    &segment.content,
                    crate::SegmentContent::Text(text) if text.contains("restored edit")
                ))
        );
    }

    #[test]
    fn seeded_docx_state_round_trips_through_encode_and_load() {
        let bytes = include_bytes!("../tests/fixtures/footnote-anchor.docx");
        let seeded = EditingDoc::new(1);
        seed_from_docx(&seeded, bytes).unwrap();

        let loaded = EditingDoc::new(2);
        loaded
            .apply_update_v1(&seeded.encode_state_as_update_v1())
            .unwrap();
        let txn = yrs::Transact::transact(seeded.yrs_doc());
        let stories = txn.get_map(crate::STORIES).unwrap();
        let story_ids: Vec<String> = stories.keys(&txn).map(|key| key.to_string()).collect();
        drop(txn);
        assert!(!story_ids.is_empty());
        for story_id in story_ids {
            assert_stories_equivalent(&seeded, &loaded, &story_id);
        }
    }

    #[test]
    fn insert_format_and_delete_apply_in_one_batch() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        // story: A(0) B(1) pilcrow(2)
        let ctx = EditCtx::local(String::new(), String::new());
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::Insert {
                    index: 1,
                    text: "X".into(),
                    attrs: attrs(&[("bold", Any::Bool(true))]),
                },
                // story: A(0) X(1) B(2) pilcrow(3)
                RawOp::Format {
                    index: 0,
                    len: 1,
                    attrs: attrs(&[("italic", Any::Bool(true))]),
                },
                RawOp::Delete { index: 2, len: 1 }, // remove B
                                                    // story: A(0) X(1) pilcrow(2)
            ],
            &ctx,
        )
        .unwrap();

        let paras = doc.paragraphs("body").unwrap();
        assert_eq!(paras.len(), 1);
        assert_eq!(paras[0].text, "AX");
    }

    #[test]
    fn insert_embed_pilcrow_splits_a_paragraph() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        doc.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 1,
                kind: PILCROW_KIND.to_owned(),
                payload: vec![
                    ("paraId".into(), Any::from("7:seed")),
                    ("pStyle".into(), Any::from("Normal")),
                    ("alignment".into(), Any::from("left")),
                ],
                attrs: Attrs::new(),
            }],
            &ctx,
        )
        .unwrap();

        let paras = doc.paragraphs("body").unwrap();
        assert_eq!(paras.len(), 2);
        assert_eq!(paras[0].text, "A");
        assert_eq!(paras[1].text, "B");
    }

    #[test]
    fn set_embed_attr_updates_a_pilcrow_property() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        // The pilcrow sits at index 2 (after "AB").
        doc.apply_raw_ops(
            "body",
            vec![RawOp::SetEmbedAttr {
                index: 2,
                key: "alignment".into(),
                value: Any::from("center"),
            }],
            &ctx,
        )
        .unwrap();

        let paras = doc.paragraphs("body").unwrap();
        assert_eq!(
            paras[0].properties.get("alignment"),
            Some(&Any::from("center"))
        );
    }

    #[test]
    fn set_comment_upserts_and_remove_comment_deletes() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "ABCDE", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        doc.apply_raw_ops(
            "body",
            vec![RawOp::SetComment {
                id: "9".into(),
                ranges: vec![(1, 3)],
                author: "Ada".into(),
                date: "2026-07-13T12:00:00Z".into(),
                body: Any::from("hi"),
            }],
            &ctx,
        )
        .unwrap();
        let resolved = doc.resolve_comment("9").unwrap();
        assert_eq!((resolved[0].start, resolved[0].end), (1, 3));

        // Sticky anchors ride an insertion before the range.
        doc.apply_raw_ops(
            "body",
            vec![RawOp::Insert {
                index: 0,
                text: "xx".into(),
                attrs: Attrs::new(),
            }],
            &ctx,
        )
        .unwrap();
        let resolved = doc.resolve_comment("9").unwrap();
        assert_eq!((resolved[0].start, resolved[0].end), (3, 5));

        // Upsert on the same key re-anchors.
        doc.apply_raw_ops(
            "body",
            vec![RawOp::SetComment {
                id: "9".into(),
                ranges: vec![(0, 2), (4, 6)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            }],
            &ctx,
        )
        .unwrap();
        let resolved = doc.resolve_comment("9").unwrap();
        assert_eq!(resolved.len(), 2);
        assert_eq!((resolved[0].start, resolved[0].end), (0, 2));
        assert_eq!((resolved[1].start, resolved[1].end), (4, 6));

        doc.apply_raw_ops("body", vec![RawOp::RemoveComment { id: "9".into() }], &ctx)
            .unwrap();
        assert!(doc.resolve_comment("9").is_err());
        // Removing an unknown comment is a typed error, not silence.
        let missing =
            doc.apply_raw_ops("body", vec![RawOp::RemoveComment { id: "9".into() }], &ctx);
        assert!(matches!(missing, Err(OpError::UnknownComment(_))));
    }

    #[test]
    fn set_comment_rejects_empty_and_out_of_bounds_ranges() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        let empty = doc.apply_raw_ops(
            "body",
            vec![RawOp::SetComment {
                id: "1".into(),
                ranges: vec![(1, 1)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            }],
            &ctx,
        );
        assert!(matches!(empty, Err(OpError::InvalidRange { .. })));
        let outside = doc.apply_raw_ops(
            "body",
            vec![RawOp::SetComment {
                id: "1".into(),
                ranges: vec![(0, 99)],
                author: String::new(),
                date: String::new(),
                body: Any::Null,
            }],
            &ctx,
        );
        assert!(matches!(outside, Err(OpError::OutOfBounds { .. })));
    }

    #[test]
    fn out_of_bounds_index_is_a_typed_error() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        let ctx = EditCtx::local(String::new(), String::new());
        let result = doc.apply_raw_ops("body", vec![RawOp::Delete { index: 99, len: 1 }], &ctx);
        assert!(matches!(result, Err(OpError::OutOfBounds { .. })));
    }
}
