//! Tracked-change resolution: `accept_change` and `reject_change`.
//!
//! Each stamp class resolves two ways:
//!
//! | stamp    | accept                           | reject                           |
//! |----------|----------------------------------|----------------------------------|
//! | `ins`    | drop the stamp, text stays       | remove the text                  |
//! | `del`    | remove the text                  | drop the stamp, text stays       |
//! | `pPrIns` | clear the marker, split stays    | remove the pilcrow, paragraphs join |
//! | `pPrDel` | remove the pilcrow, paragraphs join | clear the marker, split stays |
//!
//! A unit carrying BOTH `ins` and `del` — one author suggesting over another's
//! suggestion — is removed either way: the remove class wins over the keep
//! class on the same content.
//!
//! Removing a boundary pilcrow joins two paragraphs, and it is the FOLLOWING
//! paragraph's mark that survives, so the merged paragraph keeps the SECOND
//! paragraph's properties and paraId. That is the OOXML rule — the surviving
//! `w:p` owns the properties — and it deliberately differs from a plain
//! delete, which models a user removing a paragraph mark rather than a
//! revision being applied. A story's FINAL pilcrow is never removed, because a
//! document always keeps its last paragraph mark; a join that would remove it
//! clears the markers instead. A page or column break of the source, which the stream holds beside
//! its paragraph without a stamp, goes with the last unit of its change. A mark before a surviving block embed stays when
//! paragraph content would otherwise interrupt the block, inheriting any pending
//! revision that could remove that block.
//!
//! Resolving authors no new revision id; the context's suggesting mode is ignored.
//!
//! Structural table-row revisions (`trIns`/`trDel`) live in each row's `trPr`
//! bag and resolve in the same transaction as story-unit revisions; removing a
//! row also removes the cell stories it made unreachable. Paragraph-property
//! revisions (`pPrChange`) resolve alongside them: accepting drops the record,
//! rejecting restores the properties it captured.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use yrs::types::Attrs;
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, MapRef, Out, ReadTxn, StickyIndex, Text, TextRef, TransactionMut};

use crate::op::{OpError, OpResult, Receipt, loc_range_in_txn};
use crate::ops::bookmarks::{Carry, Change};
use crate::ops::paragraph::{
    TABS, follow_restored_paragraph, inherit_tab_stops, keep_rejected_run_formatting,
    paragraph_formatting, restore_paragraph_style, sync_original_formatting,
};
use crate::ops::table::resolve_table_row_revisions;
use crate::ops::{
    After, Chunk, ChunkKind, SuggestionEnds, inherit_block_revisions, is_move_pair, remove_units,
    snapshot, snapshot_range,
};
use crate::queries::{OMML, revision_parts};
use crate::seed::SourceMetadata;
use crate::structured::RevisionKind;
use crate::structured::source::{InlineRecord, Provenance, Witness};
use crate::{
    DEL, EditCtx, EditingDoc, INS, PARA_ID, PPR_CHANGE, PPR_DEL, PPR_INS, RevisionId, StoryRange,
    check_range, map_string, story_ref,
};

/// What a resolve op targets.
#[derive(Clone, Debug, PartialEq)]
pub enum ChangeTarget {
    /// Resolve every tracked change overlapping the range (no id filtering).
    Range(StoryRange),
    /// Resolve every unit stamped with this revision id, in any story.
    Revision(RevisionId),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum ResolveMode {
    Accept,
    Reject,
}

/// Returns the stamp value when it is active (non-null) and — under a revision-id
/// filter — carries that id. Stamps without a parseable revision id never match a filter
/// (they remain resolvable by range).
fn active_stamp(value: Option<Any>, filter: Option<&str>) -> Option<Any> {
    let value = value?;
    if value == Any::Null {
        return None;
    }
    match filter {
        None => Some(value),
        Some(id) => match revision_parts(&value) {
            Some((stamp_id, ..)) if stamp_id == id => Some(value),
            _ => None,
        },
    }
}

fn map_stamp<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<Any> {
    match map.get(txn, key) {
        Some(Out::Any(value)) => Some(value),
        _ => None,
    }
}

/// Records the revision id carried by a resolved stamp (deduplicated, resolution order).
fn record(resolved: &mut Vec<String>, stamp: Option<&Any>) {
    let Some(stamp) = stamp else {
        return;
    };
    if let Some((id, ..)) = revision_parts(stamp)
        && !resolved.contains(&id)
    {
        resolved.push(id);
    }
}

fn clear_attr(txn: &mut TransactionMut<'_>, story: &TextRef, start: u32, len: u32, key: &str) {
    story.format(txn, start, len, Attrs::from([(Arc::from(key), Any::Null)]));
}

fn resolve_inline_content(
    content: &Any,
    mode: ResolveMode,
    filter: Option<&str>,
    resolved: &mut Vec<String>,
) -> Any {
    let Any::Array(children) = content else {
        return content.clone();
    };
    let mut remaining = Vec::new();
    for child in children.iter() {
        let Any::Map(child) = child else {
            remaining.push(child.clone());
            continue;
        };
        let mut child = child.as_ref().clone();
        let mut attrs = match child.get("attrs") {
            Some(Any::Map(attrs)) => attrs.as_ref().clone(),
            _ => Default::default(),
        };
        let original_attrs = attrs.clone();
        let ins = active_stamp(attrs.get(INS).cloned(), filter);
        let del = active_stamp(attrs.get(DEL).cloned(), filter);
        let remove = match mode {
            ResolveMode::Accept => del.as_ref(),
            ResolveMode::Reject => ins.as_ref(),
        };
        if remove.is_some() {
            record(resolved, remove);
            resolve_run_property_changes(&attrs.into_iter().collect(), mode, filter, resolved);
            continue;
        }
        let (key, keep) = match mode {
            ResolveMode::Accept => (INS, ins.as_ref()),
            ResolveMode::Reject => (DEL, del.as_ref()),
        };
        if keep.is_some() {
            record(resolved, keep);
            attrs.remove(key);
        }
        let patch = resolve_run_property_changes(
            &attrs
                .iter()
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect(),
            mode,
            filter,
            resolved,
        );
        for (key, value) in patch {
            if value == Any::Null {
                attrs.remove(key.as_ref());
            } else {
                attrs.insert(key.to_string(), value);
            }
        }
        if attrs != original_attrs {
            child.insert("attrs".to_owned(), Any::Map(Arc::new(attrs)));
        }
        if let Some(Any::Map(payload)) = child.get("payload")
            && let Some(content) = payload.get("content")
        {
            let content = resolve_inline_content(content, mode, filter, resolved);
            let mut payload = payload.as_ref().clone();
            payload.insert("content".to_owned(), content);
            child.insert("payload".to_owned(), Any::Map(Arc::new(payload)));
        }
        remaining.push(Any::Map(Arc::new(child)));
    }
    Any::Array(Arc::from(remaining))
}

fn resolve_run_property_changes(
    attrs: &std::collections::BTreeMap<String, Any>,
    mode: ResolveMode,
    filter: Option<&str>,
    resolved: &mut Vec<String>,
) -> Attrs {
    let mut patch = Attrs::new();
    let Some(Any::Array(changes)) = attrs.get(crate::format::RPR_CHANGE) else {
        return patch;
    };
    let mut remaining = Vec::new();
    for change in changes.iter().rev() {
        if active_stamp(Some(change.clone()), filter).is_some() {
            record(resolved, Some(change));
            if mode == ResolveMode::Reject {
                patch.extend(crate::format::previous_run_properties(attrs, change));
            }
        } else {
            remaining.push(change.clone());
        }
    }
    if remaining.len() < changes.len() {
        remaining.reverse();
        patch.insert(
            Arc::from(crate::format::RPR_CHANGE),
            if remaining.is_empty() {
                Any::Null
            } else {
                Any::Array(Arc::from(remaining))
            },
        );
    }
    patch
}

fn property_map<'a>(change: &'a Any, key: &str) -> Option<&'a HashMap<String, Any>> {
    let Any::Map(change) = change else {
        return None;
    };
    match change.get(key) {
        Some(Any::Map(value)) => Some(value.as_ref()),
        _ => None,
    }
}

/// Rewinds a pilcrow to the `previousFormatting` a `pPrChange` captured:
/// properties the change introduced are removed, then the previous values are
/// written back. Introducing `numPr` also clears the derived list attributes.
/// Schema-managed keys are never touched. Returns whether the paragraph went back to another style.
#[allow(clippy::too_many_arguments)]
fn restore_paragraph_properties(
    txn: &mut TransactionMut<'_>,
    source: Option<&SourceMetadata>,
    story_id: &str,
    story: &TextRef,
    chunks: &[Chunk],
    pilcrow: u32,
    map: &MapRef,
    change: &Any,
) -> bool {
    let previous = property_map(change, "previousFormatting");
    let current = property_map(change, "currentFormatting");
    if let Some(current) = current {
        for key in current.keys() {
            if previous.is_none_or(|prior| !prior.contains_key(key))
                && !crate::is_identity_key(key)
                && !matches!(key.as_str(), PPR_INS | PPR_DEL | PPR_CHANGE)
            {
                map.remove(txn, key);
            }
        }
        if current.contains_key("numPr")
            && previous.is_none_or(|prior| !prior.contains_key("numPr"))
        {
            for key in [
                "numPr",
                crate::LIST_DEF,
                "listIsBullet",
                "listNumFmt",
                "listMarker",
                "listLevel",
                "listStart",
            ] {
                map.remove(txn, key);
            }
        }
    }
    if let Some(previous) = previous {
        for (key, value) in previous {
            if !crate::is_identity_key(key)
                && !matches!(key.as_str(), PPR_INS | PPR_DEL | PPR_CHANGE)
            {
                map.insert(txn, key.clone(), value.clone());
            }
        }
    }
    // A change read from a file names the style as `styleId`: writing its keys back leaves the live style.
    let style = |formatting: Option<&HashMap<String, Any>>| {
        formatting.and_then(|formatting| formatting.get("styleId").cloned())
    };
    if let Some(source) = source
        && style(previous) != style(current)
    {
        let earlier = previous.cloned().unwrap_or_default();
        restore_paragraph_style(
            source, txn, story_id, story, chunks, pilcrow, map, &earlier, change,
        );
        return true;
    }
    // A change read from a file does not hold the direct formatting that a save starts from.
    let holds = |formatting: Option<&HashMap<String, Any>>, key: &str| {
        formatting.is_some_and(|formatting| formatting.contains_key(key))
    };
    if !holds(previous, "_originalFormatting") && (holds(previous, TABS) || holds(current, TABS)) {
        sync_original_formatting(txn, map, &[TABS], &[]);
        if let Some(source) = source {
            inherit_tab_stops(source, txn, story_id, map);
        }
    }
    false
}

/// Resolves the `pPrChange` records on one pilcrow. Matching records are
/// consumed — rejecting restores their captured properties, accepting only
/// drops them, the newest first — and non-matching records stay for a later resolve. Returns
/// whether the paragraph went back to another style.
#[allow(clippy::too_many_arguments)]
fn resolve_paragraph_property_changes(
    txn: &mut TransactionMut<'_>,
    source: Option<&SourceMetadata>,
    story_id: &str,
    story: &TextRef,
    chunks: &[Chunk],
    pilcrow: u32,
    map: &MapRef,
    mode: ResolveMode,
    filter: Option<&str>,
    resolved: &mut Vec<String>,
) -> bool {
    let changes = match map.get(txn, PPR_CHANGE) {
        Some(Out::Any(Any::Array(changes))) => changes.to_vec(),
        _ => return false,
    };
    let mut restyled = false;
    let total = changes.len();
    let mut remaining = Vec::new();
    for change in changes.into_iter().rev() {
        if active_stamp(Some(change.clone()), filter).is_some() {
            record(resolved, Some(&change));
            if mode == ResolveMode::Reject {
                let live = restyled.then(|| snapshot_range(story, txn, 0, pilcrow));
                let chunks = live.as_deref().unwrap_or(chunks);
                let before = paragraph_formatting(map, txn);
                if restore_paragraph_properties(
                    txn, source, story_id, story, chunks, pilcrow, map, &change,
                ) {
                    restyled = true;
                    let after = paragraph_formatting(map, txn);
                    for later in &mut remaining {
                        *later = follow_restored_paragraph(later, &before, &after);
                    }
                }
            }
        } else {
            remaining.push(change);
        }
    }
    if remaining.is_empty() {
        map.remove(txn, PPR_CHANGE);
    } else if remaining.len() < total {
        remaining.reverse();
        map.insert(txn, PPR_CHANGE, Any::Array(Arc::from(remaining)));
    }
    restyled
}

/// The breaks of a story that go with the resolved changes.
#[derive(Default)]
struct TrackedBreaks {
    /// The units of the break embeds, which can lie beside the range whose change they go with.
    embeds: BTreeSet<u32>,
    /// The paragraphs whose `pageBreakBeforeRun` flag stands for the break.
    leading: HashSet<String>,
}

/// A change by what tells it from others: whether it is a move, and its id, author and time.
type ChangeKey = (bool, (String, String, String));

fn change_key(stamp: &Any) -> Option<ChangeKey> {
    Some((is_move_pair(stamp), revision_parts(stamp)?))
}

impl TrackedBreaks {
    /// The tracked breaks of a story that resolving could take along, with the change each follows.
    fn pending<'a>(
        provenance: &'a Provenance,
        story_id: &str,
        mode: ResolveMode,
        filter: Option<&str>,
    ) -> Vec<(&'a InlineRecord, ChangeKey)> {
        let records = provenance.by_story.get(story_id).into_iter();
        records
            .flat_map(|(records, _)| records)
            .filter_map(|index| {
                let record = &provenance.inline[*index];
                let revision = record.follows.as_ref()?;
                let moved = matches!(revision.kind, RevisionKind::MoveFrom | RevisionKind::MoveTo);
                let deletion = matches!(
                    revision.kind,
                    RevisionKind::Deletion | RevisionKind::MoveFrom
                );
                if deletion != (mode == ResolveMode::Accept)
                    || filter.is_some_and(|id| revision.id.as_deref() != Some(id))
                {
                    return None;
                }
                let text = |value: &Option<String>| value.clone().unwrap_or_default();
                let parts = (
                    text(&revision.id),
                    text(&revision.author),
                    text(&revision.date),
                );
                Some((record, (moved, parts)))
            })
            .collect()
    }

    fn of<T: ReadTxn>(
        provenance: &Provenance,
        txn: &T,
        story_id: &str,
        chunks: &[Chunk],
        mode: ResolveMode,
        span: (u32, u32),
        filter: Option<&str>,
    ) -> Self {
        let mut breaks = Self::default();
        let pending = Self::pending(provenance, story_id, mode, filter);
        if pending.is_empty() {
            return breaks;
        }
        let followed = pending.iter().map(|(_, change)| change).collect();
        let mut removed = changes_removed_within(&followed, txn, chunks, mode, span);
        // A break that is gone already asks for no look at the rest of the story.
        let held: Vec<_> = pending
            .iter()
            .filter(|(_, change)| removed.contains(change))
            .filter_map(|(record, change)| match record.witness {
                Witness::Embed(index) => {
                    let unit = provenance.relocated[index].pin.live(txn)?;
                    Some((record, change, Some(unit)))
                }
                Witness::Leading => Some((record, change, None)),
                Witness::Invisible => None,
            })
            .collect();
        let followed: HashSet<_> = held.iter().map(|(_, change, _)| *change).collect();
        removed.retain(|change| followed.contains(change));
        keep_changes_shown_beside(&mut removed, txn, chunks, mode, span);
        for (record, _, unit) in held
            .iter()
            .filter(|(_, change, _)| removed.contains(change))
        {
            match unit {
                Some(unit) => breaks.embeds.insert(*unit),
                None => breaks.leading.insert(record.para_id.clone()),
            };
        }
        breaks
    }
}

fn lies_within(chunk: &Chunk, (start, end): (u32, u32)) -> bool {
    start <= chunk.start && chunk.end() <= end
}

/// Those of the changes `followed` of which resolving `span` removes something.
fn changes_removed_within<T: ReadTxn>(
    followed: &HashSet<&ChangeKey>,
    txn: &T,
    chunks: &[Chunk],
    mode: ResolveMode,
    span: (u32, u32),
) -> HashSet<ChangeKey> {
    let first = chunks.partition_point(|chunk| chunk.end() <= span.0);
    let last = chunks.partition_point(|chunk| chunk.start < span.1);
    let mut removed = HashSet::new();
    for chunk in chunks[first..last]
        .iter()
        .filter(|chunk| lies_within(chunk, span))
    {
        visit_removed_stamps(chunk, txn, mode, &mut |stamp| {
            removed.extend(change_key(stamp).filter(|change| followed.contains(change)));
        });
    }
    removed
}

/// Takes the changes off `removed` of which the story shows something beside `span` too.
fn keep_changes_shown_beside<T: ReadTxn>(
    removed: &mut HashSet<ChangeKey>,
    txn: &T,
    chunks: &[Chunk],
    mode: ResolveMode,
    span: (u32, u32),
) {
    for chunk in chunks.iter().filter(|chunk| !lies_within(chunk, span)) {
        if removed.is_empty() {
            return;
        }
        visit_removed_stamps(chunk, txn, mode, &mut |stamp| {
            if let Some(change) = change_key(stamp) {
                removed.remove(&change);
            }
        });
    }
}

/// The stamps by which resolving in `mode` removes something of `chunk`: its own, those of a
/// paragraph mark, and those in the content of an inline control.
fn visit_removed_stamps<T: ReadTxn>(
    chunk: &Chunk,
    txn: &T,
    mode: ResolveMode,
    visitor: &mut impl FnMut(&Any),
) {
    let (attr_key, ppr_key) = match mode {
        ResolveMode::Accept => (DEL, PPR_DEL),
        ResolveMode::Reject => (INS, PPR_INS),
    };
    if let Some(stamp) = chunk.attrs.get(attr_key) {
        visitor(stamp);
    }
    match &chunk.kind {
        ChunkKind::Pilcrow(map) => {
            if let Some(stamp) = map_stamp(map, txn, ppr_key) {
                visitor(&stamp);
            }
        }
        ChunkKind::Embed(Some(map))
            if map_string(map, txn, crate::KIND_KEY).as_deref() == Some("sdt") =>
        {
            if let Some(Out::Any(content)) = map.get(txn, "content") {
                crate::inline_content::visit(&content, &mut |child| {
                    if let Some(Any::Map(attrs)) = child.get("attrs")
                        && let Some(stamp) = attrs.get(attr_key)
                    {
                        visitor(stamp);
                    }
                });
            }
        }
        _ => {}
    }
}

fn removes_chunk<T: ReadTxn>(
    chunk: &Chunk,
    txn: &T,
    mode: ResolveMode,
    span: (u32, u32),
    filter: Option<&str>,
) -> bool {
    if chunk.start < span.0 || chunk.end() > span.1 {
        return false;
    }
    let (attr_key, ppr_key) = match mode {
        ResolveMode::Accept => (DEL, PPR_DEL),
        ResolveMode::Reject => (INS, PPR_INS),
    };
    active_stamp(chunk.attrs.get(attr_key).cloned(), filter).is_some()
        || matches!(&chunk.kind, ChunkKind::Pilcrow(map)
            if active_stamp(map_stamp(map, txn, ppr_key), filter).is_some())
        || decided_equation(chunk, txn, mode, filter).is_some_and(|(left, _)| left.is_none())
}

/// What is left of the equation `chunk`, its XML and its words, with the changes inside it decided,
/// and their numbers. `None` when it holds none of them.
fn decided_equation<T: ReadTxn>(
    chunk: &Chunk,
    txn: &T,
    mode: ResolveMode,
    filter: Option<&str>,
) -> Option<(Option<(String, String)>, Vec<String>)> {
    let ChunkKind::Embed(Some(map)) = &chunk.kind else {
        return None;
    };
    let omml = map_string(map, txn, OMML)?;
    docx_parse::equation_changes::decided(&omml, mode == ResolveMode::Accept, filter)
}

fn raw_move_range(xml: &str) -> Option<(&'static str, &str, usize)> {
    let (tag, id) = xml.split_once(" w:id=\"")?;
    let (stamp, edge) = match tag {
        "<w:moveFromRangeStart" => (DEL, 0),
        "<w:moveFromRangeEnd" => (DEL, 1),
        "<w:moveToRangeStart" => (INS, 0),
        "<w:moveToRangeEnd" => (INS, 1),
        _ => return None,
    };
    Some((stamp, id.split_once('"')?.0, edge))
}

fn remove_resolved_move_ranges(
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    chunks: &[Chunk],
    mode: ResolveMode,
    span: (u32, u32),
    filter: Option<&str>,
) {
    let remove_stamp = match mode {
        ResolveMode::Accept => DEL,
        ResolveMode::Reject => INS,
    };
    let resolves = |chunk: &Chunk, stamp| {
        [stamp, remove_stamp]
            .into_iter()
            .any(|key| active_stamp(chunk.attrs.get(key).cloned(), filter).is_some())
    };
    if !chunks.iter().any(|chunk| {
        chunk.start < span.1
            && chunk.end() > span.0
            && [INS, DEL]
                .into_iter()
                .any(|key| chunk.attrs.get(key).is_some_and(is_move_pair) && resolves(chunk, key))
    }) {
        return;
    }
    let Some(marks) = txn.get_map(crate::RAW_INLINES) else {
        return;
    };
    let mut ranges = BTreeMap::new();
    for (key, value) in marks.iter(txn) {
        let Out::Any(Any::Map(mark)) = value else {
            continue;
        };
        if let (Some(Any::String(story)), Some(Any::String(xml)), Some(Any::Buffer(at))) =
            (mark.get("story"), mark.get("xml"), mark.get("at"))
            && story.as_ref() == story_id
            && let Some((stamp, id, edge)) = raw_move_range(xml)
            && let Ok(at) = StickyIndex::decode_v1(at)
            && let Some(offset) = crate::sticky_offset(&at, txn)
        {
            ranges.entry((stamp, id.to_owned())).or_insert([None, None])[edge] =
                Some((key.to_owned(), offset.index));
        }
    }
    for ((stamp, _), edges) in ranges {
        let [Some((start_key, start)), Some((end_key, end))] = edges else {
            continue;
        };
        if start >= end {
            continue;
        }
        let first = chunks.partition_point(|chunk| chunk.end() <= start);
        let mut moved = chunks[first..]
            .iter()
            .take_while(|chunk| chunk.start < end)
            .filter(|chunk| chunk.attrs.get(stamp).is_some_and(is_move_pair))
            .peekable();
        if moved.peek().is_some()
            && moved.all(|chunk| {
                chunk.start.max(start) >= span.0
                    && chunk.end().min(end) <= span.1
                    && resolves(chunk, stamp)
            })
        {
            marks.remove(txn, &start_key);
            marks.remove(txn, &end_key);
        }
    }
}

/// Removes the breaks that go with the changes resolved in `range` but lie beside it, and returns
/// how many of them lay in front of it.
fn remove_breaks_beside(
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    story: &TextRef,
    provenance: &Provenance,
    mode: ResolveMode,
    range: std::ops::Range<u32>,
) -> u32 {
    if TrackedBreaks::pending(provenance, story_id, mode, None).is_empty() {
        return 0;
    }
    let chunks = snapshot(story, txn);
    let span = (range.start, range.end);
    let breaks = TrackedBreaks::of(provenance, txn, story_id, &chunks, mode, span, None);
    let beside: Vec<u32> = breaks
        .embeds
        .into_iter()
        .filter(|unit| !range.contains(unit))
        .collect();
    let (Some(first), Some(last)) = (beside.first(), beside.last()) else {
        return 0;
    };
    let carry = Carry::capture(story, txn, *first, *last + 1, None);
    let mut changes = Vec::new();
    for unit in beside.iter().rev() {
        remove_units(txn, story, *unit, 1, &chunks, After::Changed);
        changes.push(Change::Remove {
            from: *unit,
            to: *unit + 1,
        });
    }
    if let Some(carry) = carry {
        carry.apply(txn, &changes, &[]);
    }
    beside.partition_point(|unit| *unit < range.start) as u32
}

/// Resolves one story's tracked changes in place. `span` limits the walk to a story range
/// (`None` = the whole story, the by-id path); `filter` limits it to one revision id.
/// Returns the number of units physically removed inside `span`.
#[allow(clippy::too_many_arguments)]
fn resolve_story(
    doc: &EditingDoc,
    txn: &mut TransactionMut<'_>,
    source: Option<&SourceMetadata>,
    story_id: &str,
    story: &TextRef,
    mode: ResolveMode,
    span: Option<(u32, u32)>,
    filter: Option<&str>,
    provenance: Option<&Provenance>,
    resolved: &mut Vec<String>,
) -> u32 {
    let (span_start, span_end) = span.unwrap_or((0, u32::MAX));
    let chunks = snapshot(story, txn);
    let breaks = provenance.map_or_else(TrackedBreaks::default, |provenance| {
        TrackedBreaks::of(
            provenance,
            txn,
            story_id,
            &chunks,
            mode,
            (span_start, span_end),
            filter,
        )
    });
    let carry = Carry::capture(story, txn, span_start, span_end, None);
    let mut changes = Vec::new();
    // A range that ends inside a suggestion leaves a part of it, and opens that part again when it
    // takes the suggestion off the units before. Units it removes open nothing.
    let kept = match mode {
        ResolveMode::Accept => INS,
        ResolveMode::Reject => DEL,
    };
    let ends = span.map(|(_, end)| SuggestionEnds::inside(story, txn, kept, end, &chunks));
    remove_resolved_move_ranges(txn, story_id, &chunks, mode, (span_start, span_end), filter);
    let final_pilcrow = chunks.iter().rev().find_map(|chunk| match chunk.kind {
        ChunkKind::Pilcrow(_) => Some(chunk.start),
        _ => None,
    });
    let mut content = false;
    let content_before: Vec<bool> = chunks
        .iter()
        .map(|chunk| {
            let before = content;
            if Some(chunk.start) == final_pilcrow
                || !(breaks.embeds.contains(&chunk.start)
                    || removes_chunk(chunk, txn, mode, (span_start, span_end), filter))
            {
                content =
                    !matches!(chunk.kind, ChunkKind::Pilcrow(_)) && !chunk.is_block_embed(txn);
            }
            before
        })
        .collect();
    if mode == ResolveMode::Reject
        && let Some(source) = source
    {
        let mut first = 0;
        for (slot, chunk) in chunks.iter().enumerate() {
            if let ChunkKind::Pilcrow(map) = &chunk.kind {
                keep_rejected_run_formatting(
                    story,
                    source,
                    txn,
                    story_id,
                    map,
                    &chunks[first..slot],
                    (span_start, span_end),
                    |change| active_stamp(Some(change.clone()), filter).is_some(),
                );
            }
            if matches!(chunk.kind, ChunkKind::Pilcrow(_)) || chunk.is_block_embed(txn) {
                first = slot + 1;
            }
        }
    }
    if !breaks.leading.is_empty() {
        for chunk in &chunks {
            if let ChunkKind::Pilcrow(map) = &chunk.kind
                && map_string(map, txn, PARA_ID).is_some_and(|id| breaks.leading.contains(&id))
            {
                map.remove(txn, "pageBreakBeforeRun");
            }
        }
    }
    let mut removed = 0;
    let mut next_block_revisions = None;
    let mut restyled = false;
    // Reverse walk so physical removals never shift the indices still to be visited.
    for (slot, chunk) in chunks.iter().enumerate().rev() {
        let overlap_start = chunk.start.max(span_start);
        let overlap_end = chunk.end().min(span_end);
        if overlap_end <= overlap_start {
            next_block_revisions = chunk.block_revisions(txn);
            continue;
        }
        match &chunk.kind {
            ChunkKind::Pilcrow(map) => {
                restyled = resolve_paragraph_property_changes(
                    txn,
                    source,
                    story_id,
                    story,
                    &chunks,
                    chunk.start,
                    map,
                    mode,
                    filter,
                    resolved,
                );
                // A suggested split/merge stamps BOTH the pilcrow unit's text attr and the
                // pPr marker; either signal (matching the filter) selects the mark.
                let ppr_ins = active_stamp(map_stamp(map, txn, PPR_INS), filter);
                let ppr_del = active_stamp(map_stamp(map, txn, PPR_DEL), filter);
                let attr_ins = active_stamp(chunk.attrs.get(INS).cloned(), filter);
                let attr_del = active_stamp(chunk.attrs.get(DEL).cloned(), filter);
                let ins_hit = ppr_ins.is_some() || attr_ins.is_some();
                let del_hit = ppr_del.is_some() || attr_del.is_some();
                let join = match mode {
                    ResolveMode::Accept => del_hit,
                    ResolveMode::Reject => ins_hit,
                };
                let boundary_revisions = next_block_revisions
                    .as_ref()
                    .filter(|_| content_before[slot]);
                if join && Some(chunk.start) != final_pilcrow && boundary_revisions.is_none() {
                    match mode {
                        ResolveMode::Accept => {
                            record(resolved, ppr_del.as_ref());
                            record(resolved, attr_del.as_ref());
                        }
                        ResolveMode::Reject => {
                            record(resolved, ppr_ins.as_ref());
                            record(resolved, attr_ins.as_ref());
                        }
                    }
                    remove_units(txn, story, chunk.start, 1, &chunks, After::Changed);
                    changes.push(Change::Remove {
                        from: chunk.start,
                        to: chunk.start + 1,
                    });
                    removed += 1;
                    continue;
                }
                for (ppr_key, attr_key, ppr_stamp, attr_stamp) in [
                    (PPR_INS, INS, &ppr_ins, &attr_ins),
                    (PPR_DEL, DEL, &ppr_del, &attr_del),
                ] {
                    record(resolved, ppr_stamp.as_ref());
                    record(resolved, attr_stamp.as_ref());
                    if ppr_stamp.is_some() {
                        map.remove(txn, ppr_key);
                    }
                    if attr_stamp.is_some() {
                        clear_attr(txn, story, chunk.start, 1, attr_key);
                    }
                }
                if join && Some(chunk.start) != final_pilcrow {
                    if let Some(revisions) = boundary_revisions {
                        inherit_block_revisions(txn, story, chunk.start, map, revisions);
                    }
                } else if join
                    && chunks[..slot].last().is_none_or(|ahead| {
                        matches!(ahead.kind, ChunkKind::Pilcrow(_)) || ahead.is_block_embed(txn)
                    })
                {
                    let change = match mode {
                        ResolveMode::Accept => (true, ppr_del.as_ref()),
                        ResolveMode::Reject => (false, ppr_ins.as_ref()),
                    };
                    crate::identity::went(doc, txn, map, change);
                }
                next_block_revisions = None;
            }
            ChunkKind::Text(_) | ChunkKind::Embed(_) => {
                let ins = active_stamp(chunk.attrs.get(INS).cloned(), filter);
                let del = active_stamp(chunk.attrs.get(DEL).cloned(), filter);
                let equation = decided_equation(chunk, txn, mode, filter);
                let (left, ids) = equation.unzip();
                for id in ids.into_iter().flatten() {
                    if !resolved.contains(&id) {
                        resolved.push(id);
                    }
                }
                // A unit carrying BOTH stamps is removed in either mode: the
                // remove class wins over the keep class on the same content.
                let remove = match mode {
                    ResolveMode::Accept => del.is_some(),
                    ResolveMode::Reject => ins.is_some(),
                } || breaks.embeds.contains(&chunk.start)
                    || left == Some(None);
                if remove {
                    resolve_run_property_changes(&chunk.attrs, mode, filter, resolved);
                    match mode {
                        ResolveMode::Accept => record(resolved, del.as_ref()),
                        ResolveMode::Reject => record(resolved, ins.as_ref()),
                    }
                    remove_units(
                        txn,
                        story,
                        overlap_start,
                        overlap_end - overlap_start,
                        &chunks,
                        After::Changed,
                    );
                    changes.push(Change::Remove {
                        from: overlap_start,
                        to: overlap_end,
                    });
                    removed += overlap_end - overlap_start;
                    if overlap_start > chunk.start || overlap_end < chunk.end() {
                        next_block_revisions = None;
                    }
                } else {
                    let live = (restyled && chunk.attrs.contains_key(crate::format::RPR_CHANGE))
                        .then(|| snapshot_range(story, txn, overlap_start, overlap_end));
                    for part in live.as_deref().unwrap_or(std::slice::from_ref(chunk)) {
                        let start = part.start.max(overlap_start);
                        let end = part.end().min(overlap_end);
                        let patch =
                            resolve_run_property_changes(&part.attrs, mode, filter, resolved);
                        if !patch.is_empty() {
                            story.format(txn, start, end - start, patch);
                        }
                    }
                    if let ChunkKind::Embed(Some(map)) = &chunk.kind
                        && crate::map_string(map, txn, crate::KIND_KEY).as_deref() == Some("sdt")
                        && let Some(Out::Any(content)) = map.get(txn, "content")
                    {
                        let mut tracked = false;
                        crate::inline_content::visit(&content, &mut |child| {
                            if let Some(Any::Map(attrs)) = child.get("attrs") {
                                tracked |= attrs.contains_key(INS)
                                    || attrs.contains_key(DEL)
                                    || attrs.contains_key(crate::format::RPR_CHANGE);
                            }
                        });
                        if tracked {
                            let updated = resolve_inline_content(&content, mode, filter, resolved);
                            if updated != content {
                                map.insert(txn, "content", updated);
                            }
                        }
                    }
                    if let ChunkKind::Embed(Some(map)) = &chunk.kind
                        && let Some(Some((omml, text))) = left
                    {
                        map.insert(txn, OMML, omml);
                        map.insert(txn, "plainText", text);
                    }
                    match mode {
                        ResolveMode::Accept if ins.is_some() => {
                            record(resolved, ins.as_ref());
                            clear_attr(txn, story, overlap_start, overlap_end - overlap_start, INS);
                        }
                        ResolveMode::Reject if del.is_some() => {
                            record(resolved, del.as_ref());
                            clear_attr(txn, story, overlap_start, overlap_end - overlap_start, DEL);
                        }
                        _ => {}
                    }
                    next_block_revisions = chunk.block_revisions(txn).map(|mut revisions| {
                        for stamp in &mut revisions {
                            if active_stamp(stamp.clone(), filter).is_some() {
                                *stamp = None;
                            }
                        }
                        revisions
                    });
                }
            }
        }
    }
    if let Some(carry) = carry {
        carry.apply(txn, &changes, &[]);
    }
    if let Some(ends) = ends {
        ends.write(txn, story, span_end - removed);
    }
    removed
}

impl EditingDoc {
    /// Accepts the targeted changes: pending insertions become plain content
    /// and pending deletions are carried out. See the module docs for the full
    /// matrix and the join rule.
    ///
    /// The receipt's `revision_ids` lists the ids resolved, deduplicated and
    /// in resolution order; a range target also echoes the surviving range.
    /// A [`ChangeTarget::Range`] errors when empty, a
    /// [`ChangeTarget::Revision`] when the id matches nothing.
    pub fn accept_change(&self, ctx: &EditCtx, target: &ChangeTarget) -> OpResult<Receipt> {
        self.resolve_change(ctx, target, ResolveMode::Accept)
    }

    /// Rejects the targeted changes — the inverse of
    /// [`EditingDoc::accept_change`]: pending insertions are rolled back and
    /// pending deletions restored to plain content. Same receipt and errors.
    pub fn reject_change(&self, ctx: &EditCtx, target: &ChangeTarget) -> OpResult<Receipt> {
        self.resolve_change(ctx, target, ResolveMode::Reject)
    }

    fn resolve_change(
        &self,
        ctx: &EditCtx,
        target: &ChangeTarget,
        mode: ResolveMode,
    ) -> OpResult<Receipt> {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let source = self.own_layout();
        let provenance = source.as_deref().map(|source| &source.read().provenance);
        let mut txn = self.transact_for(ctx);
        let metadata = self.source_metadata();
        let mut resolved: Vec<String> = Vec::new();
        match target {
            ChangeTarget::Range(range) => {
                let len = crate::format::range_len(range)?;
                if len == 0 {
                    return Err(OpError::EmptyRange);
                }
                let story = story_ref(&txn, &range.story)?;
                check_range(&story, &txn, range.start, len)?;
                let (start, end) =
                    crate::ops::code_point_range(&story, &txn, range.start, range.end);
                let range = &StoryRange::new(range.story.clone(), start, end);
                let removed_tables = resolve_table_row_revisions(
                    &mut txn,
                    &story,
                    &range.story,
                    mode == ResolveMode::Accept,
                    Some((range.start, range.end)),
                    None,
                    &mut resolved,
                )?;
                let end = range.end - removed_tables;
                let before = provenance.map_or(0, |provenance| {
                    remove_breaks_beside(
                        &mut txn,
                        &range.story,
                        &story,
                        provenance,
                        mode,
                        range.start..end,
                    )
                });
                let (start, end) = (range.start - before, end - before);
                let removed = resolve_story(
                    self,
                    &mut txn,
                    metadata.as_deref(),
                    &range.story,
                    &story,
                    mode,
                    Some((start, end)),
                    None,
                    provenance,
                    &mut resolved,
                );
                let loc_range = loc_range_in_txn(&range.story, &story, &txn, start, end - removed)?;
                Ok(Receipt {
                    new_para_ids: Vec::new(),
                    revision_ids: resolved,
                    range: Some(loc_range),
                })
            }
            ChangeTarget::Revision(revision_id) => {
                let stories: Vec<(String, TextRef)> = {
                    let Some(stories) = txn.get_map(crate::STORIES) else {
                        return Err(OpError::UnknownChange(revision_id.clone()));
                    };
                    let mut ids: Vec<String> = crate::live_stories(&stories, &txn)
                        .map(|(id, _)| id.to_owned())
                        .collect();
                    ids.sort();
                    ids.into_iter()
                        .filter_map(|story_id| match stories.get(&txn, &story_id) {
                            Some(Out::YText(story)) => Some((story_id, story)),
                            _ => None,
                        })
                        .collect()
                };
                let original = revision_id.parse::<u32>().ok().and_then(|id| {
                    let saved = self.saved_revision_ids.lock().unwrap();
                    if saved.held_version.as_ref()? != &self.version() {
                        return None;
                    }
                    saved.ledger.get(&id)?.clone()
                });
                if original.is_some()
                    && stories
                        .iter()
                        .flat_map(|(id, story)| self.story_raw_changes(id, story, &txn))
                        .any(|change| &change.id == revision_id)
                {
                    return Err(OpError::UnknownChange(revision_id.clone()));
                }
                let resolve_id = original.as_deref().unwrap_or(revision_id);
                for (story_id, story) in &stories {
                    resolve_table_row_revisions(
                        &mut txn,
                        story,
                        story_id,
                        mode == ResolveMode::Accept,
                        None,
                        Some(resolve_id),
                        &mut resolved,
                    )?;
                    resolve_story(
                        self,
                        &mut txn,
                        metadata.as_deref(),
                        story_id,
                        story,
                        mode,
                        None,
                        Some(resolve_id),
                        provenance,
                        &mut resolved,
                    );
                }
                if resolved.is_empty() {
                    return Err(OpError::UnknownChange(revision_id.clone()));
                }
                Ok(Receipt {
                    new_para_ids: Vec::new(),
                    revision_ids: resolved,
                    range: None,
                })
            }
        }
    }
}
