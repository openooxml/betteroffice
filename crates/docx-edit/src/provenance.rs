use std::cell::{OnceCell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::sync::atomic::Ordering;
use std::sync::{Arc, Mutex, MutexGuard};

use crate::reading_order::{StoryPlace as _, StoryText as _};
use docx_parse::paragraph_patch::DonorV1;
use serde::{Deserialize, Serialize};
use yrs::block::{BLOCK_ITEM_STRING_REF_NUMBER, HAS_ORIGIN, HAS_RIGHT_ORIGIN};
use yrs::branch::{Branch, BranchID};
use yrs::encoding::write::Write;
use yrs::types::text::YChange;
use yrs::types::{Attrs, DeepObservable, Delta, EntryChange, Event, Events, PathSegment};
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::{Encode, Encoder};
use yrs::{
    Any, Assoc, ClientID, Doc, ID, Map, MapRef, Observable, Out, ReadTxn, Snapshot, StateVector,
    StickyIndex, Subscription, TextRef, Transact, TransactionMut,
};

use crate::identity::{GENERATION, SESSION};
use crate::op::ParaBounds;
use crate::ops::{Chunk, ChunkKind, IndexedStory};
use crate::sticky_positions::{sticky_index, sticky_offset};
use crate::{EditError, EditResult, EditingDoc, PARA_ID, STORIES, UpdateOrigin};

const OCCURRENCE_BYTES: usize = 8 * 1024;
const OPENING_BYTES: usize = 256 * 1024;
const VERSION: u8 = 2;
const CHECKSUM_BYTES: usize = 32;
/// The bits of a block's info that say what it holds.
const BLOCK_KIND: u8 = 0x1f;

#[derive(Clone, Copy, Debug, PartialEq, Deserialize, Serialize)]
struct UnitId(u64, u32);

impl From<ID> for UnitId {
    fn from(id: ID) -> Self {
        Self(id.client.get(), id.clock)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Deserialize, Serialize)]
struct Span {
    first: UnitId,
    len: u32,
}

impl Span {
    fn end(self) -> Option<u32> {
        self.first.1.checked_add(self.len)
    }

    fn offset(self, id: UnitId) -> Option<u32> {
        if id.0 != self.first.0 || id.1 >= self.end()? {
            return None;
        }
        id.1.checked_sub(self.first.1)
    }

    fn intersects(self, other: Self) -> bool {
        self.len > 0
            && other.len > 0
            && self.first.0 == other.first.0
            && self.end().is_some_and(|end| other.first.1 < end)
            && other.end().is_some_and(|end| self.first.1 < end)
    }

    fn matches<T: ReadTxn>(self, story: &TextRef, txn: &T, at: u32) -> bool {
        if self.end().is_none()
            || at
                .checked_add(self.len)
                .is_none_or(|end| end > story.len(txn))
        {
            return false;
        }
        (0..self.len)
            .all(|i| unit_id(story, txn, at + i) == Some(UnitId(self.first.0, self.first.1 + i)))
    }

    fn slice(self, from: u32, to: u32) -> Option<Self> {
        (to <= self.len).then_some(())?;
        Some(Self {
            first: UnitId(self.first.0, self.first.1.checked_add(from)?),
            len: to.checked_sub(from)?,
        })
    }
}

#[derive(Clone, Debug, PartialEq, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Splice {
    left: Option<UnitId>,
    removed: Option<Span>,
    inserted: Vec<Span>,
    donor: DonorV1,
}

impl Splice {
    fn range(&self, seed: Span) -> Option<(u32, u32)> {
        if self.removed.is_none() && self.inserted.is_empty() {
            return None;
        }
        let from = match self.left {
            Some(left) => seed.offset(left)?.checked_add(1)?,
            None => 0,
        };
        let to = match self.removed {
            Some(removed) if removed.len != 0 && seed.offset(removed.first)? == from => {
                from.checked_add(removed.len)?
            }
            Some(_) => return None,
            None => from,
        };
        (to <= seed.len).then_some((from, to))
    }

    fn conflicts(&self, other: &Self, seed: Span) -> bool {
        let Some(((from, to), (other_from, other_to))) = self.range(seed).zip(other.range(seed))
        else {
            return true;
        };
        from == other_from
            || (from < other_to && other_from < to)
            || (from == to
                && from == other_to
                && (other.inserted.is_empty()
                    || matches!(self.donor, DonorV1::At { at } if (other_from..other_to).contains(&at))))
            || (other_from == other_to
                && other_from == to
                && (self.inserted.is_empty()
                    || matches!(other.donor, DonorV1::At { at } if (from..to).contains(&at))))
    }
}

#[derive(Clone, Debug, PartialEq, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Records {
    story: String,
    seed: Span,
    splices: Vec<Splice>,
}

#[derive(Clone, Debug, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
enum Entry {
    Unproven,
    HistoryReplacement,
    Recorded(Records),
}

impl Entry {
    fn records(&self) -> Option<&Records> {
        match self {
            Self::Recorded(records) => Some(records),
            _ => None,
        }
    }
}

#[derive(Clone, Default)]
pub(crate) struct Provenance {
    generation: Option<String>,
    entries: BTreeMap<String, Entry>,
    bytes: usize,
    overflowed: bool,
    outgoing: Option<Outgoing>,
    /// The pilcrows this session deleted without the next one taking their settings, as when a
    /// program deletes a whole paragraph, with the key of theirs. One without words reads like one
    /// that was joined with the next, and nothing in the document tells them apart.
    deleted: BTreeMap<(u64, u32), String>,
    /// By the key of a paragraph that closes a section, the one joined with it last.
    joined: BTreeMap<String, Joined>,
}

/// A paragraph that was joined with the one behind it.
#[derive(Clone)]
struct Joined {
    key: String,
    /// Behind the last of its text.
    met: StickyIndex,
    /// Whether it showed nothing.
    empty: bool,
}

#[derive(Clone)]
struct Outgoing {
    epoch: u64,
    base: Vec<u8>,
    digest: [u8; CHECKSUM_BYTES],
}

#[derive(Serialize)]
struct Sidecar<'a> {
    generation: &'a str,
    base: Option<&'a [u8]>,
    digest: [u8; CHECKSUM_BYTES],
    state_digest: Option<[u8; CHECKSUM_BYTES]>,
    overflowed: bool,
    entries: &'a BTreeMap<String, Entry>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Incoming {
    generation: String,
    base: Option<Vec<u8>>,
    digest: [u8; CHECKSUM_BYTES],
    state_digest: Option<[u8; CHECKSUM_BYTES]>,
    overflowed: bool,
    entries: BTreeMap<String, Entry>,
}

fn encoded_entry_size(key: &str, entry: &Entry) -> usize {
    let size = || {
        let key = serde_json::to_vec(key).ok()?;
        let entry = serde_json::to_vec(entry).ok()?;
        key.len().checked_add(entry.len())?.checked_add(2)
    };
    size().unwrap_or(usize::MAX)
}

fn lock_provenance(provenance: &Mutex<Provenance>) -> MutexGuard<'_, Provenance> {
    provenance.lock().unwrap_or_else(|poisoned| {
        let mut proof = poisoned.into_inner();
        proof.overflow();
        provenance.clear_poison();
        proof
    })
}

impl Provenance {
    pub(crate) fn overflow(&mut self) {
        self.entries.clear();
        self.generation = None;
        self.bytes = 0;
        self.overflowed = true;
        self.outgoing = None;
    }

    fn set(&mut self, key: String, mut entry: Entry) {
        if key.is_empty() || self.overflowed {
            return;
        }
        let previous = self.entries.get(&key);
        if matches!(previous, Some(Entry::HistoryReplacement))
            || matches!(previous, Some(Entry::Unproven))
                && !matches!(entry, Entry::HistoryReplacement)
        {
            return;
        }
        let mut size = encoded_entry_size(&key, &entry);
        if size > OCCURRENCE_BYTES {
            entry = Entry::Unproven;
            size = encoded_entry_size(&key, &entry);
        }
        let old_size = previous.map_or(0, |old| encoded_entry_size(&key, old));
        self.bytes = self.bytes.saturating_sub(old_size).saturating_add(size);
        if size > OCCURRENCE_BYTES
            || self
                .bytes
                .saturating_add(self.generation.as_ref().map_or(0, String::len))
                > OPENING_BYTES
        {
            self.overflow();
        } else {
            self.entries.insert(key, entry);
            self.outgoing = None;
        }
    }

    pub(crate) fn mark(&mut self, key: String) {
        self.set(key, Entry::Unproven);
    }

    pub(crate) fn has_records(&self, key: &str) -> bool {
        matches!(self.entries.get(key), Some(Entry::Recorded(_)))
    }

    pub(crate) fn equal_output_candidates(&self) -> impl Iterator<Item = &str> {
        self.entries
            .iter()
            .filter_map(|(key, entry)| entry.records().map(|_| key.as_str()))
    }

    pub(crate) fn unproven(&self, key: &str) -> bool {
        self.overflowed
            || matches!(
                self.entries.get(key),
                Some(Entry::Unproven | Entry::HistoryReplacement)
            )
    }

    fn invalidate_records(&mut self) {
        let keys: Vec<_> = self
            .entries
            .iter()
            .filter(|(_, entry)| entry.records().is_some())
            .map(|(key, _)| key.clone())
            .collect();
        for key in keys {
            self.mark(key);
        }
    }

    fn record(
        &mut self,
        generation: String,
        key: String,
        story: String,
        seed: Span,
        splice: Splice,
    ) {
        if self.unproven(&key) {
            return;
        }
        if self
            .generation
            .as_ref()
            .is_some_and(|old| *old != generation)
        {
            self.overflow();
            return;
        }
        if generation.len() > OPENING_BYTES {
            self.overflow();
            return;
        }
        self.generation = Some(generation);
        let mut records = self
            .entries
            .get(&key)
            .and_then(Entry::records)
            .cloned()
            .unwrap_or_else(|| Records {
                story: story.clone(),
                seed,
                splices: Vec::new(),
            });
        if splice.range(seed).is_none()
            || records.story != story
            || records.seed != seed
            || records
                .splices
                .iter()
                .any(|other| splice.conflicts(other, seed))
        {
            self.mark(key);
        } else {
            records.splices.push(splice);
            self.set(key, Entry::Recorded(records));
        }
    }

    fn merge(&mut self, generation: &str, entries: BTreeMap<String, Entry>, overflowed: bool) {
        if overflowed {
            self.overflow();
            return;
        }
        for (key, entry) in entries {
            if let Entry::Recorded(records) = entry {
                for splice in records.splices {
                    if self
                        .entries
                        .get(&key)
                        .and_then(Entry::records)
                        .is_some_and(|old| {
                            old.seed == records.seed
                                && old.story == records.story
                                && old.splices.contains(&splice)
                        })
                    {
                        continue;
                    }
                    self.record(
                        generation.to_owned(),
                        key.clone(),
                        records.story.clone(),
                        records.seed,
                        splice,
                    );
                }
            } else {
                self.set(key, entry);
            }
        }
    }
}

pub(crate) fn state_digest(txn: &impl ReadTxn) -> [u8; CHECKSUM_BYTES] {
    crate::sha256::digest(crate::deterministic::encode_state_as_update_v1(
        txn,
        &StateVector::default(),
    ))
    .into()
}

fn references_older_insertions(entry: &Entry, base: &StateVector) -> bool {
    entry.records().is_some_and(|records| {
        records.splices.iter().any(|splice| {
            splice
                .inserted
                .iter()
                .any(|span| span.first.1 < base.get(&ClientID::new(span.first.0)))
        })
    })
}

fn generation<T: ReadTxn>(txn: &T) -> Option<String> {
    crate::map_string(&txn.get_map(SESSION)?, txn, GENERATION)
}

fn unit_id<T: ReadTxn>(story: &TextRef, txn: &T, at: u32) -> Option<UnitId> {
    story
        .sticky_index(txn, at, Assoc::After)?
        .id()
        .copied()
        .map(UnitId::from)
}

fn seeded_span<T: ReadTxn>(
    txn: &T,
    story: &TextRef,
    bounds: &ParaBounds,
    mark: UnitId,
    (clock, len): (u32, u32),
    recorded: Option<Span>,
) -> Option<Span> {
    let BranchID::Nested(origin) = AsRef::<Branch>::as_ref(story).id() else {
        return None;
    };
    let client = origin.client.get();
    let seeded = Span {
        first: UnitId(client, clock),
        len,
    };
    if origin.clock >= clock || seeded.offset(mark).is_none() {
        return None;
    }
    if let Some(recorded) = recorded {
        seeded.offset(recorded.first)?;
        return (recorded.end()? == mark.1).then_some(recorded);
    }
    let first = unit_id(story, txn, bounds.start)?;
    seeded.offset(first)?;
    Some(Span {
        first,
        len: mark.1.checked_sub(first.1)?,
    })
}

pub(crate) struct PendingSplice {
    key: String,
    story: String,
    generation: String,
    seed: Span,
    splice: Splice,
}

impl PendingSplice {
    pub(crate) fn capture(
        doc: &EditingDoc,
        txn: &TransactionMut<'_>,
        story_id: &str,
        story: &TextRef,
        start: u32,
        end: u32,
        chunks: &[Chunk],
        indexed: Option<&IndexedStory>,
        inheriting: bool,
    ) -> Option<Self> {
        let work = &doc.work_counts;
        work.provenance_captures.fetch_add(1, Ordering::Relaxed);
        let seed_identity = doc.source_metadata()?.seed_identity(story_id)?;
        let generation = generation(txn)?;
        let bounds = if let Some(index) = indexed {
            index
                .bounds_at(txn, start)
                .filter(|bounds| bounds.start <= start && start <= bounds.pilcrow)
        } else {
            work.provenance_story_scans.fetch_add(1, Ordering::Relaxed);
            crate::op::para_bounds(story, txn)
                .into_iter()
                .find(|bounds| bounds.start <= start && start <= bounds.pilcrow)
        };
        let mut bounds = bounds?;
        bounds.start = crate::ops::past_leading_blocks_indexed(story, txn, bounds.start, indexed);
        if !inheriting || end > bounds.pilcrow || start < bounds.start || end < start {
            let to = if end > bounds.pilcrow && inheriting {
                end
            } else {
                end.saturating_sub(1).max(start)
            };
            if indexed.is_some() && to <= bounds.pilcrow {
                doc.mark_provenance_key(txn, &bounds.para_id);
            } else {
                work.provenance_story_scans.fetch_add(1, Ordering::Relaxed);
                doc.mark_provenance_range(txn, story, start, to);
            }
            return None;
        }
        let recorded = {
            let proof = lock_provenance(&doc.provenance);
            if proof.unproven(&bounds.para_id) {
                return None;
            }
            proof
                .entries
                .get(&bounds.para_id)
                .and_then(Entry::records)
                .map(|records| records.seed)
        };
        let captured = unit_id(story, txn, bounds.pilcrow)
            .and_then(|mark| seeded_span(txn, story, &bounds, mark, seed_identity, recorded))
            .and_then(|seed| {
                let splice = capture_splice(txn, story, &bounds, start, end, chunks, seed)?;
                Some((seed, splice))
            });
        if let Some((seed, splice)) = captured {
            Some(Self {
                key: bounds.para_id,
                story: story_id.to_owned(),
                generation,
                seed,
                splice,
            })
        } else {
            lock_provenance(&doc.provenance).mark(bounds.para_id);
            None
        }
    }

    pub(crate) fn finish(
        mut self,
        doc: &EditingDoc,
        txn: &TransactionMut<'_>,
        story: &TextRef,
        from: u32,
        to: u32,
    ) {
        let client = txn.doc().client_id().get();
        for at in from..to {
            let Some(id) = unit_id(story, txn, at).filter(|id| id.0 == client) else {
                lock_provenance(&doc.provenance).mark(self.key);
                return;
            };
            if let Some(last) = self.splice.inserted.last_mut()
                && last.first.0 == id.0
                && last.end() == Some(id.1)
            {
                let Some(len) = last.len.checked_add(1) else {
                    lock_provenance(&doc.provenance).mark(self.key);
                    return;
                };
                last.len = len;
            } else {
                self.splice.inserted.push(Span { first: id, len: 1 });
                if self.splice.inserted.len() > OCCURRENCE_BYTES / 16 {
                    lock_provenance(&doc.provenance).mark(self.key);
                    return;
                }
            }
        }
        lock_provenance(&doc.provenance).record(
            self.generation,
            self.key,
            self.story,
            self.seed,
            self.splice,
        );
    }
}

fn capture_splice(
    txn: &TransactionMut<'_>,
    story: &TextRef,
    bounds: &ParaBounds,
    start: u32,
    end: u32,
    chunks: &[Chunk],
    seed: Span,
) -> Option<Splice> {
    let (from, removed, donor) = if start < end {
        let first = unit_id(story, txn, start)?;
        let from = seed.offset(first)?;
        let removed = Span {
            first,
            len: end - start,
        };
        if removed.end()? > seed.end()? || !removed.matches(story, txn, start) {
            return None;
        }
        let donor = chunks
            .iter()
            .find_map(|chunk| {
                let at = chunk.start.max(start);
                (at < end.min(chunk.end()) && matches!(chunk.kind, ChunkKind::Text(_)))
                    .then_some(at)
            })
            .map(|at| {
                seed.offset(unit_id(story, txn, at)?)
                    .map(|at| DonorV1::At { at })
            })
            .unwrap_or(Some(DonorV1::Pilcrow))?;
        (from, Some(removed), donor)
    } else if start == bounds.start {
        if start == bounds.pilcrow {
            if seed.len != 0 {
                return None;
            }
            (0, None, DonorV1::Pilcrow)
        } else {
            let at = seed.offset(unit_id(story, txn, start)?)?;
            if at != 0 {
                return None;
            }
            (0, None, DonorV1::At { at })
        }
    } else {
        let from = seed
            .offset(unit_id(story, txn, start.checked_sub(1)?)?)?
            .checked_add(1)?;
        let (_, width) = crate::ops::code_point_boundary(chunks, start, false);
        let donor = if width == 0 {
            DonorV1::Pilcrow
        } else {
            DonorV1::At {
                at: from.checked_sub(width)?,
            }
        };
        (from, None, donor)
    };
    let left = if let Some(offset) = from.checked_sub(1) {
        Some(UnitId(seed.first.0, seed.first.1.checked_add(offset)?))
    } else {
        None
    };
    Some(Splice {
        left,
        removed,
        inserted: Vec::new(),
        donor,
    })
}

pub(crate) struct Proof {
    pub(crate) seed_width: u32,
    pub(crate) live_width: u32,
    pub(crate) edits: Vec<ProvenEdit>,
}

pub(crate) struct ProvenEdit {
    pub(crate) from: u32,
    pub(crate) to: u32,
    pub(crate) live_from: u32,
    pub(crate) live_to: u32,
    /// The recorded donor, or none where only the position is known.
    pub(crate) donor: Option<DonorV1>,
}

/// The most starts of a story that its pilcrows may tell before nothing is known of it.
const TOLD_STARTS: usize = 1024;
/// The most lines that are looked for at the places such a start gives them.
const TOLD_PLACES: usize = 8;
/// Lookups in one story before an index of its units is cheaper than walking to each.
const STORY_WALKS: u32 = 64;

/// The most edits of one paragraph found by position. With more, its text is written from the
/// model, as text too long to align is.
const POSITIONED_EDITS: usize = 256;

/// The units a session wrote into a story when it opened the file: all at once, each with the number
/// behind the one before it.
#[derive(Clone, Copy)]
pub(crate) struct Fill {
    pub(crate) first: ID,
    pub(crate) len: u32,
}

impl Fill {
    /// The unit that was opened at `place`.
    pub(crate) fn unit(&self, place: u32) -> Option<ID> {
        let clock = self.first.clock.checked_add(place)?;
        (place < self.len).then(|| ID::new(self.first.client, clock))
    }

    /// Where the unit `id` was opened, if it is one of them.
    pub(crate) fn place(&self, id: ID) -> Option<u32> {
        let place = id.clock.checked_sub(self.first.clock)?;
        (id.client == self.first.client && place < self.len).then_some(place)
    }
}

/// Where the units of a document's stories stand, by their ids.
pub(crate) struct UnitPositions<'a, T> {
    txn: &'a T,
    deleted: HashMap<ClientID, Vec<(u32, u32)>>,
    replica: OnceCell<Option<EditingDoc>>,
    stories: RefCell<HashMap<String, StoryUnits>>,
}

#[derive(Default)]
struct StoryUnits {
    walks: u32,
    index: Option<StoryIndex>,
}

/// The pieces of a story, found by the clocks of their units.
#[derive(Default)]
struct StoryIndex {
    /// The first clock of each piece and its place in `pieces`, by client and in clock order.
    clocks: HashMap<ClientID, Vec<(u32, u32)>>,
    /// The width and offset of each piece, and its first unit.
    pieces: Vec<(u32, u32, ID)>,
}

impl<'a, T: ReadTxn> UnitPositions<'a, T> {
    pub(crate) fn new(txn: &'a T) -> Self {
        let deleted = txn
            .snapshot()
            .delete_set
            .iter()
            .map(|(client, ranges)| {
                let mut ranges: Vec<_> = ranges.iter().map(|at| (at.start, at.end)).collect();
                ranges.sort_unstable();
                (*client, ranges)
            })
            .collect();
        Self {
            txn,
            deleted,
            replica: OnceCell::new(),
            stories: RefCell::default(),
        }
    }

    /// Whether the unit `id` was not deleted.
    pub(crate) fn holds(&self, id: ID) -> bool {
        let end = id.clock.checked_add(1);
        end.is_some_and(|end| self.deleted(id.client, id.clock, end).is_empty())
    }

    fn deleted(&self, client: ClientID, from: u32, to: u32) -> Vec<(u32, u32)> {
        let ranges = self.deleted.get(&client).map_or(&[][..], Vec::as_slice);
        ranges[ranges.partition_point(|(_, end)| *end <= from)..]
            .iter()
            .take_while(|(start, _)| *start < to)
            .copied()
            .collect()
    }

    /// Whether nobody deleted any of the units of `client` from one clock to another.
    pub(crate) fn untouched(&self, client: ClientID, from: u32, to: u32) -> bool {
        self.deleted(client, from, to).is_empty()
    }

    /// The clocks of the units that were deleted side by side with the unit `id`, if that one was.
    pub(crate) fn gone_with(&self, id: ID) -> Option<(u32, u32)> {
        let behind = id.clock.checked_add(1)?;
        self.deleted(id.client, id.clock, behind).first().copied()
    }

    /// Where the unit `id` stands in the story, if nobody deleted it. With `undone`, also where an
    /// undo of this session brought it back, which takes a walk through the story.
    pub(crate) fn stands(&self, name: &str, id: ID, undone: bool) -> Option<u32> {
        let story = crate::story_text(self.txn, name)?;
        if self.lives(id) {
            return self.offset(name, &story, id);
        }
        // Only a unit that is there has a place before and one behind it.
        let place = |side| {
            let place = StickyIndex::from_id(id, side).reading_offset(self.txn)?;
            (place.branch.id() == AsRef::<Branch>::as_ref(&story).id()).then_some(place.index)
        };
        let before = undone.then(|| place(Assoc::After)).flatten()?;
        (before.checked_add(1) == place(Assoc::Before)).then_some(before)
    }

    /// How many units of the story stand before the end of the unit `id`, or before the place it had
    /// if it is deleted. An undo brings one back right in front of that place, so it counts then.
    /// Every session of the document finds the same.
    pub(crate) fn up_to(&self, name: &str, id: ID) -> Option<u32> {
        let story = crate::story_text(self.txn, name)?;
        if self.lives(id) {
            return self.offset(name, &story, id)?.checked_add(1);
        }
        let end = StickyIndex::from_id(id, Assoc::Before).reading_offset(self.txn)?;
        (end.branch.id() == AsRef::<Branch>::as_ref(&story).id()).then_some(end.index)
    }

    pub(crate) fn unit_at(&self, name: &str, place: u32) -> Option<ID> {
        let stories = self.stories.borrow();
        if let Some(index) = stories.get(name).and_then(|units| units.index.as_ref()) {
            let at = index.pieces.partition_point(|piece| piece.1 <= place);
            let (width, offset, id) = index.pieces.get(at.checked_sub(1)?)?;
            return (place - offset < *width)
                .then(|| ID::new(id.client, id.clock + (place - offset)));
        }
        let story = crate::story_text(self.txn, name)?;
        story
            .sticky_index(self.txn, place, Assoc::After)?
            .id()
            .copied()
    }

    /// Whether nobody deleted the unit `id`.
    pub(crate) fn lives(&self, id: ID) -> bool {
        let behind = id.clock.checked_add(1);
        behind.is_some_and(|behind| self.deleted(id.client, id.clock, behind).is_empty())
    }

    /// The first unit of a story as it was opened, whose pilcrows stood at `places`, in order. Each
    /// of the `marks` that are left tells it, by the place given with it or, as a deletion moves
    /// the key of a line to the mark of another, by the place of any line. A fill writes a story in
    /// one go, so what was written right before that unit and right behind the last pilcrow is no
    /// part of the story, and what stood between is. Text written later can look the same, so the
    /// earliest is taken. Deleted units count, as the document knows which story they were in.
    pub(crate) fn first_unit(
        &self,
        name: &str,
        places: &[u32],
        marks: &[(u32, &MapRef)],
    ) -> Option<ID> {
        let story = crate::story_text(self.txn, name)?;
        let BranchID::Nested(origin) = AsRef::<Branch>::as_ref(&story).id() else {
            return None;
        };
        let id = |clock| ID::new(origin.client, clock);
        let written = |clock| {
            let unit = StickyIndex::from_id(id(clock), Assoc::After).reading_offset(self.txn);
            unit.is_some_and(|unit| unit.branch.id() == BranchID::Nested(origin))
        };
        let end = *places.last()?;
        let begins = |first: u32| {
            let behind = first.checked_add(end).and_then(|last| last.checked_add(1));
            let outside = [first.checked_sub(1), behind];
            let mut inside = places.iter().take(TOLD_PLACES).chain([&0, &end]);
            (outside.iter()).all(|clock| clock.is_some_and(|clock| !written(clock)))
                && inside.all(|place| written(first + place))
        };
        let clocks: Vec<_> = marks
            .iter()
            .filter_map(|(place, mark)| match AsRef::<Branch>::as_ref(*mark).id() {
                BranchID::Nested(mark) if mark.client == origin.client => {
                    Some((*place, mark.clock))
                }
                _ => None,
            })
            .collect();
        let earliest = |told: &mut dyn Iterator<Item = u32>| {
            let mut starts = BTreeSet::new();
            for first in told.filter(|first| *first > origin.clock) {
                if starts.insert(first) && starts.len() == TOLD_STARTS {
                    break;
                }
            }
            starts.into_iter().find(|first| begins(*first))
        };
        let own = |(place, clock): &(u32, u32)| clock.checked_sub(*place);
        let any = clocks.iter().flat_map(|(_, clock)| {
            let places = places.iter();
            places.filter_map(move |place| clock.checked_sub(*place))
        });
        earliest(&mut clocks.iter().filter_map(own))
            .or_else(|| earliest(&mut any.into_iter()))
            .map(id)
    }

    fn offset(&self, name: &str, story: &TextRef, id: ID) -> Option<u32> {
        let mut stories = self.stories.borrow_mut();
        if !stories.contains_key(name) {
            stories.insert(name.to_owned(), StoryUnits::default());
        }
        let units = stories.get_mut(name)?;
        units.walks = units.walks.saturating_add(1);
        if units.walks == STORY_WALKS {
            units.index = self.index(name);
        }
        let indexed = units.index.as_ref().and_then(|index| {
            let clocks = index.clocks.get(&id.client)?;
            let at = clocks.partition_point(|(clock, _)| *clock <= id.clock);
            let (clock, piece) = clocks.get(at.checked_sub(1)?)?;
            let (width, offset, _) = index.pieces.get(*piece as usize)?;
            (id.clock - clock < *width).then(|| offset + id.clock - clock)
        });
        indexed.or_else(|| {
            let offset = StickyIndex::from_id(id, Assoc::After).reading_offset(self.txn)?;
            (offset.branch.id() == AsRef::<Branch>::as_ref(story).id()).then_some(offset.index)
        })
    }

    /// Yrs names the units of a story only when it compares two snapshots, which takes a
    /// transaction that can write, so a replica is asked.
    fn index(&self, name: &str) -> Option<StoryIndex> {
        let replica = self.replica.get_or_init(|| {
            // Not the changes that wait for others: the padding could let them in.
            let state = crate::deterministic::encode_diff_v1(self.txn, &StateVector::default());
            let replica = EditingDoc::build(1, true);
            replica.apply_verbatim_v1(&state).ok()?;
            let padding = padding(&self.txn.state_vector());
            replica.apply_verbatim_v1(&padding).ok()?;
            Some(replica)
        });
        let mut txn = replica.as_ref()?.doc.transact_mut();
        let story = crate::story_text(&txn, name)?;
        let now = txn.snapshot();
        let mut index = StoryIndex::default();
        let mut offset = 0u32;
        for piece in story.diff_range(
            &mut txn,
            Some(&now),
            Some(&Snapshot::default()),
            YChange::identity,
        ) {
            let width = crate::out_len(&piece.insert);
            let id = piece
                .ychange
                .map(|change| change.id)
                .or_else(|| match &piece.insert {
                    Out::YMap(map) => match AsRef::<Branch>::as_ref(map).id() {
                        BranchID::Nested(id) => Some(id),
                        BranchID::Root(_) => None,
                    },
                    _ => None,
                });
            if let Some(id) = id {
                let piece = u32::try_from(index.pieces.len()).ok()?;
                index.pieces.push((width, offset, id));
                index
                    .clocks
                    .entry(id.client)
                    .or_default()
                    .push((id.clock, piece));
            }
            offset = offset.checked_add(width)?;
        }
        for clocks in index.clocks.values_mut() {
            clocks.sort_unstable();
        }
        Some(index)
    }
}

/// An update with two collected units for each client of `known` that wrote only one or two. To
/// compare snapshots Yrs divides by the clock of a client's last unit, and looks past the end of
/// the client's list when that is one.
fn padding(known: &StateVector) -> Vec<u8> {
    use crate::update_chunks::write_var;

    const COLLECTED: u8 = 0;
    let short = known.iter().filter(|(_, clock)| (1..3).contains(*clock));
    let short: Vec<_> = short.collect();
    let mut update = Vec::new();
    write_var(&mut update, short.len() as u64);
    for (client, clock) in short {
        write_var(&mut update, 1);
        write_var(&mut update, client.get());
        write_var(&mut update, u64::from(*clock));
        update.push(COLLECTED);
        write_var(&mut update, 2);
    }
    write_var(&mut update, 0);
    update
}

/// The first unit of the fill that wrote a story, after which each unit stands at its place in the
/// source. An edit never removes a story's last pilcrow, so `last` tells it: that pilcrow and its
/// place in the source. `kept` gives the place of each pilcrow the story still has from its source,
/// with its story and map in the shared document.
///
/// A pilcrow added or brought back later comes after the whole fill and tells nothing; one that
/// does not fit for another reason gives `None`. The last one may itself be an added one, and an
/// added one fits only by chance, so the unit is known where more fit than the `made` paragraphs, or
/// where the story `begins` with it.
/// `ends` are the places of all pilcrows the source gave the story.
/// For the caller to ask whether [`story_starts`] has the same.
pub(crate) fn story_fill<'a, T: ReadTxn>(
    txn: &T,
    story_id: &str,
    (end, last): (u32, Option<&MapRef>),
    made: usize,
    kept: impl Iterator<Item = (u32, &'a str, &'a MapRef)>,
    ends: &HashSet<u32>,
    begins: impl Fn(ID) -> bool,
) -> Option<Option<ID>> {
    let id = |branch: &Branch| match branch.id() {
        BranchID::Nested(id) => Some(id),
        BranchID::Root(_) => None,
    };
    let origin = crate::story_text(txn, story_id).and_then(|text| id(text.as_ref()));
    let last = last.and_then(|mark| id(mark.as_ref()));
    let fill = origin.zip(last).and_then(|(origin, last)| {
        let first = last.clock.checked_sub(end)?;
        (last.client == origin.client && first > origin.clock)
            .then(|| (ID::new(last.client, first), last))
    });
    let mut fitting = 1;
    for (at, story, pilcrow) in kept {
        let mark = id(pilcrow.as_ref())?;
        if story != story_id {
            return None;
        }
        let Some((first, last)) = fill.filter(|(first, _)| first.client == mark.client) else {
            continue;
        };
        if first.clock.checked_add(at) == Some(mark.clock) {
            fitting += usize::from(mark != last);
        } else if mark.clock <= last.clock {
            // Two paragraphs joined keep the name of the first and the pilcrow of the second.
            let place = mark.clock.checked_sub(first.clock);
            if !place.is_some_and(|place| ends.contains(&place)) {
                return None;
            }
        }
    }
    let first = fill.map(|(first, _)| first);
    Some(first.filter(|first| fitting > made || begins(*first)))
}

/// The first unit written into each story, as a fill writes it: behind the paragraph the story was
/// made with, which is deleted then, and with nothing behind it. What somebody added or an undo
/// brought back stands behind a later unit or ahead of one, also where it reads the same. A fill is
/// written in one go, so its first unit tells all of them.
pub(crate) fn story_starts<T: ReadTxn>(txn: &T) -> HashMap<String, ID> {
    #[cfg(test)]
    STORY_START_WALKS.with(|walks| walks.set(walks.get() + 1));
    let Some(stories) = txn.get_map(STORIES) else {
        return HashMap::new();
    };
    let made_with = |name: &str| match AsRef::<Branch>::as_ref(&crate::story_text(txn, name)?).id()
    {
        BranchID::Nested(story) => Some(ID::new(story.client, story.clock.checked_add(1)?)),
        BranchID::Root(_) => None,
    };
    let names = stories.keys(txn).map(str::to_owned);
    let mut walk = StoryStarts {
        behind: names
            .filter_map(|name| Some((made_with(&name)?, name)))
            .collect(),
        found: HashMap::new(),
        unit: None,
        info: 0,
        width: 0,
    };
    txn.encode_diff(&StateVector::default(), &mut walk);
    walk.found
}

/// Reads the shared document once, as it would be written, and keeps nothing of it but the units
/// [`story_starts`] tells.
struct StoryStarts {
    /// The stories by the paragraph each was made with.
    behind: HashMap<ID, String>,
    found: HashMap<String, ID>,
    /// The first unit of the block that is read, what it is, and how many units it has.
    unit: Option<ID>,
    info: u8,
    width: u32,
}

impl Write for StoryStarts {
    fn write_all(&mut self, _: &[u8]) {}

    fn write_u8(&mut self, _: u8) {}

    fn write_string(&mut self, text: &str) {
        // The content of a block comes last.
        if self.info & BLOCK_KIND == BLOCK_ITEM_STRING_REF_NUMBER {
            self.width = text.encode_utf16().count() as u32;
        }
    }
}

impl Encoder for StoryStarts {
    fn to_vec(self) -> Vec<u8> {
        Vec::new()
    }

    fn write_client(&mut self, client: ClientID) {
        (self.unit, self.width) = (Some(ID::new(client, 0)), 0);
    }

    fn write_info(&mut self, info: u8) {
        if let Some(unit) = &mut self.unit {
            unit.clock += self.width;
        }
        (self.info, self.width) = (info, 1);
    }

    fn write_left_id(&mut self, id: &ID) {
        // What was written between nothing names what it stands in here.
        if self.info & (HAS_ORIGIN | HAS_RIGHT_ORIGIN) == HAS_ORIGIN
            && let (Some(unit), Some(story)) = (self.unit, self.behind.get(id))
            && unit.client == id.client
        {
            self.found.entry(story.clone()).or_insert(unit);
        }
    }

    fn write_len(&mut self, len: u32) {
        self.width = len;
    }

    fn write_right_id(&mut self, _: &ID) {}

    fn write_parent_info(&mut self, _: bool) {}

    fn write_type_ref(&mut self, _: u8) {}

    fn write_any(&mut self, _: &Any) {}

    fn write_json(&mut self, _: &Any) {}

    fn write_key(&mut self, _: &str) {}

    fn reset_ds_cur_val(&mut self) {}

    fn write_ds_clock(&mut self, _: u32) {}

    fn write_ds_len(&mut self, _: u32) {}
}

/// The stretches of a seeded paragraph's units its story still holds side by side: the first unit
/// and the one behind the last, counted from the paragraph's start, and where the first stands in
/// the story. `first` is the unit the fill wrote the paragraph's start as.
pub(crate) fn stayed_units<T: ReadTxn>(
    positions: &UnitPositions<'_, T>,
    story_id: &str,
    first: ID,
    width: u32,
) -> Option<Vec<(u32, u32, u32)>> {
    let story = &crate::story_text(positions.txn, story_id)?;
    let offset = |clock| positions.offset(story_id, story, ID::new(first.client, clock));
    let end = first.clock.checked_add(width)?;
    let mut deleted = positions.deleted(first.client, first.clock, end);
    deleted.push((end, end));
    let mut stayed = Vec::new();
    let mut at = first.clock;
    for (from, to) in deleted {
        while at < from {
            if stayed.len() > POSITIONED_EDITS {
                return None;
            }
            let start = offset(at)?;
            // Text typed between two units only moves them apart, so the search can halve.
            let adjoins = |clock: u32| offset(clock) == start.checked_add(clock - at);
            let (mut last, mut end) = (at, from);
            if adjoins(end - 1) {
                last = end - 1;
            }
            while end - last > 1 {
                let middle = last + (end - last) / 2;
                if adjoins(middle) {
                    last = middle;
                } else {
                    end = middle;
                }
            }
            stayed.push((at - first.clock, last + 1 - first.clock, start));
            at = last + 1;
        }
        at = at.max(to);
    }
    Some(stayed)
}

/// The edits of a seeded paragraph, read from which of its seeded units are left and where. `mark`
/// is the unit the fill wrote its pilcrow as.
pub(crate) fn positioned_edits<T: ReadTxn>(
    positions: &UnitPositions<'_, T>,
    story_id: &str,
    pilcrow: &MapRef,
    mark: ID,
    (seed_width, live_width): (u32, u32),
) -> Option<Proof> {
    let story = &crate::story_text(positions.txn, story_id)?;
    if AsRef::<Branch>::as_ref(pilcrow).id() != BranchID::Nested(mark) {
        return None;
    }
    let first = mark.clock.checked_sub(seed_width)?;
    let offset = |clock| positions.offset(story_id, story, ID::new(mark.client, clock));
    let start = offset(mark.clock)?.checked_sub(live_width)?;
    let stayed = stayed_units(positions, story_id, ID::new(mark.client, first), seed_width)?;
    let mut edits = Vec::new();
    let mut previous = (0, 0);
    let mut edit = |previous: (u32, u32), from: u32, live_from: u32| {
        if from < previous.0 || live_from < previous.1 {
            return None;
        }
        if (from, live_from) != previous {
            if edits.len() == POSITIONED_EDITS {
                return None;
            }
            edits.push(ProvenEdit {
                from: previous.0,
                to: from,
                live_from: previous.1,
                live_to: live_from,
                donor: None,
            });
        }
        Some(())
    };
    for (from, to, offset) in stayed {
        let live = offset.checked_sub(start)?;
        edit(previous, from, live)?;
        previous = (to, live + (to - from));
    }
    edit(previous, seed_width, live_width)?;
    Some(Proof {
        seed_width,
        live_width,
        edits,
    })
}

impl Provenance {
    pub(crate) fn single_body_insertion(&self, doc: &EditingDoc) -> Option<(&str, Proof)> {
        if self.entries.len() != 1 {
            return None;
        }
        let (key, _) = self.entries.first_key_value()?;
        let proof = self.prove(doc, &doc.yrs_doc().transact(), "body", key)?;
        let [edit] = proof.edits.as_slice() else {
            return None;
        };
        (edit.from == edit.to && edit.live_from < edit.live_to).then_some((key, proof))
    }

    pub(crate) fn prove(
        &self,
        doc: &EditingDoc,
        txn: &impl ReadTxn,
        story_id: &str,
        key: &str,
    ) -> Option<Proof> {
        let records = self.entries.get(key)?.records()?;
        if self.overflowed || records.story != story_id || generation(txn) != self.generation {
            return None;
        }
        let story = crate::story_text(txn, story_id)?;
        let mut bounds = crate::op::para_bounds(&story, txn)
            .into_iter()
            .find(|bounds| bounds.para_id == key)?;
        bounds.start = crate::ops::past_leading_blocks(&story, txn, bounds.start);
        let seed = records.seed;
        let mark = unit_id(&story, txn, bounds.pilcrow)?;
        let seed_identity = doc.source_metadata()?.seed_identity(story_id)?;
        seeded_span(txn, &story, &bounds, mark, seed_identity, Some(seed))?;
        let mut ordered = records
            .splices
            .iter()
            .map(|splice| Some((splice.range(seed)?, splice)))
            .collect::<Option<Vec<_>>>()?;
        ordered.sort_unstable_by_key(|((from, _), _)| *from);
        let mut seed_at = 0;
        let mut live_at = bounds.start;
        let mut edits = Vec::new();
        for ((from, to), splice) in ordered {
            if from < seed_at
                || edits
                    .last()
                    .is_some_and(|edit: &ProvenEdit| edit.from == from)
                || !seed.slice(seed_at, from)?.matches(&story, txn, live_at)
            {
                return None;
            }
            live_at = live_at.checked_add(from.checked_sub(seed_at)?)?;
            let live_from = live_at.checked_sub(bounds.start)?;
            for &span in &splice.inserted {
                if span.len == 0 || seed.intersects(span) || !span.matches(&story, txn, live_at) {
                    return None;
                }
                live_at = live_at.checked_add(span.len)?;
            }
            edits.push(ProvenEdit {
                from,
                to,
                live_from,
                live_to: live_at.checked_sub(bounds.start)?,
                donor: Some(splice.donor.clone()),
            });
            seed_at = to;
        }
        if live_at.checked_add(seed.len.checked_sub(seed_at)?)? != bounds.pilcrow
            || !seed.slice(seed_at, seed.len)?.matches(&story, txn, live_at)
        {
            return None;
        }
        Some(Proof {
            seed_width: seed.len,
            live_width: bounds.pilcrow.checked_sub(bounds.start)?,
            edits,
        })
    }
}

#[derive(Clone, Copy, PartialEq)]
pub(crate) enum WatchKind {
    All,
    Recorded,
    History,
    Unpaired,
}

#[derive(Default)]
struct Touched {
    keys: BTreeSet<String>,
    history: BTreeSet<String>,
    recorded: BTreeSet<String>,
    recorded_only: bool,
    bytes: usize,
    unknown: bool,
    overflowed: bool,
}

impl Touched {
    fn add(&mut self, key: &str) {
        if self.overflowed
            || key.is_empty()
            || self.keys.contains(key)
            || (self.recorded_only && !self.recorded.contains(key))
        {
            return;
        }
        self.bytes = self
            .bytes
            .saturating_add(encoded_entry_size(key, &Entry::Unproven));
        if self.bytes > OPENING_BYTES {
            self.overflowed = true;
            self.keys.clear();
            self.history.clear();
        } else {
            self.keys.insert(key.to_owned());
        }
    }

    fn range(&mut self, bounds: &[ParaBounds], from: u32, to: u32) {
        for bounds in overlapping(bounds, from, to) {
            self.add(&bounds.para_id);
        }
    }

    fn recorded_range(&mut self, bounds: &[ParaBounds], from: u32, to: u32) {
        for bounds in overlapping(bounds, from, to) {
            self.add_recorded(&bounds.para_id);
        }
    }

    fn add_recorded(&mut self, key: &str) {
        if self.recorded.contains(key) {
            self.add(key);
        }
    }
}

fn overlapping(bounds: &[ParaBounds], from: u32, to: u32) -> impl Iterator<Item = &ParaBounds> {
    let first = bounds.partition_point(|bounds| bounds.pilcrow < from);
    bounds
        .iter()
        .skip(first)
        .take_while(move |bounds| bounds.start <= to)
}

fn lock_touched(touched: &Mutex<Touched>) -> MutexGuard<'_, Touched> {
    touched.lock().unwrap_or_else(|poisoned| {
        let mut touched = poisoned.into_inner();
        touched.unknown = true;
        touched
    })
}

/// Whether the attributes suggest to insert or to delete the text they are on.
fn suggests(attrs: &Attrs) -> bool {
    let active = |key| attrs.get(key).is_some_and(|value| *value != Any::Null);
    active(crate::INS) || active(crate::DEL)
}

#[derive(Default)]
struct StoryBounds {
    paragraphs: Vec<ParaBounds>,
    /// The starts of the paragraphs that hold a suggested insertion or deletion.
    suggested: BTreeSet<u32>,
    blocks: Vec<u32>,
}

impl StoryBounds {
    /// Everything as it is stored, which is how the changes of a commit count.
    fn new(story: &TextRef, txn: &impl ReadTxn) -> Option<Self> {
        let mut bounds = Self::default();
        let (mut start, mut at) = (0u32, 0u32);
        for diff in yrs::Text::diff(story, txn, YChange::identity) {
            let end = at.checked_add(crate::out_len(&diff.insert))?;
            if diff.attributes.as_deref().is_some_and(suggests) {
                bounds.suggested.insert(start);
            }
            if let Out::YMap(map) = diff.insert {
                if is_block_map(&map, txn) {
                    bounds.blocks.push(at);
                } else if crate::is_pilcrow(&map, txn) {
                    bounds.paragraphs.push(ParaBounds {
                        para_id: crate::map_string(&map, txn, PARA_ID).unwrap_or_default(),
                        start,
                        pilcrow: at,
                    });
                    start = end;
                }
            }
            at = end;
        }
        Some(bounds)
    }

    fn block_only(&self, from: u32, to: u32) -> bool {
        let start = self.blocks.partition_point(|at| *at < from);
        let end = self.blocks.partition_point(|at| *at < to);
        to.checked_sub(from)
            .is_some_and(|width| end - start == width as usize)
    }
}

pub(crate) struct Watch {
    provenance: Arc<Mutex<Provenance>>,
    touched: Arc<Mutex<Touched>>,
    subscriptions: Vec<Subscription>,
}

impl Watch {
    pub(crate) fn new(doc: &Doc, provenance: &Arc<Mutex<Provenance>>, kind: WatchKind) -> Self {
        let touched = Arc::new(Mutex::new(Touched::default()));
        let mut watch = Self {
            provenance: Arc::clone(provenance),
            touched,
            subscriptions: Vec::new(),
        };
        let recorded = {
            let proof = lock_provenance(provenance);
            if proof.overflowed {
                return watch;
            }
            proof
                .entries
                .iter()
                .filter_map(|(key, entry)| Some((key.clone(), entry.records()?.story.clone())))
                .collect::<BTreeMap<_, _>>()
        };
        if matches!(kind, WatchKind::Recorded | WatchKind::Unpaired) && recorded.is_empty() {
            return watch;
        }
        {
            let mut touched = lock_touched(&watch.touched);
            touched.recorded = recorded.keys().cloned().collect();
            touched.recorded_only = kind == WatchKind::Recorded;
        }
        let Ok(txn) = doc.try_transact() else {
            lock_provenance(provenance).invalidate_records();
            return watch;
        };
        if generation(&txn).is_none() {
            return watch;
        }
        let Some(stories) = txn.get_map(STORIES) else {
            return watch;
        };
        let before = {
            let recorded_stories: BTreeSet<_> = recorded.values().map(String::as_str).collect();
            crate::live_stories(&stories, &txn)
                .filter(|(story, _)| {
                    kind != WatchKind::Recorded || recorded_stories.contains(story)
                })
                .filter_map(|(key, value)| match value {
                    Out::YText(text) => Some((key.to_owned(), StoryBounds::new(&text, &txn)?)),
                    _ => None,
                })
                .collect::<BTreeMap<_, _>>()
        };
        let removed = txn.get_map(crate::REMOVED_STORIES);
        let marks = txn.get_map(crate::RAW_INLINES);
        let comments = txn
            .get_map(crate::COMMENTS)
            .filter(|_| !recorded.is_empty());
        let comment_anchors = comments
            .as_ref()
            .map(|_| crate::canonical::comment_anchors_by_story(&txn));
        drop(txn);
        let before = Arc::new(before);
        let touched = Arc::clone(&watch.touched);
        let prior = Arc::clone(&before);
        watch
            .subscriptions
            .push(stories.observe_deep(move |txn, events| {
                let mut touched = lock_touched(&touched);
                collect_touched(txn, events, &prior, kind, &mut touched);
            }));
        if let Some(removed) = removed {
            let touched = Arc::clone(&watch.touched);
            watch.subscriptions.push(removed.observe(move |txn, event| {
                let mut touched = lock_touched(&touched);
                for story in event.keys(txn).keys() {
                    if let Some(bounds) = before.get(story.as_ref()) {
                        touched.range(&bounds.paragraphs, 0, u32::MAX);
                    }
                }
            }));
        }
        if let Some(marks) = marks.filter(|_| !recorded.is_empty()) {
            let touched = Arc::clone(&watch.touched);
            watch.subscriptions.push(marks.observe(move |txn, event| {
                let mut touched = lock_touched(&touched);
                for change in event.keys(txn).values() {
                    match change {
                        EntryChange::Inserted(value) | EntryChange::Removed(value) => {
                            touch_raw_mark(txn, value, &mut touched);
                        }
                        EntryChange::Updated(before, after) => {
                            touch_raw_mark(txn, before, &mut touched);
                            touch_raw_mark(txn, after, &mut touched);
                        }
                    }
                }
            }));
        }
        if let Some((comments, before)) = comments.zip(comment_anchors) {
            let touched = Arc::clone(&watch.touched);
            watch
                .subscriptions
                .push(comments.observe_deep(move |txn, events| {
                    let keys = changed_comment_anchors(txn, events);
                    if keys.is_empty() {
                        return;
                    }
                    let after = crate::canonical::comment_anchors_by_story(txn);
                    let mut touched = lock_touched(&touched);
                    for (story, anchors) in before.iter().chain(&after) {
                        let Some(text) = crate::story_text(txn, story) else {
                            continue;
                        };
                        let bounds = crate::op::para_bounds(&text, txn);
                        for anchor in keys.iter().filter_map(|key| anchors.get(key)).flatten() {
                            if let (Some(start), Some(end)) = (
                                anchor.start.reading_offset(txn),
                                anchor.end.reading_offset(txn),
                            ) {
                                touched.recorded_range(&bounds, start.index, end.index);
                            }
                        }
                    }
                }));
        }
        watch
    }

    fn disarm(&mut self) {
        self.subscriptions.clear();
    }
}

impl Drop for Watch {
    fn drop(&mut self) {
        if self.subscriptions.is_empty() {
            return;
        }
        self.disarm();
        let touched = std::mem::take(&mut *lock_touched(&self.touched));
        let mut proof = lock_provenance(&self.provenance);
        if touched.overflowed {
            proof.overflow();
            return;
        }
        if touched.unknown {
            proof.invalidate_records();
        }
        for key in touched.keys {
            if touched.history.contains(&key) {
                proof.set(key, Entry::HistoryReplacement);
            } else {
                proof.mark(key);
            }
        }
    }
}

fn changed_comment_anchors(txn: &TransactionMut<'_>, events: &Events) -> BTreeSet<String> {
    let mut keys = BTreeSet::new();
    for event in events.iter() {
        let Event::Map(event) = event else {
            continue;
        };
        let path = event.path();
        if path.is_empty() {
            keys.extend(event.keys(txn).keys().map(ToString::to_string));
        } else if path.len() == 1
            && event.keys(txn).contains_key("anchors")
            && let Some(PathSegment::Key(key)) = path.front()
        {
            keys.insert(key.to_string());
        }
    }
    keys
}

fn touch_raw_mark(txn: &TransactionMut<'_>, value: &Out, touched: &mut Touched) {
    let mark = (|| {
        let Out::Any(Any::Map(mark)) = value else {
            return None;
        };
        let (Some(Any::String(story)), Some(Any::Buffer(at))) = (mark.get("story"), mark.get("at"))
        else {
            return None;
        };
        let text = crate::story_text(txn, story)?;
        let offset = StickyIndex::decode_v1(at).ok()?.reading_offset(txn)?;
        let bounds = crate::op::para_bounds(&text, txn);
        Some((bounds, offset.index))
    })();
    if let Some((bounds, at)) = mark {
        touched.recorded_range(&bounds, at, at);
    }
}

fn collect_touched(
    txn: &TransactionMut<'_>,
    events: &Events,
    before: &BTreeMap<String, StoryBounds>,
    kind: WatchKind,
    touched: &mut Touched,
) {
    let mut after = BTreeMap::new();
    for event in events.iter() {
        let path = event.path();
        let Some(PathSegment::Key(story)) = path.front() else {
            if let Event::Map(event) = event {
                for story in event.keys(txn).keys() {
                    if let Some(bounds) = before.get(story.as_ref()) {
                        touched.range(&bounds.paragraphs, 0, u32::MAX);
                    }
                }
            }
            continue;
        };
        let old_story = before.get(story.as_ref());
        let old = old_story.map_or(&[][..], |bounds| bounds.paragraphs.as_slice());
        let now = after.entry(story.to_string()).or_insert_with(|| {
            crate::story_text(txn, story.as_ref())
                .map_or_else(Vec::new, |text| crate::op::para_bounds(&text, txn))
        });
        match event {
            Event::Text(event) if path.len() == 1 => {
                if let Some(old_story) = old_story
                    && collect_text_touches(txn, event.delta(txn), old_story, now, kind, touched)
                        .is_none()
                {
                    touched.recorded_range(old, 0, u32::MAX);
                }
            }
            Event::Map(event) => {
                let keys = event.keys(txn);
                let pilcrow = crate::is_pilcrow(event.target(), txn);
                if is_block_map(event.target(), txn) {
                    continue;
                }
                if pilcrow && !keys.contains_key(PARA_ID) && !keys.contains_key(crate::KIND_KEY) {
                    if kind == WatchKind::History
                        && let Some(key) = crate::map_string(event.target(), txn, PARA_ID)
                    {
                        touched.add_recorded(&key);
                    }
                    continue;
                }
                if let Some(
                    EntryChange::Updated(Out::Any(Any::String(key)), _)
                    | EntryChange::Removed(Out::Any(Any::String(key))),
                ) = keys.get(PARA_ID)
                {
                    touched.add(key);
                }
                if pilcrow && let Some(key) = crate::map_string(event.target(), txn, PARA_ID) {
                    if old.iter().any(|bounds| bounds.para_id == key) {
                        touched.add(&key);
                    }
                } else if let Some(PathSegment::Index(at)) = path.get(1) {
                    touched.range(now, *at, *at);
                } else {
                    touched.recorded_range(old, 0, u32::MAX);
                }
            }
            _ => {
                if let Some(PathSegment::Index(at)) = path.get(1) {
                    touched.range(now, *at, *at);
                } else {
                    touched.recorded_range(old, 0, u32::MAX);
                }
            }
        }
    }
}

fn collect_text_touches(
    txn: &TransactionMut<'_>,
    deltas: &[Delta<Out>],
    before: &StoryBounds,
    now: &[ParaBounds],
    kind: WatchKind,
    touched: &mut Touched,
) -> Option<()> {
    let old = &before.paragraphs;
    let old_keys: BTreeSet<_> = old.iter().map(|bounds| bounds.para_id.as_str()).collect();
    let (mut was, mut is) = (0u32, 0u32);
    let mut deleted = BTreeSet::new();
    let mut inserted = BTreeSet::new();
    for delta in deltas {
        match delta {
            Delta::Retain(len, attrs) => {
                let old_end = was.checked_add(*len)?;
                let new_end = is.checked_add(*len)?;
                if let Some(attrs) = attrs.as_ref().filter(|_| *len != 0) {
                    if suggests(attrs) {
                        touched.range(old, was, old_end - 1);
                        touched.range(now, is, new_end - 1);
                    } else if attrs.contains_key(crate::INS) || attrs.contains_key(crate::DEL) {
                        // An edit that writes the end of a suggestion anew is reported as taking
                        // the suggestion from all text behind it, also from text that had none.
                        for bounds in overlapping(old, was, old_end - 1) {
                            if before.suggested.contains(&bounds.start) {
                                touched.add(&bounds.para_id);
                            }
                        }
                        for bounds in overlapping(now, is, new_end - 1) {
                            if !old_keys.contains(bounds.para_id.as_str()) {
                                touched.add(&bounds.para_id);
                            }
                        }
                    }
                    let formats = attrs
                        .keys()
                        .any(|key| !crate::ops::SUGGESTIONS.contains(&key.as_ref()));
                    if formats && kind == WatchKind::History {
                        touched.recorded_range(old, was, old_end - 1);
                        touched.recorded_range(now, is, new_end - 1);
                    }
                }
                was = old_end;
                is = new_end;
            }
            Delta::Deleted(len) if *len != 0 => {
                let end = was.checked_add(*len)?;
                for bounds in overlapping(old, was, end - 1) {
                    let from = was.max(bounds.start);
                    let to = end.min(bounds.pilcrow.checked_add(1)?);
                    if !before.block_only(from, to) {
                        touched.add(&bounds.para_id);
                    }
                    if kind == WatchKind::History
                        && from < end.min(bounds.pilcrow)
                        && !before.block_only(from, end.min(bounds.pilcrow))
                    {
                        deleted.insert(bounds.para_id.as_str());
                    }
                }
                if overlapping(old, was, was)
                    .any(|bounds| bounds.pilcrow < end && !before.block_only(bounds.start, was))
                {
                    touched.range(now, is, is);
                }
                was = end;
            }
            Delta::Deleted(_) => {}
            Delta::Inserted(value, _) => {
                let len = crate::out_len(value);
                let end = is.checked_add(len)?;
                if let Out::YMap(map) = value
                    && crate::is_pilcrow(map, txn)
                {
                    for bounds in overlapping(old, was, was) {
                        if !before.block_only(bounds.start, was) {
                            touched.add(&bounds.para_id);
                        }
                    }
                } else if len != 0 && !is_block(value, txn) {
                    for bounds in overlapping(now, is, end - 1) {
                        if old_keys.contains(bounds.para_id.as_str()) {
                            touched.add(&bounds.para_id);
                            if kind == WatchKind::History
                                && matches!(value, Out::Any(Any::String(_)))
                            {
                                inserted.insert(bounds.para_id.as_str());
                            }
                        }
                    }
                }
                is = end;
            }
        }
    }
    for key in deleted.intersection(&inserted) {
        if touched.keys.contains(*key) {
            touched.history.insert((*key).to_owned());
        }
    }
    Some(())
}

fn is_block(value: &Out, txn: &impl ReadTxn) -> bool {
    matches!(value, Out::YMap(map) if is_block_map(map, txn))
}

fn is_block_map(map: &yrs::MapRef, txn: &impl ReadTxn) -> bool {
    crate::map_string(map, txn, crate::KIND_KEY)
        .is_some_and(|kind| crate::segments::is_block_embed(&kind))
}

impl EditingDoc {
    pub(crate) fn provenance_snapshot(&self) -> Provenance {
        lock_provenance(&self.provenance).clone()
    }

    /// The edit provenance, without the binding to the latest outgoing diff.
    pub(crate) fn provenance_checkpoint(&self) -> Provenance {
        Provenance {
            outgoing: None,
            ..self.provenance_snapshot()
        }
    }

    pub(crate) fn restore_provenance(&self, provenance: Provenance) {
        *lock_provenance(&self.provenance) = provenance;
    }

    pub(crate) fn clear_edit_provenance(&self) {
        *lock_provenance(&self.provenance) = Provenance::default();
    }

    pub(crate) fn watch_provenance(&self, kind: WatchKind) -> Option<Watch> {
        self.source_metadata()?;
        Some(Watch::new(&self.doc, &self.provenance, kind))
    }

    pub(crate) fn mark_provenance_range(
        &self,
        txn: &impl ReadTxn,
        story: &TextRef,
        from: u32,
        to: u32,
    ) {
        if self.source_metadata().is_none() || generation(txn).is_none() {
            return;
        }
        let to = from.max(to);
        let ranges = crate::op::para_bounds(story, txn);
        let mut proof = lock_provenance(&self.provenance);
        if !proof.deleted.is_empty() {
            let keys = overlapping(&ranges, from, to).map(|bounds| bounds.para_id.as_str());
            let keys: HashSet<&str> = keys.collect();
            proof
                .deleted
                .retain(|_, deleted| !keys.contains(deleted.as_str()));
        }
        for bounds in overlapping(&ranges, from, to) {
            proof.mark(bounds.para_id.clone());
        }
    }

    /// Keeps that the paragraphs from `from` to `to` are deleted as a whole.
    pub(crate) fn mark_deleted_whole(
        &self,
        txn: &impl ReadTxn,
        story: &TextRef,
        from: u32,
        to: u32,
    ) {
        for chunk in crate::ops::snapshot_range(story, txn, from, to) {
            if let crate::ops::ChunkKind::Pilcrow(mark) = &chunk.kind {
                self.mark_deleted_mark(txn, mark);
            }
        }
    }

    /// Keeps that the pilcrow `mark` goes without the next one taking its settings.
    pub(crate) fn mark_deleted_mark(&self, txn: &impl ReadTxn, mark: &MapRef) {
        if let BranchID::Nested(id) = AsRef::<Branch>::as_ref(mark).id() {
            let UnitId(client, clock) = id.into();
            let key = crate::map_string(mark, txn, PARA_ID).unwrap_or_default();
            let mut proof = lock_provenance(&self.provenance);
            proof.deleted.insert((client, clock), key);
        }
    }

    /// Whether this session deleted the pilcrow `mark` so that the next one kept its settings.
    pub(crate) fn deleted_mark(&self, mark: ID) -> bool {
        let UnitId(client, clock) = mark.into();
        let proof = lock_provenance(&self.provenance);
        proof.deleted.contains_key(&(client, clock))
    }

    pub(crate) fn mark_provenance_key(&self, txn: &impl ReadTxn, key: &str) {
        if self.source_metadata().is_some() && generation(txn).is_some() {
            let mut proof = lock_provenance(&self.provenance);
            proof.deleted.retain(|_, deleted| deleted != key);
            proof.mark(key.to_owned());
        }
    }

    pub(crate) fn invalidate_fork_provenance(&self, fork: &Self) {
        let original = self.provenance_snapshot();
        let mut proof = lock_provenance(&fork.provenance);
        if original.overflowed {
            proof.overflow();
        } else {
            for (key, entry) in original.entries {
                if matches!(entry, Entry::HistoryReplacement) {
                    proof.set(key, entry);
                } else {
                    proof.mark(key);
                }
            }
        }
    }

    pub(crate) fn stage_text_provenance(&self, stage: &Self) -> bool {
        let Some(source) = self.source_metadata() else {
            return false;
        };
        *stage.metadata.lock().unwrap() = Some(source);
        *lock_provenance(&stage.provenance) = self.provenance_snapshot();
        true
    }

    /// Keeps that the paragraph `key` was joined with `line`, which closes a section, and that the
    /// two met at `at`. One that went with all it showed is not kept.
    pub(crate) fn mark_joined<T: ReadTxn>(
        &self,
        txn: &T,
        line: String,
        key: &str,
        (story, at, cut): (&TextRef, u32, bool),
    ) {
        let empty = !crate::ops::paragraph_content_before(story, txn, at);
        if empty && cut {
            return;
        }
        if let Some(met) = sticky_index(story, txn, at, Assoc::Before) {
            let key = key.to_owned();
            let mut proof = lock_provenance(&self.provenance);
            proof.joined.insert(line, Joined { key, met, empty });
        }
    }

    /// The key of the first part where `line`, which ends at `end`, is parted at `at`: that of the
    /// paragraph joined with it last, where some of its text is still there, or where it showed
    /// nothing and the part is as empty. `new` where all that `line` shows is such text and stays
    /// behind. None where the two met in another line by now, as after an undo, where a paragraph
    /// has that key, or where `line` shows nothing of its own and holds what the document does not
    /// tell.
    pub(crate) fn parted_front<T: ReadTxn>(
        &self,
        txn: &T,
        line: &str,
        (story, at, end): (&TextRef, u32, u32),
        new: &str,
    ) -> Option<String> {
        let joined = lock_provenance(&self.provenance)
            .joined
            .get(line)
            .cloned()?;
        let met = sticky_offset(&joined.met, txn)?.index;
        let here = crate::next_pilcrow(story, txn, met).is_some_and(|(mark, _)| mark == end);
        let shows = |at| crate::ops::paragraph_content_before(story, txn, at);
        let (left, own) = if joined.empty {
            (!shows(at), at)
        } else {
            (shows(met), met)
        };
        let bare = own == end;
        if !here
            || !left
            || bare && !self.source_index()?.holds_only_text(line)
            || crate::identity::paragraph_key_counts(txn).contains_key(&joined.key)
        {
            return None;
        }
        let stays_behind = bare && !joined.empty && !shows(at);
        Some(if stays_behind {
            new.to_owned()
        } else {
            joined.key
        })
    }

    /// Keeps which paragraphs a batch deleted as a whole.
    pub(crate) fn adopt_deleted(&self, stage: &Self) {
        let deleted = lock_provenance(&stage.provenance).deleted.clone();
        lock_provenance(&self.provenance).deleted.extend(deleted);
    }

    pub(crate) fn adopt_staged_provenance(&self, stage: &Self) {
        let staged = stage.provenance_snapshot();
        lock_provenance(&self.provenance).merge(
            staged.generation.as_deref().unwrap_or_default(),
            staged.entries,
            staged.overflowed,
        );
    }

    pub(crate) fn bind_edit_provenance(&self, base: &StateVector, update: &[u8]) {
        let mut proof = lock_provenance(&self.provenance);
        if proof.entries.is_empty() && !proof.overflowed {
            return;
        }
        let base = base.encode_v1();
        if base
            .len()
            .saturating_add(proof.bytes)
            .saturating_add(proof.generation.as_ref().map_or(0, String::len))
            > OPENING_BYTES
        {
            proof.outgoing = None;
            return;
        }
        proof.outgoing = Some(Outgoing {
            epoch: self.committed_epoch(),
            base,
            digest: crate::sha256::digest(update).into(),
        });
    }

    /// Encodes provenance for the latest diff of the current state.
    #[doc(hidden)]
    pub fn encode_edit_provenance(&self) -> Vec<u8> {
        if !self.can_certify_edit_provenance() {
            return Vec::new();
        }
        let Ok(txn) = self.doc.try_transact() else {
            return Vec::new();
        };
        let proof = self.provenance_snapshot();
        let Some(outgoing) = proof
            .outgoing
            .as_ref()
            .filter(|out| out.epoch == self.committed_epoch())
        else {
            return Vec::new();
        };
        let Ok(base) = StateVector::decode_v1(&outgoing.base) else {
            lock_provenance(&self.provenance).invalidate_records();
            return Vec::new();
        };
        encode_sidecar(&txn, &proof, Some((&outgoing.base, &base)), outgoing.digest)
    }

    /// Encodes provenance bound to a diff or full bootstrap state.
    #[doc(hidden)]
    pub fn encode_edit_provenance_for_transfer(
        &self,
        bytes: &[u8],
        base: Option<&[u8]>,
    ) -> Vec<u8> {
        if !self.can_certify_edit_provenance() {
            return Vec::new();
        }
        let Ok(txn) = self.doc.try_transact() else {
            return Vec::new();
        };
        if txn.has_missing_updates() {
            return Vec::new();
        }
        let digest = crate::sha256::digest(bytes).into();
        let base = match base {
            Some(base) if base.len() <= OPENING_BYTES => {
                let Ok(vector) = StateVector::decode_v1(base) else {
                    return Vec::new();
                };
                if crate::deterministic::encode_diff_v1(&txn, &vector).as_slice() != bytes {
                    return Vec::new();
                }
                Some((base, vector))
            }
            Some(_) => return Vec::new(),
            None if state_digest(&txn) == digest => None,
            None => return Vec::new(),
        };
        let proof = self.provenance_snapshot();
        encode_sidecar(
            &txn,
            &proof,
            base.as_ref().map(|(bytes, vector)| (*bytes, vector)),
            digest,
        )
    }

    fn can_certify_edit_provenance(&self) -> bool {
        self.source_metadata()
            .is_some_and(|source| source.has_seed_identities())
    }

    pub(crate) fn install_bootstrap_provenance(&self, state: &[u8], sidecar: &[u8]) {
        let txn = self.doc.transact();
        let incoming = decode_sidecar(&txn, state, sidecar)
            .filter(|incoming| incoming.base.is_none() && incoming.state_digest.is_none());
        let mut proof = lock_provenance(&self.provenance);
        match incoming {
            Some(incoming) => {
                proof.merge(&incoming.generation, incoming.entries, incoming.overflowed);
            }
            None => proof.overflow(),
        }
    }

    /// Applies a local update and its bound provenance.
    #[doc(hidden)]
    pub fn apply_local_update_with_provenance(
        &self,
        update: &[u8],
        sidecar: &[u8],
    ) -> EditResult<()> {
        let decoded = yrs::Update::decode_v1(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        let incoming = {
            let txn = self.doc.transact();
            decode_update_sidecar(&txn, update, sidecar)
        };
        let mut watch = self.watch_provenance(WatchKind::All);
        let result = self.integrate_updates_inner(vec![decoded], UpdateOrigin::Local);
        if result.is_ok()
            && !self.holds_pending_update()
            && let Some((mut incoming, base)) = incoming
        {
            let txn = self.doc.transact();
            if generation(&txn).as_deref() == Some(incoming.generation.as_str()) {
                if incoming
                    .state_digest
                    .is_some_and(|digest| digest != state_digest(&txn))
                {
                    incoming
                        .entries
                        .retain(|_, entry| !references_older_insertions(entry, &base));
                    if let Some(watch) = watch.take() {
                        lock_touched(&watch.touched)
                            .keys
                            .retain(|key| !incoming.entries.contains_key(key));
                        drop(watch);
                    }
                } else if let Some(watch) = watch.as_mut() {
                    watch.disarm();
                }
                lock_provenance(&self.provenance).merge(
                    &incoming.generation,
                    incoming.entries,
                    incoming.overflowed,
                );
            }
        }
        result
    }
}

fn encode_sidecar(
    txn: &impl ReadTxn,
    proof: &Provenance,
    base: Option<(&[u8], &StateVector)>,
    digest: [u8; CHECKSUM_BYTES],
) -> Vec<u8> {
    let Some(generation) = generation(txn).filter(|value| value.len() <= OPENING_BYTES) else {
        return Vec::new();
    };
    if proof
        .generation
        .as_ref()
        .is_some_and(|recorded| recorded != &generation)
    {
        return Vec::new();
    }
    let encode = |entries: &BTreeMap<String, Entry>, overflowed| {
        let mut bytes = vec![VERSION];
        let sidecar = Sidecar {
            generation: &generation,
            base: base.map(|(bytes, _)| bytes),
            digest,
            state_digest: base
                .is_some_and(|(_, vector)| {
                    entries
                        .values()
                        .any(|entry| references_older_insertions(entry, vector))
                })
                .then(|| state_digest(txn)),
            overflowed,
            entries,
        };
        serde_json::to_writer(&mut bytes, &sidecar).ok()?;
        let checksum = crate::sha256::digest(&bytes);
        bytes.extend_from_slice(&checksum);
        Some(bytes)
    };
    encode(&proof.entries, proof.overflowed)
        .filter(|bytes| bytes.len() <= OPENING_BYTES)
        .or_else(|| encode(&BTreeMap::new(), true).filter(|bytes| bytes.len() <= OPENING_BYTES))
        .unwrap_or_default()
}

fn decode_update_sidecar(
    txn: &impl ReadTxn,
    update: &[u8],
    sidecar: &[u8],
) -> Option<(Incoming, StateVector)> {
    let incoming = decode_sidecar(txn, update, sidecar)?;
    let base = StateVector::decode_v1(incoming.base.as_deref()?).ok()?;
    if base != txn.state_vector()
        || (incoming.state_digest.is_none()
            && incoming
                .entries
                .values()
                .any(|entry| references_older_insertions(entry, &base)))
    {
        return None;
    }
    Some((incoming, base))
}

fn decode_sidecar(txn: &impl ReadTxn, bytes: &[u8], sidecar: &[u8]) -> Option<Incoming> {
    if sidecar.first() != Some(&VERSION) || sidecar.len() > OPENING_BYTES {
        return None;
    }
    let (data, checksum) = sidecar.split_at(sidecar.len().checked_sub(CHECKSUM_BYTES)?);
    if data.is_empty() || &crate::sha256::digest(data)[..] != checksum {
        return None;
    }
    let incoming: Incoming = serde_json::from_slice(&data[1..]).ok()?;
    if generation(txn)?.as_str() != incoming.generation
        || incoming.digest != <[u8; CHECKSUM_BYTES]>::from(crate::sha256::digest(bytes))
        || txn.store().pending_update().is_some()
        || txn.store().pending_ds().is_some()
        || incoming.entries.iter().any(|(key, entry)| {
            key.is_empty()
                || encoded_entry_size(key, entry) > OCCURRENCE_BYTES
                || entry.records().is_some_and(|records| {
                    records.seed.end().is_none()
                        || records.splices.is_empty()
                        || records.splices.iter().any(|splice| {
                            splice.range(records.seed).is_none()
                                || splice.inserted.iter().any(|span| {
                                    span.first.0 >= (1 << 53)
                                        || span.len == 0
                                        || span.end().is_none()
                                })
                        })
                })
        })
    {
        return None;
    }
    Some(incoming)
}

#[cfg(test)]
thread_local! {
    pub(crate) static STORY_START_WALKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod tests {
    use yrs::types::Attrs;
    use yrs::{MapPrelim, TextPrelim};

    use super::*;

    #[test]
    fn a_provenance_watch_inside_a_write_transaction_fails_closed() {
        let mut proof = Provenance::default();
        proof.record(
            "generation".to_owned(),
            "paragraph".to_owned(),
            "body".to_owned(),
            Span {
                first: UnitId(1, 0),
                len: 1,
            },
            Splice {
                left: None,
                removed: Some(Span {
                    first: UnitId(1, 0),
                    len: 1,
                }),
                inserted: Vec::new(),
                donor: DonorV1::At { at: 0 },
            },
        );
        let proof = Arc::new(Mutex::new(proof));
        let doc = Doc::new();
        let _txn = doc.transact_mut();

        let watch = Watch::new(&doc, &proof, WatchKind::Recorded);
        assert!(watch.subscriptions.is_empty());
        let proof = lock_provenance(&proof);
        assert!(proof.unproven("paragraph"));
        assert!(!proof.unproven("neighbor"));
    }

    #[test]
    fn a_story_is_told_by_a_mark_behind_many_lines() {
        let editing = EditingDoc::build(7, true);
        let doc = &editing.doc;
        let stories = doc.get_or_insert_map(STORIES);
        let mut txn = doc.transact_mut();
        let story = stories.insert(&mut txn, "body", TextPrelim::new(""));
        stories.insert(&mut txn, "before", TextPrelim::new("x"));
        let places: Vec<u32> = (0..40).map(|line| 2 * line + 1).collect();
        let mut line = |end: &u32| {
            story.insert(&mut txn, end - 1, "a");
            story.insert_embed(&mut txn, *end, MapPrelim::default())
        };
        let marks: Vec<MapRef> = places.iter().map(&mut line).collect();
        stories.insert(&mut txn, "behind", TextPrelim::new("y"));
        drop(txn);
        let BranchID::Nested(mark) = AsRef::<Branch>::as_ref(&marks[38]).id() else {
            unreachable!()
        };
        // The key of the first line has moved to that mark, so only the place of any line tells.
        let txn = doc.transact();
        let first = UnitPositions::new(&txn).first_unit("body", &places, &[(1, &marks[38])]);
        assert_eq!(
            first.map(|first| first.clock),
            Some(mark.clock - places[38])
        );
    }

    #[test]
    fn a_story_begins_where_nothing_else_was_written_into_it() {
        for keeps_deleted in [true, false] {
            begins_where_it_was_filled(keeps_deleted);
        }
    }

    fn begins_where_it_was_filled(keeps_deleted: bool) {
        // Two lines written at once, between two other stories.
        let opened = || {
            let editing = EditingDoc::build(7, keeps_deleted);
            let doc = &editing.doc;
            let stories = doc.get_or_insert_map(STORIES);
            let mut txn = doc.transact_mut();
            let story = stories.insert(&mut txn, "body", TextPrelim::new(""));
            stories.insert(&mut txn, "before", TextPrelim::new("x"));
            let line = |txn: &mut _, at: u32, text: &str| {
                story.insert(txn, at, text);
                let end = at + u32::try_from(text.len()).unwrap();
                story.insert_embed(txn, end, MapPrelim::default())
            };
            let marks = [line(&mut txn, 0, "ab"), line(&mut txn, 3, "cd")];
            stories.insert(&mut txn, "behind", TextPrelim::new("y"));
            drop(txn);
            (editing, story, marks)
        };
        let clock = |mark: &MapRef| match AsRef::<Branch>::as_ref(mark).id() {
            BranchID::Nested(id) => id.clock,
            BranchID::Root(_) => unreachable!(),
        };
        let begins = |doc: &Doc, marks: &[(u32, &MapRef)]| {
            let txn = doc.transact();
            let first = UnitPositions::new(&txn).first_unit("body", &[2, 5], marks);
            first.map(|first| first.clock)
        };
        let (editing, story, [first, last]) = opened();
        let start = Some(clock(&first) - 2);
        assert_eq!(begins(&editing.doc, &[(2, &first), (5, &last)]), start);
        assert_eq!(begins(&editing.doc, &[(5, &last)]), start);
        // A deletion between the two leaves the key of the first on the mark of the last.
        story.remove_range(&mut editing.doc.transact_mut(), 0, 3);
        assert_eq!(begins(&editing.doc, &[(2, &last)]), start);
        // The last line is gone, and the first one's mark is the last.
        let (editing, story, [first, _]) = opened();
        story.remove_range(&mut editing.doc.transact_mut(), 3, 3);
        assert_eq!(begins(&editing.doc, &[(5, &first)]), start);
        // A line was added at the end, right after the fill or later.
        for later in [true, false] {
            let (editing, story, [first, last]) = opened();
            let other = editing.doc.get_or_insert_map("other");
            let added = {
                let mut txn = editing.doc.transact_mut();
                if later {
                    other.insert(&mut txn, "a", 1);
                }
                story.insert(&mut txn, 6, "ef");
                story.insert_embed(&mut txn, 8, MapPrelim::default())
            };
            assert_eq!(begins(&editing.doc, &[(5, &added)]), None);
            assert_eq!(begins(&editing.doc, &[(5, &added), (2, &first)]), start);
            story.remove_range(&mut editing.doc.transact_mut(), 2, 3);
            assert_eq!(begins(&editing.doc, &[(2, &last), (5, &added)]), start);
        }
        // Two lines as wide as those of the fill, written in one go.
        let (editing, story, [first, _]) = opened();
        editing
            .doc
            .get_or_insert_map("other")
            .insert(&mut editing.doc.transact_mut(), "a", 1);
        let same = {
            let mut txn = editing.doc.transact_mut();
            story.insert(&mut txn, 6, "ef");
            story.insert_embed(&mut txn, 8, MapPrelim::default());
            story.insert(&mut txn, 9, "gh");
            story.insert_embed(&mut txn, 11, MapPrelim::default())
        };
        assert_eq!(begins(&editing.doc, &[(5, &same), (2, &first)]), start);
    }

    #[test]
    fn a_unit_stands_where_an_undo_brought_it_back() {
        let editing = EditingDoc::build(7, true);
        let doc = &editing.doc;
        let edit = || doc.transact_mut_with(editing.client_id);
        let stories = doc.get_or_insert_map(STORIES);
        let story = stories.insert(&mut edit(), "body", TextPrelim::new("abc"));
        let id = {
            let txn = doc.transact();
            let second = story.sticky_index(&txn, 1, Assoc::After).unwrap();
            *second.id().unwrap()
        };
        let stands = || {
            let txn = doc.transact();
            let positions = UnitPositions::new(&txn);
            [false, true].map(|undone| positions.stands("body", id, undone))
        };
        assert_eq!(stands(), [Some(1); 2]);
        let mut undo = editing.undo_manager();
        story.remove_range(&mut edit(), 1, 1);
        assert_eq!(stands(), [None; 2]);
        assert!(undo.undo());
        story.insert(&mut edit(), 0, "x");
        assert_eq!(stands(), [None, Some(2)]);
    }

    #[test]
    fn each_story_starts_with_the_first_unit_of_its_fill() {
        let doc = EditingDoc::build(7, true).doc;
        let stories = doc.get_or_insert_map(STORIES);
        let mut txn = doc.transact_mut();
        let mut made = |name: &str| {
            let story = stories.insert(&mut txn, name, TextPrelim::new(""));
            story.insert_embed(&mut txn, 0, MapPrelim::from([("a", "b")]));
            story
        };
        let [body, note, _] = ["body", "fn:2", "body:t0:r0c0"].map(&mut made);
        let mut fill = |story: &TextRef, lines: &[&str]| {
            story.remove_range(&mut txn, 0, 1);
            let mut marks = Vec::new();
            for line in lines {
                let end = story.len(&txn);
                story.insert(&mut txn, end, line);
                let end = story.len(&txn);
                marks.push(story.insert_embed(&mut txn, end, MapPrelim::from([("a", "b")])));
            }
            marks.remove(0)
        };
        let ahead = |mark: &MapRef, width: u32| match AsRef::<Branch>::as_ref(mark).id() {
            BranchID::Nested(id) => ID::new(id.client, id.clock - width),
            BranchID::Root(_) => unreachable!(),
        };
        let first = ahead(&fill(&body, &["one \u{1f600}", "two"]), 6);
        let in_note = ahead(&fill(&note, &["one \u{1f600}", "one"]), 6);
        // What is put in front, added behind or written again is not the fill.
        for (at, text) in [(Some(0), "one"), (Some(2), "x"), (None, "one")] {
            let at = at.unwrap_or_else(|| body.len(&txn));
            body.insert(&mut txn, at, text);
            body.insert_embed(&mut txn, at + text.len() as u32, MapPrelim::default());
        }
        let end = note.len(&txn);
        note.remove_range(&mut txn, 0, end);
        note.insert(&mut txn, 0, "one \u{1f600}");
        let starts = [("body".to_owned(), first), ("fn:2".to_owned(), in_note)];
        assert_eq!(story_starts(&txn), HashMap::from(starts));
    }

    #[test]
    fn a_story_starts_with_its_fill_whatever_was_collected_or_somebody_else_wrote() {
        let [host, guest] = [7, 9].map(|client| EditingDoc::build(client, false).doc);
        let send = |from: &Doc, to: &Doc| {
            let state = from.transact().encode_diff_v1(&StateVector::default());
            let update = yrs::Update::decode_v1(&state).unwrap();
            to.transact_mut().apply_update(update).unwrap();
        };
        let story = |doc: &Doc, name: &str| crate::story_text(&doc.transact(), name).unwrap();
        let names = ["body", "fn:2"];
        let stories = host.get_or_insert_map(STORIES);
        for name in names {
            let mut txn = host.transact_mut();
            let story = stories.insert(&mut txn, name, TextPrelim::new(""));
            story.insert_embed(&mut txn, 0, MapPrelim::from([("a", "b"), ("c", "d")]));
        }
        // Collected when the transaction ends, with its properties as one block.
        for name in names {
            story(&host, name).remove_range(&mut host.transact_mut(), 0, 1);
        }
        send(&host, &guest);
        // Somebody writes into a story whose fill has not come yet.
        story(&guest, "fn:2").insert(&mut guest.transact_mut(), 0, "zz");
        let fill = |name: &str| {
            let story = story(&host, name);
            story.insert(&mut host.transact_mut(), 0, "one");
            let first = story.sticky_index(&host.transact(), 0, Assoc::After);
            let first = *first.unwrap().id().unwrap();
            story.remove_range(&mut host.transact_mut(), 1, 2);
            (name.to_owned(), first)
        };
        let starts = HashMap::from(names.map(fill));
        send(&host, &guest);
        story(&guest, "body").insert(&mut guest.transact_mut(), 0, "x");
        send(&guest, &host);
        for doc in [&host, &guest] {
            assert_eq!(story_starts(&doc.transact()), starts);
        }
    }

    #[test]
    fn a_fill_is_known_by_more_marks_than_were_made_since() {
        let doc = EditingDoc::build(7, true).doc;
        let stories = doc.get_or_insert_map(STORIES);
        let mut txn = doc.transact_mut();
        let story = stories.insert(&mut txn, "body", TextPrelim::new(""));
        let mut line = |at: u32, text: &str| {
            story.insert(&mut txn, at, text);
            let end = at + u32::try_from(text.len()).unwrap();
            story.insert_embed(&mut txn, end, MapPrelim::default())
        };
        let (first, last) = (line(0, "ab"), line(3, "cde"));
        let (later, latest) = (line(0, "ab"), line(3, "cde"));
        let fill = |end: &MapRef, marks: &[(u32, &MapRef)], made| {
            let kept = marks.iter().map(|(at, mark)| (*at, "body", *mark));
            story_fill(
                &txn,
                "body",
                (6, Some(end)),
                made,
                kept,
                &HashSet::new(),
                |_| false,
            )
        };
        let BranchID::Nested(mark) = AsRef::<Branch>::as_ref(&first).id() else {
            unreachable!()
        };
        let start = Some(ID::new(mark.client, mark.clock - 2));
        assert_eq!(fill(&last, &[(2, &first), (6, &last)], 1), Some(start));
        assert_eq!(fill(&last, &[(6, &last)], 0), Some(start));
        assert_eq!(fill(&last, &[(2, &later), (6, &last)], 0), Some(start));
        assert_eq!(fill(&last, &[(2, &later), (6, &latest)], 0), Some(start));
        // The one that fits may be the one that was made, and two later ones fit by chance.
        assert_eq!(fill(&last, &[(6, &last)], 1), Some(None));
        assert_eq!(fill(&latest, &[(2, &later), (6, &latest)], 2), Some(None));
        // A paragraph behind the source's last one, or another source.
        assert_eq!(fill(&latest, &[(2, &first), (6, &last)], 1), None);
        assert_eq!(fill(&last, &[(1, &first), (6, &last)], 0), None);
    }

    #[test]
    fn a_story_index_finds_each_unit_where_a_walk_does() {
        let doc = EditingDoc::build(7, true).doc;
        let stories = doc.get_or_insert_map(STORIES);
        let story = {
            let mut txn = doc.transact_mut();
            let story =
                stories.insert(&mut txn, "body", TextPrelim::new("one \u{1f600} two three"));
            story.insert_embed(&mut txn, 4, MapPrelim::default());
            story
        };
        for (at, removed, typed) in [(2, 0, "e"), (9, 3, ""), (0, 1, "\u{e9}"), (6, 0, "xy")] {
            let mut txn = doc.transact_mut();
            story.remove_range(&mut txn, at, removed);
            story.insert(&mut txn, at, typed);
        }
        let bold = Attrs::from([("bold".into(), true.into())]);
        story.format(&mut doc.transact_mut(), 3, 4, bold);
        indexed_as_walked(&doc, &story);
        // Somebody who wrote one character, two in a row or apart, and one who took theirs back.
        type Colleague<'a> = (u64, &'a [(u32, &'a str)], Option<u32>);
        let colleagues: [Colleague<'_>; 5] = [
            (11, &[(1, "a")], None),
            (12, &[(3, "bc")], None),
            (13, &[(5, "d"), (0, "e")], None),
            (14, &[(2, "f")], Some(2)),
            (15, &[(7, "g"), (1, "h")], Some(1)),
        ];
        for (client, typed, removed) in colleagues {
            let colleague = joined(client, &doc);
            for (at, typed) in typed {
                body(&colleague).insert(&mut colleague.transact_mut(), *at, typed);
            }
            if let Some(at) = removed {
                body(&colleague).remove_range(&mut colleague.transact_mut(), at, 1);
            }
            let known = doc.transact().state_vector();
            receive(&doc, &colleague, &known);
            indexed_as_walked(&doc, &story);
        }
        // Text behind a letter that is still on its way is not in the document yet.
        for (client, waiting) in [(21, "x"), (31, "xyz")] {
            let first = joined(client, &doc);
            body(&first).insert(&mut first.transact_mut(), 1, "ab");
            let known = doc.transact().state_vector();
            receive(&doc, &first, &known);
            body(&first).insert(&mut first.transact_mut(), 3, "c");
            let second = joined(client + 1, &first);
            let known = second.transact().state_vector();
            body(&second).insert(&mut second.transact_mut(), 4, waiting);
            let before = story.len(&doc.transact());
            receive(&doc, &second, &known);
            assert!(doc.transact().store().pending_update().is_some());
            assert_eq!(story.len(&doc.transact()), before);
            indexed_as_walked(&doc, &story);
        }
    }

    #[test]
    fn a_block_stored_behind_text_is_counted_where_it_is_asked_for() {
        let doc = EditingDoc::new(7);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        let story = body(doc.yrs_doc());
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let table = MapPrelim::from([(crate::KIND_KEY, "table")]);
            yrs::Text::insert_embed(&story, &mut txn, 2, table);
            yrs::Text::insert(&story, &mut txn, 5, "xyz");
        }
        // Places of units as the line is read.
        indexed_as_walked(doc.yrs_doc(), &story);
        // What a commit took out as it is stored: `a`, then `b` and the table, then the table.
        let txn = doc.yrs_doc().transact();
        let bounds = StoryBounds::new(&story, &txn).unwrap();
        let only = [(0, 1), (1, 3), (2, 3)].map(|(from, to)| bounds.block_only(from, to));
        assert_eq!(only, [false, false, true]);
    }

    fn body(doc: &Doc) -> TextRef {
        crate::story_text(&doc.transact(), "body").unwrap()
    }

    /// A participant who opens `doc` as it is.
    fn joined(client: u64, doc: &Doc) -> Doc {
        let colleague = EditingDoc::build(client, true).doc;
        receive(&colleague, doc, &StateVector::default());
        colleague
    }

    /// Gives `doc` what `from` holds beyond `known`.
    fn receive(doc: &Doc, from: &Doc, known: &StateVector) {
        let update = from.transact().encode_diff_v1(known);
        let update = yrs::Update::decode_v1(&update).unwrap();
        doc.transact_mut().apply_update(update).unwrap();
    }

    fn indexed_as_walked(doc: &Doc, story: &TextRef) {
        let txn = doc.transact();
        let positions = UnitPositions::new(&txn);
        let index = positions.index("body").unwrap();
        let mut seen = 0;
        for (client, clocks) in index.clocks {
            for (clock, piece) in clocks {
                let (width, offset, first) = index.pieces[piece as usize];
                assert_eq!(first, ID::new(client, clock));
                for at in 0..width {
                    let id = ID::new(client, clock + at);
                    let walked = StickyIndex::from_id(id, Assoc::After).reading_offset(&txn);
                    assert_eq!(walked.unwrap().index, offset + at);
                    seen += 1;
                }
            }
        }
        assert_eq!(seen, story.len(&txn));
    }

    #[test]
    fn only_paragraphs_that_held_a_suggestion_can_lose_one() {
        let paragraph = |id: &str, start: u32| ParaBounds {
            para_id: id.to_owned(),
            start,
            pilcrow: start + 4,
        };
        let now = ["a", "b", "c"]
            .into_iter()
            .zip([0, 5, 10])
            .map(|(id, start)| paragraph(id, start))
            .collect::<Vec<_>>();
        let before = StoryBounds {
            paragraphs: now.clone(),
            suggested: BTreeSet::from([5]),
            blocks: Vec::new(),
        };
        let doc = Doc::new();
        let txn = doc.transact_mut();
        let found = |kind: WatchKind, marks: &[(&str, Any)]| {
            let marks = marks
                .iter()
                .map(|(key, value)| (Arc::from(*key), value.clone()));
            let deltas = [Delta::Retain(15, Some(Box::new(marks.collect())))];
            let mut touched = Touched {
                recorded: BTreeSet::from(["c".to_owned()]),
                ..Touched::default()
            };
            collect_text_touches(&txn, &deltas, &before, &now, kind, &mut touched).unwrap();
            touched.keys.into_iter().collect::<Vec<_>>()
        };
        let gone = (crate::INS, Any::Null);
        let plain = ("bold", Any::Null);
        let stamped = (crate::INS, Any::from("stamp"));
        assert_eq!(found(WatchKind::Unpaired, &[gone.clone()]), ["b"]);
        assert_eq!(found(WatchKind::Unpaired, &[stamped]), ["a", "b", "c"]);
        // Undo looks at every note about text whose formatting changes, also in the same report.
        assert_eq!(found(WatchKind::History, &[gone.clone()]), ["b"]);
        assert_eq!(found(WatchKind::History, &[gone, plain]), ["b", "c"]);
    }
}
