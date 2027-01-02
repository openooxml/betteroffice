//! The order a story is read in. A table, a content control around lines, a page or column break
//! stands in front of the text of its line. What two people do at one moment can store one behind
//! text there. It reads as standing in front all the same, for everybody, and every index counts
//! that way: this module alone knows how such a line is stored, and nothing is stored for it.

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Mutex, RwLock};

use yrs::block::{EmbedPrelim, Prelim};
use yrs::branch::{Branch, BranchID};
use yrs::types::text::{Diff, TextEvent, YChange};
use yrs::types::{Attrs, Delta, EntryChange, Event, Events, PathSegment, TypeRef};
use yrs::{
    Any, Assoc, In, MapPrelim, MapRef, Offset, Out, ReadTxn, Snapshot, StateVector, StickyIndex,
    TextRef, TransactionMut,
};

use crate::{KIND_KEY, is_pilcrow, map_string, out_len, segments::is_block_embed};

/// The stories seen to hold such a line, by address, and how many: reads of all others ask only
/// for the number.
static STORIES: RwLock<BTreeMap<usize, Seen>> = RwLock::new(BTreeMap::new());
static COUNT: AtomicUsize = AtomicUsize::new(0);

/// A story as it was last read. It holds until something is written or taken out.
struct Seen {
    written: StateVector,
    len: u32,
    order: Option<Arc<Order>>,
}

/// The stories of one document among [`STORIES`], forgotten before the document goes.
#[derive(Default)]
pub(crate) struct Held(Arc<Mutex<BTreeSet<usize>>>);

impl Held {
    pub(crate) fn share(&self) -> Self {
        Self(Arc::clone(&self.0))
    }

    fn keep(&self, story: usize, seen: Option<Seen>) {
        let mut own = self.0.lock().unwrap();
        if seen.is_none() && !own.contains(&story) {
            return;
        }
        let mut stories = STORIES.write().unwrap();
        match seen {
            Some(seen) => {
                own.insert(story);
                stories.insert(story, seen);
            }
            None => {
                own.remove(&story);
                stories.remove(&story);
            }
        }
        COUNT.store(stories.len(), Ordering::Relaxed);
    }
}

impl Drop for Held {
    fn drop(&mut self) {
        let own = std::mem::take(&mut *self.0.lock().unwrap());
        if !own.is_empty() {
            let mut stories = STORIES.write().unwrap();
            stories.retain(|story, _| !own.contains(story));
            COUNT.store(stories.len(), Ordering::Relaxed);
        }
    }
}

fn address(story: &TextRef) -> usize {
    std::ptr::from_ref::<Branch>(story.as_ref()) as usize
}

/// Whether some story is known to hold such a line.
pub(crate) fn any() -> bool {
    COUNT.load(Ordering::Relaxed) != 0
}

/// Whether `story` is known to have held such a line at the last commit. What a walk takes out may
/// bring it in order, or out of it again, so a walk asks this once and goes one way to its end.
pub(crate) fn known(story: &TextRef) -> bool {
    any() && STORIES.read().unwrap().contains_key(&address(story))
}

/// Looks through the stories that a commit brought along or may have put out of order. `typed`
/// names the story of a commit that did nothing but write inside the text of one line.
pub(crate) fn note(held: &Held, txn: &TransactionMut, events: &Events, typed: Option<&str>) {
    for event in events.iter() {
        match event {
            Event::Text(event) if may_mix(event, txn, typed) => look(held, event.target(), txn),
            Event::Map(event) => match event.target().as_ref().id() {
                BranchID::Root(_) => {
                    for change in event.keys(txn).values() {
                        if let EntryChange::Removed(Out::YText(story))
                        | EntryChange::Updated(Out::YText(story), _) = change
                        {
                            held.keep(address(story), None);
                        }
                        if let EntryChange::Inserted(Out::YText(story))
                        | EntryChange::Updated(_, Out::YText(story)) = change
                        {
                            look(held, story, txn);
                        }
                    }
                }
                // A unit that somebody else names a block only now.
                BranchID::Nested(_) if event.keys(txn).contains_key(KIND_KEY) => {
                    if let Some(PathSegment::Key(story)) = event.path().front()
                        && let Some(story) = crate::story_text(txn, story)
                    {
                        look(held, &story, txn);
                    }
                }
                BranchID::Nested(_) => {}
            },
            _ => {}
        }
    }
}

/// More changes than this in one story are not asked one by one.
const ASKED: usize = 16;

/// Whether a change can have put a block behind text in a story that was in order: it brought a
/// block, or something came or went right in front of one.
fn may_mix(event: &TextEvent, txn: &TransactionMut, typed: Option<&str>) -> bool {
    let story = event.target();
    if known(story) {
        return true;
    }
    if let Some(typed) = typed
        && matches!(event.path().make_contiguous(), [PathSegment::Key(key)] if **key == *typed)
    {
        return false;
    }
    #[cfg(test)]
    LISTS.with(|lists| lists.set(lists.get() + 1));
    let (mut at, mut asked) = (0, 0);
    for delta in event.delta(txn) {
        match delta {
            Delta::Retain(len, _) => {
                at += len;
                continue;
            }
            Delta::Inserted(Out::YMap(map), _) if is_block(map, txn) => return true,
            Delta::Inserted(value, _) => at += out_len(value),
            Delta::Deleted(_) => {}
        }
        asked += 1;
        if asked > ASKED || block_at(story, txn, at) {
            return true;
        }
    }
    false
}

/// Whether `value` is put in as a block.
pub(crate) fn names_block(value: &In) -> bool {
    matches!(value, In::Map(map) if matches!(map.get(KIND_KEY),
        Some(In::Any(Any::String(kind))) if is_block_embed(kind)))
}

fn is_block<T: ReadTxn>(map: &MapRef, txn: &T) -> bool {
    map_string(map, txn, KIND_KEY).is_some_and(|kind| is_block_embed(&kind))
}

/// Whether the unit stored at `index` is a block.
fn block_at(story: &TextRef, txn: &TransactionMut, index: u32) -> bool {
    yrs::IndexedSequence::sticky_index(story, txn, index, Assoc::After)
        .and_then(|unit| BranchID::Nested(*unit.id()?).get_branch(txn))
        .filter(|branch| matches!(branch.type_ref(), TypeRef::Map))
        .is_some_and(|branch| is_block(&MapRef::from(branch), txn))
}

#[cfg(test)]
thread_local! {
    /// Stories read from end to end because a commit may have put one out of order.
    static LOOKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    /// Times the changes of a commit were listed, which goes over the whole story.
    static LISTS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    /// Times a story was read for its order.
    static READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn look(held: &Held, story: &TextRef, txn: &TransactionMut) {
    #[cfg(test)]
    LOOKS.with(|looks| looks.set(looks.get() + 1));
    let seen = Order::read(story, txn).map(|order| Seen {
        written: txn.state_vector(),
        len: yrs::Text::len(story, txn),
        order: Some(Arc::new(order)),
    });
    held.keep(address(story), seen);
}

/// Units stored one after the other.
#[derive(Clone, Copy)]
struct Piece {
    stored: u32,
    len: u32,
}

/// A line whose blocks are not all stored in front, in reading order, its mark left out.
struct Line {
    range: Range<u32>,
    /// How many of the pieces are blocks, each one unit.
    blocks: u32,
    pieces: Vec<Piece>,
}

impl Line {
    /// Where its text starts.
    fn text(&self) -> u32 {
        self.range.start + self.blocks
    }

    fn letters(&self) -> &[Piece] {
        &self.pieces[self.blocks as usize..]
    }
}

struct Order(Vec<Line>);

impl Order {
    fn of<T: ReadTxn>(story: &TextRef, txn: &T) -> Option<Arc<Self>> {
        if !any() {
            return None;
        }
        let (address, len) = (address(story), yrs::Text::len(story, txn));
        let written = {
            let stories = STORIES.read().unwrap();
            let seen = stories.get(&address)?;
            let written = txn.state_vector();
            if seen.len == len && seen.written == written {
                return seen.order.clone();
            }
            written
        };
        let order = Self::read(story, txn).map(Arc::new);
        if let Some(seen) = STORIES.write().unwrap().get_mut(&address) {
            let order = order.clone();
            *seen = Seen {
                written,
                len,
                order,
            };
        }
        order
    }

    fn read<T: ReadTxn>(story: &TextRef, txn: &T) -> Option<Self> {
        #[cfg(test)]
        READS.with(|reads| reads.set(reads.get() + 1));
        let mut lines = Vec::new();
        let (mut start, mut at, mut behind) = (0, 0, false);
        let mut blocks = Vec::new();
        let mut inline: Vec<Piece> = Vec::new();
        for diff in yrs::Text::diff(story, txn, YChange::identity) {
            let len = out_len(&diff.insert);
            let piece = Piece { stored: at, len };
            at += len;
            match &diff.insert {
                Out::YMap(map) if is_pilcrow(map, txn) => {
                    if std::mem::take(&mut behind) {
                        lines.push(Line {
                            range: start..piece.stored,
                            blocks: blocks.len() as u32,
                            pieces: blocks.drain(..).chain(inline.drain(..)).collect(),
                        });
                    }
                    blocks.clear();
                    inline.clear();
                    start = at;
                }
                Out::YMap(map) if is_block(map, txn) => {
                    behind |= !inline.is_empty();
                    blocks.push(piece);
                }
                _ => inline.push(piece),
            }
        }
        if behind {
            lines.push(Line {
                range: start..at,
                blocks: blocks.len() as u32,
                pieces: blocks.into_iter().chain(inline).collect(),
            });
        }
        (!lines.is_empty()).then_some(Self(lines))
    }

    fn line(&self, index: u32) -> Option<&Line> {
        self.0
            .get(self.0.partition_point(|line| line.range.end <= index))
            .filter(|line| line.range.contains(&index))
    }

    /// Where the unit read at `index` is stored.
    fn stored(&self, index: u32) -> u32 {
        let Some(line) = self.line(index) else {
            return index;
        };
        let mut at = line.range.start;
        for piece in &line.pieces {
            if index < at + piece.len {
                return piece.stored + (index - at);
            }
            at += piece.len;
        }
        index
    }

    /// Where the unit stored at `index` is read.
    fn read_at(&self, index: u32) -> u32 {
        let Some(line) = self.line(index) else {
            return index;
        };
        let mut at = line.range.start;
        for piece in &line.pieces {
            if (piece.stored..piece.stored + piece.len).contains(&index) {
                return at + (index - piece.stored);
            }
            at += piece.len;
        }
        index
    }

    /// Where a unit that is put in at `index` is stored: at the start of the line in front of all
    /// of it, a block behind the blocks it is put behind, all else behind no letter that it is put
    /// in front of.
    fn place(&self, index: u32, block: bool) -> u32 {
        let Some(line) = self.line(index) else {
            return index;
        };
        let behind = |at: u32| {
            at.checked_sub(1)
                .map_or(0, |before| self.stored(before) + 1)
        };
        match (block, index <= line.text()) {
            (true, true) => behind(index),
            (true, false) => self.stored(index).max(behind(line.text())),
            (false, true) => behind(index).min(line.letters()[0].stored),
            (false, false) => self.stored(index),
        }
    }

    /// Where a line end that is put in at `index` is read: it takes along the blocks stored behind
    /// its place.
    fn ending(&self, index: u32) -> u32 {
        let Some(line) = self.line(index) else {
            return index;
        };
        let place = self.place(index, false);
        let before = line.pieces[..line.blocks.min(index - line.range.start) as usize].iter();
        index - before.filter(|block| block.stored >= place).count() as u32
    }

    /// Where a unit is read that stood at `index` and is gone: what stands next to it in the text.
    fn gone(&self, index: u32, assoc: Assoc) -> u32 {
        let Some(line) = self.line(index) else {
            return index;
        };
        let mut letters = line.letters().iter();
        match assoc {
            Assoc::After => letters
                .find(|letters| index < letters.stored + letters.len)
                .map_or(line.range.end, |letters| {
                    self.read_at(index.max(letters.stored))
                }),
            Assoc::Before => letters
                .rfind(|letters| letters.stored < index)
                .map_or(line.text(), |letters| {
                    self.read_at(index.min(letters.stored + letters.len) - 1) + 1
                }),
        }
    }

    /// `chunks`, read in the order they are stored in, in reading order. Text that a block stood
    /// between is one again.
    fn sort<D>(&self, chunks: Vec<Diff<D>>) -> Vec<Diff<D>> {
        let mut at = 0;
        let mut placed: Vec<(u32, Range<u32>, Diff<D>)> = chunks
            .into_iter()
            .map(|chunk| {
                let stored = at..at + out_len(&chunk.insert);
                at = stored.end;
                (self.read_at(stored.start), stored, chunk)
            })
            .collect();
        placed.sort_by_key(|(place, ..)| *place);
        let mut read: Vec<Diff<D>> = Vec::with_capacity(placed.len());
        let mut end = 0;
        for (_, stored, chunk) in placed {
            let parted = stored.start != std::mem::replace(&mut end, stored.end);
            if parted
                && let Some(last) = read.last_mut()
                && let (Out::Any(Any::String(before)), Out::Any(Any::String(text))) =
                    (&last.insert, &chunk.insert)
                && last.attributes == chunk.attributes
                && last.ychange.is_none()
                && chunk.ychange.is_none()
            {
                last.insert = Out::Any(Any::from(format!("{before}{text}")));
                continue;
            }
            read.push(chunk);
        }
        read
    }

    /// The stored ranges that `start..start + len` is read from, the last one first.
    fn ranges(&self, start: u32, len: u32) -> Vec<Range<u32>> {
        let end = start + len;
        let mut ranges: Vec<Range<u32>> = Vec::new();
        let mut at = start;
        while at < end {
            let stored = self.stored(at);
            let units = match self.line(at) {
                Some(line) => {
                    let mut from = line.range.start;
                    line.pieces
                        .iter()
                        .find_map(|piece| {
                            from += piece.len;
                            (at < from).then(|| from - at)
                        })
                        .unwrap_or(1)
                }
                None => self
                    .0
                    .get(self.0.partition_point(|line| line.range.end <= at))
                    .map_or(end - at, |next| next.range.start - at),
            }
            .min(end - at);
            ranges.push(stored..stored + units);
            at += units;
        }
        ranges.sort_unstable_by_key(|range| std::cmp::Reverse(range.start));
        ranges
    }
}

/// `yrs::Text` and `yrs::IndexedSequence` in reading order, by the same names.
pub(crate) trait StoryText {
    fn len<T: ReadTxn>(&self, txn: &T) -> u32;
    fn diff<T, D, F>(&self, txn: &T, compute: F) -> Vec<Diff<D>>
    where
        T: ReadTxn,
        F: Fn(YChange) -> D;
    fn diff_range<D, F>(
        &self,
        txn: &mut TransactionMut,
        hi: Option<&Snapshot>,
        lo: Option<&Snapshot>,
        compute: F,
    ) -> Vec<Diff<D>>
    where
        F: Fn(YChange) -> D;
    fn apply_delta(&self, txn: &mut TransactionMut, deltas: impl IntoIterator<Item = Delta<In>>);
    #[cfg(test)]
    fn insert(&self, txn: &mut TransactionMut, index: u32, chunk: &str);
    fn insert_with_attributes(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        chunk: &str,
        attributes: Attrs,
    );
    #[cfg(test)]
    fn insert_embed<V>(&self, txn: &mut TransactionMut, index: u32, content: V) -> V::Return
    where
        V: Into<EmbedPrelim<V>> + Prelim;
    fn insert_embed_with_attributes<V>(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        embed: V,
        attributes: Attrs,
    ) -> V::Return
    where
        V: Into<EmbedPrelim<V>> + Prelim;
    fn remove_range(&self, txn: &mut TransactionMut, index: u32, len: u32);
    fn format(&self, txn: &mut TransactionMut, index: u32, len: u32, attributes: Attrs);
    /// Puts in a map of `kind`, known as such from the start.
    fn insert_kind(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        kind: &str,
        attributes: Attrs,
    ) -> MapRef;
    fn sticky_index<T: ReadTxn>(&self, txn: &T, index: u32, assoc: Assoc) -> Option<StickyIndex>;
    /// Where the units of `range` are stored, the first one first, if the story holds a line out of
    /// order; for an empty range where a unit goes, a `block` or another one. The marks around a
    /// unit go by these places.
    fn stored<T: ReadTxn>(
        &self,
        txn: &T,
        range: Range<u32>,
        block: bool,
    ) -> Option<Vec<Range<u32>>>;
    /// Where a line end that is put in at `index` is read.
    fn ending<T: ReadTxn>(&self, txn: &T, index: u32) -> u32;
}

impl StoryText for TextRef {
    fn len<T: ReadTxn>(&self, txn: &T) -> u32 {
        yrs::Text::len(self, txn)
    }

    fn diff<T, D, F>(&self, txn: &T, compute: F) -> Vec<Diff<D>>
    where
        T: ReadTxn,
        F: Fn(YChange) -> D,
    {
        let chunks = yrs::Text::diff(self, txn, compute);
        match Order::of(self, txn) {
            Some(order) => order.sort(chunks),
            None => chunks,
        }
    }

    fn diff_range<D, F>(
        &self,
        txn: &mut TransactionMut,
        hi: Option<&Snapshot>,
        lo: Option<&Snapshot>,
        compute: F,
    ) -> Vec<Diff<D>>
    where
        F: Fn(YChange) -> D,
    {
        let chunks = yrs::Text::diff_range(self, txn, hi, lo, compute);
        match Order::of(self, txn) {
            Some(order) => order.sort(chunks),
            None => chunks,
        }
    }

    fn apply_delta(&self, txn: &mut TransactionMut, deltas: impl IntoIterator<Item = Delta<In>>) {
        let Some(order) = Order::of(self, txn) else {
            return yrs::Text::apply_delta(self, txn, deltas);
        };
        // A line end that comes or goes moves blocks, so every step is placed before the first one
        // is made. What is set is kept by its units and set last.
        let (mut set, mut out, mut put) = (Vec::new(), Vec::new(), Vec::new());
        let mut at = 0;
        for delta in deltas {
            match delta {
                Delta::Retain(len, attributes) => {
                    if let Some(attributes) = attributes {
                        for range in order.ranges(at, len) {
                            let kept = |index, assoc| {
                                yrs::IndexedSequence::sticky_index(self, txn, index, assoc)
                            };
                            set.push((
                                kept(range.start, Assoc::After),
                                kept(range.end, Assoc::Before),
                                attributes.clone(),
                            ));
                        }
                    }
                    at += len;
                }
                Delta::Deleted(len) => {
                    out.extend(order.ranges(at, len));
                    at += len;
                }
                Delta::Inserted(value, attributes) => {
                    put.push((order.place(at, names_block(&value)), value, attributes));
                }
            }
        }
        // From the end to the start; at one place what goes before what comes, the last one first.
        out.sort_unstable_by_key(|range| std::cmp::Reverse(range.start));
        put.reverse();
        put.sort_by_key(|(at, _, _)| std::cmp::Reverse(*at));
        let mut out = out.into_iter().peekable();
        for (at, value, attributes) in put {
            while let Some(range) = out.next_if(|range| range.start >= at) {
                crate::ops::remove_all_stored(txn, self, vec![range]);
            }
            let attributes = Some(attributes.unwrap_or_default());
            let steps = [Delta::Retain(at, None), Delta::Inserted(value, attributes)];
            yrs::Text::apply_delta(self, txn, steps);
        }
        crate::ops::remove_all_stored(txn, self, out.collect());
        for (start, end, attributes) in set {
            let place = |kept: &Option<StickyIndex>| Some(kept.as_ref()?.get_offset(txn)?.index);
            if let (Some(start), Some(end)) = (place(&start), place(&end))
                && start < end
            {
                yrs::Text::format(self, txn, start, end - start, *attributes);
            }
        }
    }

    #[cfg(test)]
    fn insert(&self, txn: &mut TransactionMut, index: u32, chunk: &str) {
        let index = Order::of(self, txn).map_or(index, |order| order.place(index, false));
        yrs::Text::insert(self, txn, index, chunk);
    }

    fn insert_with_attributes(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        chunk: &str,
        attributes: Attrs,
    ) {
        let index = Order::of(self, txn).map_or(index, |order| order.place(index, false));
        yrs::Text::insert_with_attributes(self, txn, index, chunk, attributes);
    }

    #[cfg(test)]
    fn insert_embed<V>(&self, txn: &mut TransactionMut, index: u32, content: V) -> V::Return
    where
        V: Into<EmbedPrelim<V>> + Prelim,
    {
        let index = Order::of(self, txn).map_or(index, |order| order.place(index, false));
        yrs::Text::insert_embed(self, txn, index, content)
    }

    fn insert_embed_with_attributes<V>(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        embed: V,
        attributes: Attrs,
    ) -> V::Return
    where
        V: Into<EmbedPrelim<V>> + Prelim,
    {
        let index = Order::of(self, txn).map_or(index, |order| order.place(index, false));
        yrs::Text::insert_embed_with_attributes(self, txn, index, embed, attributes)
    }

    fn remove_range(&self, txn: &mut TransactionMut, index: u32, len: u32) {
        let Some(order) = Order::of(self, txn) else {
            return yrs::Text::remove_range(self, txn, index, len);
        };
        // A block goes here with text in front of it, whose look must not pass to the next one.
        crate::ops::remove_all_stored(txn, self, order.ranges(index, len));
    }

    fn format(&self, txn: &mut TransactionMut, index: u32, len: u32, attributes: Attrs) {
        let Some(order) = Order::of(self, txn) else {
            return yrs::Text::format(self, txn, index, len, attributes);
        };
        for range in order.ranges(index, len) {
            let len = range.end - range.start;
            yrs::Text::format(self, txn, range.start, len, attributes.clone());
        }
    }

    fn insert_kind(
        &self,
        txn: &mut TransactionMut,
        index: u32,
        kind: &str,
        attributes: Attrs,
    ) -> MapRef {
        let index =
            Order::of(self, txn).map_or(index, |order| order.place(index, is_block_embed(kind)));
        let map = MapPrelim::from([(KIND_KEY, kind)]);
        yrs::Text::insert_embed_with_attributes(self, txn, index, map, attributes)
    }

    fn sticky_index<T: ReadTxn>(&self, txn: &T, index: u32, assoc: Assoc) -> Option<StickyIndex> {
        let index = match (Order::of(self, txn), assoc) {
            (Some(order), Assoc::Before) => index
                .checked_sub(1)
                .map_or(0, |before| order.stored(before) + 1),
            (Some(order), Assoc::After) => order.stored(index),
            (None, _) => index,
        };
        yrs::IndexedSequence::sticky_index(self, txn, index, assoc)
    }

    fn ending<T: ReadTxn>(&self, txn: &T, index: u32) -> u32 {
        Order::of(self, txn).map_or(index, |order| order.ending(index))
    }

    fn stored<T: ReadTxn>(
        &self,
        txn: &T,
        range: Range<u32>,
        block: bool,
    ) -> Option<Vec<Range<u32>>> {
        let order = Order::of(self, txn)?;
        let mut ranges = order.ranges(range.start, range.end.saturating_sub(range.start));
        if ranges.is_empty() {
            let at = order.place(range.start, block);
            ranges.push(at..at);
        }
        ranges.reverse();
        ranges.dedup_by(|next, range| {
            let joined = range.end == next.start;
            if joined {
                range.end = next.end;
            }
            joined
        });
        Some(ranges)
    }
}

/// Where a sticky position stands, in reading order.
pub(crate) trait StoryPlace {
    fn reading_offset<T: ReadTxn>(&self, txn: &T) -> Option<Offset>;
    /// Whether the unit it is kept by is deleted.
    fn gone<T: ReadTxn>(&self, txn: &T) -> bool;
}

impl StoryPlace for StickyIndex {
    fn reading_offset<T: ReadTxn>(&self, txn: &T) -> Option<Offset> {
        let mut offset = self.get_offset(txn)?;
        if any()
            && matches!(offset.branch.type_ref(), TypeRef::Text)
            && let Some(order) = Order::of(&TextRef::from(offset.branch), txn)
        {
            let (index, before) = (offset.index, offset.index.checked_sub(1));
            let beside = before.and_then(|before| order.line(before));
            offset.index = match (before, offset.assoc) {
                _ if order.line(index).or(beside).is_none() => index,
                (_, assoc) if self.gone(txn) => order.gone(index, assoc),
                (Some(before), Assoc::Before) => order.read_at(before) + 1,
                (None, Assoc::Before) => 0,
                (_, Assoc::After) => order.read_at(index),
            };
        }
        Some(offset)
    }

    fn gone<T: ReadTxn>(&self, txn: &T) -> bool {
        let place = |id, assoc| Some(StickyIndex::from_id(id, assoc).get_offset(txn)?.index);
        self.id().is_some_and(|id| {
            let ahead = place(*id, Assoc::After);
            ahead.is_some() && ahead == place(*id, Assoc::Before)
        })
    }
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use yrs::{Any, Map, MapPrelim, Transact};

    use super::*;
    use crate::{EditingDoc, PARA_ID, PILCROW_KIND, story_ref};

    /// One unit of a story: `/` ends a line, a digit is a block, any other letter is text.
    type Unit = (char, bool);

    fn leads(unit: Unit) -> bool {
        unit.0.is_ascii_digit()
    }

    /// The units in the order everybody reads them: in each line its blocks, then its text.
    fn in_order(units: &[Unit]) -> Vec<Unit> {
        let mut read = Vec::new();
        for line in units.split_inclusive(|unit| unit.0 == '/') {
            read.extend(line.iter().filter(|unit| leads(**unit)));
            read.extend(line.iter().filter(|unit| !leads(**unit)));
        }
        read
    }

    fn units(text: &str) -> Vec<Unit> {
        text.chars().map(|unit| (unit, false)).collect()
    }

    fn put(txn: &mut TransactionMut, story: &TextRef, at: u32, unit: char) {
        if unit != '/' && !unit.is_ascii_digit() {
            return yrs::Text::insert(story, txn, at, &unit.to_string());
        }
        let map = yrs::Text::insert_embed(story, txn, at, MapPrelim::default());
        let kind = if unit == '/' { PILCROW_KIND } else { "table" };
        map.insert(txn, KIND_KEY, kind);
        map.insert(txn, PARA_ID, unit.to_string());
    }

    /// A document whose story `s` is stored in the order of `text`, as others may leave it.
    fn stored(text: &str) -> EditingDoc {
        let doc = EditingDoc::new(7);
        let mut txn = doc.yrs_doc().transact_mut();
        let stories = txn.get_map(crate::STORIES).unwrap();
        let story = crate::insert_story(&mut txn, &stories, "s");
        for (at, unit) in text.chars().enumerate() {
            put(&mut txn, &story, at as u32, unit);
        }
        drop(txn);
        doc
    }

    fn read(doc: &EditingDoc) -> Vec<Unit> {
        let txn = doc.yrs_doc().transact();
        let story = story_ref(&txn, "s").unwrap();
        StoryText::diff(&story, &txn, YChange::identity)
            .into_iter()
            .flat_map(|chunk| {
                let bold = chunk
                    .attributes
                    .is_some_and(|attributes| attributes.contains_key("bold"));
                let text = match chunk.insert {
                    Out::Any(Any::String(text)) => text.to_string(),
                    // A line end may get another name when two documents meet.
                    Out::YMap(map) if is_pilcrow(&map, &txn) => "/".to_owned(),
                    Out::YMap(map) => map_string(&map, &txn, PARA_ID).unwrap(),
                    other => panic!("{other:?}"),
                };
                text.chars().map(|unit| (unit, bold)).collect::<Vec<_>>()
            })
            .collect()
    }

    /// Does `act` to the story, as one edit made here.
    fn edit(doc: &EditingDoc, act: impl FnOnce(&TextRef, &mut TransactionMut)) {
        let mut txn = doc.transact_for(&crate::EditCtx::local("", ""));
        let story = story_ref(&txn, "s").unwrap();
        act(&story, &mut txn);
    }

    fn bold() -> Attrs {
        Attrs::from([(Arc::from("bold"), Any::Bool(true))])
    }

    const STORED: [&str; 10] = [
        "n1Seed/",
        "ab/n1Se/cd/",
        "n12Se/",
        "n1m2Se/x/",
        "ab1/",
        "ab/cd1/2ef/",
        "a1/b2/c/",
        "1ab/cd/",
        "a1b2c3/",
        "abc1de2f/g/",
    ];

    /// Where text may go: behind the blocks of its line.
    fn text_places(read: &[Unit]) -> Vec<usize> {
        (0..read.len()).filter(|at| !leads(read[*at])).collect()
    }

    #[test]
    fn blocks_are_read_in_front_of_the_text_of_their_line() {
        for text in STORED {
            assert_eq!(read(&stored(text)), in_order(&units(text)), "{text}");
        }
    }

    #[test]
    fn every_write_counts_as_the_line_is_read() {
        for text in STORED {
            let order = in_order(&units(text));
            for at in text_places(&order) {
                let doc = stored(text);
                edit(&doc, |story, txn| {
                    StoryText::insert(story, txn, at as u32, "x")
                });
                let mut expected = order.clone();
                expected.insert(at, ('x', false));
                assert_eq!(read(&doc), expected, "a letter at {at} of {text}");

                let doc = stored(text);
                edit(&doc, |story, txn| {
                    StoryText::insert_with_attributes(story, txn, at as u32, "x", bold());
                });
                expected[at] = ('x', true);
                assert_eq!(read(&doc), expected, "a bold letter at {at} of {text}");
            }
            for from in 0..order.len() {
                for to in from + 1..=order.len() {
                    let (at, len) = (from as u32, (to - from) as u32);
                    let doc = stored(text);
                    edit(&doc, |story, txn| {
                        StoryText::format(story, txn, at, len, bold())
                    });
                    let mut expected = order.clone();
                    expected[from..to].iter_mut().for_each(|unit| unit.1 = true);
                    assert_eq!(read(&doc), expected, "bold over {from}..{to} of {text}");

                    let doc = stored(text);
                    edit(&doc, |story, txn| {
                        StoryText::remove_range(story, txn, at, len)
                    });
                    let mut expected = order.clone();
                    expected.drain(from..to);
                    assert_eq!(
                        read(&doc),
                        in_order(&expected),
                        "{from}..{to} out of {text}"
                    );
                }
            }
        }
    }

    /// A line end takes along what is stored behind it: the blocks too, which then lead the new line.
    #[test]
    fn a_line_end_leaves_the_text_in_order_and_takes_the_blocks_stored_behind_it() {
        for text in STORED {
            let stored_units = units(text);
            let order = in_order(&stored_units);
            for at in text_places(&order) {
                // The unit read at `at` is stored where the same count of letters and marks ends.
                let before = order[..at].iter().filter(|unit| !leads(**unit)).count();
                let place = (0..stored_units.len())
                    .filter(|at| !leads(stored_units[*at]))
                    .nth(before)
                    .unwrap();
                let doc = stored(text);
                edit(&doc, |story, txn| {
                    let map = StoryText::insert_embed(story, txn, at as u32, MapPrelim::default());
                    map.insert(txn, KIND_KEY, PILCROW_KIND);
                    map.insert(txn, PARA_ID, "/");
                });
                let mut expected = stored_units.clone();
                expected.insert(place, ('/', false));
                let letters = |units: &[Unit]| -> String {
                    units
                        .iter()
                        .filter(|unit| !leads(**unit))
                        .map(|unit| unit.0)
                        .collect()
                };
                let now = read(&doc);
                assert_eq!(now, in_order(&expected), "a line end at {at} of {text}");
                let mut plain: Vec<char> = letters(&order).chars().collect();
                plain.insert(before, '/');
                assert_eq!(
                    letters(&now),
                    plain.into_iter().collect::<String>(),
                    "{at} of {text}"
                );
            }
        }
    }

    #[test]
    fn a_line_end_says_where_it_is_read() {
        for text in STORED {
            let order = in_order(&units(text));
            for at in 0..order.len() {
                let doc = stored(text);
                let mut ending = 0;
                edit(&doc, |story, txn| {
                    ending = StoryText::ending(story, txn, at as u32) as usize;
                    let map = StoryText::insert_kind(
                        story,
                        txn,
                        at as u32,
                        PILCROW_KIND,
                        Attrs::default(),
                    );
                    map.insert(txn, PARA_ID, "new");
                });
                let txn = doc.yrs_doc().transact();
                let marks = crate::pilcrows(&story_ref(&txn, "s").unwrap(), &txn);
                let new = marks
                    .iter()
                    .find(|(_, map)| map_string(map, &txn, PARA_ID).is_some_and(|id| id == "new"));
                assert_eq!(new.unwrap().0 as usize, ending, "{at} of {text}");
                let letters = |units: &[Unit]| units.iter().filter(|unit| !leads(**unit)).count();
                let now = read(&doc);
                assert_eq!(
                    letters(&now[..ending]),
                    letters(&order[..at]),
                    "{at} of {text}"
                );
                // In front of a whole line it leaves that line as it was.
                if at == 0 || order[at - 1].0 == '/' {
                    let mut expected = order.clone();
                    expected.insert(at, ('/', false));
                    assert_eq!(now, expected, "{at} of {text}");
                }
            }
        }
    }

    #[test]
    fn a_block_is_read_behind_the_blocks_it_is_put_behind() {
        for text in STORED {
            let order = in_order(&units(text));
            for at in 0..order.len() {
                let mut expected = order.clone();
                expected.insert(at, ('9', false));
                let expected = in_order(&expected);
                let doc = stored(text);
                edit(&doc, |story, txn| {
                    let map =
                        StoryText::insert_kind(story, txn, at as u32, "table", Attrs::default());
                    map.insert(txn, PARA_ID, "9");
                });
                assert_eq!(read(&doc), expected, "{at} of {text}");
                let doc = stored(text);
                edit(&doc, |story, txn| {
                    let block = MapPrelim::from([(KIND_KEY, "table"), (PARA_ID, "9")]);
                    let steps = [
                        Delta::Retain(at as u32, None),
                        Delta::Inserted(In::Map(block), None),
                    ];
                    StoryText::apply_delta(story, txn, steps);
                });
                assert_eq!(read(&doc), expected, "{at} of {text}, as steps");
            }
        }
    }

    #[test]
    fn several_steps_at_once_count_as_the_line_is_read() {
        for text in STORED {
            let order = in_order(&units(text));
            let places = text_places(&order);
            for (&at, &then) in places.iter().zip(places.iter().skip(1)) {
                let doc = stored(text);
                edit(&doc, |story, txn| {
                    let steps = [
                        Delta::Retain(at as u32, None),
                        Delta::Inserted(In::Any(Any::from("xy")), None),
                        Delta::Retain((then - at) as u32, Some(Box::new(bold()))),
                        Delta::Deleted(1),
                    ];
                    StoryText::apply_delta(story, txn, steps);
                });
                let mut expected = order.clone();
                expected.remove(then);
                expected[at..then].iter_mut().for_each(|unit| unit.1 = true);
                expected.splice(at..at, [('x', false), ('y', false)]);
                assert_eq!(read(&doc), in_order(&expected), "{at} and {then} of {text}");
            }
        }
    }

    #[test]
    fn random_steps_at_once_come_out_as_in_a_plain_list() {
        let mut seed = 20_270_102_u32;
        let mut pick = |below: usize| {
            seed = seed.wrapping_mul(1_103_515_245).wrapping_add(12_345);
            (seed >> 8) as usize % below
        };
        for round in 0..600 {
            let text = STORED[pick(STORED.len())];
            let order = in_order(&units(text));
            let (mut steps, mut expected, mut at) = (Vec::new(), Vec::new(), 0);
            while at < order.len() {
                let len = 1 + pick((order.len() - at).min(3));
                match pick(5) {
                    4 => {
                        let block = MapPrelim::from([(KIND_KEY, "table"), (PARA_ID, "9")]);
                        steps.push(Delta::Inserted(In::Map(block), None));
                        expected.push(('9', false));
                        if pick(3) > 0 {
                            continue;
                        }
                        steps.push(Delta::Retain(len as u32, None));
                        expected.extend_from_slice(&order[at..at + len]);
                    }
                    // Nobody puts text in front of a block.
                    0 if !leads(order[at]) => {
                        let letter = char::from(b'p' + pick(8) as u8);
                        steps.push(Delta::Inserted(
                            In::Any(Any::from(letter.to_string())),
                            None,
                        ));
                        expected.push((letter, false));
                        continue;
                    }
                    1 => steps.push(Delta::Deleted(len as u32)),
                    2 => {
                        steps.push(Delta::Retain(len as u32, Some(Box::new(bold()))));
                        expected.extend(order[at..at + len].iter().map(|unit| (unit.0, true)));
                    }
                    _ => {
                        steps.push(Delta::Retain(len as u32, None));
                        expected.extend_from_slice(&order[at..at + len]);
                    }
                }
                at += len;
            }
            let told = format!("{round}: {steps:?} in {text}");
            let doc = stored(text);
            edit(&doc, |story, txn| StoryText::apply_delta(story, txn, steps));
            assert_eq!(read(&doc), in_order(&expected), "{told}");
        }
    }

    #[test]
    fn a_kept_place_is_found_again_where_it_is_read() {
        for text in STORED {
            let doc = stored(text);
            let txn = doc.yrs_doc().transact();
            let story = story_ref(&txn, "s").unwrap();
            for at in 0..StoryText::len(&story, &txn) {
                for (assoc, at) in [
                    (Assoc::After, at),
                    (Assoc::Before, at),
                    (Assoc::Before, at + 1),
                ] {
                    let kept = StoryText::sticky_index(&story, &txn, at, assoc).unwrap();
                    assert_eq!(
                        kept.reading_offset(&txn).unwrap().index,
                        at,
                        "{text} {assoc:?}"
                    );
                }
            }
        }
    }

    /// The place of a letter that is gone is where the text around it goes on, as in a line whose
    /// blocks are stored in front.
    #[test]
    fn the_place_of_a_letter_that_is_gone_stays_in_the_text() {
        for text in STORED {
            let front: String = in_order(&units(text)).iter().map(|unit| unit.0).collect();
            let mut next = 0;
            for line in text.split_inclusive('/') {
                let (start, blocks) = (
                    next,
                    line.matches(|unit: char| unit.is_ascii_digit()).count(),
                );
                next += line.len();
                let letters = line.len() - blocks - 1;
                let first = line.find(|unit: char| unit.is_ascii_digit()).unwrap_or(0);
                // With one letter in front of the blocks the line is in order once it is gone.
                for letter in (0..letters).filter(|_| first > 1) {
                    let at = (start + blocks + letter) as u32;
                    let places = [text, &front].map(|text| {
                        let doc = stored(text);
                        let kept = {
                            let txn = doc.yrs_doc().transact();
                            let story = story_ref(&txn, "s").unwrap();
                            [(Assoc::After, at), (Assoc::Before, at + 1)].map(|(assoc, at)| {
                                StoryText::sticky_index(&story, &txn, at, assoc).unwrap()
                            })
                        };
                        assert!(!kept[0].gone(&doc.yrs_doc().transact()));
                        edit(&doc, |story, txn| {
                            StoryText::remove_range(story, txn, at, 1)
                        });
                        let txn = doc.yrs_doc().transact();
                        assert!(kept.iter().all(|kept| kept.gone(&txn)));
                        kept.map(|kept| kept.reading_offset(&txn).unwrap().index)
                    });
                    assert_eq!(places[0], places[1], "{at} of {text}");
                }
            }
        }
    }

    #[test]
    fn a_story_is_read_once_until_something_is_written() {
        let doc = stored("n1Seed/");
        let reads = |act: &dyn Fn(&TextRef, &mut TransactionMut)| {
            READS.with(|reads| reads.set(0));
            edit(&doc, act);
            READS.with(std::cell::Cell::get)
        };
        let ask = |story: &TextRef, txn: &mut TransactionMut| {
            for at in 0..5 {
                StoryText::sticky_index(story, txn, at, Assoc::After).unwrap();
            }
        };
        assert_eq!(reads(&ask), 0);
        // Once behind what was written, and once for the commit.
        assert_eq!(
            reads(&|story, txn| {
                StoryText::insert(story, txn, 3, "x");
                ask(story, txn);
            }),
            2
        );
        assert_eq!(read(&doc), in_order(&units("n1Sxeed/")));
        assert_eq!(
            reads(&|story, txn| {
                StoryText::remove_range(story, txn, 3, 1);
                ask(story, txn);
            }),
            2
        );
        assert_eq!(read(&doc), in_order(&units("n1Seed/")));
        // As long as before, but not the same.
        edit(&doc, |story, txn| {
            yrs::Text::remove_range(story, txn, 0, 1);
            yrs::Text::insert(story, txn, 3, "x");
            let first = StoryText::sticky_index(story, txn, 0, Assoc::After).unwrap();
            assert_eq!(first.get_offset(txn).unwrap().index, 0);
        });
        assert_eq!(read(&doc), units("1Sexed/"));
    }

    #[test]
    fn text_is_one_again_where_a_block_stood_in_it() {
        let doc = stored("ab1cd/");
        let txn = doc.yrs_doc().transact();
        let story = story_ref(&txn, "s").unwrap();
        let read = StoryText::diff(&story, &txn, YChange::identity);
        let text = Out::Any(Any::from("abcd"));
        assert_eq!(read.iter().map(|chunk| &chunk.insert).nth(1), Some(&text));
        assert_eq!(read.len(), 3);
    }

    #[test]
    fn a_document_that_goes_is_forgotten() {
        let doc = stored("n1Seed/");
        let held = {
            let txn = doc.yrs_doc().transact();
            address(&story_ref(&txn, "s").unwrap())
        };
        let yrs_doc = doc.yrs_doc().clone();
        assert!(STORIES.read().unwrap().contains_key(&held));
        drop(doc);
        assert!(!STORIES.read().unwrap().contains_key(&held));
        drop(yrs_doc);
    }

    #[test]
    fn a_unit_that_is_named_a_block_later_leads_its_line_from_then_on() {
        let doc = stored("aSeed/");
        from_peer(&doc, |story, txn| {
            let map = yrs::Text::insert_embed(story, txn, 1, MapPrelim::default());
            map.insert(txn, PARA_ID, "1");
        });
        assert_eq!(read(&doc), units("a1Seed/"));
        let looks = from_peer(&doc, |story, txn| {
            let unit = yrs::Text::diff(story, txn, YChange::identity).remove(1);
            let Out::YMap(map) = unit.insert else {
                panic!("{unit:?}")
            };
            map.insert(txn, KIND_KEY, "table");
        });
        assert_eq!(looks, 1);
        assert_eq!(read(&doc), in_order(&units("a1Seed/")));
    }

    /// What somebody else did to `doc`, and how many stories it made this one read.
    fn from_peer(doc: &EditingDoc, act: impl FnOnce(&TextRef, &mut TransactionMut)) -> usize {
        let before = doc.yrs_doc().transact().state_vector();
        let peer = EditingDoc::new(9);
        let state = doc
            .yrs_doc()
            .transact()
            .encode_state_as_update_v1(&Default::default());
        peer.load_state_v1(&state).unwrap();
        {
            let mut txn = peer.yrs_doc().transact_mut();
            let story = story_ref(&txn, "s").unwrap();
            act(&story, &mut txn);
        }
        let update = peer.yrs_doc().transact().encode_diff_v1(&before);
        LOOKS.with(|looks| looks.set(0));
        doc.apply_update_v1(&update).unwrap();
        LOOKS.with(std::cell::Cell::get)
    }

    #[test]
    fn a_story_is_read_from_end_to_end_only_where_something_may_be_out_of_order() {
        type Act = fn(&TextRef, &mut TransactionMut);
        let cases: [(&str, Act, &str, bool); 9] = [
            ("1Seed/", |s, t| put(t, s, 0, 'n'), "n1Seed/", true),
            (
                "ab/1Se/",
                |s, t| yrs::Text::remove_range(s, t, 2, 1),
                "ab1Se/",
                true,
            ),
            ("ab/", |s, t| put(t, s, 1, '1'), "a1b/", true),
            ("ab/12/", |s, t| put(t, s, 4, 'n'), "ab/1n2/", true),
            (
                "a/12/",
                |s, t| yrs::Text::remove_range(s, t, 0, 2),
                "12/",
                true,
            ),
            ("1Seed/", |s, t| put(t, s, 1, 'n'), "1nSeed/", false),
            ("ab/1Se/", |s, t| put(t, s, 2, 'n'), "abn/1Se/", false),
            (
                "ab/1Se/",
                |s, t| yrs::Text::remove_range(s, t, 0, 2),
                "/1Se/",
                false,
            ),
            (
                "1Se/cd/",
                |s, t| yrs::Text::remove_range(s, t, 3, 1),
                "1Secd/",
                false,
            ),
        ];
        for (text, act, becomes, looks) in cases {
            let doc = stored(text);
            assert_eq!(from_peer(&doc, act) > 0, looks, "{text} to {becomes}");
            assert_eq!(read(&doc), in_order(&units(becomes)), "{text} to {becomes}");
        }
        // Once out of order it is looked at again at every commit, until it is in order.
        let doc = stored("1Seed/");
        from_peer(&doc, |story, txn| put(txn, story, 0, 'n'));
        assert_eq!(from_peer(&doc, |story, txn| put(txn, story, 4, 'x')), 1);
        assert_eq!(read(&doc), in_order(&units("n1Sexed/")));
        assert_eq!(
            from_peer(&doc, |story, txn| yrs::Text::remove_range(story, txn, 0, 1)),
            1
        );
        assert_eq!(from_peer(&doc, |story, txn| put(txn, story, 2, 'y')), 0);
        assert_eq!(read(&doc), units("1Syexed/"));
        // Many changes at once are not asked one by one.
        let long = stored(&"ab/".repeat(40));
        let all = from_peer(&long, |story, txn| {
            for line in (0..40).rev() {
                put(txn, story, line * 3, 'n');
            }
        });
        assert_eq!(all, 1);
    }

    #[test]
    fn a_decided_line_leaves_the_line_behind_it_whole() {
        let ada = crate::EditCtx::local("Ada", "2026-01-01T00:00:00Z");
        let suggesting = ada.clone().suggesting();
        for rest in ["n1Seed/", "1x/n2Seed/", "xy/ab1c/"] {
            let whole = in_order(&units(rest));
            let line = crate::StoryRange::new("s", 0, 4);
            // Struck out with its end, then accepted.
            let doc = stored(&format!("abc/{rest}"));
            doc.delete_range(&suggesting, line.clone()).unwrap();
            doc.accept_change(&ada, &crate::ChangeTarget::Range(line.clone()))
                .unwrap();
            assert_eq!(read(&doc), whole, "abc/{rest}");
            // Suggested, then rejected.
            let doc = stored(rest);
            let at = crate::Position::new("s", 0);
            doc.split_paragraph(&suggesting, at.clone(), None).unwrap();
            let look = crate::FormatPolicy::Plain;
            doc.insert_text(&suggesting, at, "abc", look).unwrap();
            assert_eq!(read(&doc)[4..], whole);
            doc.reject_change(&ada, &crate::ChangeTarget::Range(line))
                .unwrap();
            assert_eq!(read(&doc), whole, "{rest}");
        }
    }

    /// Three lines: `abc`, one that a table leads, and one whose table is stored behind a letter.
    fn two_tables(ctx: &crate::EditCtx) -> EditingDoc {
        let doc = EditingDoc::new(7);
        doc.create_story("s", "abcxySeed", "Normal", "left")
            .unwrap();
        let here = crate::EditCtx::local("", "");
        for at in [5, 3] {
            doc.split_paragraph(&here, crate::Position::new("s", at), None)
                .unwrap();
        }
        doc.insert_table(ctx, crate::Position::new("s", 7), 1, 1)
            .unwrap();
        doc.insert_table(&here, crate::Position::new("s", 4), 1, 1)
            .unwrap();
        edit(&doc, |story, txn| yrs::Text::insert(story, txn, 8, "n"));
        doc
    }

    fn told(doc: &EditingDoc) -> String {
        let txn = doc.yrs_doc().transact();
        let story = story_ref(&txn, "s").unwrap();
        let read = StoryText::diff(&story, &txn, YChange::identity);
        let units = read.iter().map(|chunk| match &chunk.insert {
            Out::Any(Any::String(text)) => text.to_string(),
            Out::YMap(map) if is_pilcrow(map, &txn) => "/".to_owned(),
            _ => "#".to_owned(),
        });
        units.collect()
    }

    #[test]
    fn everything_decided_at_once_leaves_the_block_that_stays() {
        let here = crate::EditCtx::local("Ada", "2026-01-01T00:00:00Z");
        let suggesting = here.clone().suggesting();
        let all = |doc: &EditingDoc| {
            let txn = doc.yrs_doc().transact();
            let len = StoryText::len(&story_ref(&txn, "s").unwrap(), &txn);
            crate::ChangeTarget::Range(crate::StoryRange::new("s", 0, len))
        };
        // The line `abc` and the table behind the letter, struck out and accepted.
        let doc = two_tables(&here);
        assert_eq!(told(&doc), "abc/#xy/#nSeed/");
        doc.delete_table(&suggesting, &crate::TableLocator::new("s", 1))
            .unwrap();
        doc.delete_range(&suggesting, crate::StoryRange::new("s", 0, 4))
            .unwrap();
        doc.accept_change(&here, &all(&doc)).unwrap();
        assert_eq!(told(&doc), "#xy/nSeed/");
        // That table and a new line, suggested and rejected.
        let doc = two_tables(&suggesting);
        let at = crate::Position::new("s", 4);
        doc.split_paragraph(&suggesting, at, None).unwrap();
        let at = crate::Position::new("s", 4);
        doc.insert_text(&suggesting, at, "new", crate::FormatPolicy::Plain)
            .unwrap();
        assert_eq!(told(&doc), "abc/new/#xy/#nSeed/");
        doc.reject_change(&here, &all(&doc)).unwrap();
        assert_eq!(told(&doc), "abc/#xy/nSeed/");
    }

    #[test]
    fn a_story_that_is_deleted_is_forgotten() {
        let doc = stored("n1Seed/");
        let held = {
            let txn = doc.yrs_doc().transact();
            address(&story_ref(&txn, "s").unwrap())
        };
        assert!(STORIES.read().unwrap().contains_key(&held));
        {
            let mut txn = doc.yrs_doc().transact_mut();
            let stories = txn.get_map(crate::STORIES).unwrap();
            stories.remove(&mut txn, "s");
        }
        assert!(!STORIES.read().unwrap().contains_key(&held));
    }

    #[test]
    fn paragraphs_of_a_program_stand_where_they_are_put() {
        // Put behind the blocks that lead a line, they stand in front of the whole line.
        let places = [
            ("ab/n1Seed/", 3, 3),
            ("n1Seed/", 0, 0),
            ("n1Seed/", 1, 0),
            ("ab1cd/ef/", 6, 6),
        ];
        for (text, at, stand) in places {
            for lines in [&["", "xy"][..], &[""], &["xy"]] {
                let records: Vec<_> = lines
                    .iter()
                    .map(|line| crate::ops::paragraph::ParagraphRecord {
                        text: (*line).to_owned(),
                        runs: Vec::new(),
                        properties: Vec::new(),
                        run: vec![("bold".to_owned(), Any::Bool(true))],
                    })
                    .collect();
                let doc = stored(text);
                doc.insert_paragraph_records("s", at, &records).unwrap();
                let mut expected = in_order(&units(text));
                let new = lines.iter().flat_map(|line| {
                    let text = line.chars().map(|unit| (unit, true));
                    text.chain([('/', false)])
                });
                expected.splice(stand..stand, new);
                assert_eq!(read(&doc), expected, "{lines:?} at {at} of {text}");
            }
        }
    }

    #[test]
    fn a_bookmark_stays_at_its_letter_when_the_line_ends_around_it() {
        for at in 1..=7 {
            let doc = stored("hello1S/");
            edit(&doc, |story, txn| {
                let (_, mark) = crate::pilcrows(story, txn).remove(0);
                let bounds = [("start", 3), ("end", 4)].map(|(kind, offset)| {
                    Any::from_json(&format!(
                        r#"{{"kind":"{kind}","id":"1","offset":{offset}}}"#
                    ))
                    .unwrap()
                });
                mark.insert(txn, "bookmarks", Any::Array(Arc::from(bounds)));
            });
            let ctx = crate::EditCtx::local("", "");
            doc.split_paragraph(&ctx, crate::Position::new("s", at), None)
                .unwrap();
            let txn = doc.yrs_doc().transact();
            let (now, mut start, mut found) = (read(&doc), 0, Vec::new());
            for (end, mark) in crate::pilcrows(&story_ref(&txn, "s").unwrap(), &txn) {
                let line = &now[start as usize..end as usize];
                let blocks = line.iter().take_while(|unit| leads(**unit)).count();
                if let Some(Out::Any(Any::Array(bounds))) = mark.get(&txn, "bookmarks") {
                    for bound in bounds.iter() {
                        let Any::Map(bound) = bound else { panic!() };
                        let offset: u32 = bound["offset"].clone().try_into().unwrap();
                        let place = start as usize + blocks + offset as usize;
                        let letters = now[..place].iter();
                        let before = letters.filter(|unit| !leads(**unit) && unit.0 != '/');
                        found.push(before.count());
                    }
                }
                start = end + 1;
            }
            assert_eq!(found, [3, 4], "{at}");
        }
    }

    #[test]
    fn a_block_keeps_its_look_when_the_text_stored_before_it_goes() {
        // The mark that ends the bold text in front of the block goes by the units as stored.
        for (text, set, gone) in [
            ("ab1cd/", [0, 1, 3, 4], 2..3),
            ("xab1cd/", [1, 2, 4, 5], 2..4),
        ] {
            let doc = stored(text);
            edit(&doc, |_, _| {});
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "s").unwrap();
                for at in set {
                    yrs::Text::format(&story, &mut txn, at, 1, bold());
                }
            }
            let mut expected = read(&doc);
            doc.delete_range(
                &crate::EditCtx::local("", ""),
                crate::StoryRange::new("s", gone.start, gone.end),
            )
            .unwrap();
            expected.drain(gone.start as usize..gone.end as usize);
            assert_eq!(read(&doc), expected, "{text}");
        }
    }

    #[test]
    fn what_goes_leaves_its_look_to_nobody() {
        for text in ["ab12cd/", "a1b2cd/", "ab1cd2/"] {
            let count = text.len() as u32 - 1;
            for look in 0..(1_u32 << count) {
                let marked = || {
                    let doc = stored(text);
                    edit(&doc, |_, _| {});
                    let mut txn = doc.yrs_doc().transact_mut();
                    let story = story_ref(&txn, "s").unwrap();
                    for at in (0..count).filter(|at| look & (1 << at) != 0) {
                        yrs::Text::format(&story, &mut txn, at, 1, bold());
                    }
                    drop(txn);
                    doc
                };
                for at in 0..count {
                    let doc = marked();
                    let mut expected = read(&doc);
                    edit(&doc, |story, txn| {
                        StoryText::remove_range(story, txn, at, 1)
                    });
                    expected.remove(at as usize);
                    assert_eq!(read(&doc), expected, "{at} of {text}, {look:b}");
                }
            }
        }
    }

    #[test]
    fn a_typed_letter_lists_no_changes() {
        let ctx = crate::EditCtx::local("", "");
        let doc = EditingDoc::new(7);
        doc.create_story("s", "Seed", "Normal", "left").unwrap();
        LISTS.with(|lists| lists.set(0));
        for at in 1..4 {
            let range = crate::StoryRange::new("s", at, at);
            doc.replace_range(&ctx, range, "x").unwrap();
        }
        assert_eq!(LISTS.with(std::cell::Cell::get), 0);
        edit(&doc, |story, txn| put(txn, story, 2, '1'));
        assert_eq!(LISTS.with(std::cell::Cell::get), 1);
        doc.replace_range(&ctx, crate::StoryRange::new("s", 3, 3), "y")
            .unwrap();
        let read: String = read(&doc).iter().map(|(unit, _)| *unit).collect();
        assert_eq!(read, "1Sxyxxeed/");
    }

    #[test]
    fn nothing_that_came_before_hides_what_a_commit_did() {
        // An edit that changes nothing, then an update that counts as made here.
        let doc = stored("1Seed/");
        let before = doc.yrs_doc().transact().state_vector();
        let peer = EditingDoc::new(9);
        let state = doc
            .yrs_doc()
            .transact()
            .encode_state_as_update_v1(&Default::default());
        peer.load_state_v1(&state).unwrap();
        {
            let mut txn = peer.yrs_doc().transact_mut();
            let story = story_ref(&txn, "s").unwrap();
            put(&mut txn, &story, 0, 'n');
        }
        edit(&doc, |_, _| {});
        let update = peer.yrs_doc().transact().encode_diff_v1(&before);
        doc.apply_local_update_v1(&update).unwrap();
        assert_eq!(read(&doc), in_order(&units("n1Seed/")));
        // One edit made here that puts a block behind text, as a program may.
        let doc = stored("Seed/");
        edit(&doc, |story, txn| put(txn, story, 2, '1'));
        assert_eq!(read(&doc), in_order(&units("Se1ed/")));
    }

    #[test]
    fn a_line_is_looked_through_however_it_came_and_forgotten_once_it_is_in_order() {
        let held = |doc: &EditingDoc| {
            let txn = doc.yrs_doc().transact();
            STORIES
                .read()
                .unwrap()
                .contains_key(&address(&story_ref(&txn, "s").unwrap()))
        };
        let one = stored("n1Seed/");
        assert!(held(&one));
        // Opened from what is stored alone.
        let state = one
            .yrs_doc()
            .transact()
            .encode_state_as_update_v1(&Default::default());
        let other = EditingDoc::new(8);
        other.load_state_v1(&state).unwrap();
        assert!(held(&other));
        assert_eq!(read(&other), in_order(&units("n1Seed/")));
        // The letter in front of the block goes: nothing is left to read otherwise.
        edit(&one, |story, txn| StoryText::remove_range(story, txn, 1, 1));
        assert!(!held(&one));
        assert_eq!(read(&one), units("1Seed/"));
        // A colleague's letter makes an ordinary line such a one.
        let mut plain = stored("1Seed/");
        assert!(!held(&plain));
        let before = plain.yrs_doc().transact().state_vector();
        let peer = EditingDoc::new(9);
        peer.load_state_v1(
            &plain
                .yrs_doc()
                .transact()
                .encode_state_as_update_v1(&Default::default()),
        )
        .unwrap();
        {
            let mut txn = peer.yrs_doc().transact_mut();
            let story = story_ref(&txn, "s").unwrap();
            yrs::Text::insert(&story, &mut txn, 0, "n");
        }
        let update = peer.yrs_doc().transact().encode_diff_v1(&before);
        plain.apply_update_v1(&update).unwrap();
        assert!(held(&plain));
        assert_eq!(read(&plain), in_order(&units("n1Seed/")));
        let _ = &mut plain;
    }
}
