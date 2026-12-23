use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::ops::Range;
use std::rc::Rc;
use std::sync::{Arc, Mutex};

use yrs::types::text::{Diff, YChange};
use yrs::types::{Attrs, DeepObservable, Delta, EntryChange, Event, PathSegment};
use yrs::{
    Any, Doc, Map, MapRef, Out, ReadTxn, Subscription, Text, TextRef, Transact, TransactionMut,
};

use crate::ops::bookmarks::{Carry, Change};
use crate::ops::{After, Chunk, ChunkKind, remove_units, snapshot_range, utf16_len};
use crate::page_references::field_update;
use crate::segments::utf16_byte_offset;
use crate::{EditCtx, EditError, EditResult, EditingDoc, PARA_ID, STORIES, StoryRange};

pub(crate) const MARK: &str = "pageNumber";
type Stamp = (u128, u64);

fn unit_id(story: &TextRef, txn: &impl ReadTxn, at: u32) -> yrs::ID {
    crate::sticky_index(story, txn, at, yrs::Assoc::After)
        .and_then(|position| position.id().copied())
        .expect("a live text unit has an item id")
}

fn mark(entry: &str, (clock, client): Stamp, first: u32, len: u32) -> Any {
    Any::from(format!("{clock}:{client}:{first}:{len}:{entry}"))
}

pub(crate) struct Number<'a> {
    pub(crate) entry: &'a str,
    stamp: Stamp,
    clocks: Range<u32>,
}

impl Number<'_> {
    pub(crate) fn contains(&self, story: &TextRef, txn: &impl ReadTxn, at: u32) -> bool {
        let id = unit_id(story, txn, at);
        id.client.get() == self.stamp.1 && self.clocks.contains(&id.clock)
    }
}

pub(crate) fn number(diff: &Diff<YChange>) -> Option<Number<'_>> {
    let Out::Any(Any::String(_)) = &diff.insert else {
        return None;
    };
    let Any::String(value) = diff.attributes.as_ref()?.get(MARK)? else {
        return None;
    };
    parse(value)
}

fn parse(value: &str) -> Option<Number<'_>> {
    let (clock, tail) = value.split_once(':')?;
    let (client, tail) = tail.split_once(':')?;
    let (first, tail) = tail.split_once(':')?;
    let (len, entry) = tail.split_once(':')?;
    let clock = clock.parse().ok()?;
    let first: u32 = first.parse().ok()?;
    (clock < 1_u128 << 96).then_some(Number {
        entry,
        stamp: (clock, client.parse().ok()?),
        clocks: first..first.checked_add(len.parse().ok()?)?,
    })
}

pub(crate) fn ranges(txn: &impl ReadTxn, story_id: &str) -> BTreeMap<String, Vec<Range<u32>>> {
    let mut ranges = BTreeMap::<_, Vec<_>>::new();
    let Some(story) = crate::story_text(txn, story_id) else {
        return ranges;
    };
    let diffs = story.diff(txn, YChange::identity);
    let (mut base, mut at) = (0, 0);
    let mut marked: Vec<(&str, Range<u32>)> = Vec::new();
    for diff in &diffs {
        let start = at;
        at += crate::out_len(&diff.insert);
        if let Out::YMap(map) = &diff.insert
            && crate::is_pilcrow(map, txn)
        {
            if !marked.is_empty()
                && let Some(id) = crate::map_string(map, txn, PARA_ID)
            {
                for (entry, range) in marked.drain(..) {
                    if entry == id {
                        ranges.entry(id.clone()).or_default().push(range);
                    }
                }
            }
            marked.clear();
            base = at;
            continue;
        }
        if start == base
            && let Out::YMap(map) = &diff.insert
            && crate::map_string(map, txn, crate::KIND_KEY)
                .is_some_and(|kind| crate::segments::is_block_embed(&kind))
        {
            base = at;
        }
        if let Some(number) = number(diff) {
            for index in start..at {
                if number.contains(&story, txn, index) {
                    let offset = index - base;
                    if let Some((id, range)) = marked.last_mut()
                        && *id == number.entry
                        && range.end == offset
                    {
                        range.end += 1;
                    } else {
                        marked.push((number.entry, offset..offset + 1));
                    }
                }
            }
        }
    }
    ranges
}

/// Text runs as authored, joined across internal number boundaries.
pub(crate) fn visible(story: &TextRef, txn: &impl ReadTxn) -> Vec<Diff<YChange>> {
    let mut diffs = story.diff(txn, YChange::identity);
    if !diffs.iter().any(|diff| {
        diff.attributes
            .as_ref()
            .is_some_and(|attrs| attrs.contains_key(MARK))
    }) {
        return diffs;
    }
    for diff in &mut diffs {
        if let Some(attrs) = &mut diff.attributes
            && attrs.remove(MARK).is_some()
            && attrs.is_empty()
        {
            diff.attributes = None;
        }
    }
    diffs.dedup_by(|next, prev| {
        if let (Out::Any(Any::String(left)), Out::Any(Any::String(right))) =
            (&mut prev.insert, &next.insert)
            && prev.attributes == next.attributes
        {
            *left = format!("{left}{right}").into();
            return true;
        }
        false
    });
    diffs
}

#[derive(Default)]
pub(crate) struct State {
    latest: Mutex<u128>,
    pending: History,
}

impl State {
    pub(crate) fn has_marks(&self) -> bool {
        *self.latest.lock().unwrap() != 0
    }

    pub(crate) fn watch(&self, doc: &Doc, marked: Option<bool>) -> Watch {
        if marked != Some(true) && !self.has_marks() {
            return Watch::default();
        }
        Watch::new(doc, marked.unwrap_or(true))
    }

    /// Also remembers stamps hidden by deletes in the same update.
    pub(crate) fn observe_v1(&self, bytes: &[u8]) -> bool {
        let latest = memchr::memmem::find_iter(bytes, MARK.as_bytes())
            .filter(|&at| at > 0 && bytes[at - 1] == MARK.len() as u8)
            .filter_map(|at| crate::update_chunks::v1_string(&bytes[at + MARK.len()..]))
            .filter_map(|json| parse(json.strip_prefix('"')?.strip_suffix('"')?))
            .map(|number| number.stamp.0)
            .max();
        if let Some(clock) = latest {
            let mut seen = self.latest.lock().unwrap();
            *seen = (*seen).max(clock);
        }
        latest.is_some()
    }

    fn stamp(&self, txn: &TransactionMut<'_>) -> Stamp {
        let sum: u128 = txn.state_vector().iter().map(|(_, &n)| u128::from(n)).sum();
        let mut latest = self.latest.lock().unwrap();
        *latest = sum.max(*latest + 1);
        (*latest, txn.doc().client_id().get())
    }

    pub(crate) fn writing(&self) -> bool {
        !self.pending.0.lock().unwrap().is_empty()
    }

    pub(crate) fn capture(&self, history: &History) {
        let entries = self.pending.0.lock().unwrap();
        if !entries.is_empty() {
            history.0.lock().unwrap().clone_from(&entries);
        }
    }
}

type Entries = BTreeMap<String, StoryEntries>;

#[derive(Clone, Default)]
struct StoryEntries {
    text: BTreeSet<String>,
    fields: Vec<Field>,
}

#[derive(Clone)]
struct Field {
    map: yrs::Hook<MapRef>,
    before: [String; 2],
    after: [String; 2],
}

fn set_field(map: &MapRef, txn: &mut TransactionMut<'_>, [display, data]: &[String; 2]) {
    map.insert(txn, "displayText", display.as_str());
    map.insert(txn, "fieldData", data.as_str());
}

#[derive(Default)]
pub(crate) struct History(Mutex<Entries>);

impl History {
    pub(crate) fn is_refresh(&self) -> bool {
        !self.0.lock().unwrap().is_empty()
    }
}

type Callback = Rc<RefCell<dyn FnMut(&[u8], bool)>>;
type Notification = (Callback, Vec<u8>, bool);

struct Delivery {
    callback: Callback,
    updates: Vec<Vec<u8>>,
}

#[derive(Default)]
struct Pending {
    pop: Option<Vec<Delivery>>,
    followups: Option<VecDeque<Notification>>,
}

#[derive(Clone, Default)]
pub(crate) struct Publications(Rc<RefCell<Pending>>);

impl Publications {
    pub(crate) fn hold(&self) -> PublishOnDrop {
        self.0.borrow_mut().pop = Some(Vec::new());
        PublishOnDrop {
            pending: Rc::clone(&self.0),
        }
    }

    pub(crate) fn subscriber(
        self,
        callback: impl FnMut(&[u8], bool) + 'static,
    ) -> impl FnMut(&[u8], bool) + 'static {
        let callback: Callback = Rc::new(RefCell::new(callback));
        let pending = self.0;
        move |update: &[u8], remote| {
            let mut queue = pending.borrow_mut();
            if let Some(deliveries) = &mut queue.pop {
                if let Some(delivery) = deliveries
                    .iter_mut()
                    .find(|delivery| Rc::ptr_eq(&delivery.callback, &callback))
                {
                    delivery.updates.push(update.to_vec());
                } else {
                    deliveries.push(Delivery {
                        callback: Rc::clone(&callback),
                        updates: vec![update.to_vec()],
                    });
                }
                return;
            }
            if let Some(followups) = &mut queue.followups {
                followups.push_back((Rc::clone(&callback), update.to_vec(), remote));
                return;
            }
            drop(queue);
            callback.borrow_mut()(update, remote);
        }
    }
}

/// Publish the pop and its repairs together after all transactions close.
pub(crate) struct PublishOnDrop {
    pending: Rc<RefCell<Pending>>,
}

impl Drop for PublishOnDrop {
    fn drop(&mut self) {
        let mut pending = self.pending.borrow_mut();
        let deliveries = pending.pop.take().unwrap_or_default();
        // A subscriber may itself edit the document while receiving the pop.
        let sending = pending.followups.is_some();
        let queue = pending.followups.get_or_insert_default();
        for Delivery { callback, updates } in deliveries {
            let merged = yrs::merge_updates_v1(updates.iter().map(Vec::as_slice))
                .expect("committed yrs updates are valid");
            queue.push_back((callback, merged, false));
        }
        if sending {
            return;
        }
        while let Some((callback, update, remote)) =
            pending.followups.as_mut().and_then(VecDeque::pop_front)
        {
            drop(pending);
            callback.borrow_mut()(&update, remote);
            pending = self.pending.borrow_mut();
        }
        pending.followups = None;
    }
}

fn current(chunks: &[Chunk], range: &StoryRange) -> Option<String> {
    let mut current = String::new();
    for chunk in chunks.iter().take_while(|c| c.start < range.end) {
        let ChunkKind::Text(text) = &chunk.kind else {
            return None;
        };
        let start = utf16_byte_offset(text, range.start.saturating_sub(chunk.start))?;
        let end = utf16_byte_offset(text, range.end.min(chunk.end()) - chunk.start)?;
        current.push_str(&text[start..end]);
    }
    Some(current)
}

impl EditingDoc {
    /// Replaces text and embedded page numbers in one undo step.
    pub(crate) fn write_page_numbers(&self, numbers: &[(StoryRange, String)]) -> EditResult<usize> {
        let mut sorted: Vec<_> = numbers.iter().collect();
        sorted.sort_unstable_by_key(|&(range, _)| (&range.story, range.start));
        let _watch = self.watch_provenance(crate::provenance::WatchKind::Unpaired);
        let mut txn = self.transact_for(&EditCtx::local("", ""));
        let mut stories = Vec::new();
        for group in sorted.chunk_by(|a, b| a.0.story == b.0.story) {
            let story = crate::story_ref(&txn, &group[0].0.story)?;
            let mut end = 0;
            for (range, value) in group {
                if range.start < end
                    || range.end <= range.start
                    || range.end > story.len(&txn)
                    || value.is_empty()
                    || crate::ops::text::validate_text(value).is_err()
                    || !value.chars().all(crate::ops::text::xml_character)
                {
                    return Err(EditError::InvalidRange {
                        start: range.start,
                        end: range.end,
                    });
                }
                end = range.end;
            }
            stories.push((story, group));
        }
        let had_marks = self.page_numbers.has_marks();
        let mut stamp = None;
        let mut entries = Entries::new();
        let mut count = 0;
        for (story, group) in stories {
            let chunks = snapshot_range(&story, &txn, 0, story.len(&txn));
            let mut saved = StoryEntries::default();
            for (range, value) in group.iter().rev() {
                let at = range.start;
                let i = chunks.partition_point(|c| c.end() <= at);
                let Some(first) = chunks.get(i) else { continue };
                if let ChunkKind::Embed(Some(map)) = &first.kind
                    && range.end == at + 1
                {
                    if let Some((before, after)) = field_update(map, &txn, value) {
                        set_field(map, &mut txn, &after);
                        saved.fields.push(Field {
                            map: yrs::SharedRef::hook(map),
                            before,
                            after,
                        });
                        count += 1;
                    }
                    continue;
                }
                if current(&chunks[i..], range).is_none_or(|old| old == *value) {
                    continue;
                }
                let pilcrow = chunks
                    .iter()
                    .enumerate()
                    .skip(i)
                    .find_map(|(j, chunk)| match &chunk.kind {
                        ChunkKind::Pilcrow(map) => Some((j, map)),
                        _ => None,
                    });
                let Some((end, map)) = pilcrow else { continue };
                let Some(id) = crate::map_string(map, &txn, PARA_ID) else {
                    continue;
                };
                let carry = Carry::from_chunks(&story, &txn, &chunks[..end], map);
                let mut attrs: Attrs = first
                    .attrs
                    .iter()
                    .map(|(key, value)| (Arc::from(key.as_str()), value.clone()))
                    .collect();
                let stamp = *stamp.get_or_insert_with(|| self.page_numbers.stamp(&txn));
                let len = utf16_len(value);
                // Given all formatting of the first digit, yrs inserts inside its format items and
                // adds only the mark, one item before the text: an undo takes no formatting away.
                let next = txn.state_vector().get(&self.doc.client_id()) + 1;
                attrs.insert(Arc::from(MARK), mark(&id, stamp, next, len));
                story.insert_with_attributes(&mut txn, at, value, attrs.clone());
                let first = unit_id(&story, &txn, at).clock;
                if first != next {
                    attrs.insert(Arc::from(MARK), mark(&id, stamp, first, len));
                    story.format(&mut txn, at, len, attrs);
                }
                // With plain text before the number, yrs leaves both format items for redo.
                if had_marks {
                    let clear = Attrs::from([(Arc::from(MARK), Any::Null)]);
                    story.format(&mut txn, at + len, range.end - at, clear);
                }
                remove_units(
                    &mut txn,
                    &story,
                    at + len,
                    range.end - at,
                    &chunks[i..],
                    After::Inserted(len),
                );
                if let Some(carry) = carry {
                    let changes = [
                        Change::Insert { at, len },
                        Change::Remove {
                            from: at + len,
                            to: range.end + len,
                        },
                    ];
                    carry.apply(&mut txn, &changes, &[]);
                }
                saved.text.insert(id);
                count += 1;
            }
            if !saved.text.is_empty() || !saved.fields.is_empty() {
                entries.insert(group[0].0.story.clone(), saved);
            }
        }
        *self.page_numbers.pending.0.lock().unwrap() = entries;
        drop(txn);
        self.page_numbers.pending.0.lock().unwrap().clear();
        Ok(count)
    }
}

#[derive(Default)]
struct Restored {
    entries: Entries,
    stories: BTreeMap<String, StoryChanges>,
}

#[derive(Default)]
struct StoryChanges {
    inserted: Vec<(Range<u32>, Option<String>)>,
    deleted: BTreeSet<u32>,
}

fn discard(story: &TextRef, txn: &mut TransactionMut<'_>, chunks: &[Chunk], at: u32, len: u32) {
    let i = chunks.partition_point(|c| c.end() < at);
    remove_units(txn, story, at, len, &chunks[i..], After::Inserted(0));
}

fn restamp(
    story: &TextRef,
    txn: &mut TransactionMut<'_>,
    chunks: &[Chunk],
    range: Range<u32>,
    entry: &str,
    stamp: Stamp,
) {
    let mut at = range.start;
    while at < range.end {
        let first = unit_id(story, txn, at);
        let chunk = &chunks[chunks.partition_point(|c| c.end() <= at)];
        let end = range.end.min(chunk.end());
        let mut len = 1;
        while at + len < end
            && unit_id(story, txn, at + len) == yrs::ID::new(first.client, first.clock + len)
        {
            len += 1;
        }
        // Without an old mark and with the text's own formatting, the new one goes next to it.
        let mut attrs: Attrs = chunk
            .attrs
            .iter()
            .map(|(key, value)| (Arc::from(key.as_str()), value.clone()))
            .collect();
        attrs.insert(Arc::from(MARK), mark(entry, stamp, first.clock, len));
        let clear = Attrs::from([(Arc::from(MARK), Any::Null)]);
        story.format(txn, at, len, clear);
        story.format(txn, at, len, attrs);
        at += len;
    }
}

#[derive(Clone, Default)]
pub(crate) struct Pop(Arc<Mutex<Restored>>);

impl Pop {
    pub(crate) fn observe(&self, path: Option<&PathSegment>, deltas: &[Delta<Out>]) {
        let Some(PathSegment::Key(key)) = path else {
            return;
        };
        let mut restored = self.0.lock().unwrap();
        let changes = restored.stories.entry(key.to_string()).or_default();
        let mut at = 0;
        for delta in deltas {
            match delta {
                Delta::Retain(len, _) => at += len,
                Delta::Deleted(_) => {
                    changes.deleted.insert(at);
                }
                Delta::Inserted(value, attrs) => {
                    let end = at + crate::out_len(value);
                    if matches!(value, Out::Any(Any::String(_))) {
                        let entry = match attrs.as_ref().and_then(|a| a.get(MARK)) {
                            Some(Any::String(value)) => parse(value).map(|n| n.entry.to_owned()),
                            _ => None,
                        };
                        changes.inserted.push((at..end, entry));
                    }
                    at = end;
                }
            }
        }
    }

    pub(crate) fn popped(&self, history: &History) {
        self.0.lock().unwrap().entries = history.0.lock().unwrap().clone();
    }

    pub(crate) fn carry(&self, history: &History) {
        let entries = &mut self.0.lock().unwrap().entries;
        *history.0.lock().unwrap() = std::mem::take(entries);
    }

    pub(crate) fn finish(
        &self,
        txn: &mut TransactionMut<'_>,
        state: &State,
        undoing: bool,
    ) -> bool {
        let restored = self.0.lock().unwrap();
        let mut stamp = None;
        for (key, entries) in &restored.entries {
            let Some(story) = crate::story_text(txn, key) else {
                continue;
            };
            for field in &entries.fields {
                if let Some(map) = field.map.get(txn)
                    && !(map.contains_key(txn, "displayText") && map.contains_key(txn, "fieldData"))
                {
                    set_field(
                        &map,
                        txn,
                        if undoing { &field.before } else { &field.after },
                    );
                }
            }
            let Some(changes) = restored.stories.get(key) else {
                continue;
            };
            let bounds = crate::op::para_bounds(&story, txn);
            let mut chunks = None;
            for span in changes.inserted.chunk_by(|a, b| a.0.end == b.0.start).rev() {
                let start = span[0].0.start;
                let slot = bounds.partition_point(|para| para.pilcrow < start);
                let Some(para) = bounds
                    .get(slot)
                    .filter(|p| entries.text.contains(&p.para_id))
                else {
                    continue;
                };
                let chunks: &[Chunk] =
                    chunks.get_or_insert_with(|| snapshot_range(&story, txn, 0, story.len(txn)));
                let mut deleted = changes.deleted.range(para.start..=para.pilcrow);
                if deleted.next().is_none() {
                    let len = span.last().unwrap().0.end - start;
                    discard(&story, txn, chunks, start, len);
                    continue;
                }
                let stamp = *stamp.get_or_insert_with(|| state.stamp(txn));
                let marked = span
                    .iter()
                    .any(|(_, id)| id.as_ref() == Some(&para.para_id));
                for (range, id) in span {
                    if !marked || id.as_ref() == Some(&para.para_id) {
                        restamp(&story, txn, chunks, range.clone(), &para.para_id, stamp);
                    }
                }
            }
        }
        undoing
            || restored.entries.is_empty()
            || restored.entries.values().any(|e| !e.fields.is_empty())
            || restored.stories.values().any(|s| !s.deleted.is_empty())
    }
}

#[derive(Default)]
pub(crate) struct Watch {
    stories: Option<Arc<Mutex<BTreeSet<String>>>>,
    subscription: Option<Subscription>,
}

impl Watch {
    fn new(doc: &Doc, marked: bool) -> Self {
        let txn = doc.transact();
        let root = txn.get_map(STORIES).unwrap();
        let prefilled = marked || txn.store().pending_update().is_some();
        let stories = Arc::new(Mutex::new(BTreeSet::new()));
        let touched = Arc::clone(&stories);
        let subscription = root.observe_deep(move |txn, events| {
            for event in events.iter() {
                match event {
                    Event::Text(text) => {
                        if text.delta(txn).iter().any(|change| {
                            matches!(change,
                                Delta::Inserted(Out::Any(Any::String(_)), Some(attrs))
                                | Delta::Retain(_, Some(attrs))
                                if matches!(attrs.get(MARK), Some(Any::String(_))))
                        }) && let Some(PathSegment::Key(key)) = event.path().front()
                        {
                            touched.lock().unwrap().insert(key.to_string());
                        }
                    }
                    // Prefilled story branches arrive without text events.
                    Event::Map(map) if prefilled => {
                        for (key, change) in map.keys(txn) {
                            if matches!(
                                change,
                                EntryChange::Inserted(Out::YText(_))
                                    | EntryChange::Updated(_, Out::YText(_))
                            ) && event.path().is_empty()
                            {
                                touched.lock().unwrap().insert(key.to_string());
                            }
                        }
                    }
                    _ => {}
                }
            }
        });
        Self {
            stories: Some(stories),
            subscription: Some(subscription),
        }
    }

    pub(crate) fn repair(self, doc: &Doc, state: &State) {
        drop(self.subscription);
        let Some(stories) = self.stories else {
            return;
        };
        let stories = stories.lock().unwrap();
        if stories.is_empty() {
            return;
        }
        let mut txn = doc.transact_mut_with("system");
        for key in stories.iter() {
            if let Some(story) = crate::story_text(&txn, key) {
                repair(&story, &mut txn, state);
            }
        }
    }
}

#[cfg(test)]
thread_local! {
    static SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn repair(story: &TextRef, txn: &mut TransactionMut<'_>, state: &State) {
    #[cfg(test)]
    SCANS.with(|count| count.set(count.get() + 1));
    let diffs = story.diff(txn, YChange::identity);
    let mut removals = Vec::new();
    let mut at = 0;
    let mut latest = state.latest.lock().unwrap();
    for paragraph in diffs.split_inclusive(
        |diff| matches!(&diff.insert, Out::YMap(map) if crate::is_pilcrow(map, txn)),
    ) {
        let mut chunks = Vec::new();
        for diff in paragraph {
            let end = at + crate::out_len(&diff.insert);
            if let Some(number) = number(diff) {
                *latest = (*latest).max(number.stamp.0);
                chunks.push((at..end, number));
            }
            at = end;
        }
        if chunks.len() < 2 {
            continue;
        }
        let mut winners = BTreeMap::new();
        let mut units = Vec::new();
        for (range, number) in chunks {
            for index in range {
                if number.contains(story, txn, index) {
                    let winner = winners.entry(number.entry).or_insert(number.stamp);
                    *winner = number.stamp.max(*winner);
                    units.push((index, number.entry, number.stamp));
                }
            }
        }
        for (index, id, stamp) in units {
            if stamp < winners[id] {
                removals.push(index);
            }
        }
    }
    drop(latest);
    if removals.is_empty() {
        return;
    }
    let chunks = snapshot_range(story, txn, 0, story.len(txn));
    for range in removals.chunk_by(|a, b| a + 1 == *b).rev() {
        discard(story, txn, &chunks, range[0], range.len() as u32);
    }
}

#[cfg(test)]
mod tests;
