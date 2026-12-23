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

fn mark(entry: &str, (clock, client): Stamp) -> Any {
    Any::from(format!("{clock}:{client}:{entry}"))
}

pub(crate) fn number(diff: &Diff<YChange>) -> Option<(&str, Stamp)> {
    let Out::Any(Any::String(_)) = &diff.insert else {
        return None;
    };
    let Any::String(value) = diff.attributes.as_ref()?.get(MARK)? else {
        return None;
    };
    parse(value)
}

fn parse(value: &str) -> Option<(&str, Stamp)> {
    let (clock, tail) = value.split_once(':')?;
    let (client, entry) = tail.split_once(':')?;
    let clock = clock.parse().ok()?;
    (clock < 1_u128 << 96).then_some((entry, (clock, client.parse().ok()?)))
}

pub(crate) fn ranges(txn: &impl ReadTxn, story_id: &str) -> BTreeMap<String, Vec<Range<u32>>> {
    let mut ranges = BTreeMap::<_, Vec<_>>::new();
    let Some(story) = crate::story_text(txn, story_id) else {
        return ranges;
    };
    let diffs = story.diff(txn, YChange::identity);
    let mut at = 0;
    let mut marked = Vec::new();
    for diff in &diffs {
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
            at = 0;
            continue;
        }
        if at == 0
            && let Out::YMap(map) = &diff.insert
            && crate::map_string(map, txn, crate::KIND_KEY)
                .is_some_and(|kind| crate::segments::is_block_embed(&kind))
        {
            continue;
        }
        let end = at + crate::out_len(&diff.insert);
        if let Some((entry, _)) = number(diff) {
            marked.push((entry, at..end));
        }
        at = end;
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
            .map(|(_, (clock, _))| clock)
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
                attrs.insert(Arc::from(MARK), mark(&id, stamp));
                // With plain text before the number, yrs leaves both format items for redo.
                if had_marks {
                    let clear = Attrs::from([(Arc::from(MARK), Any::Null)]);
                    story.format(&mut txn, at, range.end - at, clear);
                }
                let around = &chunks[i.saturating_sub(1)..];
                remove_units(&mut txn, &story, at, range.end - at, around, After::Known);
                story.insert_with_attributes(&mut txn, at, value, attrs);
                if let Some(carry) = carry {
                    // Insert first for offsets so an end just after the number stays after it.
                    let len = utf16_len(value);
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
                            Some(Any::String(value)) => parse(value).map(|(id, _)| id.to_owned()),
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

    pub(crate) fn finish(&self, txn: &mut TransactionMut<'_>, state: &State, undoing: bool) {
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
            for span in changes.inserted.chunk_by(|a, b| a.0.end == b.0.start).rev() {
                let start = span[0].0.start;
                let slot = bounds.partition_point(|para| para.pilcrow < start);
                let Some(para) = bounds
                    .get(slot)
                    .filter(|p| entries.text.contains(&p.para_id))
                else {
                    continue;
                };
                let mut deleted = changes.deleted.range(para.start..=para.pilcrow);
                if deleted.next().is_none() {
                    story.remove_range(txn, start, span.last().unwrap().0.end - start);
                    continue;
                }
                let stamp = *stamp.get_or_insert_with(|| state.stamp(txn));
                let attrs = Attrs::from([(Arc::from(MARK), mark(&para.para_id, stamp))]);
                let marked = span
                    .iter()
                    .any(|(_, id)| id.as_ref() == Some(&para.para_id));
                for (range, id) in span {
                    if !marked || id.as_ref() == Some(&para.para_id) {
                        story.format(txn, range.start, range.end - range.start, attrs.clone());
                    }
                }
            }
        }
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
            if let Some((id, stamp)) = number(diff) {
                *latest = (*latest).max(stamp.0);
                chunks.push((at..end, id, stamp));
            }
            at = end;
        }
        if chunks.len() < 2 {
            continue;
        }
        let mut winners = BTreeMap::new();
        let mut units = Vec::new();
        for (range, id, stamp) in chunks {
            for index in range {
                if crate::sticky_index(story, txn, index, yrs::Assoc::After)
                    .and_then(|position| position.id().copied())
                    .is_some_and(|item| item.client.get() == stamp.1)
                {
                    let winner = winners.entry(id).or_insert(stamp);
                    *winner = stamp.max(*winner);
                    units.push((index, id, stamp));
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
    for range in removals.chunk_by(|a, b| a + 1 == *b).rev() {
        story.remove_range(txn, range[0], range.len() as u32);
    }
}

#[cfg(test)]
mod tests;
