use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::ops::Range;
use std::rc::Rc;
use std::sync::{Arc, Mutex};

use yrs::types::text::{Diff, YChange};
use yrs::types::{Attrs, DeepObservable, Delta, EntryChange, Event, PathSegment};
use yrs::{Any, Doc, Out, ReadTxn, Subscription, Text, TextRef, Transact, TransactionMut};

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
    pub(crate) fn watch(&self, doc: &Doc, marked: Option<bool>) -> Watch {
        if marked != Some(true) && *self.latest.lock().unwrap() == 0 {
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

    fn stamp(&self, txn: &TransactionMut<'_>, client: u64) -> Stamp {
        let sum: u128 = txn.state_vector().iter().map(|(_, &n)| u128::from(n)).sum();
        let mut latest = self.latest.lock().unwrap();
        *latest = sum.max(*latest + 1);
        (*latest, client)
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

type Entries = BTreeMap<String, BTreeSet<String>>;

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

struct Change<'a> {
    story: TextRef,
    range: &'a StoryRange,
    id: String,
    value: &'a str,
    attrs: Attrs,
    field: Option<(yrs::MapRef, String)>,
}

fn format_mark(story: &TextRef, txn: &mut TransactionMut<'_>, range: Range<u32>, value: Any) {
    let attrs = Attrs::from([(Arc::from(MARK), value)]);
    story.format(txn, range.start, range.end - range.start, attrs);
}

fn resolve<'a>(
    story: TextRef,
    txn: &impl ReadTxn,
    range: &'a StoryRange,
    value: &'a str,
) -> Option<Change<'a>> {
    let mut at = 0;
    let mut current = String::new();
    let mut first = None;
    let mut field = None;
    for diff in story.diff(txn, YChange::identity) {
        let end = at + crate::out_len(&diff.insert);
        if at < range.end && end > range.start {
            if let Out::YMap(map) = &diff.insert
                && at == range.start
                && end == range.end
            {
                let data = crate::page_references::field_update(map, txn, value)?;
                field = Some((map.clone(), data));
                first = Some(Attrs::new());
                at = end;
                continue;
            }
            let Out::Any(Any::String(text)) = &diff.insert else {
                return None;
            };
            let start = crate::segments::utf16_byte_offset(text, range.start.saturating_sub(at))?;
            let stop = crate::segments::utf16_byte_offset(text, range.end.min(end) - at)?;
            current.push_str(&text[start..stop]);
            first.get_or_insert_with(|| diff.attributes.as_deref().cloned().unwrap_or_default());
        } else if at >= range.end
            && let Out::YMap(map) = &diff.insert
            && crate::is_pilcrow(map, txn)
        {
            if current == value {
                return None;
            }
            return Some(Change {
                story,
                range,
                id: crate::map_string(map, txn, PARA_ID)?,
                value,
                attrs: first?,
                field,
            });
        }
        at = end;
    }
    None
}

impl EditingDoc {
    /// Replaces text and embedded page numbers in one undo step.
    pub(crate) fn write_page_numbers(&self, numbers: &[(StoryRange, String)]) -> EditResult<usize> {
        let txn = self.doc.transact();
        let mut changes = Vec::new();
        let mut ends = BTreeMap::new();
        let mut sorted: Vec<_> = numbers.iter().collect();
        sorted.sort_by_key(|(range, _)| range.start);
        for (range, value) in sorted {
            let story = crate::story_ref(&txn, &range.story)?;
            let previous = ends.entry(&range.story).or_insert(0);
            if range.start < *previous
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
            *previous = range.end;
            changes.extend(resolve(story, &txn, range, value));
        }
        drop(txn);
        if changes.is_empty() {
            return Ok(0);
        }
        let _watch = self.watch_provenance(crate::provenance::WatchKind::Unpaired);
        let count = changes.len();
        self.replace_page_numbers(changes);
        Ok(count)
    }

    fn replace_page_numbers(&self, changes: Vec<Change<'_>>) {
        let mut txn = self.transact_for(&EditCtx::local("", ""));
        for change in changes.iter().rev().filter(|change| change.field.is_none()) {
            crate::ops::remove_units(
                &mut txn,
                &change.story,
                change.range.start,
                change.range.end - change.range.start,
                &[],
                crate::ops::After::Changed,
            );
        }
        let stamp = self.page_numbers.stamp(&txn, self.client_id());
        let mut shifts = BTreeMap::new();
        let mut entries = Entries::new();
        for change in changes {
            let range = change.range;
            entries
                .entry(range.story.clone())
                .or_default()
                .insert(change.id.clone());
            if let Some((field, data)) = change.field {
                use yrs::Map;
                field.insert(&mut txn, "displayText", change.value);
                field.insert(&mut txn, "fieldData", data);
                continue;
            }
            let shift = shifts.entry(&range.story).or_insert(0_i64);
            let at = (i64::from(range.start) + *shift) as u32;
            let mut attrs = change.attrs;
            attrs.insert(Arc::from(MARK), mark(&change.id, stamp));
            change
                .story
                .insert_with_attributes(&mut txn, at, change.value, attrs);
            *shift = i64::from(at + crate::ops::utf16_len(change.value)) - i64::from(range.end);
        }
        *self.page_numbers.pending.0.lock().unwrap() = entries;
        drop(txn);
        self.page_numbers.pending.0.lock().unwrap().clear();
    }
}

#[derive(Default)]
struct Restored {
    entries: Entries,
    stories: BTreeMap<String, StoryChanges>,
}

#[derive(Default)]
struct StoryChanges {
    inserted: Vec<Range<u32>>,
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
                Delta::Inserted(value, _) => {
                    let end = at + crate::out_len(value);
                    if matches!(value, Out::Any(Any::String(_))) {
                        changes.inserted.push(at..end);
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

    pub(crate) fn finish(&self, txn: &mut TransactionMut<'_>, state: &State) {
        let restored = self.0.lock().unwrap();
        let mut keep = Vec::new();
        for (key, changes) in &restored.stories {
            if changes.inserted.is_empty() {
                continue;
            }
            let Some(ids) = restored.entries.get(key) else {
                continue;
            };
            let Some(story) = crate::story_text(txn, key) else {
                continue;
            };
            let bounds = crate::op::para_bounds(&story, txn);
            let mut removed = 0;
            for span in &changes.inserted {
                let slot = bounds.partition_point(|para| para.pilcrow < span.start);
                let Some(para) = bounds.get(slot).filter(|para| ids.contains(&para.para_id)) else {
                    continue;
                };
                let range = span.start - removed..span.end - removed;
                // A delete can fall on either edge of the restored number, including the pilcrow.
                let mut deleted = changes.deleted.range(para.start..=para.pilcrow);
                if deleted.next().is_some() {
                    keep.push((story.clone(), range, para.para_id.clone()));
                } else {
                    let len = range.end - range.start;
                    story.remove_range(txn, range.start, len);
                    removed += len;
                }
            }
        }
        if !keep.is_empty() {
            let stamp = state.stamp(txn, txn.doc().client_id().get());
            for (story, span, id) in keep {
                format_mark(&story, txn, span, mark(&id, stamp));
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

fn typed<'a>(
    mut adjacent: impl Iterator<Item = &'a Diff<YChange>>,
    id: &str,
    before: bool,
) -> bool {
    let Some(first) = adjacent.next().filter(|diff| number(diff).is_none()) else {
        return false;
    };
    let Out::Any(Any::String(text)) = &first.insert else {
        return false;
    };
    let edge = if before {
        text.chars().next_back()
    } else {
        text.chars().next()
    };
    edge.is_some_and(char::is_alphanumeric)
        || adjacent
            .take_while(|diff| matches!(diff.insert, Out::Any(Any::String(_))))
            .find_map(number)
            .is_some_and(|(other, _)| other == id)
}

// Formatting a restored range can also cover a concurrent insertion inside it.
fn owns(story: &TextRef, txn: &impl ReadTxn, mut range: Range<u32>, writer: u64) -> bool {
    range.all(|at| {
        crate::sticky_index(story, txn, at, yrs::Assoc::After)
            .and_then(|position| position.id().copied())
            .is_some_and(|id| id.client.get() == writer)
    })
}

fn repair(story: &TextRef, txn: &mut TransactionMut<'_>, state: &State) {
    #[cfg(test)]
    SCANS.with(|count| count.set(count.get() + 1));
    let diffs = story.diff(txn, YChange::identity);
    let mut removals = Vec::new();
    let mut at = 0;
    let mut i = 0;
    let mut latest = state.latest.lock().unwrap();
    while i < diffs.len() {
        let Some((id, mut winner)) = number(&diffs[i]) else {
            at += crate::out_len(&diffs[i].insert);
            i += 1;
            continue;
        };
        let start = i;
        while let Some((entry, stamp)) = diffs.get(i).and_then(number) {
            if entry != id {
                break;
            }
            winner = winner.max(stamp);
            i += 1;
        }
        *latest = (*latest).max(winner.0);
        let mut skip = i == start + 1
            || typed(diffs[..start].iter().rev(), id, true)
            || typed(diffs[i..].iter(), id, false);
        let previous = removals.len();
        for diff in &diffs[start..i] {
            let len = crate::out_len(&diff.insert);
            let (_, stamp) = number(diff).unwrap();
            if !skip {
                if !owns(story, txn, at..at + len, stamp.1) {
                    skip = true;
                    removals.truncate(previous);
                } else if stamp != winner {
                    removals.push((at, len));
                }
            }
            at += len;
        }
    }
    drop(latest);
    for (at, len) in removals.into_iter().rev() {
        story.remove_range(txn, at, len);
    }
}

#[cfg(test)]
mod tests;
