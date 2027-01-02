//! Local-origin undo management.
//!
//! One manager per session, scoped on the stories root, so every story — body, headers, footers,
//! notes and table cells — shares one ordered history. yrs gates `SystemClock`,
//! `Options::default()` and `UndoManager::new` off `wasm32-unknown-unknown`, so the manager is
//! built from explicit `Options` around an injectable [`Clock`]: native code reads the system
//! clock and the wasm host injects `Date.now`.

use std::cell::{Cell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::sync::{Arc, Mutex, Weak};

use yrs::sync::time::Clock;
use yrs::types::text::YChange;
use yrs::types::{DeepObservable, Delta, EntryChange, Event, Events, PathSegment};
use yrs::updates::decoder::Decode;
use yrs::{
    Any, Assoc, BranchID, Doc, ID, IdSet, Map, MapRef, Origin, Out, ReadTxn, Snapshot, StateVector,
    StickyIndex, Subscription, Text, TextRef, Transact, TransactionMut,
};

use crate::identity::{IdentityRepair, IdentityWatch};
use crate::page_numbers::{Fields, restore_deleted};
use crate::sticky_positions::{sticky_index, sticky_offset};
use crate::{COMMENTS, EditingDoc, STORIES};

/// Undo capture window.
pub const UNDO_CAPTURE_TIMEOUT_MS: u64 = 500;

/// Target undo depth; yrs exposes no stack-trim API.
pub const UNDO_DEPTH: usize = 100;

type AnchorBoundaries = [IdSet; 2];
type StoryVisibility = Vec<(String, bool)>;

#[derive(Default)]
struct AnchorHistory(
    Arc<Mutex<AnchorBoundaries>>,
    Arc<Mutex<StoryVisibility>>,
    Arc<Mutex<Option<HashSet<String>>>>,
    Fields,
    Mutex<Written>,
);

/// What the transactions of a history step have inserted and deleted, and the comments they moved.
#[derive(Default)]
struct Written {
    inserted: IdSet,
    deleted: IdSet,
    moved: HashSet<String>,
}

impl Written {
    fn note(&mut self, txn: &TransactionMut<'_>) {
        self.inserted.merge_with(txn.insert_set().clone());
        self.deleted.merge_with(txn.delete_set().clone());
    }
}

#[derive(Default)]
struct AnchorState {
    current: AnchorBoundaries,
    pending: AnchorBoundaries,
    latest: Weak<Mutex<AnchorBoundaries>>,
    removed_before: HashSet<String>,
    /// The state a transaction began at, and the comments whose ranges it replaced.
    moved: (StateVector, HashSet<String>),
}

/// Policy for grouping tracked local transactions.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum UndoCaptureMode {
    #[default]
    Auto,
    Manual,
}

struct CaptureClock {
    source: Arc<dyn Clock>,
    /// The fields of the page number update being written.
    update: Arc<Fields>,
    state: Mutex<CaptureClockState>,
}

#[cfg(test)]
thread_local! {
    static LINE_ENDS_FOUND: Cell<usize> = const { Cell::new(0) };
}

struct CaptureClockState {
    mode: UndoCaptureMode,
    ticks: u64,
    last_source: u64,
    input: Option<(u64, u64)>,
    last_input: Option<u64>,
    after_update: bool,
    /// The line ends whose settings the open step has overwritten.
    rewritten: BTreeSet<ID>,
    /// Those the transaction being written overwrites.
    rewriting: Vec<ID>,
    /// What the open step and the transaction being written have inserted.
    made: IdSet,
    making: IdSet,
    /// What somebody else has written on line ends that the open step has made.
    theirs: BTreeSet<(ID, Arc<str>)>,
    /// Whether the transaction being written begins a step.
    parts: bool,
}

impl CaptureClock {
    fn new(source: Arc<dyn Clock>, update: Arc<Fields>) -> Self {
        Self {
            state: Mutex::new(CaptureClockState {
                mode: UndoCaptureMode::Auto,
                ticks: 1,
                last_source: source.now(),
                input: None,
                last_input: None,
                after_update: false,
                rewritten: BTreeSet::new(),
                rewriting: Vec::new(),
                made: IdSet::new(),
                making: IdSet::new(),
                theirs: BTreeSet::new(),
                parts: false,
            }),
            source,
            update,
        }
    }

    fn mode(&self) -> UndoCaptureMode {
        self.state.lock().unwrap().mode
    }

    fn set_mode(&self, mode: UndoCaptureMode) {
        self.state.lock().unwrap().mode = mode;
    }

    fn set_input_time(&self, span: Option<(u64, u64)>) {
        self.state.lock().unwrap().input = span.map(|(first, last)| (first, first.max(last)));
    }

    /// Reads which line ends an own transaction overwrites, and whether it takes one the open step has
    /// overwritten or writes over what somebody else has written on one the open step has made. One that
    /// somebody else takes is only forgotten: Undo does not bring it back.
    fn note_line_ends(&self, own: bool, txn: &TransactionMut<'_>, events: &Events<'_>) {
        let mut state = self.state.lock().unwrap();
        if state.mode == UndoCaptureMode::Manual {
            return;
        }
        let (mut taken, mut gone) = (Vec::new(), Vec::new());
        let none: Arc<str> = Arc::from("");
        for (client, ranges) in txn.delete_set().iter() {
            for range in ranges.iter() {
                let ids = ID::new(*client, range.start)..ID::new(*client, range.end);
                let theirs = (ids.start, none.clone())..(ids.end, none.clone());
                gone.extend(state.theirs.range(theirs).cloned());
                taken.extend(state.rewritten.range(ids).copied());
            }
        }
        #[cfg(test)]
        LINE_ENDS_FOUND.with(|found| found.set(found.get() + taken.len()));
        state.parts = own && !taken.is_empty();
        for end in taken {
            state.rewritten.remove(&end);
        }
        if own {
            let written = written_line_ends(txn, events, true);
            state.parts |= written.iter().any(|written| state.theirs.contains(written));
            state.rewriting = written.into_iter().map(|(end, _)| end).collect();
            state.making = txn.insert_set().clone();
        } else if !state.made.is_empty() {
            let mut written = written_line_ends(txn, events, false);
            written.retain(|(end, _)| state.made.contains(end) && !txn.delete_set().contains(end));
            state.theirs.extend(written);
        }
        for written in gone {
            state.theirs.remove(&written);
        }
    }

    fn forget_line_ends(&self) {
        let mut state = self.state.lock().unwrap();
        state.rewritten.clear();
        state.theirs.clear();
        state.made = IdSet::new();
    }
}

/// What `events` write on line ends, or only what they overwrite there.
fn written_line_ends(
    txn: &TransactionMut<'_>,
    events: &Events<'_>,
    over: bool,
) -> Vec<(ID, Arc<str>)> {
    let mut written = Vec::new();
    for event in events.iter() {
        let Event::Map(event) = event else { continue };
        if !crate::is_pilcrow(event.target(), txn) {
            continue;
        }
        let BranchID::Nested(end) = event.target().as_ref().id() else {
            continue;
        };
        for (key, change) in event.keys(txn) {
            if !over || !matches!(change, EntryChange::Inserted(_)) {
                written.push((end, key.clone()));
            }
        }
    }
    written
}

impl Clock for CaptureClock {
    fn now(&self) -> u64 {
        let mut state = self.state.lock().unwrap();
        let now = self.source.now();
        // Yrs has no runtime timeout setter; its clock controls capture policy.
        let update = !self.update.is_empty();
        let parts = std::mem::take(&mut state.parts);
        let elapsed = match state.mode {
            // A page number update is a step of its own.
            _ if update || state.after_update => UNDO_CAPTURE_TIMEOUT_MS + 1,
            // Undoing both in one step brings the line end back without its settings for the others.
            UndoCaptureMode::Auto if parts => UNDO_CAPTURE_TIMEOUT_MS + 1,
            UndoCaptureMode::Auto => match (state.input, state.last_input) {
                (Some((first, _)), Some(previous)) => first.saturating_sub(previous),
                _ => now.saturating_sub(state.last_source),
            },
            UndoCaptureMode::Manual => 0,
        };
        state.after_update = update;
        state.last_source = now;
        state.last_input = state.input.map(|(_, last)| last);
        state.ticks = state.ticks.saturating_add(elapsed);
        if elapsed >= UNDO_CAPTURE_TIMEOUT_MS {
            state.rewritten.clear();
            state.theirs.clear();
            state.made = IdSet::new();
        }
        let making = std::mem::take(&mut state.making);
        state.made.merge_with(making);
        let rewriting = std::mem::take(&mut state.rewriting);
        state.rewritten.extend(rewriting);
        state.ticks
    }
}

/// Stands in for the method of [`Doc`] with this name, which only this workspace's version of yrs
/// has. The registry's version drops the offset inside an item while it follows redone links: there
/// snapshot splitting preserves it, without authoring document changes.
#[allow(dead_code)]
trait KeepsRedoneOffsets {
    fn keeps_redone_offsets(&self) -> bool {
        false
    }
}

impl KeepsRedoneOffsets for Doc {}

/// The contract-shaped undo surface over yrs [`yrs::undo::UndoManager`].
pub struct DocUndoManager {
    inner: yrs::undo::UndoManager<AnchorHistory>,
    changed_stories: Arc<Mutex<Vec<String>>>,
    _popped: Subscription,
    doc: Doc,
    identities: IdentityRepair,
    provenance: Arc<Mutex<crate::provenance::Provenance>>,
    anchor_state: Arc<Mutex<AnchorState>>,
    /// The ids of what undo and redo have brought back so far, before it had others.
    renewed: Arc<Mutex<IdSet>>,
    _anchors: [Subscription; 2],
    _removals: Subscription,
    _history: [Subscription; 2],
    _line_ends: Subscription,
    clock: Arc<CaptureClock>,
}

/// System clock on native targets. `wasm32-unknown-unknown` has no ambient clock, so the fallback
/// advances a counter by a full capture window per reading: every transaction is its own step.
pub(crate) fn default_clock() -> Arc<dyn Clock> {
    #[cfg(not(all(target_family = "wasm", target_os = "unknown")))]
    {
        Arc::new(|| {
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .map(|elapsed| elapsed.as_millis() as u64)
                .unwrap_or_default()
        })
    }
    #[cfg(all(target_family = "wasm", target_os = "unknown"))]
    {
        use std::sync::atomic::{AtomicU64, Ordering};
        let ticks = AtomicU64::new(0);
        Arc::new(move || ticks.fetch_add(UNDO_CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed))
    }
}

impl EditingDoc {
    /// Local-origin undo manager over every story, on the default clock. The replica keeps
    /// deleted content from then on.
    pub fn undo_manager(&self) -> DocUndoManager {
        DocUndoManager::new(self, default_clock())
    }
}

impl DocUndoManager {
    /// Tracks the local client id only, so agent, remote and system transactions (string
    /// origins) never enter the history; groups edits within [`UNDO_CAPTURE_TIMEOUT_MS`].
    fn new(doc: &EditingDoc, clock: Arc<dyn Clock>) -> Self {
        doc.keep_deleted();
        let clock = Arc::new(CaptureClock::new(clock, Arc::clone(&doc.page_numbers)));
        let options = yrs::undo::Options {
            capture_timeout_millis: UNDO_CAPTURE_TIMEOUT_MS,
            tracked_origins: HashSet::from([Origin::from(doc.client_id())]),
            capture_transaction: None,
            timestamp: clock.clone(),
            init_undo_stack: Vec::new(),
            init_redo_stack: Vec::new(),
        };
        let mut inner = yrs::undo::UndoManager::<AnchorHistory>::with_options(options);
        let root = stories_root(&doc.yrs_doc().transact());
        inner.expand_scope(doc.yrs_doc(), &root);
        let line_ends = {
            let clock = Arc::clone(&clock);
            let own = Origin::from(doc.client_id());
            root.observe_deep(move |txn, events| {
                clock.note_line_ends(txn.origin() == Some(&own), txn, events);
            })
        };
        let removed = doc
            .yrs_doc()
            .transact()
            .get_map(crate::REMOVED_STORIES)
            .expect("removed stories root is declared");
        inner.expand_scope(doc.yrs_doc(), &removed);
        let removal_root = removed.clone();
        let comments = doc
            .yrs_doc()
            .transact()
            .get_map(COMMENTS)
            .expect("comments root is declared");
        inner.expand_scope(doc.yrs_doc(), &comments);
        let parts = doc
            .yrs_doc()
            .transact()
            .get_map(crate::part_metadata::PART_METADATA)
            .expect("part metadata root is declared");
        inner.expand_scope(doc.yrs_doc(), &parts);
        let properties = doc
            .yrs_doc()
            .transact()
            .get_map(crate::document_properties::DOCUMENT_PROPERTIES)
            .expect("document properties root is declared");
        inner.expand_scope(doc.yrs_doc(), &properties);
        let languages = doc
            .yrs_doc()
            .transact()
            .get_map(crate::style_languages::STYLE_LANGUAGES)
            .expect("style languages root is declared");
        inner.expand_scope(doc.yrs_doc(), &languages);
        let lists = doc
            .yrs_doc()
            .transact()
            .get_map(crate::list_definitions::LIST_DEFINITIONS)
            .expect("list definitions root is declared");
        inner.expand_scope(doc.yrs_doc(), &lists);
        let margins = doc
            .yrs_doc()
            .transact()
            .get_map(crate::section_margins::SECTION_MARGINS)
            .expect("section margins root is declared");
        inner.expand_scope(doc.yrs_doc(), &margins);
        let anchor_root = comments.clone();
        let anchor_state = Arc::new(Mutex::new(AnchorState {
            current: anchor_boundaries(&doc.doc.transact()),
            ..AnchorState::default()
        }));
        let changed_stories = Arc::new(Mutex::new(Vec::new()));
        let popped = {
            let changed_stories = Arc::clone(&changed_stories);
            let state = Arc::clone(&anchor_state);
            inner.observe_item_popped(move |txn, event| {
                if let Some(latest) = state.lock().unwrap().latest.upgrade() {
                    merge_boundaries(&mut latest.lock().unwrap(), &event.meta().0.lock().unwrap());
                }
                let comments_changed = event.has_changed(&comments)
                    || event.has_changed(&removed)
                    || event.has_changed(&parts)
                    || event.has_changed(&properties)
                    || event.has_changed(&margins);
                let mut changed: Vec<String> = crate::live_stories(&stories_root(txn), txn)
                    .filter_map(|(story, value)| match value {
                        Out::YText(text) if comments_changed || event.has_changed(&text) => {
                            Some(story.to_owned())
                        }
                        _ => None,
                    })
                    .collect();
                changed.sort();
                *lock(&changed_stories) = changed;
            })
        };
        let raw_inlines = doc
            .yrs_doc()
            .transact()
            .get_map(crate::RAW_INLINES)
            .expect("raw inlines root is declared");
        let observe_anchors = |root: &MapRef| {
            let state = Arc::clone(&anchor_state);
            root.observe_deep(move |txn, events| {
                let next = anchor_boundaries(txn);
                let mut state = state.lock().unwrap();
                // Both roots are told of one transaction, in any order.
                let moved = moved_comments(txn, events);
                if state.moved.0 == *txn.before_state() {
                    state.moved.1.extend(moved);
                } else {
                    state.moved = (txn.before_state().clone(), moved);
                }
                if state.current == next {
                    return;
                }
                state.pending = std::mem::replace(&mut state.current, next.clone());
                merge_boundaries(&mut state.pending, &next);
            })
        };
        let anchors = [observe_anchors(&anchor_root), observe_anchors(&raw_inlines)];
        let removals = {
            let state = Arc::clone(&anchor_state);
            let removed = removal_root.clone();
            removal_root.observe_deep(move |txn, events| {
                let mut before: HashSet<_> = removed.keys(txn).map(str::to_owned).collect();
                for event in events.iter() {
                    if let Event::Map(event) = event {
                        for (story, change) in event.keys(txn) {
                            match change {
                                EntryChange::Inserted(_) => {
                                    before.remove(story.as_ref());
                                }
                                EntryChange::Removed(_) | EntryChange::Updated(_, _) => {
                                    before.insert(story.to_string());
                                }
                            }
                        }
                    }
                }
                state.lock().unwrap().removed_before = before;
            })
        };
        let added = {
            let state = Arc::clone(&anchor_state);
            let update = Arc::clone(&clock.update);
            inner.observe_item_added(move |txn, event| {
                event.meta().3.copy(&update);
                event.meta().4.lock().unwrap().note(txn);
                remember_history_boundaries(txn, event, &state);
            })
        };
        let updated = {
            let state = Arc::clone(&anchor_state);
            inner.observe_item_updated(move |txn, event| {
                event.meta().4.lock().unwrap().note(txn);
                remember_history_boundaries(txn, event, &state);
            })
        };
        Self {
            doc: doc.doc.clone(),
            identities: doc.identity_repair(),
            provenance: Arc::clone(&doc.provenance),
            anchor_state,
            renewed: Arc::default(),
            _anchors: anchors,
            _removals: removals,
            _history: [added, updated],
            _line_ends: line_ends,
            clock,
            inner,
            changed_stories,
            _popped: popped,
        }
    }

    pub fn capture_mode(&self) -> UndoCaptureMode {
        self.clock.mode()
    }

    /// Pins the input span used to measure the next capture gap.
    pub fn set_input_time(&self, span: Option<(u64, u64)>) {
        self.clock.set_input_time(span);
    }

    /// Changes capture policy and closes the current group, retaining history.
    pub fn set_capture_mode(&mut self, mode: UndoCaptureMode) {
        if self.capture_mode() != mode {
            self.add_undo_barrier();
            self.clock.set_mode(mode);
        }
    }

    pub fn undo(&mut self) -> bool {
        self.pop(true)
    }

    pub fn redo(&mut self) -> bool {
        self.pop(false)
    }

    fn pop(&mut self, undoing: bool) -> bool {
        lock(&self.changed_stories).clear();
        let tables = Arc::new(Mutex::new(Vec::new()));
        let restored_stories = Arc::new(Mutex::new(HashSet::new()));
        let restored = {
            let tables = Arc::clone(&tables);
            let restored_stories = Arc::clone(&restored_stories);
            stories_root(&self.doc.transact()).observe_deep(move |txn, events| {
                let mut tables = tables.lock().unwrap();
                let mut restored_stories = restored_stories.lock().unwrap();
                let mut keys = None;
                for event in events.iter() {
                    match event {
                        Event::Map(event) if event.keys(txn).contains_key("rows") => {
                            let mut previous = HashSet::new();
                            match &event.keys(txn)["rows"] {
                                EntryChange::Updated(Out::Any(rows), _)
                                | EntryChange::Removed(Out::Any(rows)) => {
                                    collect_row_stories(rows, &mut previous);
                                }
                                _ => {}
                            }
                            let mut current = HashSet::new();
                            if let Some(Out::Any(rows)) = event.target().get(txn, "rows") {
                                collect_row_stories(&rows, &mut current);
                            }
                            for story in current.difference(&previous) {
                                collect_story_tree(
                                    txn,
                                    keys.get_or_insert_with(|| story_keys(txn)),
                                    story,
                                    &mut restored_stories,
                                );
                            }
                            if !tables.contains(event.target()) {
                                tables.push(event.target().clone());
                            }
                        }
                        Event::Text(event) => {
                            for delta in event.delta(txn) {
                                if let Delta::Inserted(Out::YMap(map), _) = delta {
                                    collect_table_stories(
                                        txn,
                                        keys.get_or_insert_with(|| story_keys(txn)),
                                        map,
                                        &mut restored_stories,
                                    );
                                    if !tables.contains(map) {
                                        tables.push(map.clone());
                                    }
                                }
                            }
                        }
                        _ => {}
                    }
                }
            })
        };
        let visibility = Arc::new(Mutex::new(Vec::new()));
        let protected_stories = Arc::new(Mutex::new(None));
        let update = Arc::new(Fields::default());
        let popped = {
            let update = Arc::clone(&update);
            let visibility = Arc::clone(&visibility);
            let protected_stories = Arc::clone(&protected_stories);
            let renewed = Arc::clone(&self.renewed);
            self.inner.observe_item_popped(move |_, event| {
                update.copy(&event.meta().3);
                {
                    let written = event.meta().4.lock().unwrap();
                    let brought_back = written.deleted.diff(&written.inserted);
                    renewed.lock().unwrap().merge_with(brought_back);
                }
                *visibility.lock().unwrap() = event.meta().1.lock().unwrap().clone();
                *protected_stories.lock().unwrap() = event.meta().2.lock().unwrap().clone();
            })
        };
        let identities = IdentityWatch::new(&self.doc);
        let provenance = crate::provenance::Watch::new(
            &self.doc,
            &self.provenance,
            crate::provenance::WatchKind::History,
        );
        let applied = if undoing {
            self.inner.undo_blocking()
        } else {
            self.inner.redo_blocking()
        };
        drop((restored, popped, provenance));
        if applied {
            self.clock.forget_line_ends();
            let mut txn = self.doc.transact_mut_with("system");
            update.restore(&mut txn, undoing);
            let removed = txn
                .get_map(crate::REMOVED_STORIES)
                .expect("removed stories root is declared");
            let tables = tables.lock().unwrap();
            restore_deleted(&tables, &mut txn);
            let live_tables: Vec<_> = if tables.is_empty() {
                Vec::new()
            } else {
                crate::live_stories(&stories_root(&txn), &txn)
                    .filter_map(|(_, value)| match value {
                        Out::YText(text) => Some(text),
                        _ => None,
                    })
                    .flat_map(|text| text.diff(&txn, YChange::identity))
                    .filter_map(|diff| match diff.insert {
                        Out::YMap(map) => Some(map),
                        _ => None,
                    })
                    .collect()
            };
            let mut cells = HashSet::new();
            let keys = if tables.is_empty() {
                Vec::new()
            } else {
                story_keys(&txn)
            };
            for table in tables.iter() {
                if live_tables.contains(table) {
                    collect_table_stories(&txn, &keys, table, &mut cells);
                }
            }
            let mut inverse = BTreeMap::new();
            let protected_stories = protected_stories
                .lock()
                .unwrap()
                .clone()
                .unwrap_or_default();
            let visibility = visibility.lock().unwrap();
            let kept_visible = stories_named_after_hiding(&txn, &visibility);
            for (story, hidden) in visibility.iter() {
                if *hidden && kept_visible.contains(story) {
                    continue;
                }
                if *hidden {
                    removed.insert(&mut txn, story.as_str(), true);
                    lock(&self.changed_stories).push(story.clone());
                } else if cells.contains(story) && !protected_stories.contains(story) {
                    removed.remove(&mut txn, story);
                    lock(&self.changed_stories).push(story.clone());
                } else {
                    continue;
                }
                inverse.insert(story.clone(), !*hidden);
            }
            for story in cells.intersection(&restored_stories.lock().unwrap()) {
                if !protected_stories.contains(story) && removed.remove(&mut txn, story).is_some() {
                    inverse.insert(story.clone(), true);
                    lock(&self.changed_stories).push(story.clone());
                }
            }
            drop(visibility);
            drop(txn);
            let stack = if undoing {
                self.inner.redo_stack()
            } else {
                self.inner.undo_stack()
            };
            if let Some(item) = stack.last() {
                *item.meta().1.lock().unwrap() = inverse.into_iter().collect();
                *item.meta().2.lock().unwrap() = Some(protected_stories);
                item.meta().3.copy(&update);
            }
            {
                let mut changed = lock(&self.changed_stories);
                changed.sort();
                changed.dedup();
            }
            self.restore_history(identities);
        }
        applied
    }

    fn restore_history(&self, identities: IdentityWatch) {
        let changed = identities.changed();
        drop(identities);
        if changed {
            let stories = self
                .identities
                .repair(&mut self.doc.transact_mut_with("system"));
            let mut changed = lock(&self.changed_stories);
            changed.extend(stories);
            changed.sort();
            changed.dedup();
        }
        self.restore_anchor_boundaries();
        self.renew_comment_ranges();
    }

    /// Writes the ranges of the comments whose letters have come back with other ids. Only this
    /// replica knows which those are, so for everybody else such a comment would be about nothing.
    /// A range that a step of the history wrote stays: yrs undoes no value that another replaced.
    fn renew_comment_ranges(&self) {
        let steps = self
            .inner
            .undo_stack()
            .iter()
            .chain(self.inner.redo_stack());
        let moved: HashSet<String> = steps
            .flat_map(|step| step.meta().4.lock().unwrap().moved.clone())
            .collect();
        let ranges = {
            let txn = self.doc.transact();
            renewed_comment_ranges(&self.renewed.lock().unwrap(), &moved, &txn)
        };
        if ranges.is_empty() {
            return;
        }
        let mut txn = self.doc.transact_mut_with("system");
        for (comment, anchors) in ranges {
            comment.insert(&mut txn, "anchors", Any::Array(Arc::from(anchors)));
        }
    }

    fn restore_anchor_boundaries(&self) {
        let mut boundaries = self.anchor_state.lock().unwrap().current.clone();
        for item in self
            .inner
            .undo_stack()
            .iter()
            .chain(self.inner.redo_stack())
        {
            merge_boundaries(&mut boundaries, &item.meta().0.lock().unwrap());
        }
        if boundaries.iter().all(IdSet::is_empty) {
            return;
        }
        let mut txn = self.doc.transact_mut();
        let Some(Out::YText(text)) = crate::live_stories(&stories_root(&txn), &txn)
            .map(|(_, value)| value)
            .find(|value| matches!(value, Out::YText(_)))
        else {
            return;
        };
        if !self.doc.keeps_redone_offsets() {
            for remembered in boundaries {
                let deleted = held(&remembered, &txn);
                if deleted.is_empty() {
                    continue;
                }
                let snapshot = Snapshot::new(Default::default(), deleted);
                text.diff_range(&mut txn, Some(&snapshot), None, |_| ());
            }
        }
        let mut boundaries = anchor_boundaries(&txn);
        for (story, sticky) in anchored_positions(&txn) {
            let Some(story) = crate::story_text(&txn, &story) else {
                continue;
            };
            let Some(offset) = sticky_offset(&sticky, &txn) else {
                continue;
            };
            let Some(current) = sticky_index(&story, &txn, offset.index, sticky.assoc) else {
                continue;
            };
            if let Some(id) = current.id() {
                boundaries[id.clock as usize % 2].insert(*id, 1);
            }
        }
        let mut state = self.anchor_state.lock().unwrap();
        if let Some(latest) = state.latest.upgrade() {
            merge_boundaries(&mut latest.lock().unwrap(), &boundaries);
        }
        state.current = boundaries;
    }

    pub fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    /// How many steps can be undone, one after the other.
    pub fn undo_steps(&self) -> usize {
        self.inner.undo_stack().len()
    }

    pub fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    /// Stories changed by the latest undo or redo, sorted.
    pub fn changed_stories(&self) -> Vec<String> {
        lock(&self.changed_stories).clone()
    }

    /// Closes the current capture group.
    pub fn add_undo_barrier(&mut self) {
        self.clock.forget_line_ends();
        self.inner.reset();
    }

    /// Current undo stack size (see [`UNDO_DEPTH`]).
    pub fn undo_depth(&self) -> usize {
        self.inner.undo_stack().len()
    }

    /// Current redo stack size — the redo twin of [`DocUndoManager::undo_depth`].
    pub fn redo_depth(&self) -> usize {
        self.inner.redo_stack().len()
    }

    /// Clears both stacks (file-load reset).
    pub fn clear(&mut self) {
        self.clock.forget_line_ends();
        self.inner.clear_all();
        *self.renewed.lock().unwrap() = IdSet::default();
        *self.anchor_state.lock().unwrap() = AnchorState {
            current: anchor_boundaries(&self.doc.transact()),
            ..AnchorState::default()
        };
    }
}

fn story_keys(txn: &impl ReadTxn) -> Vec<String> {
    let mut keys: Vec<String> = stories_root(txn).keys(txn).map(str::to_owned).collect();
    keys.sort_unstable();
    keys
}

fn collect_table_stories(
    txn: &impl ReadTxn,
    keys: &[String],
    table: &MapRef,
    stories: &mut HashSet<String>,
) {
    if crate::map_string(table, txn, crate::KIND_KEY).as_deref() != Some("table") {
        return;
    }
    let Some(Out::Any(rows)) = table.get(txn, "rows") else {
        return;
    };
    let mut cells = HashSet::new();
    collect_row_stories(&rows, &mut cells);
    for cell in cells {
        collect_story_tree(txn, keys, &cell, stories);
    }
}

pub(crate) fn collect_row_stories(rows: &Any, stories: &mut HashSet<String>) {
    let Any::Array(rows) = rows else {
        return;
    };
    for row in rows.iter() {
        let Any::Map(row) = row else {
            continue;
        };
        let Some(Any::Array(cells)) = row.get("cells") else {
            continue;
        };
        for cell in cells.iter() {
            let Any::Map(cell) = cell else {
                continue;
            };
            let Some(Any::String(story)) = cell.get("story") else {
                continue;
            };
            stories.insert(story.to_string());
        }
    }
}

fn collect_story_tree(
    txn: &impl ReadTxn,
    keys: &[String],
    story: &str,
    stories: &mut HashSet<String>,
) {
    if !stories.insert(story.to_owned()) {
        return;
    }
    let root = stories_root(txn);
    let prefix = format!("{story}:");
    let start = keys.partition_point(|key| key.as_str() < prefix.as_str());
    for child in keys[start..]
        .iter()
        .take_while(|key| key.starts_with(&prefix))
    {
        collect_story_tree(txn, keys, child, stories);
    }
    let Some(Out::YText(text)) = root.get(txn, story) else {
        return;
    };
    for diff in text.diff(txn, YChange::identity) {
        if let Out::YMap(embed) = diff.insert {
            if let Some(child) = crate::map_string(&embed, txn, "story") {
                collect_story_tree(txn, keys, &child, stories);
            }
            collect_table_stories(txn, keys, &embed, stories);
        }
    }
}

fn merge_boundaries(target: &mut AnchorBoundaries, source: &AnchorBoundaries) {
    for (target, source) in target.iter_mut().zip(source) {
        target.merge_with(source.clone());
    }
}

/// The comments whose ranges a transaction has replaced.
fn moved_comments(txn: &TransactionMut<'_>, events: &Events) -> HashSet<String> {
    let moved = events.iter().filter_map(|event| {
        let (Event::Map(event), path) = (event, event.path()) else {
            return None;
        };
        let replaced = matches!(
            event.keys(txn).get("anchors"),
            Some(EntryChange::Updated(..))
        );
        match path.front() {
            Some(PathSegment::Key(id)) if replaced && path.len() == 1 => Some(id.to_string()),
            _ => None,
        }
    });
    moved.collect()
}

fn remember_history_boundaries(
    txn: &TransactionMut<'_>,
    event: &mut yrs::undo::Event<AnchorHistory>,
    state: &Mutex<AnchorState>,
) {
    let mut state = state.lock().unwrap();
    let mut removed_before = event.meta().2.lock().unwrap();
    if removed_before.is_none() {
        let removed = txn
            .get_map(crate::REMOVED_STORIES)
            .expect("removed stories root is declared");
        *removed_before = Some(if event.has_changed(&removed) {
            state.removed_before.clone()
        } else {
            removed.keys(txn).map(str::to_owned).collect()
        });
    }
    if state.moved.0 == *txn.before_state() {
        let moved = std::mem::take(&mut state.moved.1);
        event.meta().4.lock().unwrap().moved.extend(moved);
    }
    let mut boundaries = event.meta().0.lock().unwrap();
    merge_boundaries(&mut boundaries, &state.current);
    merge_boundaries(&mut boundaries, &state.pending);
    state.current = anchor_boundaries(txn);
    merge_boundaries(&mut boundaries, &state.current);
    state.pending = Default::default();
    state.latest = Arc::downgrade(&event.meta().0);
}

/// The ids among `ids`, one per range, that yrs can split at. A comment can arrive before its text.
fn held(ids: &IdSet, txn: &impl ReadTxn) -> IdSet {
    let state = txn.state_vector();
    let mut held = IdSet::new();
    for (client, ranges) in ids.iter() {
        for range in ranges.iter() {
            let id = ID::new(*client, range.start);
            // The state ends at the first gap in an author's edits, but text behind it is held too.
            if id.clock < state.get(client)
                || sticky_offset(&StickyIndex::from_id(id, Assoc::After), txn).is_some()
            {
                held.insert(id, 1);
            }
        }
    }
    held
}

fn anchor_boundaries(txn: &impl ReadTxn) -> AnchorBoundaries {
    let mut boundaries = AnchorBoundaries::default();
    for (_, sticky) in anchored_positions(txn) {
        if let Some(id) = sticky.id() {
            // Separate adjacent ids so IdSet cannot merge away a boundary.
            boundaries[id.clock as usize % 2].insert(*id, 1);
        }
    }
    boundaries
}

/// The comments with a range bound at a letter of `renewed` that stands under another id now, and
/// all their ranges with such bounds at that id. A bound at a letter that is deleted stays, and so
/// do the comments in `moved`.
fn renewed_comment_ranges(
    renewed: &IdSet,
    moved: &HashSet<String>,
    txn: &impl ReadTxn,
) -> Vec<(MapRef, Vec<Any>)> {
    let now = |story: &TextRef, bound: &StickyIndex| {
        let id = *bound.id().filter(|id| renewed.contains(id))?;
        let place = |assoc| Some(sticky_offset(&StickyIndex::from_id(id, assoc), txn)?.index);
        let (ahead, behind) = (place(Assoc::After)?, place(Assoc::Before)?);
        // Both are one where the letter is deleted.
        let offset = match bound.assoc {
            _ if ahead == behind => return None,
            Assoc::After => ahead,
            Assoc::Before => behind,
        };
        let now = sticky_index(story, txn, offset, bound.assoc)?;
        (now.id() != Some(&id)).then_some(now)
    };
    let range = |value: &Any| {
        let anchor = crate::decode_anchor(value).ok()?;
        let story = crate::story_text(txn, &anchor.story)?;
        let (start, end) = (now(&story, &anchor.start), now(&story, &anchor.end));
        if start.is_none() && end.is_none() {
            return None;
        }
        let (start, end) = (start.unwrap_or(anchor.start), end.unwrap_or(anchor.end));
        Some(crate::anchor_value(&anchor.story, &start, &end))
    };
    let comments = txn.get_map(COMMENTS).into_iter();
    let comments = comments.flat_map(|comments| {
        let all = comments.iter(txn).filter(|(id, _)| !moved.contains(*id));
        let all = all.map(|(_, comment)| comment);
        all.collect::<Vec<_>>()
    });
    let mut renewed = Vec::new();
    for comment in comments {
        let Out::YMap(comment) = comment else {
            continue;
        };
        let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
            continue;
        };
        let ranges: Vec<Option<Any>> = anchors.iter().map(range).collect();
        if ranges.iter().any(Option::is_some) {
            let ranges = ranges.into_iter().zip(anchors.iter());
            let ranges = ranges.map(|(now, was)| now.unwrap_or_else(|| was.clone()));
            renewed.push((comment, ranges.collect()));
        }
    }
    renewed
}

/// Every sticky position the document anchors outside its text, by story: comment range bounds
/// and kept empty inline marks.
fn anchored_positions(txn: &impl ReadTxn) -> Vec<(String, StickyIndex)> {
    let mut positions = Vec::new();
    if let Some(comments) = txn.get_map(COMMENTS) {
        for (_, value) in comments.iter(txn) {
            let Out::YMap(comment) = value else {
                continue;
            };
            let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
                continue;
            };
            for value in anchors.iter() {
                let Ok(anchor) = crate::decode_anchor(value) else {
                    continue;
                };
                positions.push((anchor.story.clone(), anchor.start));
                positions.push((anchor.story, anchor.end));
            }
        }
    }
    if let Some(marks) = txn.get_map(crate::RAW_INLINES) {
        for (_, value) in marks.iter(txn) {
            let Out::Any(Any::Map(mark)) = value else {
                continue;
            };
            if let Some(Any::String(story)) = mark.get("story")
                && let Some(Any::Buffer(at)) = mark.get("at")
                && let Ok(at) = StickyIndex::decode_v1(at)
            {
                positions.push((story.to_string(), at));
            }
        }
    }
    positions
}

/// The stories among those `visibility` would hide that a table still names once the pass is
/// done: a table counts only while the story embedding it stays live, so hiding a parent also
/// lets the cells of its nested tables go.
fn stories_named_after_hiding(
    txn: &impl ReadTxn,
    visibility: &[(String, bool)],
) -> HashSet<String> {
    let mut hiding: HashSet<String> = visibility
        .iter()
        .filter(|(_, hidden)| *hidden)
        .map(|(story, _)| story.clone())
        .collect();
    let mut kept = HashSet::new();
    loop {
        let named = live_table_cells(txn, &hiding);
        let newly_kept: Vec<String> = hiding
            .iter()
            .filter(|story| named.contains(*story))
            .cloned()
            .collect();
        if newly_kept.is_empty() {
            return kept;
        }
        for story in newly_kept {
            hiding.remove(&story);
            kept.insert(story);
        }
    }
}

/// Cell stories that a table embedded in a live story outside `excluded` names.
fn live_table_cells(txn: &impl ReadTxn, excluded: &HashSet<String>) -> HashSet<String> {
    let mut named = HashSet::new();
    for (story, value) in crate::live_stories(&stories_root(txn), txn) {
        if excluded.contains(story) {
            continue;
        }
        let Out::YText(text) = value else {
            continue;
        };
        for diff in text.diff(txn, YChange::identity) {
            if let Out::YMap(map) = diff.insert
                && let Some(Out::Any(rows)) = map.get(txn, "rows")
            {
                collect_row_stories(&rows, &mut named);
            }
        }
    }
    named
}

fn stories_root(txn: &impl ReadTxn) -> yrs::MapRef {
    txn.get_map(STORIES)
        .expect("stories root is declared by EditingDoc::new")
}

fn lock(stories: &Mutex<Vec<String>>) -> std::sync::MutexGuard<'_, Vec<String>> {
    stories
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

/// The session's undo state, shared by the WASM boundary and the native facade.
///
/// Inert until [`UndoSession::track`] runs, so a host may import or seed first without the
/// initial document becoming an undo step.
pub struct UndoSession {
    clock: Arc<dyn Clock>,
    manager: RefCell<Option<DocUndoManager>>,
    story: RefCell<Option<String>>,
    mode: Cell<UndoCaptureMode>,
    doc: Cell<Option<u64>>,
    input_time: Cell<Option<(u64, u64)>>,
}

impl Default for UndoSession {
    fn default() -> Self {
        Self::with_clock(default_clock())
    }
}

impl UndoSession {
    pub fn new() -> Self {
        Self::default()
    }

    /// Groups edits within [`UNDO_CAPTURE_TIMEOUT_MS`] as read from `clock` (milliseconds).
    pub fn with_clock(clock: Arc<dyn Clock>) -> Self {
        Self {
            clock,
            manager: RefCell::new(None),
            story: RefCell::new(None),
            mode: Cell::new(UndoCaptureMode::Auto),
            doc: Cell::new(None),
            input_time: Cell::new(None),
        }
    }

    /// Starts tracking local edits in every story; later calls keep the history. The replica keeps
    /// deleted content from then on.
    pub fn track(&self, doc: &EditingDoc) {
        let mut manager = self.manager.borrow_mut();
        if manager.is_none() {
            let mut next = DocUndoManager::new(doc, Arc::clone(&self.clock));
            next.set_capture_mode(self.mode.get());
            next.set_input_time(self.input_time.get());
            *manager = Some(next);
            self.doc.set(Some(doc.instance));
        }
    }

    /// Whether this history is unbound or tracks `doc`.
    pub fn belongs_to(&self, doc: &EditingDoc) -> bool {
        self.doc
            .get()
            .is_none_or(|instance| instance == doc.instance)
    }

    /// Story switches close capture unless manual grouping is selected.
    pub fn select_story(&self, story: &str) {
        if self.story.borrow().as_deref() == Some(story) {
            return;
        }
        *self.story.borrow_mut() = Some(story.to_owned());
        if self.mode.get() != UndoCaptureMode::Manual {
            self.add_undo_barrier();
        }
    }

    pub fn capture_mode(&self) -> UndoCaptureMode {
        self.mode.get()
    }

    /// Pins the input span used to measure the next capture gap.
    pub fn set_input_time(&self, span: Option<(u64, u64)>) {
        self.input_time.set(span);
        if let Some(manager) = self.manager.borrow().as_ref() {
            manager.set_input_time(span);
        }
    }

    /// Sets capture policy before or during tracking without clearing history.
    pub fn set_capture_mode(&self, mode: UndoCaptureMode) {
        self.mode.set(mode);
        if let Some(manager) = self.manager.borrow_mut().as_mut() {
            manager.set_capture_mode(mode);
        }
    }

    pub fn undo(&self) -> bool {
        self.manager
            .borrow_mut()
            .as_mut()
            .is_some_and(DocUndoManager::undo)
    }

    pub fn redo(&self) -> bool {
        self.manager
            .borrow_mut()
            .as_mut()
            .is_some_and(DocUndoManager::redo)
    }

    pub fn can_undo(&self) -> bool {
        self.manager
            .borrow()
            .as_ref()
            .is_some_and(DocUndoManager::can_undo)
    }

    pub fn undo_steps(&self) -> usize {
        self.manager
            .borrow()
            .as_ref()
            .map_or(0, DocUndoManager::undo_steps)
    }

    pub fn can_redo(&self) -> bool {
        self.manager
            .borrow()
            .as_ref()
            .is_some_and(DocUndoManager::can_redo)
    }

    /// Stories changed by the latest undo or redo, sorted.
    pub fn changed_stories(&self) -> Vec<String> {
        self.manager
            .borrow()
            .as_ref()
            .map(DocUndoManager::changed_stories)
            .unwrap_or_default()
    }

    pub fn add_undo_barrier(&self) {
        if let Some(manager) = self.manager.borrow_mut().as_mut() {
            manager.add_undo_barrier();
        }
    }
}

#[cfg(test)]
mod tests {
    use std::sync::atomic::{AtomicU64, Ordering};

    use yrs::types::Attrs;

    use super::*;
    use crate::format::Patch;
    use crate::{
        EditCtx, FormatPolicy, MergeDirection, ParaAttrDelta, ParaSelector, ParagraphSnapshot,
        Position, RawOp, SegmentContent, StoryRange,
    };

    #[test]
    fn discarded_history_releases_its_anchor_boundaries() {
        let doc = seed();
        let id = doc
            .add_comment(&[StoryRange::new(BODY, 0, 1)], "Ada", "", yrs::Any::Null)
            .unwrap();
        let mut undo = doc.undo_manager();
        doc.set_comment_ranges(&id, &[StoryRange::new(BODY, 2, 3)])
            .unwrap();
        assert!(undo.undo());
        let discarded = Arc::downgrade(&undo.inner.redo_stack()[0].meta().0);
        append(&doc, BODY, "!");
        assert!(!undo.can_redo());
        assert!(discarded.upgrade().is_none());
        let cleared = Arc::downgrade(&undo.inner.undo_stack()[0].meta().0);
        undo.clear();
        assert!(cleared.upgrade().is_none());
    }

    #[test]
    fn remote_reanchoring_keeps_only_current_and_pending_boundaries() {
        let peer = EditingDoc::new(200);
        peer.create_story(BODY, &"a".repeat(128), "Normal", "left")
            .unwrap();
        let id = peer
            .add_comment(&[StoryRange::new(BODY, 0, 1)], "Ada", "", yrs::Any::Null)
            .unwrap();
        let doc = EditingDoc::new(201);
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        let undo = doc.undo_manager();
        for start in 1..100 {
            peer.set_comment_ranges(&id, &[StoryRange::new(BODY, start, start + 1)])
                .unwrap();
            doc.apply_update_v1(&peer.encode_state_as_update_v1())
                .unwrap();
        }
        assert_eq!(undo.undo_depth(), 0);
        let state = undo.anchor_state.lock().unwrap();
        let count = |sets: &AnchorBoundaries| -> u32 {
            sets.iter()
                .flat_map(|set| set.iter())
                .flat_map(|(_, ranges)| ranges.iter())
                .map(|range| range.end - range.start)
                .sum()
        };
        assert!(count(&state.current) <= 2);
        assert!(count(&state.pending) <= 4);
    }

    const BODY: &str = "body";
    const HEADER: &str = "header:rId7";

    fn seed() -> EditingDoc {
        let doc = EditingDoc::new(100);
        doc.create_story(BODY, "body", "Normal", "left").unwrap();
        doc.create_story(HEADER, "header", "Header", "left")
            .unwrap();
        doc
    }

    fn append(doc: &EditingDoc, story: &str, text: &str) {
        let end = doc.story_len(story).unwrap() - 1;
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new(story, end),
            text,
            FormatPolicy::Plain,
        )
        .unwrap();
    }

    fn text(doc: &EditingDoc, story: &str) -> String {
        doc.paragraphs(story).unwrap()[0].text.clone()
    }

    /// A session whose clock only moves when the test advances `now`.
    fn stepped_session() -> (UndoSession, Arc<AtomicU64>) {
        let now = Arc::new(AtomicU64::new(1_000));
        let clock = Arc::clone(&now);
        let session = UndoSession::with_clock(Arc::new(move || clock.load(Ordering::Relaxed)));
        (session, now)
    }

    #[test]
    fn one_history_spans_every_story_in_order() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);

        append(&doc, BODY, "!");
        now.fetch_add(UNDO_CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed);
        append(&doc, HEADER, "?");
        now.fetch_add(UNDO_CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed);
        undo.track(&doc);

        assert!(undo.undo());
        assert_eq!(text(&doc, HEADER), "header");
        assert_eq!(text(&doc, BODY), "body!");
        assert_eq!(undo.changed_stories(), [HEADER]);

        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
        assert_eq!(undo.changed_stories(), [BODY]);
        assert!(!undo.undo());

        assert!(undo.redo());
        assert_eq!(text(&doc, BODY), "body!");
        assert_eq!(undo.changed_stories(), [BODY]);
    }

    #[test]
    fn keystrokes_inside_the_capture_window_form_one_step() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);

        append(&doc, BODY, "a");
        now.fetch_add(100, Ordering::Relaxed);
        append(&doc, BODY, "b");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");

        now.fetch_add(UNDO_CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed);
        append(&doc, BODY, "c");
        now.fetch_add(600, Ordering::Relaxed);
        append(&doc, BODY, "d");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodyc");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
    }

    fn type_at(doc: &EditingDoc, undo: &UndoSession, key: &str, first: u64, last: u64) {
        undo.set_input_time(Some((first, last)));
        append(doc, BODY, key);
        undo.set_input_time(None);
    }

    #[test]
    fn input_time_groups_keystrokes_that_apply_late() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);
        for (index, key) in ["a", "b", "c"].into_iter().enumerate() {
            let at = 5_000 + 50 * index as u64;
            type_at(&doc, &undo, key, at, at);
            now.fetch_add(700, Ordering::Relaxed);
        }
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
    }

    #[test]
    fn input_pauses_split_steps_that_apply_together() {
        let doc = seed();
        let (undo, _now) = stepped_session();
        undo.track(&doc);
        type_at(&doc, &undo, "a", 5_000, 5_000);
        type_at(&doc, &undo, "b", 5_600, 5_600);
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodya");
    }

    #[test]
    fn input_spans_group_from_their_last_input() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);
        type_at(&doc, &undo, "ab", 5_000, 5_600);
        now.fetch_add(700, Ordering::Relaxed);
        type_at(&doc, &undo, "c", 5_700, 5_700);
        now.fetch_add(700, Ordering::Relaxed);
        type_at(&doc, &undo, "d", 6_300, 6_300);
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodyabc");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
    }

    #[test]
    fn edits_without_input_time_measure_apply_time() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);
        type_at(&doc, &undo, "a", 5_000, 5_000);
        now.fetch_add(100, Ordering::Relaxed);
        append(&doc, BODY, "b");
        now.fetch_add(700, Ordering::Relaxed);
        type_at(&doc, &undo, "c", 5_050, 5_050);
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodyab");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
    }

    #[test]
    fn moving_the_caret_to_another_story_closes_the_capture_group() {
        let doc = seed();
        let (undo, _now) = stepped_session();
        undo.track(&doc);

        undo.select_story(BODY);
        append(&doc, BODY, "!");
        undo.select_story(HEADER);
        append(&doc, HEADER, "?");

        assert!(undo.undo());
        assert_eq!(text(&doc, HEADER), "header");
        assert_eq!(text(&doc, BODY), "body!");
        assert_eq!(undo.changed_stories(), [HEADER]);
    }

    #[test]
    fn explicit_boundaries_separate_transactions() {
        let doc = seed();
        let (undo, _now) = stepped_session();
        undo.track(&doc);
        append(&doc, BODY, "a");
        undo.add_undo_barrier();
        append(&doc, BODY, "b");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodya");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
        assert!(!undo.undo());
    }

    /// Four headings and the history behind them.
    fn headings() -> (EditingDoc, UndoSession, Arc<AtomicU64>) {
        let doc = EditingDoc::new(100);
        doc.create_story(BODY, "AlphaBetaGammaDelta", "Heading1", "center")
            .unwrap();
        for end in [14, 9, 5] {
            doc.split_paragraph(&EditCtx::local("", ""), Position::new(BODY, end), None)
                .unwrap();
        }
        let (undo, now) = stepped_session();
        undo.track(&doc);
        (doc, undo, now)
    }

    /// Joins the line after `line` to it, as a held key does.
    fn join(doc: &EditingDoc, line: usize, now: &AtomicU64) {
        let id = doc.paragraphs(BODY).unwrap().remove(line).para_id;
        doc.merge_paragraphs(&EditCtx::local("", ""), &id, MergeDirection::Forward)
            .unwrap();
        now.fetch_add(33, Ordering::Relaxed);
    }

    /// The lines of `doc`, which are those of everybody who opens it from its state.
    fn lines(doc: &EditingDoc) -> Vec<ParagraphSnapshot> {
        let lines = doc.paragraphs(BODY).unwrap();
        let other = EditingDoc::new(300);
        other
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(other.paragraphs(BODY).unwrap(), lines);
        lines
    }

    #[test]
    fn a_join_that_takes_a_line_end_the_open_step_has_rewritten_begins_a_step() {
        for joins in 2..=3 {
            let (doc, undo, now) = headings();
            let mut steps = vec![lines(&doc)];
            for _ in 0..joins {
                join(&doc, 0, &now);
                steps.push(lines(&doc));
            }
            for _ in 0..2 {
                for step in steps.iter().rev().skip(1) {
                    assert!(undo.undo());
                    assert_eq!(&lines(&doc), step);
                }
                assert!(!undo.can_undo());
                for step in &steps[1..] {
                    assert!(undo.redo());
                    assert_eq!(&lines(&doc), step);
                }
            }
        }
    }

    #[test]
    fn a_redo_with_nothing_to_redo_forgets_no_rewritten_line_end() {
        for across in [false, true] {
            let (doc, undo, now) = headings();
            if across {
                let range = StoryRange::new(BODY, 3, 8);
                doc.delete_range(&EditCtx::local("", ""), range).unwrap();
                now.fetch_add(33, Ordering::Relaxed);
            } else {
                join(&doc, 0, &now);
            }
            let once = lines(&doc);
            assert!(!undo.redo());
            join(&doc, 0, &now);
            assert!(undo.undo());
            assert_eq!(lines(&doc), once);
        }
    }

    #[test]
    fn a_line_end_taken_right_behind_its_new_alignment_comes_back_with_the_old_one() {
        let (doc, undo, now) = headings();
        let opened = lines(&doc);
        align(&doc, ParaSelector::One(opened[1].para_id.clone()), &now);
        let aligned = lines(&doc);
        join(&doc, 1, &now);
        assert!(undo.undo());
        assert_eq!(lines(&doc), aligned);
        assert!(undo.undo());
        assert_eq!(lines(&doc), opened);
    }

    #[test]
    fn joins_that_take_no_rewritten_line_end_stay_one_step() {
        let (doc, undo, now) = headings();
        let opened = lines(&doc);
        for line in [2, 1, 0] {
            join(&doc, line, &now);
        }
        append(&doc, BODY, "!");
        assert!(undo.undo());
        assert_eq!(lines(&doc), opened);
        assert!(!undo.can_undo());
    }

    fn align(doc: &EditingDoc, lines: ParaSelector, now: &AtomicU64) {
        let delta = ParaAttrDelta {
            alignment: Patch::Set("right".to_owned()),
            ..ParaAttrDelta::default()
        };
        doc.set_paragraph_attrs(&EditCtx::local("", ""), &lines, &delta)
            .unwrap();
        now.fetch_add(33, Ordering::Relaxed);
    }

    #[test]
    fn letters_behind_many_rewritten_line_ends_find_none_of_them() {
        for mode in [UndoCaptureMode::Auto, UndoCaptureMode::Manual] {
            let (doc, undo, now) = headings();
            undo.set_capture_mode(mode);
            let all = StoryRange::new(BODY, 0, doc.story_len(BODY).unwrap() - 1);
            align(&doc, ParaSelector::Range(all), &now);
            LINE_ENDS_FOUND.set(0);
            for _ in 0..20 {
                append(&doc, BODY, "x");
                now.fetch_add(33, Ordering::Relaxed);
            }
            assert_eq!(LINE_ENDS_FOUND.get(), 0);
            assert_eq!(undo.undo_steps(), 1);
        }
    }

    #[test]
    fn letters_ahead_of_a_bookmark_find_no_rewritten_line_end() {
        let body = r#"<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>ab</w:t></w:r><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:t>cd</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
        let doc = EditingDoc::new(100);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(body).bytes()).unwrap();
        let (undo, now) = stepped_session();
        undo.track(&doc);
        let all = StoryRange::new(BODY, 0, doc.story_len(BODY).unwrap() - 1);
        align(&doc, ParaSelector::Range(all), &now);
        LINE_ENDS_FOUND.set(0);
        for _ in 0..20 {
            let ctx = EditCtx::local("", "");
            doc.insert_text(&ctx, Position::new(BODY, 8), "x", FormatPolicy::Plain)
                .unwrap();
            now.fetch_add(33, Ordering::Relaxed);
        }
        assert_eq!(LINE_ENDS_FOUND.get(), 0);
        assert_eq!(undo.undo_steps(), 1);
    }

    #[test]
    fn manual_capture_remembers_no_line_end_for_the_deletes_of_others() {
        let (doc, undo, now) = headings();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        let all = StoryRange::new(BODY, 0, doc.story_len(BODY).unwrap() - 1);
        align(&doc, ParaSelector::Range(all), &now);
        {
            let manager = undo.manager.borrow();
            let state = manager.as_ref().unwrap().clock.state.lock().unwrap();
            assert!(state.rewritten.is_empty() && state.rewriting.is_empty());
        }
        let other = EditingDoc::new(300);
        other
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        LINE_ENDS_FOUND.set(0);
        join(&other, 0, &now);
        doc.apply_update_v1(&other.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(doc.paragraphs(BODY).unwrap().len(), 3);
        assert_eq!(LINE_ENDS_FOUND.get(), 0);
    }

    #[test]
    fn a_rewritten_line_end_that_somebody_else_takes_begins_no_step() {
        let (doc, undo, now) = headings();
        let first = doc.paragraphs(BODY).unwrap().remove(0).para_id;
        align(&doc, ParaSelector::One(first), &now);
        let other = EditingDoc::new(300);
        other
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        join(&other, 0, &now);
        doc.apply_update_v1(&other.encode_state_as_update_v1())
            .unwrap();
        append(&doc, BODY, "x");
        assert_eq!(undo.undo_steps(), 1);
        assert!(undo.undo());
        assert!(!undo.can_undo());
    }

    #[test]
    fn a_cleared_history_has_rewritten_no_line_end() {
        let (doc, _, now) = headings();
        let clock = Arc::clone(&now);
        let mut undo = DocUndoManager::new(&doc, Arc::new(move || clock.load(Ordering::Relaxed)));
        let first = doc.paragraphs(BODY).unwrap().remove(0).para_id;
        align(&doc, ParaSelector::One(first), &now);
        undo.clear();
        append(&doc, BODY, "x");
        now.fetch_add(33, Ordering::Relaxed);
        join(&doc, 0, &now);
        assert_eq!(undo.undo_depth(), 1);
    }

    /// Delivers everything to both until nobody has anything new, and expects one document.
    fn agree(one: &EditingDoc, other: &EditingDoc) {
        for _ in 0..8 {
            let (had, has) = (one.encode_state_vector_v1(), other.encode_state_vector_v1());
            for (from, to) in [(one, other), (other, one)] {
                let update = from.encode_diff_v1(&to.encode_state_vector_v1()).unwrap();
                to.apply_update_v1(&update).unwrap();
            }
            if had == one.encode_state_vector_v1() && has == other.encode_state_vector_v1() {
                assert_eq!(
                    one.paragraphs(BODY).unwrap(),
                    other.paragraphs(BODY).unwrap()
                );
                return;
            }
        }
        panic!("the two go on answering each other");
    }

    #[test]
    fn a_letter_behind_a_commented_emoji_stays_there_after_an_undo() {
        // The emoji stands at 4..6.
        for (from, to) in [(0, 6), (1, 6), (4, 6), (4, 10)] {
            let (one, other) = (EditingDoc::new(10), EditingDoc::new(11));
            one.create_story(BODY, "one 😀 two", "Normal", "left")
                .unwrap();
            let mut undo = one.undo_manager();
            one.add_comment(&[StoryRange::new(BODY, from, to)], "Ada", "", Any::Null)
                .unwrap();
            append(&one, BODY, "!");
            agree(&one, &other);
            assert!(undo.undo());
            let behind = Position::new(BODY, 8);
            one.insert_text(&EditCtx::local("", ""), behind, "x", FormatPolicy::Inherit)
                .unwrap();
            agree(&one, &other);
            let opened = EditingDoc::new(12);
            opened
                .apply_update_v1(&one.encode_state_as_update_v1())
                .unwrap();
            for doc in [&one, &other, &opened] {
                assert_eq!(doc.paragraphs(BODY).unwrap()[0].text, "one 😀 txwo");
            }
        }
    }

    fn enter(doc: &EditingDoc, at: u32, now: &AtomicU64) {
        doc.split_paragraph(&EditCtx::local("", ""), Position::new(BODY, at), None)
            .unwrap();
        now.fetch_add(33, Ordering::Relaxed);
    }

    #[test]
    fn writing_over_what_somebody_else_has_written_on_a_new_line_end_begins_a_step() {
        for again in ["enter", "join"] {
            let (doc, undo, now) = headings();
            let other = EditingDoc::new(300);
            agree(&doc, &other);
            enter(&doc, 13, &now);
            agree(&doc, &other);
            join(&other, 1, &AtomicU64::new(0));
            agree(&doc, &other);
            let between = doc.paragraphs(BODY).unwrap();
            if again == "enter" {
                enter(&doc, 6, &now);
            } else {
                join(&doc, 0, &now);
            }
            agree(&doc, &other);
            let after = doc.paragraphs(BODY).unwrap();
            assert_eq!(undo.undo_steps(), 2, "{again}");
            for _ in 0..2 {
                assert!(undo.undo());
                agree(&doc, &other);
                assert_eq!(doc.paragraphs(BODY).unwrap(), between, "{again}");
                assert!(undo.redo());
                agree(&doc, &other);
                assert_eq!(doc.paragraphs(BODY).unwrap(), after, "{again}");
            }
            while undo.undo() {
                agree(&doc, &other);
            }
            while undo.redo() {
                agree(&doc, &other);
            }
        }
    }

    #[test]
    fn another_setting_of_a_line_end_that_somebody_else_has_written_parts_no_step() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        agree(&doc, &other);
        append(&doc, BODY, "x");
        now.fetch_add(33, Ordering::Relaxed);
        agree(&doc, &other);
        let first = doc.paragraphs(BODY).unwrap().remove(0).para_id;
        align(&other, ParaSelector::One(first), &AtomicU64::new(0));
        agree(&doc, &other);
        doc.delete_range(&EditCtx::local("", ""), StoryRange::new(BODY, 1, 2))
            .unwrap();
        enter(&doc, 1, &now);
        agree(&doc, &other);
        assert_eq!(undo.undo_steps(), 1);
        for _ in 0..2 {
            assert!(undo.undo());
            agree(&doc, &other);
            assert!(undo.redo());
            agree(&doc, &other);
        }
    }

    #[test]
    fn nothing_is_kept_of_what_somebody_else_writes_on_line_ends_of_others() {
        let (doc, undo, _) = headings();
        let other = EditingDoc::new(300);
        agree(&doc, &other);
        append(&doc, BODY, "x");
        for _ in 0..200 {
            enter(&other, 2, &AtomicU64::new(0));
            agree(&doc, &other);
            join(&other, 0, &AtomicU64::new(0));
            agree(&doc, &other);
        }
        let manager = undo.manager.borrow();
        let state = manager.as_ref().unwrap().clock.state.lock().unwrap();
        assert!(state.theirs.is_empty());
    }

    #[test]
    fn a_line_end_made_by_a_local_worker_counts_as_made_by_the_step() {
        let (doc, undo, now) = headings();
        let (worker, other) = (EditingDoc::new(200), EditingDoc::new(300));
        agree(&doc, &worker);
        agree(&doc, &other);
        let edit = |change: &dyn Fn(&EditingDoc)| {
            let before = doc.encode_state_vector_v1();
            agree(&doc, &worker);
            change(&worker);
            let update = worker.encode_diff_v1(&before).unwrap();
            doc.apply_local_update_v1(&update).unwrap();
            agree(&doc, &other);
        };
        edit(&|worker| enter(worker, 13, &now));
        join(&other, 1, &AtomicU64::new(0));
        agree(&doc, &other);
        edit(&|worker| enter(worker, 6, &now));
        assert_eq!(undo.undo_steps(), 2);
        for _ in 0..2 {
            assert!(undo.undo());
            agree(&doc, &other);
            assert!(undo.redo());
            agree(&doc, &other);
        }
    }

    #[test]
    fn an_edit_beside_the_text_makes_no_old_line_end_new() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        agree(&doc, &other);
        let metadata = r#"{"title":"Plan"}"#;
        doc.set_document_property(&EditCtx::local("", ""), "metadata", metadata)
            .unwrap();
        now.fetch_add(33, Ordering::Relaxed);
        agree(&doc, &other);
        join(&other, 0, &AtomicU64::new(0));
        agree(&doc, &other);
        enter(&doc, 2, &now);
        assert_eq!(undo.undo_steps(), 1);
    }

    #[test]
    fn two_line_ends_made_at_once_stay_one_step_while_somebody_looks_on() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        agree(&doc, &other);
        enter(&doc, 2, &now);
        agree(&doc, &other);
        enter(&doc, 0, &now);
        agree(&doc, &other);
        assert_eq!(undo.undo_steps(), 1);
        for _ in 0..2 {
            assert!(undo.undo());
            agree(&doc, &other);
            assert!(undo.redo());
            agree(&doc, &other);
        }
    }

    fn comment(doc: &EditingDoc, from: u32, to: u32) -> String {
        let range = StoryRange::new(BODY, from, to);
        doc.add_comment(&[range], "Ada", "2026-01-01T00:00:00Z", Any::from("Why?"))
            .unwrap()
    }

    fn delete(doc: &EditingDoc, from: u32, to: u32, now: &AtomicU64) {
        let range = StoryRange::new(BODY, from, to);
        doc.delete_range(&EditCtx::local("", ""), range).unwrap();
        now.fetch_add(600, Ordering::Relaxed);
    }

    /// Where the comment `id` stands for `doc`, for `other` and for whoever opens the document now.
    fn about(doc: &EditingDoc, other: &EditingDoc, id: &str) -> [Vec<(u32, u32)>; 3] {
        let opened = EditingDoc::new(400);
        opened
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        [doc, other, &opened].map(|doc| {
            let ranges = doc.resolve_comment(id).unwrap();
            ranges
                .iter()
                .map(|range| (range.start, range.end))
                .collect()
        })
    }

    #[test]
    fn a_comment_is_about_the_same_words_for_everybody_after_undo() {
        // "Alpha", "Beta", "Gamma" and "Delta", each in a line.
        for (ranges, deleted) in [
            (&[(1, 4)][..], &[(1, 4)][..]),
            (&[(1, 4)], &[(0, 5)]),
            (&[(1, 4)], &[(2, 3)]),
            (&[(1, 5)], &[(1, 3), (1, 3)]),
            (&[(1, 5)], &[(3, 5), (1, 3)]),
            (&[(1, 8)], &[(3, 7)]),
            (&[(1, 8)], &[(0, 9)]),
            (&[(1, 4), (2, 4)], &[(1, 4)]),
            (&[(1, 4), (7, 9)], &[(1, 4)]),
        ] {
            let (doc, undo, now) = headings();
            let other = EditingDoc::new(300);
            let ids: Vec<String> = (ranges.iter())
                .map(|(from, to)| comment(&doc, *from, *to))
                .collect();
            now.fetch_add(600, Ordering::Relaxed);
            agree(&doc, &other);
            let all = || -> Vec<_> { ids.iter().map(|id| about(&doc, &other, id)).collect() };
            let opened = all();
            for (range, [own, ..]) in ranges.iter().zip(&opened) {
                assert_eq!(own, &[*range]);
            }
            let mut states = vec![opened];
            for (from, to) in deleted {
                delete(&doc, *from, *to, &now);
                agree(&doc, &other);
                states.push(all());
            }
            for _ in 0..2 {
                for state in states.iter().rev().skip(1) {
                    assert!(undo.undo());
                    agree(&doc, &other);
                    assert_eq!(&all(), state, "{ranges:?} {deleted:?}");
                }
                for state in &states[1..] {
                    assert!(undo.redo());
                    agree(&doc, &other);
                    assert_eq!(&all(), state, "{ranges:?} {deleted:?}");
                }
            }
        }
    }

    #[test]
    fn a_comment_that_undo_takes_away_comes_back_about_the_same_words() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        let end = doc.story_len(BODY).unwrap() - 1;
        append(&doc, BODY, " new");
        now.fetch_add(600, Ordering::Relaxed);
        let id = comment(&doc, end + 1, end + 4);
        now.fetch_add(600, Ordering::Relaxed);
        delete(&doc, end, end + 4, &now);
        agree(&doc, &other);
        while undo.undo() {
            agree(&doc, &other);
        }
        assert!(doc.resolve_comment(&id).is_err());
        assert!(undo.redo() && undo.redo());
        agree(&doc, &other);
        let words = || vec![(end + 1, end + 4)];
        assert_eq!(about(&doc, &other, &id), [words(), words(), words()]);
        assert!(undo.redo() && undo.undo());
        agree(&doc, &other);
        assert_eq!(about(&doc, &other, &id), [words(), words(), words()]);
    }

    #[test]
    fn a_comment_moved_before_its_words_were_deleted_can_be_moved_back() {
        // Alone first, then in one transaction with a kept mark, where either root is told last.
        let mut last = HashSet::new();
        for round in 0..32 {
            let (doc, undo, now) = headings();
            let other = EditingDoc::new(300);
            let id = comment(&doc, 0, 5);
            now.fetch_add(600, Ordering::Relaxed);
            let told = Arc::new(Mutex::new(""));
            let _told = [COMMENTS, crate::RAW_INLINES].map(|root| {
                let told = Arc::clone(&told);
                let map = doc.yrs_doc().transact().get_map(root).unwrap();
                map.observe_deep(move |_, _| *told.lock().unwrap() = root)
            });
            {
                let mut txn = doc.yrs_doc().transact_mut_with(doc.client_id());
                let story = crate::story_text(&txn, BODY).unwrap();
                let start = sticky_index(&story, &txn, 6, Assoc::After).unwrap();
                let end = sticky_index(&story, &txn, 10, Assoc::Before).unwrap();
                let ranges = Any::Array(Arc::from([crate::anchor_value(BODY, &start, &end)]));
                let comments = txn.get_map(COMMENTS).unwrap();
                let moved = comments.get(&txn, &id).unwrap().cast::<MapRef>().unwrap();
                moved.insert(&mut txn, "anchors", ranges);
                if round > 0 {
                    let kept = txn.get_map(crate::RAW_INLINES).unwrap();
                    kept.insert(&mut txn, "mark", Any::Null);
                }
            }
            last.insert(*told.lock().unwrap());
            now.fetch_add(600, Ordering::Relaxed);
            delete(&doc, 6, 10, &now);
            agree(&doc, &other);
            let own = || about(&doc, &other, &id)[0].clone();
            for _ in 0..2 {
                assert!(undo.undo());
                agree(&doc, &other);
                assert_eq!(own(), [(6, 10)]);
                assert!(undo.undo());
                agree(&doc, &other);
                assert_eq!(about(&doc, &other, &id), [[(0, 5)], [(0, 5)], [(0, 5)]]);
                assert!(undo.redo());
                agree(&doc, &other);
                assert_eq!(own(), [(6, 10)]);
                assert!(undo.redo());
                agree(&doc, &other);
            }
        }
        assert_eq!(last, HashSet::from([COMMENTS, crate::RAW_INLINES]));
    }

    #[test]
    fn a_comment_that_arrives_between_two_undos_keeps_its_letter() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        agree(&doc, &other);
        let id = comment(&other, 1, 2);
        delete(&doc, 1, 2, &now);
        delete(&doc, 0, 1, &now);
        assert!(undo.undo() && undo.undo());
        agree(&doc, &other);
        // The second letter goes again, the first one stays as it was brought back.
        assert!(undo.redo());
        agree(&doc, &other);
        assert!(undo.undo());
        agree(&doc, &other);
        assert_eq!(about(&doc, &other, &id), [[(1, 2)], [(1, 2)], [(1, 2)]]);
    }

    #[test]
    fn undo_leaves_the_references_behind_the_words_it_brings_back() {
        let reference = |id: f64, attrs: Attrs| RawOp::InsertEmbed {
            index: 5,
            kind: "field".into(),
            payload: vec![
                ("modelKind".into(), Any::from("commentReference")),
                ("commentId".into(), Any::from(id)),
            ],
            attrs,
        };
        let suggested = r#"{"id":"7","author":"Ada","date":"2026-01-01T00:00:00Z"}"#;
        let look = Attrs::from([(crate::INS.into(), Any::from_json(suggested).unwrap())]);
        let on_the_word = |id: &str| RawOp::SetComment {
            id: id.into(),
            ranges: vec![(0, 5)],
            author: "Ada".into(),
            date: "2026-01-01T00:00:00Z".into(),
            body: Any::from("Why?"),
        };
        // Save writes a reference that strays behind what was typed beside its range.
        for (typed, tracked, left) in [
            (false, false, 2),
            (false, true, 2),
            (true, false, 0),
            (true, true, 1),
        ] {
            let (doc, undo, now) = headings();
            let other = EditingDoc::new(300);
            let ctx = EditCtx::local("", "");
            let ops = vec![
                on_the_word("1"),
                on_the_word("2"),
                reference(2.0, if tracked { look.clone() } else { Attrs::new() }),
                reference(1.0, Attrs::new()),
            ];
            doc.apply_raw_ops(BODY, ops, &ctx).unwrap();
            if typed {
                let behind = Position::new(BODY, 5);
                doc.insert_text(&ctx, behind, "x", FormatPolicy::Inherit)
                    .unwrap();
            }
            now.fetch_add(600, Ordering::Relaxed);
            agree(&doc, &other);
            delete(&doc, 0, 5, &now);
            agree(&doc, &other);
            assert!(undo.undo());
            agree(&doc, &other);
            for doc in [&doc, &other] {
                let held = doc.story_segments(BODY).unwrap();
                let held = held.iter().filter(|segment| {
                    matches!(&segment.content, SegmentContent::OtherEmbed { payload, .. }
                        if payload.get("modelKind") == Some(&Any::from("commentReference")))
                });
                assert_eq!(held.count(), left);
                assert_eq!(doc.list_revisions().unwrap().len(), usize::from(tracked));
                for id in ["1", "2"] {
                    let ranges = doc.resolve_comment(id).unwrap();
                    assert_eq!((ranges[0].start, ranges[0].end), (0, 5));
                }
            }
        }
    }

    #[test]
    fn undo_writes_no_range_of_a_comment_whose_words_it_has_not_brought_back() {
        let (doc, undo, now) = headings();
        let other = EditingDoc::new(300);
        let (kept, half) = (comment(&doc, 0, 5), comment(&doc, 6, 10));
        now.fetch_add(600, Ordering::Relaxed);
        agree(&doc, &other);
        let anchors = |id: &str| {
            let txn = doc.yrs_doc().transact();
            let comments = txn.get_map(COMMENTS).unwrap();
            let comment = comments.get(&txn, id).unwrap().cast::<MapRef>().unwrap();
            comment.get(&txn, "anchors").unwrap()
        };
        let before = anchors(&kept);
        // The first half goes, then the second one, and only that comes back.
        delete(&doc, 6, 8, &now);
        let first = anchors(&half);
        delete(&doc, 6, 8, &now);
        assert!(undo.undo());
        agree(&doc, &other);
        assert_eq!(anchors(&kept), before);
        let start = |value: Out| {
            let Out::Any(Any::Array(anchors)) = value else {
                panic!("anchors are a list");
            };
            crate::decode_anchor(&anchors[0]).unwrap().start
        };
        assert_eq!(start(anchors(&half)), start(first));
        assert!(undo.undo());
        agree(&doc, &other);
        assert_eq!(about(&doc, &other, &half)[1], [(6, 10)]);
    }

    #[test]
    fn joins_in_a_manual_step_stay_one_step() {
        let (doc, undo, now) = headings();
        let opened = doc.paragraphs(BODY).unwrap();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        join(&doc, 0, &now);
        join(&doc, 0, &now);
        assert!(undo.undo());
        assert_eq!(doc.paragraphs(BODY).unwrap(), opened);
        assert!(!undo.can_undo());
    }

    #[test]
    fn manual_capture_spans_time_and_stories_until_a_boundary() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        undo.track(&doc);
        undo.select_story(BODY);
        append(&doc, BODY, "a");
        now.fetch_add(86_400_000, Ordering::Relaxed);
        undo.select_story(HEADER);
        append(&doc, HEADER, "b");
        undo.add_undo_barrier();
        append(&doc, BODY, "c");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "bodya");
        assert_eq!(text(&doc, HEADER), "headerb");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
        assert_eq!(text(&doc, HEADER), "header");
        assert_eq!(undo.changed_stories(), [BODY, HEADER]);
        assert!(!undo.undo());
        assert!(undo.redo());
        assert_eq!(text(&doc, BODY), "bodya");
        assert_eq!(text(&doc, HEADER), "headerb");
    }

    #[test]
    fn manual_capture_excludes_remote_transactions() {
        let doc = seed();
        let peer = EditingDoc::new(200);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let (undo, now) = stepped_session();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        undo.track(&doc);
        append(&doc, BODY, "a");
        append(&peer, HEADER, "remote");
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        now.fetch_add(600, Ordering::Relaxed);
        append(&doc, BODY, "b");
        assert!(undo.undo());
        assert_eq!(text(&doc, BODY), "body");
        assert_eq!(text(&doc, HEADER), "headerremote");
        assert!(!undo.undo());
    }

    #[test]
    fn switching_modes_and_repeating_a_mode_preserve_history() {
        let doc = seed();
        let (undo, now) = stepped_session();
        undo.track(&doc);
        append(&doc, BODY, "a");
        undo.set_capture_mode(UndoCaptureMode::Manual);
        append(&doc, BODY, "b");
        now.fetch_add(600, Ordering::Relaxed);
        undo.set_capture_mode(UndoCaptureMode::Manual);
        append(&doc, BODY, "c");
        undo.set_capture_mode(UndoCaptureMode::Auto);
        append(&doc, BODY, "d");
        append(&doc, BODY, "e");
        for expected in ["bodyabc", "bodya", "body"] {
            assert!(undo.undo());
            assert_eq!(text(&doc, BODY), expected);
        }
        assert!(!undo.undo());
        undo.set_capture_mode(UndoCaptureMode::Manual);
        assert!(undo.can_redo());
        for expected in ["bodya", "bodyabc", "bodyabcde"] {
            assert!(undo.redo());
            assert_eq!(text(&doc, BODY), expected);
        }
    }

    #[test]
    fn session_is_inert_until_tracked() {
        let doc = seed();
        let undo = UndoSession::new();
        append(&doc, BODY, "seed");
        assert!(!undo.can_undo());
        assert!(!undo.undo());

        undo.track(&doc);
        assert!(!undo.can_undo());
        append(&doc, BODY, "!");
        assert!(undo.can_undo());
    }
}
