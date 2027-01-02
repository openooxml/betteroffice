use std::cell::Cell;
#[cfg(any(feature = "engine", test))]
use std::collections::BTreeSet;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};

#[cfg(any(feature = "engine", test))]
use serde::Serialize;
use yrs::sync::time::Clock;
#[cfg(any(feature = "engine", test))]
use yrs::types::{Event, PathSegment};
use yrs::undo::StackItem;
use yrs::{ClientID, Doc, ID, IdSet, Origin, ReadTxn, Transact};
#[cfg(any(feature = "engine", test))]
use yrs::{DeepObservable, Map, MapRef, Subscription};

use crate::{COMMENTS, EditError, EditResult, META, SHAPES, SLIDE_ORDER, SLIDES, STORIES};

use crate::DeckSession;

const CAPTURE_TIMEOUT_MS: u64 = 500;

#[cfg(test)]
type HistorySets = Vec<(yrs::IdSet, yrs::IdSet)>;
#[cfg(test)]
type ClientClockCounts = Vec<(yrs::ClientID, u64)>;
#[cfg(test)]
type HistoryCounts = Vec<(ClientClockCounts, ClientClockCounts)>;

/// Policy for grouping tracked local transactions.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum UndoCaptureMode {
    #[default]
    Auto,
    Manual,
}

struct CaptureClock {
    source: Arc<dyn Clock>,
    state: Mutex<CaptureClockState>,
}

struct CaptureClockState {
    mode: UndoCaptureMode,
    holds: usize,
    ticks: u64,
    last_source: u64,
}

impl CaptureClock {
    fn new(source: Arc<dyn Clock>) -> Self {
        Self {
            state: Mutex::new(CaptureClockState {
                mode: UndoCaptureMode::Auto,
                holds: 0,
                ticks: 1,
                last_source: source.now(),
            }),
            source,
        }
    }

    fn mode(&self) -> UndoCaptureMode {
        self.state.lock().unwrap().mode
    }

    fn set_mode(&self, mode: UndoCaptureMode) {
        self.state.lock().unwrap().mode = mode;
    }
}

impl Clock for CaptureClock {
    fn now(&self) -> u64 {
        let mut state = self.state.lock().unwrap();
        let now = self.source.now();
        let elapsed = match (state.mode, state.holds) {
            (UndoCaptureMode::Auto, 0) => now.saturating_sub(state.last_source),
            _ => 0,
        };
        state.last_source = now;
        state.ticks = state.ticks.saturating_add(elapsed);
        state.ticks
    }
}

struct CaptureClockHold(Arc<CaptureClock>);

impl Drop for CaptureClockHold {
    fn drop(&mut self) {
        self.0.state.lock().unwrap().holds -= 1;
    }
}

impl DeckSession {
    pub(crate) fn with_undo_capture<T>(
        &self,
        operation: impl FnOnce() -> EditResult<T>,
    ) -> EditResult<T> {
        self.automatic_undo_barrier();
        let clock = self.undo.borrow().clock.clone();
        clock.state.lock().unwrap().holds += 1;
        let hold = CaptureClockHold(clock);
        let result = operation();
        drop(hold);
        self.automatic_undo_barrier();
        result
    }
}

/// A grouping or ungrouping: its shapes, their group among them, and what it overwrote in them.
#[derive(Clone, Default)]
pub(crate) struct Regrouped {
    pub shapes: HashSet<String>,
    pub overwrote: IdSet,
}

impl Regrouped {
    pub(crate) fn merge_with(&mut self, other: Self) {
        self.shapes.extend(other.shapes);
        self.overwrote.merge_with(other.overwrote);
    }
}

/// An undo step, and in it the shapes that it regrouped: they are gone with it.
type Step = StackItem<HashSet<String>>;
type Steps = yrs::undo::UndoManager<HashSet<String>>;

pub struct DeckUndoManager {
    clock: Arc<CaptureClock>,
    inner: Steps,
    kept: Arc<AtomicBool>,
    noted: Arc<Mutex<HashSet<String>>>,
    /// Whether a step here ever regrouped shapes: without one, undo has nothing to look for.
    regrouped: Cell<bool>,
    #[cfg(test)]
    looked_at: Cell<usize>,
    client_id: u64,
    tables: HashMap<String, IdSet>,
    /// How many undo items may point to content that an undo or redo has since put back as new.
    replaced: Option<usize>,
    /// Of each step that put text of the file back: the ids that were deleted, and the new ones.
    put_back: Vec<(IdSet, IdSet)>,
    #[cfg(any(feature = "engine", test))]
    history: Option<HistoryObserver>,
}

#[cfg(any(feature = "engine", test))]
#[derive(Default, Serialize, hyperfly_core::typed::Encode)]
#[serde(rename_all = "camelCase")]
pub struct HistoryReceipt {
    pub applied: bool,
    pub changed_slide_ids: BTreeSet<String>,
    pub deck_size_changed: bool,
    pub slide_order_changed: bool,
}

#[cfg(test)]
thread_local! {
    /// Whether anybody could have written at the moment the last save began.
    pub(crate) static OPEN_AS_A_SAVE_BEGAN: std::cell::Cell<Option<bool>> =
        const { std::cell::Cell::new(None) };
}

#[cfg(any(feature = "engine", test))]
#[derive(Default)]
struct HistoryState {
    owners: HashMap<String, String>,
    indexed_slides: HashSet<String>,
    comment_slides: HashMap<String, String>,
    /// Whether two slides have claimed the same id, which `owners` cannot tell.
    shared_ids: bool,
    receipt: Option<HistoryReceipt>,
    unpublished: Option<Unpublished>,
    unsaved: Option<Unpublished>,
    /// How many saves have begun.
    saves: u64,
}

#[cfg(any(feature = "engine", test))]
impl HistoryState {
    /// Returns whether `slide_id` owned `id` already.
    fn claim(&mut self, id: String, slide_id: &str) -> bool {
        let previous = self.owners.insert(id, slide_id.to_owned());
        let same = previous.as_deref() == Some(slide_id);
        self.shared_ids |= previous.is_some() && !same;
        same
    }

    fn unsaved_since(&self, last: u64) -> Option<BTreeSet<String>> {
        let unsaved = self.unsaved.as_ref().filter(|_| self.saves == last);
        self.slides_in(unsaved)
    }

    /// The slides in `changes`, or `None` when any slide may be.
    fn slides_in(&self, changes: Option<&Unpublished>) -> Option<BTreeSet<String>> {
        let changes = changes?;
        if changes.every_slide || self.shared_ids {
            return None;
        }
        let owners = changes.unowned.iter().map(|key| self.owners.get(key));
        changes
            .slides
            .iter()
            .map(Some)
            .chain(owners)
            .map(Option::<&String>::cloned)
            .collect()
    }
}

/// What changed since the deck was last published, or last saved; the slide order, size and comments go out whole.
#[cfg(any(feature = "engine", test))]
#[derive(Default)]
struct Unpublished {
    every_slide: bool,
    slides: BTreeSet<String>,
    /// Shapes and stories that no slide was known to own when they changed.
    unowned: BTreeSet<String>,
}

#[cfg(any(feature = "engine", test))]
struct HistoryObserver {
    state: Arc<Mutex<HistoryState>>,
    _subscriptions: Vec<Subscription>,
}

#[cfg(any(feature = "engine", test))]
fn index_shape<T: ReadTxn>(txn: &T, state: &mut HistoryState, shape_id: &str, slide_id: &str) {
    if !state.claim(shape_id.to_owned(), slide_id) {
        refresh_shape(txn, state, shape_id, slide_id);
    }
}

#[cfg(any(feature = "engine", test))]
fn refresh_shape<T: ReadTxn>(txn: &T, state: &mut HistoryState, shape_id: &str, slide_id: &str) {
    let Ok(shape) = crate::deck::shape_ref(txn, shape_id) else {
        return;
    };
    let Ok(stories) = crate::deck::map_string_array(&shape, txn, "textStories") else {
        return;
    };
    for story in stories {
        if let Ok(key) = crate::table::storage_key(txn, &story) {
            state.claim(key, slide_id);
        }
        state.claim(story, slide_id);
    }
    let Ok(children) = crate::deck::map_string_array(&shape, txn, "children") else {
        return;
    };
    for child in children {
        index_shape(txn, state, &child, slide_id);
    }
}

#[cfg(any(feature = "engine", test))]
fn index_slide<T: ReadTxn>(txn: &T, state: &mut HistoryState, slide_id: &str) {
    let Ok(slide) = crate::deck::slide_ref(txn, slide_id) else {
        return;
    };
    state.indexed_slides.insert(slide_id.to_owned());
    if let Ok(order) = crate::deck::slide_shape_order(&slide, txn) {
        for id in crate::deck::string_array_ref(&order, txn) {
            index_shape(txn, state, &id, slide_id);
        }
    }
}

#[cfg(any(feature = "engine", test))]
impl DeckSession {
    pub(crate) fn enable_history_receipts(&self) -> EditResult<()> {
        let mut undo = self.undo.borrow_mut();
        if undo.history.is_some() {
            return Ok(());
        }
        let txn = self.doc.transact();
        let mut initial = HistoryState::default();
        for id in crate::deck::live_slide_ids(&txn)? {
            index_slide(&txn, &mut initial, &id);
        }
        for (id, value) in crate::deck::required_map(&txn, COMMENTS)?.iter(&txn) {
            if let Ok(map) = value.cast::<MapRef>()
                && let Some(slide_id) = crate::deck::map_string(&map, &txn, "slideId")
                && crate::deck::slide_ref(&txn, &slide_id).is_ok()
            {
                initial.comment_slides.insert(id.to_owned(), slide_id);
            }
        }
        let state = Arc::new(Mutex::new(initial));
        let mut subscriptions = Vec::new();
        for root in [SLIDES, SHAPES, STORIES, COMMENTS, META] {
            let map = crate::deck::required_map(&txn, root)?;
            let state = state.clone();
            subscriptions.push(map.observe_deep(move |txn, events| {
                let mut state = state.lock().unwrap();
                let mut keys = BTreeSet::new();
                for event in events.iter() {
                    if let Some(PathSegment::Key(key)) = event.path().front() {
                        keys.insert(key.to_string());
                    } else if let Event::Map(event) = event {
                        keys.extend(event.keys(txn).keys().map(|key| key.to_string()));
                    }
                }
                for key in keys {
                    let known = if root == COMMENTS {
                        &state.comment_slides
                    } else {
                        &state.owners
                    };
                    let previous_owner = known.get(&key).cloned();
                    let owner = match root {
                        SLIDES => Some(key.clone()),
                        COMMENTS => txn
                            .get_map(COMMENTS)
                            .and_then(|map| map.get(txn, &key))
                            .and_then(|value| value.cast::<MapRef>().ok())
                            .and_then(|map| crate::deck::map_string(&map, txn, "slideId"))
                            .or_else(|| previous_owner.clone()),
                        _ => previous_owner.clone(),
                    };
                    let HistoryState {
                        unpublished,
                        unsaved,
                        ..
                    } = &mut *state;
                    for changes in [unpublished, unsaved].into_iter().flatten() {
                        match (&owner, root) {
                            (_, COMMENTS) => {}
                            (_, META) => changes.every_slide |= key != "schemaVersion",
                            (Some(id), _) => {
                                changes.slides.insert(id.clone());
                            }
                            (None, _) => {
                                changes.unowned.insert(key.clone());
                            }
                        }
                    }
                    if let Some(receipt) = &mut state.receipt {
                        if root == META {
                            if key == "widthEmu" || key == "heightEmu" {
                                receipt.deck_size_changed = true;
                            } else {
                                receipt
                                    .changed_slide_ids
                                    .extend(crate::deck::live_slide_ids(txn).unwrap_or_default());
                            }
                        }
                        if let Some(id) = &owner
                            && crate::deck::slide_ref(txn, id).is_ok()
                        {
                            receipt.changed_slide_ids.insert(id.clone());
                        }
                        if root == COMMENTS {
                            receipt.changed_slide_ids.extend(
                                previous_owner.filter(|id| crate::deck::slide_ref(txn, id).is_ok()),
                            );
                        }
                    }
                    if root == SLIDES {
                        index_slide(txn, &mut state, &key);
                    } else if let Some(id) = owner {
                        if root == SHAPES {
                            refresh_shape(txn, &mut state, &key, &id);
                        } else if root == COMMENTS {
                            state.comment_slides.insert(key, id);
                        }
                    }
                }
            }));
        }
        let order = txn
            .get_array(SLIDE_ORDER)
            .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))?;
        let order_state = state.clone();
        subscriptions.push(order.observe_deep(move |txn, _| {
            let mut state = order_state.lock().unwrap();
            for id in crate::deck::live_slide_ids(txn).unwrap_or_default() {
                if !state.indexed_slides.contains(&id) {
                    index_slide(txn, &mut state, &id);
                }
            }
            if let Some(receipt) = &mut state.receipt {
                receipt.slide_order_changed = true;
            }
        }));
        undo.history = Some(HistoryObserver {
            state,
            _subscriptions: subscriptions,
        });
        Ok(())
    }

    /// The slides that changed since `mark_published`, or `None` when any slide may have.
    pub(crate) fn unpublished_slides(&self) -> EditResult<Option<BTreeSet<String>>> {
        self.enable_history_receipts()?;
        let undo = self.undo.borrow();
        let state = undo.history.as_ref().unwrap().state.lock().unwrap();
        Ok(state.slides_in(state.unpublished.as_ref()))
    }

    /// The number of the save that begins here, and the slides that changed since the save `last`
    /// began: none when any slide may have, or when another save has begun since. What changes from
    /// now on is for the next one.
    pub(crate) fn mark_saved(&self, last: u64) -> Option<(u64, Option<BTreeSet<String>>)> {
        #[cfg(test)]
        OPEN_AS_A_SAVE_BEGAN.set(Some(self.doc.try_transact_mut().is_ok()));
        let undo = self.undo.borrow();
        let mut state = undo.history.as_ref()?.state.lock().unwrap();
        let changed = state.unsaved_since(last);
        state.unsaved = Some(Unpublished::default());
        state.saves += 1;
        Some((state.saves, changed))
    }

    #[cfg(test)]
    pub(crate) fn unsaved_slides(&self, last: u64) -> Option<BTreeSet<String>> {
        let undo = self.undo.borrow();
        let state = undo.history.as_ref()?.state.lock().unwrap();
        state.unsaved_since(last)
    }

    pub(crate) fn mark_published(&self) {
        if let Some(history) = &self.undo.borrow().history {
            history.state.lock().unwrap().unpublished = Some(Unpublished::default());
        }
    }

    pub fn history_step(&self, redo: bool) -> EditResult<HistoryReceipt> {
        self.enable_history_receipts()?;
        let state = (self.undo.borrow().history.as_ref().unwrap().state).clone();
        state.lock().unwrap().receipt = Some(HistoryReceipt::default());
        let applied = self.step_history(redo);
        let mut receipt = state.lock().unwrap().receipt.take().unwrap();
        receipt.applied = applied;
        let txn = self.doc.transact();
        receipt
            .changed_slide_ids
            .retain(|id| crate::deck::slide_ref(&txn, id).is_ok());
        Ok(receipt)
    }
}

impl DeckUndoManager {
    pub(crate) fn new(doc: &Doc, client_id: u64) -> EditResult<Self> {
        let clock = Arc::new(CaptureClock::new(default_clock()));
        let kept = Arc::new(AtomicBool::new(false));
        let noted = Arc::default();
        let stacks = (Vec::new(), Vec::new());
        let inner = build_inner(doc, client_id, &clock, &kept, &noted, stacks)?;
        Ok(Self {
            inner,
            clock,
            kept,
            noted,
            regrouped: Cell::new(false),
            #[cfg(test)]
            looked_at: Cell::new(0),
            client_id,
            tables: HashMap::new(),
            replaced: None,
            put_back: Vec::new(),
            #[cfg(any(feature = "engine", test))]
            history: None,
        })
    }

    /// Takes over the history of `from`, whose document `doc` is a copy of. A copy does not know
    /// what was put back in place of what, so the items that may need it are left out.
    pub(crate) fn adopt_history(&mut self, doc: &Doc, from: &Self) -> EditResult<()> {
        self.clock.set_mode(from.capture_mode());
        self.kept.store(from.ever_kept(), Ordering::Relaxed);
        self.tables = from.tables.clone();
        self.regrouped = from.regrouped.clone();
        let copied = |items: &[Step]| -> Vec<_> {
            let items = items.iter();
            items
                .map(|item| {
                    let (deletions, insertions) = (item.deletions(), item.insertions());
                    let (deletions, insertions) = (deletions.clone(), insertions.clone());
                    Step::with_meta(doc.guid(), deletions, insertions, item.meta().clone())
                })
                .collect()
        };
        let undo = from.inner.undo_stack().get(from.replaced.unwrap_or(0)..);
        let undo = copied(undo.unwrap_or_default());
        let redo = match from.replaced {
            Some(_) => Vec::new(),
            None => copied(from.inner.redo_stack()),
        };
        self.inner = self.built(doc, undo, redo)?;
        Ok(())
    }

    /// Knows in a copy of the document what was put back in it.
    pub(crate) fn adopt_put_back(&mut self, from: &Self) {
        self.put_back = from.put_back.clone();
    }

    /// Ties `changes` to the table or the slide's visibility `id`, so its history can be dropped on
    /// its own.
    pub(crate) fn track_structure(&mut self, id: &str, changes: IdSet) {
        self.tables
            .entry(id.to_owned())
            .or_default()
            .merge_with(changes);
    }

    pub(crate) fn adopt_tables(&mut self, stage: &Self) {
        for (shape_id, changes) in &stage.tables {
            self.track_structure(shape_id, changes.clone());
        }
    }

    pub(crate) fn tracked_tables(&self) -> impl Iterator<Item = &String> {
        self.tables.keys()
    }

    /// Drops every undo and redo item that changed the structure of table `shape_id`.
    pub(crate) fn drop_table(&mut self, doc: &Doc, shape_id: &str) -> EditResult<()> {
        match self.tables.remove(shape_id) {
            Some(changes) => self.drop_touching(doc, &changes),
            None => Ok(()),
        }
    }

    fn built(&self, doc: &Doc, undo: Vec<Step>, redo: Vec<Step>) -> EditResult<Steps> {
        let (clock, kept, noted) = (&self.clock, &self.kept, &self.noted);
        build_inner(doc, self.client_id, clock, kept, noted, (undo, redo))
    }

    /// The shapes that the step being made regroups; none once it is made.
    pub(crate) fn note(&self, shapes: HashSet<String>) {
        self.regrouped
            .set(self.regrouped.get() || !shapes.is_empty());
        *self.noted.lock().unwrap() = shapes;
    }

    /// Drops the steps that something `regrouped` outside the history has left without ground:
    /// those that wrote what it overwrote, and those that regrouped its shapes, whose undo would
    /// bring back a part of a group. A regrouping before a dropped one on the same shapes goes
    /// with it, one after it stays. What would be redone after a dropped step goes too.
    pub(crate) fn drop_regrouped(&mut self, doc: &Doc, regrouped: Regrouped) -> EditResult<()> {
        let Regrouped {
            mut shapes,
            overwrote,
        } = regrouped;
        let falls = |step: &Step, shapes: &HashSet<String>| {
            touches(step, &overwrote) || !step.meta().is_disjoint(shapes)
        };
        let (undo, redo) = (self.inner.undo_stack(), self.inner.redo_stack());
        let last = redo.iter().rposition(|step| falls(step, &shapes));
        let redo_left = &redo[last.map_or(0, |at| at + 1)..];
        let mut undo_left = Vec::new();
        for step in undo.iter().rev() {
            if falls(step, &shapes) {
                shapes.extend(step.meta().iter().cloned());
            } else {
                undo_left.push(step.clone());
            }
        }
        if undo_left.len() + redo_left.len() == undo.len() + redo.len() {
            return Ok(());
        }
        undo_left.reverse();
        let redo_left = redo_left.to_vec();
        self.inner = self.built(doc, undo_left, redo_left)?;
        Ok(())
    }

    /// Drops every undo and redo item that inserted or deleted any of `changes`.
    pub(crate) fn drop_touching(&mut self, doc: &Doc, changes: &IdSet) -> EditResult<()> {
        let keep = |stack: &[Step]| -> Vec<_> {
            stack
                .iter()
                .filter(|item| !touches(item, changes))
                .cloned()
                .collect()
        };
        let undo = keep(self.inner.undo_stack());
        let redo = keep(self.inner.redo_stack());
        if undo.len() == self.inner.undo_stack().len()
            && redo.len() == self.inner.redo_stack().len()
        {
            return Ok(());
        }
        self.inner = self.built(doc, undo, redo)?;
        Ok(())
    }

    /// Takes `changes` out of the last step, so that its undo leaves them as they are.
    pub(crate) fn leave_out(&mut self, doc: &Doc, changes: &IdSet) -> EditResult<()> {
        let mut undo = self.inner.undo_stack().to_vec();
        let redo = self.inner.redo_stack().to_vec();
        if let Some(last) = undo.last_mut() {
            let (deletions, insertions) = (last.deletions(), last.insertions());
            *last = Step::with_meta(
                doc.guid(),
                deletions.diff(changes),
                insertions.diff(changes),
                last.meta().clone(),
            );
        }
        self.inner = self.built(doc, undo, redo)?;
        Ok(())
    }

    /// Drops what the last undo or redo left for its way back.
    pub(crate) fn forget_step(&mut self, doc: &Doc, redo: bool) {
        let mut undo = self.inner.undo_stack().to_vec();
        let mut again = self.inner.redo_stack().to_vec();
        let way_back = if redo { &mut undo } else { &mut again };
        way_back.pop();
        self.replaced = self.replaced.map(|replaced| replaced.min(undo.len()));
        if let Ok(inner) = self.built(doc, undo, again) {
            self.inner = inner;
        }
    }

    pub(crate) fn step(&mut self, redo: bool) -> bool {
        let stacks = |inner: &Steps| {
            if redo {
                (inner.redo_stack().last().cloned(), inner.undo_stack().len())
            } else {
                (inner.undo_stack().last().cloned(), inner.redo_stack().len())
            }
        };
        let items = |inner: &Steps| inner.undo_stack().len() + inner.redo_stack().len();
        let all = items(&self.inner);
        let (popped, before) = stacks(&self.inner);
        let puts_back = popped
            .as_ref()
            .is_some_and(|item| !item.deletions().is_empty());
        let next = self.next_put_back(redo);
        let regrouped = self.regrouped_steps(redo);
        let applied = if redo {
            self.inner.redo_blocking()
        } else {
            self.inner.undo_blocking()
        };
        let target = if redo {
            self.inner.undo_stack()
        } else {
            self.inner.redo_stack()
        };
        if applied
            && target.len() > before
            && let (Some(popped), Some(pushed)) = (popped, target.last())
        {
            let steps = match redo {
                true => self.inner.redo_stack(),
                false => self.inner.undo_stack(),
            };
            if let Some((_, deleted)) = next.filter(|(left, _)| *left == steps.len()) {
                let added = pushed.insertions().clone();
                // What comes back once more takes the place of what stood for it before.
                match self.put_back.iter_mut().find(|(_, now)| *now == deleted) {
                    Some((_, now)) => *now = added,
                    None => self.put_back.push((deleted, added)),
                }
            }
            let pushed = pushed.insertions().merge(pushed.deletions());
            for changes in self.tables.values_mut() {
                if touches(&popped, changes) {
                    changes.merge_with(pushed.clone());
                }
            }
            let left = steps.len();
            if let Some(shapes) = regrouped
                .into_iter()
                .nth(left)
                .filter(|one| !one.is_empty())
            {
                self.carry_regrouped(shapes, redo);
            }
        }
        let left = self.inner.undo_stack().len();
        // Fewer items than before: the step skipped some without effect, which may put back too.
        self.replaced = match applied && (puts_back || items(&self.inner) < all) {
            true => Some(left),
            false => self.replaced.map(|replaced| replaced.min(left)),
        };
        applied
    }

    /// The shapes each step of one stack regrouped, or nothing where none ever did.
    fn regrouped_steps(&self, redo: bool) -> Vec<HashSet<String>> {
        if !self.regrouped.get() {
            return Vec::new();
        }
        let steps = match redo {
            true => self.inner.redo_stack(),
            false => self.inner.undo_stack(),
        };
        let shapes = |step: &Step| {
            #[cfg(test)]
            self.looked_at.set(self.looked_at.get() + 1);
            step.meta().clone()
        };
        steps.iter().map(shapes).collect()
    }

    /// Notes the shapes a step regrouped in the way back that its undo or redo has just left.
    fn carry_regrouped(&mut self, shapes: HashSet<String>, redo: bool) {
        let Some(doc) = self.inner.docs().next().cloned() else {
            return;
        };
        let mut undo = self.inner.undo_stack().to_vec();
        let mut again = self.inner.redo_stack().to_vec();
        let way_back = if redo { &mut undo } else { &mut again };
        if let Some(last) = way_back.last_mut() {
            last.meta = shapes;
        }
        if let Ok(inner) = self.built(&doc, undo, again) {
            self.inner = inner;
        }
    }

    /// The next step that puts text of the file back, by the number of steps then left, and what it
    /// puts back. A step that deleted only what it made puts nothing back and is passed over.
    fn next_put_back(&self, redo: bool) -> Option<(usize, IdSet)> {
        let steps = match redo {
            true => self.inner.redo_stack(),
            false => self.inner.undo_stack(),
        };
        let file = ClientID::new(crate::BOOTSTRAP_CLIENT_ID);
        let mut steps = steps.iter().enumerate().rev();
        let (left, deleted) = steps.find_map(|(left, step)| {
            let deleted = step.deletions().diff(step.insertions());
            let next = step.deletions().is_empty() || !deleted.is_empty();
            next.then_some((left, deleted))
        })?;
        let from_file = deleted.iter().any(|(client, _)| *client == file);
        let again = !deleted.is_empty() && !self.put_back.is_empty();
        (from_file || again).then_some((left, deleted))
    }

    /// The ids the file gave the letters that an undo or redo put back as new. `letters` are those of
    /// one text, the deleted ones among them. Yrs puts a piece right in front of the deleted one, so
    /// what a step deleted and what it put back for that stand in the same order.
    pub(crate) fn file_ids(&self, letters: &[(char, ID)]) -> HashMap<ID, ID> {
        if self.put_back.is_empty() {
            return HashMap::new();
        }
        let places = letters.iter().enumerate().map(|(at, (_, id))| (*id, at));
        let places: BTreeMap<ID, usize> = places.collect();
        let in_order = |ids: &IdSet| {
            let mut order = Vec::new();
            for (&client, ranges) in ids.iter() {
                for range in ranges.iter() {
                    let ids = ID::new(client, range.start)..ID::new(client, range.end);
                    order.extend(places.range(ids).map(|(_, at)| *at));
                }
            }
            order.sort_unstable();
            order
        };
        let text = |order: &[usize]| order.iter().map(|&at| letters[at].0).collect::<String>();
        let mut file = HashMap::new();
        for (deleted, added) in &self.put_back {
            let (before, now) = (in_order(deleted), in_order(added));
            if text(&before) != text(&now) {
                continue;
            }
            for (before, now) in before.into_iter().zip(now) {
                let before = letters[before].1;
                let first = match before.client.get() == crate::BOOTSTRAP_CLIENT_ID {
                    true => Some(before),
                    false => file.get(&before).copied(),
                };
                if let Some(first) = first {
                    file.insert(letters[now].1, first);
                }
            }
        }
        file
    }

    pub(crate) fn assert_replay_capture(&self) -> Result<(), crate::peer::PeerError> {
        if self.capture_mode() != UndoCaptureMode::Manual {
            return Err(crate::peer::PeerError::new(
                "capturePolicy",
                "replay requires manual undo capture",
            ));
        }
        Ok(())
    }

    /// Whether retained Yrs items may still reference deleted parents.
    pub(crate) fn ever_kept(&self) -> bool {
        self.kept.load(Ordering::Relaxed)
    }

    pub(crate) fn diagnostics(&self) -> (usize, usize) {
        (self.inner.undo_stack().len(), self.inner.redo_stack().len())
    }

    #[cfg(test)]
    pub(crate) fn stack_diagnostics(&self) -> (HistorySets, HistorySets) {
        let capture = |stack: &[Step]| {
            stack
                .iter()
                .map(|item| (item.deletions().clone(), item.insertions().clone()))
                .collect()
        };
        (
            capture(self.inner.undo_stack()),
            capture(self.inner.redo_stack()),
        )
    }

    #[cfg(test)]
    pub(crate) fn stack_clock_counts(&self) -> (HistoryCounts, HistoryCounts) {
        let counts = |set: &yrs::IdSet| -> ClientClockCounts {
            set.iter()
                .map(|(client, ranges)| {
                    let count = ranges
                        .iter()
                        .map(|range| u64::from(range.end - range.start))
                        .sum();
                    (*client, count)
                })
                .collect()
        };
        let capture = |stack: &[Step]| -> HistoryCounts {
            stack
                .iter()
                .map(|item| (counts(item.deletions()), counts(item.insertions())))
                .collect()
        };
        (
            capture(self.inner.undo_stack()),
            capture(self.inner.redo_stack()),
        )
    }

    pub fn capture_mode(&self) -> UndoCaptureMode {
        self.clock.mode()
    }

    pub fn set_capture_mode(&mut self, mode: UndoCaptureMode) {
        if self.capture_mode() != mode {
            self.add_undo_barrier();
            self.clock.set_mode(mode);
        }
    }

    pub fn undo(&mut self) -> bool {
        self.step(false)
    }

    pub fn redo(&mut self) -> bool {
        self.step(true)
    }

    pub fn clear(&mut self) {
        self.inner.clear_all();
        self.inner.reset();
        self.tables.clear();
        self.regrouped.set(false);
        self.replaced = None;
    }

    pub fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    pub fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    pub fn add_undo_barrier(&mut self) {
        self.inner.reset();
    }
}

fn touches(item: &Step, changes: &IdSet) -> bool {
    !item.insertions().intersect(changes).is_empty()
        || !item.deletions().intersect(changes).is_empty()
}

fn build_inner(
    doc: &Doc,
    client_id: u64,
    clock: &Arc<CaptureClock>,
    kept: &Arc<AtomicBool>,
    noted: &Arc<Mutex<HashSet<String>>>,
    (init_undo_stack, init_redo_stack): (Vec<Step>, Vec<Step>),
) -> EditResult<Steps> {
    let txn = doc.transact();
    let order = txn
        .get_array(SLIDE_ORDER)
        .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))?;
    let slides = txn
        .get_map(SLIDES)
        .ok_or_else(|| EditError::InvalidState("missing slides map".to_owned()))?;
    let shapes = txn
        .get_map(SHAPES)
        .ok_or_else(|| EditError::InvalidState("missing shapes map".to_owned()))?;
    let stories = txn
        .get_map(STORIES)
        .ok_or_else(|| EditError::InvalidState("missing stories map".to_owned()))?;
    let comments = txn
        .get_map(COMMENTS)
        .ok_or_else(|| EditError::InvalidState("missing comments map".to_owned()))?;
    let meta = txn
        .get_map(META)
        .ok_or_else(|| EditError::InvalidState("missing meta map".to_owned()))?;
    drop(txn);
    let options = yrs::undo::Options {
        capture_timeout_millis: CAPTURE_TIMEOUT_MS,
        tracked_origins: HashSet::from([Origin::from(client_id)]),
        capture_transaction: None,
        timestamp: clock.clone(),
        init_undo_stack,
        init_redo_stack,
    };
    let mut inner = yrs::undo::UndoManager::with_options(options);
    inner.expand_scope(doc, &order);
    inner.expand_scope(doc, &slides);
    inner.expand_scope(doc, &shapes);
    inner.expand_scope(doc, &stories);
    inner.expand_scope(doc, &comments);
    inner.expand_scope(doc, &meta);
    let flag = Arc::clone(kept);
    inner.observe_item_added_with("kept", move |_, _| flag.store(true, Ordering::Relaxed));
    let write = |noted: Arc<Mutex<HashSet<String>>>| {
        move |_: &yrs::TransactionMut, step: &mut yrs::undo::Event<HashSet<String>>| {
            step.meta_mut().extend(noted.lock().unwrap().drain());
        }
    };
    inner.observe_item_added_with("regrouped", write(Arc::clone(noted)));
    inner.observe_item_updated_with("regrouped", write(Arc::clone(noted)));
    Ok(inner)
}

fn default_clock() -> Arc<dyn Clock> {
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
        Arc::new(move || ticks.fetch_add(CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{EditCtx, ReadRequest, ShapeDraft, ShapeRect, TextStyle};

    fn session() -> DeckSession {
        let mut package = pptx_parse::PptxPackage::default();
        package.presentation.width_emu = 9144000;
        package.presentation.height_emu = 6858000;
        DeckSession::from_package_with_fingerprint(package, "history-receipts".to_owned(), 7)
            .unwrap()
    }

    #[test]
    fn undo_looks_for_regroupings_only_where_there_was_one() {
        let session = session();
        let context = crate::EditCtx::local("test");
        let slide = session.insert_slide(&context, 0, None).unwrap().slide_id;
        let steps = |session: &crate::DeckSession| session.undo.borrow().inner.undo_stack().len();
        // the steps that one undo looks at
        let looked_at = |session: &crate::DeckSession| {
            session.undo.borrow().looked_at.set(0);
            assert!(session.undo());
            session.undo.borrow().looked_at.get()
        };
        let shape = |name: &str| crate::PresetShapeDraft {
            name: name.to_owned(),
            geometry: "rect".to_owned(),
            rect: crate::ShapeRect {
                x: 0,
                y: 0,
                width: 10,
                height: 10,
            },
            fill: None,
            text: None,
            style: None,
            text_anchor: None,
        };
        let add = |name: &str| {
            let made = session.add_shape(&context, &slide, &shape(name));
            made.unwrap().shape_id
        };
        let ids = [add("one"), add("two")];
        for _ in 0..3 {
            add("more");
            session.add_undo_barrier();
        }
        assert_eq!(steps(&session), 3);
        assert_eq!(looked_at(&session), 0, "without a grouping");
        session.group_shapes(&context, &slide, &ids).unwrap();
        let fork = session.fork().unwrap();
        for one in [&session, &fork] {
            let all = steps(one);
            assert!(all > 0);
            assert_eq!(looked_at(one), all);
        }
        session.clear_undo_history();
        add("three");
        assert_eq!(looked_at(&session), 0);
    }

    #[test]
    fn letters_put_back_stand_for_those_of_the_file_in_the_order_of_the_text() {
        let id = |client, clock| ID::new(ClientID::new(client), clock);
        let ids = |client, clock, length| {
            let mut ids = IdSet::new();
            ids.insert(id(client, clock), length);
            ids
        };
        let file = crate::BOOTSTRAP_CLIENT_ID;
        let session = session();
        let mut undo = session.undo.borrow_mut();
        undo.put_back = vec![
            (ids(file, 0, 2), ids(7, 10, 2)),
            (ids(7, 10, 1), ids(7, 20, 1)),
            (ids(file, 5, 1), ids(7, 30, 1)),
        ];
        // "ab" came back in two pieces, the last one first, then "b" once more. "x" is not "y".
        let letters = [
            ('a', id(7, 11)),
            ('a', id(file, 0)),
            ('b', id(7, 20)),
            ('b', id(7, 10)),
            ('b', id(file, 1)),
            ('x', id(7, 30)),
            ('y', id(file, 5)),
        ];
        let found = undo.file_ids(&letters);
        assert_eq!(found.get(&id(7, 11)), Some(&id(file, 0)));
        assert_eq!(found.get(&id(7, 20)), Some(&id(file, 1)));
        assert_eq!(found.get(&id(7, 30)), None);
    }

    #[test]
    fn history_receipts_exclude_deleted_slides_for_text_and_meta_changes() {
        let session = session();
        let context = EditCtx::local("test");
        let deleted = session.insert_slide(&context, 0, None).unwrap().slide_id;
        let live = session.insert_slide(&context, 1, None).unwrap().slide_id;
        let shape = session
            .add_text_box(
                &context,
                &deleted,
                &ShapeDraft {
                    name: "Text".to_owned(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1000,
                        height: 1000,
                    },
                    text: "alpha".to_owned(),
                    style: TextStyle::default(),
                    text_anchor: None,
                    autofit: None,
                    text_insets: None,
                },
            )
            .unwrap();
        session.clear_undo_history();
        let story = format!("story:{}:0", shape.shape_id);
        session
            .insert_text(&context, &story, 0, "X", &TextStyle::default())
            .unwrap();
        session.add_undo_barrier();
        session
            .delete_slide(
                &EditCtx {
                    origin: crate::EditOrigin::Remote,
                    author: "peer".to_owned(),
                },
                &deleted,
            )
            .unwrap();
        session.enable_history_receipts().unwrap();
        assert!(
            session
                .history_step(false)
                .unwrap()
                .changed_slide_ids
                .is_empty()
        );
        {
            let mut txn = session.transact_for(&context);
            let meta = txn.get_map(META).unwrap();
            meta.insert(&mut txn, "title", "changed");
        }
        session.add_undo_barrier();
        for redo in [false, true] {
            assert_eq!(
                session.history_step(redo).unwrap().changed_slide_ids,
                BTreeSet::from([live.clone()])
            );
        }
    }

    #[test]
    fn history_receipts_scope_text_without_reading_untouched_slide() {
        let session = session();
        let context = EditCtx::local("test");
        session.set_undo_capture_mode(UndoCaptureMode::Manual);
        session.enable_history_receipts().unwrap();
        let mut slides = Vec::new();
        let mut shapes = Vec::new();
        for index in 0..2 {
            let slide = session.insert_slide(&context, index, None).unwrap();
            let shape = session
                .add_text_box(
                    &context,
                    &slide.slide_id,
                    &ShapeDraft {
                        name: "Text".to_owned(),
                        rect: ShapeRect {
                            x: 0,
                            y: 0,
                            width: 1000,
                            height: 1000,
                        },
                        text: "alpha".to_owned(),
                        style: TextStyle::default(),
                        text_anchor: None,
                        autofit: None,
                        text_insets: None,
                    },
                )
                .unwrap();
            slides.push(slide.slide_id);
            shapes.push(shape.shape_id);
        }
        session.add_undo_barrier();
        {
            let mut txn = session.doc.transact_mut_with(crate::REMOTE_ORIGIN);
            let shape = crate::deck::shape_ref(&txn, &shapes[1]).unwrap();
            shape.remove(&mut txn, "width");
        }
        assert!(session.snapshot().is_err());
        let story_id = format!("story:{}:0", shapes[0]);
        session
            .insert_text(&context, &story_id, 0, "Z", &TextStyle::default())
            .unwrap();
        session.add_undo_barrier();
        for (redo, text) in [(false, "alpha"), (true, "Zalpha")] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert_eq!(
                receipt.changed_slide_ids,
                BTreeSet::from([slides[0].clone()])
            );
            assert!(!receipt.deck_size_changed);
            assert!(!receipt.slide_order_changed);
            let read = session
                .read_command_content(&ReadRequest {
                    slide_ids: Some(vec![slides[0].clone()]),
                })
                .unwrap()
                .unwrap();
            let value = serde_json::to_value(read).unwrap();
            assert_eq!(value["stories"][0]["text"], text);
        }
        assert!(session.snapshot().is_err());
    }

    #[test]
    fn history_receipts_report_slide_order_and_deck_size() {
        let session = session();
        let context = EditCtx::local("test");
        session.enable_history_receipts().unwrap();
        session.set_undo_capture_mode(UndoCaptureMode::Manual);
        let slide = session.insert_slide(&context, 0, None).unwrap();
        session.add_undo_barrier();
        for redo in [false, true] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert!(receipt.slide_order_changed);
            assert!(!receipt.deck_size_changed);
            assert_eq!(
                receipt.changed_slide_ids,
                if redo {
                    BTreeSet::from([slide.slide_id.clone()])
                } else {
                    BTreeSet::new()
                }
            );
        }
        session.add_undo_barrier();
        {
            let mut txn = session.transact_for(&context);
            let meta = crate::deck::required_map(&txn, META).unwrap();
            meta.insert(&mut txn, "widthEmu", 1000_f64);
        }
        session.add_undo_barrier();
        for redo in [false, true] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert!(receipt.deck_size_changed);
            assert!(!receipt.slide_order_changed);
        }
    }
}
