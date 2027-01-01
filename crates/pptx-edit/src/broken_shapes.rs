//! Undoing a change that won over somebody else's at the same moment: Yrs takes the change away
//! and puts nothing back. A shape would lose its position or size, or the deck the size of its
//! slides, and no editor can read such a deck. A step that does this leaves them as they were, and
//! peers get both in one update.

use std::cell::RefCell;
use std::collections::HashMap;
use std::sync::{Arc, Mutex};

use yrs::types::{EntryChange, Event, PathSegment};
use yrs::updates::encoder::Encode;
use yrs::{Any, DeepObservable, Doc, IdSet, Map, MapRef, Out, Subscription, Transact, Update};

use crate::{EditResult, META, SHAPES};

const REPAIR_ORIGIN: &str = "pptx:repair";

/// Entries no shape can be read without.
const REQUIRED: [&str; 4] = ["x", "y", "width", "height"];

/// The deck's entries that hold the size of its slides.
const SLIDE_SIZE: [&str; 2] = ["widthEmu", "heightEmu"];

/// A shape or the deck, and the required entries the step took from it.
type Broken = (MapRef, Vec<(&'static str, Any)>);

#[derive(Default)]
struct Step {
    broken: Vec<Broken>,
    /// How many items the step wrote or deleted, and how many of them change nothing in the end.
    items: u32,
    idle_items: u32,
    /// Whether the step did it to a shape that is removed.
    removed: bool,
}

/// The shapes, and the size of the slides, that the undo or redo being run has broken.
#[derive(Clone, Default)]
pub(crate) struct BrokenShapes(Arc<Mutex<Step>>);

impl BrokenShapes {
    pub(crate) fn watch(&self, doc: &Doc) -> EditResult<[Subscription; 2]> {
        let txn = doc.transact();
        let shapes = crate::deck::required_map(&txn, SHAPES)?;
        let meta = crate::deck::required_map(&txn, META)?;
        drop(txn);
        let step = Arc::clone(&self.0);
        let slide_size = meta.observe_deep(move |txn, events| {
            let mut step = step.lock().unwrap();
            for event in events.iter() {
                if let Event::Map(event) = event
                    && event.path().is_empty()
                {
                    let (lost, idle_items) = taken(event.keys(txn), &SLIDE_SIZE);
                    step.idle_items += idle_items;
                    if !lost.is_empty() {
                        step.broken.push((event.target().clone(), lost));
                    }
                }
            }
            step.items = items_of(txn.insert_set()) + items_of(txn.delete_set());
        });
        let (step, live) = (Arc::clone(&self.0), shapes.clone());
        let shapes = shapes.observe_deep(move |txn, events| {
            let mut idle_items = 0;
            let mut removed = false;
            let broken = events.iter().filter_map(|event| {
                let Event::Map(event) = event else {
                    return None;
                };
                let shape = event.target();
                let Some(PathSegment::Key(id)) = event.path().front().cloned() else {
                    return None;
                };
                if live.get(txn, &id) != Some(Out::YMap(shape.clone())) {
                    return None;
                }
                let (lost, idle) = taken(event.keys(txn), &REQUIRED);
                idle_items += idle;
                removed |= !lost.is_empty() && !shape.contains_key(txn, "id");
                (!lost.is_empty()).then(|| (shape.clone(), lost))
            });
            let broken: Vec<_> = broken.collect();
            let mut step = step.lock().unwrap();
            step.broken.extend(broken);
            step.idle_items += idle_items;
            step.removed |= removed;
            step.items = items_of(txn.insert_set()) + items_of(txn.delete_set());
        });
        Ok([slide_size, shapes])
    }

    /// Gives back what the step took. Says whether nothing is left of the step.
    pub(crate) fn repair(&self, doc: &Doc) -> bool {
        let step = std::mem::take(&mut *self.0.lock().unwrap());
        if step.broken.is_empty() {
            return false;
        }
        let mut txn = doc.transact_mut_with(REPAIR_ORIGIN);
        for (map, lost) in step.broken {
            for (key, held) in lost {
                map.insert(&mut txn, key, held);
            }
        }
        !step.removed && step.items == step.idle_items
    }

    /// What to publish for a transaction that wrote `update`. A step that broke a shape is `held`
    /// back until its repair, the next transaction.
    pub(crate) fn publish(&self, update: &[u8], held: &RefCell<Vec<u8>>) -> Option<Vec<u8>> {
        if !self.0.lock().unwrap().broken.is_empty() {
            held.replace(update.to_vec());
            return None;
        }
        let step = held.take();
        if step.is_empty() {
            return Some(update.to_vec());
        }
        Some(yrs::merge_updates_v1([&step[..], update]).expect("both are updates of this deck"))
    }
}

/// A shape and the required entries it lacks.
type Lacking = (String, Vec<&'static str>);

/// The shapes that lost their position or size on the way from `deck` to `staged`, removed ones
/// among them: an undo can show those again. An undo in an earlier version sends such deletions.
/// None while `staged` waits for another update, which may bring what is missing.
pub(crate) fn lacking(deck: Option<&Doc>, staged: &Doc) -> Vec<Lacking> {
    let staged = staged.transact();
    if crate::staging::pending(&staged) {
        return Vec::new();
    }
    let Ok(shapes) = crate::deck::required_map(&staged, SHAPES) else {
        return Vec::new();
    };
    let deck = deck.map(|deck| deck.transact());
    let lost = shapes.iter(&staged).filter_map(|(id, shape)| {
        let Out::YMap(shape) = shape else { return None };
        let gone = |key: &&str| !shape.contains_key(&staged, key);
        let mut keys: Vec<_> = REQUIRED.into_iter().filter(gone).collect();
        if !keys.is_empty()
            && let Some(deck) = &deck
            && let Ok(shapes) = crate::deck::required_map(deck, SHAPES)
            && let Some(Out::YMap(shape)) = shapes.get(deck, id)
        {
            keys.retain(|key| shape.contains_key(deck, key));
        }
        (!keys.is_empty()).then(|| (id.to_owned(), keys))
    });
    lost.collect()
}

/// `incoming`, for the deck `state`, without the deletions of what `lacking` found.
pub(crate) fn without(state: &[u8], incoming: &Update, lost: Vec<Lacking>) -> Option<Update> {
    if incoming.delete_set().is_empty() {
        return None;
    }
    let bytes = incoming.encode_v1();
    let deletions = incoming.delete_set().encode_v1();
    let added = bytes.strip_suffix(&deletions[..])?;
    let with =
        |deletions: &IdSet| crate::decode_update_v1(&[added, &deletions.encode_v1()].concat()).ok();
    let before = crate::session_doc(1);
    crate::hydrate_doc(&before, state).ok()?;
    before
        .transact_mut()
        .apply_update(with(&IdSet::new())?)
        .ok()?;
    let mut txn = before.transact_mut();
    let shapes = crate::deck::required_map(&txn, SHAPES).ok()?;
    for (id, keys) in lost {
        if let Some(Out::YMap(shape)) = shapes.get(&txn, &id) {
            for key in keys {
                shape.remove(&mut txn, key);
            }
        }
    }
    let spared = txn.delete_set().clone();
    if spared.is_empty() {
        return None;
    }
    with(&incoming.delete_set().diff(&spared))
}

/// The `required` entries that a step took and put nothing in their place, and how many of its
/// items change nothing once they are back.
fn taken(
    changes: &HashMap<Arc<str>, EntryChange>,
    required: &[&'static str],
) -> (Vec<(&'static str, Any)>, u32) {
    let same =
        |change: &&EntryChange| matches!(change, EntryChange::Updated(old, new) if old == new);
    let unchanged = changes.values().filter(same).count();
    let held = |key: &&'static str| match changes.get(*key) {
        Some(EntryChange::Removed(Out::Any(held))) => Some((*key, held.clone())),
        _ => None,
    };
    let lost: Vec<_> = required.iter().filter_map(held).collect();
    let idle_items = 2 * unchanged + lost.len();
    (lost, idle_items as u32)
}

fn items_of(set: &IdSet) -> u32 {
    let ranges = set.iter().flat_map(|(_, ranges)| ranges.iter());
    ranges.map(|range| range.end - range.start).sum()
}

#[cfg(test)]
mod tests;
