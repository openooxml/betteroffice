//! Undoing a change that won over somebody else's at the same moment: Yrs takes the change away
//! and puts nothing back. A shape would lose its position or size, and no editor can read such a
//! deck. A step that does this leaves them as they were, and peers get both in one update.

use std::cell::RefCell;
use std::sync::{Arc, Mutex};

use yrs::types::{EntryChange, Event, PathSegment};
use yrs::{Any, DeepObservable, Doc, IdSet, Map, MapRef, Out, Subscription, Transact};

use crate::{EditResult, SHAPES};

const REPAIR_ORIGIN: &str = "pptx:repair";

/// Entries no shape can be read without.
const REQUIRED: [&str; 4] = ["x", "y", "width", "height"];

/// A shape and the required entries the step took from it.
type Shape = (MapRef, Vec<(&'static str, Any)>);

#[derive(Default)]
struct Step {
    broken: Vec<Shape>,
    /// Whether the step did more than that, or did it to a shape that is removed.
    more: bool,
}

/// The shapes that the undo or redo being run has broken.
#[derive(Clone, Default)]
pub(crate) struct BrokenShapes(Arc<Mutex<Step>>);

impl BrokenShapes {
    pub(crate) fn watch(&self, doc: &Doc) -> EditResult<Subscription> {
        let shapes = crate::deck::required_map(&doc.transact(), SHAPES)?;
        let (step, live) = (Arc::clone(&self.0), shapes.clone());
        Ok(shapes.observe_deep(move |txn, events| {
            let mut lost_items = 0;
            let mut more = false;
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
                let changes = event.keys(txn);
                let lost = REQUIRED
                    .into_iter()
                    .filter_map(|key| match changes.get(key) {
                        Some(EntryChange::Removed(Out::Any(held))) => Some((key, held.clone())),
                        _ => None,
                    });
                let lost: Vec<_> = lost.collect();
                lost_items += lost.len() as u32;
                more |= !lost.is_empty() && !shape.contains_key(txn, "id");
                (!lost.is_empty()).then(|| (shape.clone(), lost))
            });
            let broken = broken.collect();
            more |= items_of(txn.insert_set()) + items_of(txn.delete_set()) != lost_items;
            *step.lock().unwrap() = Step { broken, more };
        }))
    }

    /// Gives the shapes back what the step took. Says whether nothing is left of the step.
    pub(crate) fn repair(&self, doc: &Doc) -> bool {
        let Step { broken, more } = std::mem::take(&mut *self.0.lock().unwrap());
        if broken.is_empty() {
            return false;
        }
        let mut txn = doc.transact_mut_with(REPAIR_ORIGIN);
        for (shape, lost) in broken {
            for (key, held) in lost {
                shape.insert(&mut txn, key, held);
            }
        }
        !more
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

fn items_of(set: &IdSet) -> u32 {
    let ranges = set.iter().flat_map(|(_, ranges)| ranges.iter());
    ranges.map(|range| range.end - range.start).sum()
}

#[cfg(test)]
mod tests;
