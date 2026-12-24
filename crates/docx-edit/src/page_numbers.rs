use std::sync::Mutex;

use yrs::{Hook, Map, MapRef, TransactionMut};

use crate::page_references::field_update;
use crate::seed::{LINK_RUNS, linked_page_reference_text};
use crate::{EditCtx, EditingDoc};

/// A field that an update wrote, with its `displayText` and `fieldData` before and after.
#[derive(Clone)]
struct Field {
    map: Hook<MapRef>,
    before: [String; 2],
    after: [String; 2],
}

/// The fields of one update: of the one being written, or of the one an undo step holds.
#[derive(Default)]
pub(crate) struct Fields(Mutex<Vec<Field>>);

impl Fields {
    pub(crate) fn is_empty(&self) -> bool {
        self.0.lock().unwrap().is_empty()
    }

    pub(crate) fn copy(&self, other: &Self) {
        let fields = other.0.lock().unwrap().clone();
        *self.0.lock().unwrap() = fields;
    }

    /// Fills the fields a pop of this update left empty.
    pub(crate) fn restore(&self, txn: &mut TransactionMut<'_>, undoing: bool) {
        for field in self.0.lock().unwrap().iter() {
            if let Some(map) = field.map.get(txn)
                && is_empty(&map, txn)
            {
                let value = if undoing { &field.before } else { &field.after };
                write(&map, txn, value);
            }
        }
    }
}

/// Fills a page reference that came back empty with its line, with the number the file has.
pub(crate) fn restore_source(map: &MapRef, txn: &mut TransactionMut<'_>) {
    if is_empty(map, txn)
        && let Some(runs) = crate::map_string(map, txn, LINK_RUNS)
        && let Some(value) = linked_page_reference_text(&runs)
    {
        write(map, txn, &value);
    }
}

/// Yrs restores no value of a field that somebody else wrote over in the meantime.
fn is_empty(map: &MapRef, txn: &TransactionMut<'_>) -> bool {
    !(map.contains_key(txn, "displayText") && map.contains_key(txn, "fieldData"))
}

fn write(map: &MapRef, txn: &mut TransactionMut<'_>, [display, data]: &[String; 2]) {
    map.insert(txn, "displayText", display.as_str());
    map.insert(txn, "fieldData", data.as_str());
}

impl EditingDoc {
    /// Changes what these fields show in one undo step and returns how many changed.
    pub(crate) fn write_page_numbers(&self, numbers: &[(Hook<MapRef>, String)]) -> usize {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::Unpaired);
        let mut txn = self.transact_for(&EditCtx::local("", ""));
        let mut fields = Vec::new();
        for (hook, value) in numbers {
            if let Some(map) = hook.get(&txn)
                && let Some((before, after)) = field_update(&map, &txn, value)
            {
                write(&map, &mut txn, &after);
                fields.push(Field {
                    map: hook.clone(),
                    before,
                    after,
                });
            }
        }
        let count = fields.len();
        *self.page_numbers.0.lock().unwrap() = fields;
        drop(txn);
        self.page_numbers.0.lock().unwrap().clear();
        count
    }
}

#[cfg(test)]
mod tests;
