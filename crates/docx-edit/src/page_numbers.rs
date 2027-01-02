use std::sync::Mutex;

use crate::reading_order::StoryText as _;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::{Encoder, EncoderV1};
use yrs::{
    ClientID, Doc, Hook, IdSet, Map, MapRef, Options, Out, ReadTxn, SharedRef, Snapshot,
    StateVector, Transact, TransactionMut, Update,
};

use crate::page_references::field_update;
use crate::seed::{LINK_RUNS, linked_page_reference_text};
use crate::{EditCtx, EditingDoc, STORIES, map_string};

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

/// Fills the page references that came back empty with their line: one in a link with the number
/// the file has, any other with what it showed last.
pub(crate) fn restore_deleted(maps: &[MapRef], txn: &mut TransactionMut<'_>) {
    let mut kept = None;
    for map in maps {
        if !is_empty(map, txn) || !holds_number(map, txn) {
            continue;
        }
        let value = if let Some(runs) = map_string(map, txn, LINK_RUNS) {
            linked_page_reference_text(&runs)
        } else {
            let kept = kept.get_or_insert_with(|| undeleted(txn).unwrap_or_default());
            last_value(&map.hook(), kept)
        };
        if let Some(value) = value {
            write(map, txn, &value);
        }
    }
}

fn holds_number(map: &MapRef, txn: &impl ReadTxn) -> bool {
    let kind = map_string(map, txn, "fieldType");
    matches!(kind.as_deref(), Some("PAGEREF" | "TOC"))
}

/// A page reference or contents field, deleted or not, with what it showed last.
struct Kept {
    field: Hook<MapRef>,
    code: Option<String>,
    value: Option<[String; 2]>,
}

/// These fields as if nobody had deleted anything: an undo history keeps all of it.
fn undeleted(txn: &TransactionMut<'_>) -> Option<Vec<Kept>> {
    let mut state = EncoderV1::new();
    let known = txn.state_vector();
    // Yrs cannot encode a client whose first change is still missing.
    let known = known.iter().filter(|(_, clock)| **clock > 0);
    let known = StateVector::new(known.map(|(client, clock)| (*client, *clock)).collect());
    let everything = Snapshot::new(known, IdSet::default());
    txn.encode_state_from_snapshot(&everything, &mut state)
        .ok()?;
    let mut options = Options::with_client_id(ClientID::new(1));
    options.skip_gc = true;
    let doc = Doc::with_options(options);
    let stories = doc.get_or_insert_map(STORIES);
    let update = Update::decode_v1(&state.to_vec()).ok()?;
    doc.transact_mut().apply_update(update).ok()?;
    let txn = doc.transact();
    let mut kept = Vec::new();
    for (_, story) in stories.iter(&txn) {
        let Out::YText(story) = story else { continue };
        for unit in story.diff(&txn, YChange::identity) {
            if let Out::YMap(map) = unit.insert
                && holds_number(&map, &txn)
            {
                let display = map_string(&map, &txn, "displayText");
                let data = map_string(&map, &txn, "fieldData");
                kept.push(Kept {
                    field: map.hook(),
                    code: map_string(&map, &txn, "instruction"),
                    value: display.zip(data).map(<[String; 2]>::from),
                });
            }
        }
    }
    Some(kept)
}

/// What the deleted field that `field` came back for showed last: it stands right behind it.
fn last_value(field: &Hook<MapRef>, kept: &[Kept]) -> Option<[String; 2]> {
    let mut kept = kept.iter();
    let back = kept.find(|kept| kept.field == *field)?;
    kept.filter(|kept| kept.code == back.code)
        .find_map(|kept| kept.value.clone())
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
