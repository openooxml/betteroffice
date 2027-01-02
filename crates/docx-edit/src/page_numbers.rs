use std::sync::Mutex;

use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::{Encoder, EncoderV1};
use yrs::{
    ClientID, Doc, Hook, IdSet, Map, MapRef, Options, Out, ReadTxn, SharedRef, Snapshot,
    StateVector, Text, Transact, TransactionMut, Update,
};

use crate::op::{OpError, OpResult};
use crate::ops::embed::embed_map_at;
use crate::page_references::{field_update, rewritten};
use crate::seed::{LINK_RUNS, linked_page_reference_text};
use crate::{EditCtx, EditingDoc, KIND_KEY, Position, STORIES, map_string};

/// What only a field whose code or result has several paragraphs or controls keeps.
const MULTI_PARAGRAPH: [&str; 4] = [
    "resultProjection",
    "fieldResultBlocks",
    "fieldCodeMarks",
    "fieldCodeTarget",
];

/// What a field shows, as an update writes it.
#[derive(Clone)]
struct Shown {
    /// `None` for an update that leaves the instruction alone.
    instruction: Option<String>,
    display: String,
    /// `None` for a field that has none.
    data: Option<String>,
}

impl From<[String; 2]> for Shown {
    fn from([display, data]: [String; 2]) -> Self {
        Self {
            instruction: None,
            display,
            data: Some(data),
        }
    }
}

impl Shown {
    /// Yrs restores no value of a field that somebody else wrote over in the meantime.
    fn is_missing(&self, map: &MapRef, txn: &TransactionMut<'_>) -> bool {
        !map.contains_key(txn, "displayText")
            || self.data.is_some() && !map.contains_key(txn, "fieldData")
            || self.instruction.is_some() && !map.contains_key(txn, "instruction")
    }

    fn write(&self, map: &MapRef, txn: &mut TransactionMut<'_>) {
        if let Some(instruction) = &self.instruction {
            map.insert(txn, "instruction", instruction.as_str());
        }
        map.insert(txn, "displayText", self.display.as_str());
        if let Some(data) = &self.data {
            map.insert(txn, "fieldData", data.as_str());
        }
    }
}

/// A field that an update wrote, with what it showed before and after.
#[derive(Clone)]
struct Field {
    map: Hook<MapRef>,
    before: Shown,
    after: Shown,
}

/// A formula field and the instruction and result it is to have.
pub(crate) struct FormulaUpdate {
    pub(crate) at: Position,
    pub(crate) instruction: String,
    pub(crate) result: String,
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
            let value = if undoing { &field.before } else { &field.after };
            if let Some(map) = field.map.get(txn)
                && value.is_missing(&map, txn)
            {
                value.write(&map, txn);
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
            Shown::from(value).write(map, txn);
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

fn is_empty(map: &MapRef, txn: &TransactionMut<'_>) -> bool {
    !(map.contains_key(txn, "displayText") && map.contains_key(txn, "fieldData"))
}

/// The change `update` makes to the formula `map`, or `None` when it has both already.
fn formula_update(
    map: &MapRef,
    txn: &impl ReadTxn,
    update: &FormulaUpdate,
) -> OpResult<Option<Field>> {
    let instruction = map_string(map, txn, "instruction").unwrap_or_default();
    if map_string(map, txn, KIND_KEY).as_deref() != Some("field")
        || !docx_parse::is_formula(&instruction)
        || MULTI_PARAGRAPH.iter().any(|key| map.contains_key(txn, key))
    {
        return Err(OpError::InvalidTable(
            "expected a formula in one paragraph".to_owned(),
        ));
    }
    let display = map_string(map, txn, "displayText").unwrap_or_default();
    let changed = instruction.trim() != update.instruction.trim();
    if !changed && display == update.result {
        return Ok(None);
    }
    let code = if changed {
        &update.instruction
    } else {
        &instruction
    };
    let source = map_string(map, txn, "fieldData");
    let kept = (!changed)
        .then(|| field_update(map, txn, &update.result))
        .flatten();
    let data = match (kept, &source) {
        (Some((_, [_, data])), _) => Some(data),
        (None, Some(source)) => Some(rewritten(source, code, &update.result).ok_or_else(|| {
            OpError::InvalidTable("the data of a formula cannot be read".to_owned())
        })?),
        (None, None) => None,
    };
    // One of two people wins all of these keys, so that they always belong together.
    let after = Shown {
        instruction: Some(code.clone()),
        display: update.result.clone(),
        data,
    };
    let before = Shown {
        instruction: Some(instruction),
        display,
        data: source,
    };
    Ok(Some(Field {
        map: map.hook(),
        before,
        after,
    }))
}

impl EditingDoc {
    /// Changes what these fields show in one undo step and returns how many changed.
    pub(crate) fn write_page_numbers(&self, numbers: &[(Hook<MapRef>, String)]) -> usize {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::Unpaired);
        let txn = self.transact_for(&EditCtx::local("", ""));
        let mut fields = Vec::new();
        for (hook, value) in numbers {
            if let Some(map) = hook.get(&txn)
                && let Some((before, after)) = field_update(&map, &txn, value)
            {
                fields.push(Field {
                    map: hook.clone(),
                    before: before.into(),
                    after: after.into(),
                });
            }
        }
        self.write_fields(txn, fields)
    }

    /// Gives formulas a new instruction or result in one undo step and returns how many changed.
    /// Nothing changes when one of them is no formula in one paragraph.
    pub(crate) fn update_formulas(&self, updates: &[FormulaUpdate]) -> OpResult<usize> {
        for update in updates {
            self.refuse_cell_write(&update.at.story)?;
        }
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut fields = Vec::new();
        let txn = self.transact_for(&EditCtx::local("", ""));
        for update in updates {
            let story = crate::story_ref(&txn, &update.at.story)?;
            let map = embed_map_at(&story, &txn, update.at.index)?;
            fields.extend(formula_update(&map, &txn, update)?);
        }
        Ok(self.write_fields(txn, fields))
    }

    fn write_fields(&self, mut txn: TransactionMut<'_>, fields: Vec<Field>) -> usize {
        for field in &fields {
            if let Some(map) = field.map.get(&txn) {
                field.after.write(&map, &mut txn);
                if field.after.instruction.is_some() {
                    map.insert(&mut txn, "hasCachedResult", true);
                }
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
