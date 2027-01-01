//! Data validation edits in a collaborative document. Each is one key on its
//! sheet's map, `dv:{seq}:{client}:{clock}:{n}`, whose order is the order the
//! edits apply in. The rules the file holds are not here: every replica opened
//! the same ones.

use xlsx_model::DataValidationEdit;

use super::*;
use crate::data_validation::{decode_edit, encode_edit};

pub(super) const VALIDATION_PREFIX: &str = "dv:";

/// `(seq, client, clock, n)`: one past the last edit the replica saw, then the
/// client, its clock before the batch wrote, and the place in that batch.
pub(super) type EditId = (u64, u64, u64, u64);

fn edit_key((seq, client, clock, index): EditId) -> String {
    format!("{VALIDATION_PREFIX}{seq}:{client}:{clock}:{index}")
}

pub(super) fn parse_edit_key(key: &str) -> Result<EditId, String> {
    let mut parts = key
        .strip_prefix(VALIDATION_PREFIX)
        .unwrap_or_default()
        .split(':');
    let mut number = || parts.next().and_then(|part| part.parse::<u64>().ok());
    match (number(), number(), number(), number()) {
        (Some(seq), Some(client), Some(clock), Some(index))
            if edit_key((seq, client, clock, index)) == key =>
        {
            Ok((seq, client, clock, index))
        }
        _ => Err(format!("invalid data validation key {key}")),
    }
}

fn stored_edits<T: ReadTxn>(
    sheet: &MapRef,
    txn: &T,
) -> Result<BTreeMap<EditId, DataValidationEdit>, String> {
    let mut edits = BTreeMap::new();
    for (key, value) in sheet.iter(txn) {
        if !key.starts_with(VALIDATION_PREFIX) {
            continue;
        }
        let id = parse_edit_key(key)?;
        let Out::Any(Any::Buffer(stored)) = value else {
            return Err(format!("data validation {key} is not in stored form"));
        };
        edits.insert(id, decode_edit(&stored)?);
    }
    Ok(edits)
}

pub(super) fn stored_data_validations<T: ReadTxn>(
    sheet: &MapRef,
    txn: &T,
) -> Result<Vec<DataValidationEdit>, String> {
    Ok(stored_edits(sheet, txn)?.into_values().collect())
}

impl WorkbookAuthority {
    /// Whether the document holds an edit, also on a sheet that has been removed.
    pub(crate) fn has_data_validation_edits(&self) -> bool {
        let txn = self.doc.transact();
        let Some(sheets) = txn.get_map(SHEETS) else {
            return false;
        };
        sheets
            .iter(&txn)
            .filter_map(|(_, sheet)| sheet.cast::<MapRef>().ok())
            .any(|sheet| {
                sheet
                    .keys(&txn)
                    .any(|key| key.starts_with(VALIDATION_PREFIX))
            })
    }
}

/// The stored value of the edit `id` names.
pub(super) fn stored_data_validation<T: ReadTxn>(
    sheet: &MapRef,
    txn: &T,
    id: EditId,
) -> Option<Arc<[u8]>> {
    match sheet.get(txn, &edit_key(id)) {
        Some(Out::Any(Any::Buffer(stored))) => Some(stored),
        _ => None,
    }
}

/// Writes what moved between the stored edits and `sheet`: the stored ones that
/// lead its list stay, any other goes, and the rest follow under new keys.
pub(super) fn sync_data_validations(
    txn: &mut TransactionMut<'_>,
    sheet_map: &MapRef,
    sheet: &Sheet,
) -> Result<(), String> {
    let stored = stored_edits(sheet_map, txn)?;
    let mut edits = sheet.data_validation_edits.iter().peekable();
    let mut last = None;
    for (id, edit) in stored {
        last = Some(id.0);
        if edits.peek() == Some(&&edit) {
            edits.next();
        } else {
            sheet_map.remove(txn, &edit_key(id));
        }
    }
    if edits.peek().is_none() {
        return Ok(());
    }
    let client = txn.doc().client_id();
    let clock = u64::from(txn.state_vector().get(&client));
    let mut seq = last.map_or(0, |last| last.saturating_add(1));
    for (index, edit) in (0..).zip(edits) {
        let stored = encode_edit(edit);
        // what a peer has to accept, so the author is held to it before writing
        if decode_edit(&stored)? != *edit {
            return Err("a data validation does not read back as it was".to_owned());
        }
        let key = edit_key((seq, client.get(), clock, index));
        sheet_map.insert(txn, key, Any::Buffer(stored.into()));
        seq = seq.saturating_add(1);
    }
    Ok(())
}
