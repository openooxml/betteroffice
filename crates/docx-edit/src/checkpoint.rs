use std::collections::BTreeMap;
use std::sync::Arc;

use yrs::updates::decoder::Decode;
use yrs::{ReadTxn, StateVector, Transact};

use crate::identity::SeenIds;
use crate::provenance::{Provenance, state_digest};
use crate::session_ids::SessionIds;
use crate::{
    EditError, EditResult, EditingDoc, MAX_UPDATE_BYTES, SavedRevisionIds, check_peer_update_size,
    deterministic,
};

/// A replica's edits since a base state, with the identity allocation and edit provenance they
/// left, to continue on another replica that holds that base. Owned, so `Send + Sync`.
pub struct SessionCheckpoint {
    client_id: u64,
    source_session: Option<(String, String)>,
    base: StateVector,
    base_digest: [u8; 32],
    update: Vec<u8>,
    ids: BTreeMap<u64, Arc<SessionIds>>,
    saved_revision_ids: SavedRevisionIds,
    seen: Option<SeenIds>,
    provenance: Provenance,
}

impl EditingDoc {
    /// Captures edits against a base encoded as its SHA-256 state digest and v1 state vector.
    #[doc(hidden)]
    pub fn checkpoint(&self, base: &[u8]) -> EditResult<SessionCheckpoint> {
        let (base_digest, vector) = base.split_first_chunk::<32>().ok_or_else(|| {
            EditError::InvalidUpdate("the checkpoint base state is unknown".to_owned())
        })?;
        let vector = StateVector::decode_v1(vector)
            .map_err(|error| EditError::InvalidStateVector(error.to_string()))?;
        let update = {
            let txn = self.yrs_doc().transact();
            if txn.has_missing_updates() {
                return Err(EditError::InvalidUpdate(
                    "a replica holding unintegrated updates cannot be checkpointed".to_owned(),
                ));
            }
            let current = txn.state_vector();
            if vector
                .iter()
                .any(|(client, clock)| current.get(client) < *clock)
            {
                return Err(EditError::InvalidUpdate(
                    "the checkpoint base state is unknown".to_owned(),
                ));
            }
            deterministic::encode_diff_v1(&txn, &vector)
        };
        check_peer_update_size(update.len())?;
        let seen = self.checkpoint_seen_ids(MAX_UPDATE_BYTES)?;
        let ids = SessionIds::new(self.client_id);
        ids.adopt(&self.ids);
        let mut clients = self.checkpoint_ids.lock().unwrap().clone();
        clients.insert(self.client_id, Arc::new(ids));
        let mut saved_revision_ids = self.saved_revision_ids.lock().unwrap().clone();
        saved_revision_ids.held_version = saved_revision_ids
            .held_version
            .filter(|version| *version == self.version());
        Ok(SessionCheckpoint {
            client_id: self.client_id,
            source_session: self.checkpoint_source_session(),
            base: vector,
            base_digest: *base_digest,
            update,
            ids: clients,
            saved_revision_ids,
            seen,
            provenance: self.provenance_checkpoint(),
        })
    }

    /// Continues from `checkpoint` on a replica holding its base state.
    #[doc(hidden)]
    pub fn restore_checkpoint(&self, checkpoint: &SessionCheckpoint) -> EditResult<()> {
        check_peer_update_size(checkpoint.update.len())?;
        {
            let source = self.checkpoint_source_session();
            let txn = self.yrs_doc().transact();
            if source != checkpoint.source_session
                || (checkpoint.client_id != self.client_id && source.is_none())
                || txn.has_missing_updates()
                || txn.state_vector() != checkpoint.base
                || state_digest(&txn) != checkpoint.base_digest
            {
                return Err(EditError::InvalidUpdate(
                    "the replica does not hold the checkpoint's base state".to_owned(),
                ));
            }
        }
        self.apply_verbatim_v1(&checkpoint.update)?;
        self.set_own_layout(None);
        self.settle();
        if let Some(ids) = checkpoint.ids.get(&self.client_id) {
            self.ids.adopt(ids);
        }
        *self.checkpoint_ids.lock().unwrap() = checkpoint.ids.clone();
        if let Some(seen) = &checkpoint.seen {
            self.reserve_seen(seen);
        }
        self.restore_provenance(checkpoint.provenance.clone());
        let mut saved = self.saved_revision_ids.lock().unwrap();
        let previous = &checkpoint.saved_revision_ids;
        for (&id, revision) in &previous.ledger {
            let owner = saved.ledger.entry(id).or_insert_with(|| revision.clone());
            if owner != revision {
                *owner = None;
            }
        }
        saved.held_version = previous.held_version.as_ref().map(|_| self.version());
        Ok(())
    }

    fn checkpoint_source_session(&self) -> Option<(String, String)> {
        let source = self.source_index()?;
        Some((source.package_digest().to_owned(), self.session_id()))
    }
}

#[cfg(test)]
pub(super) fn base_bytes(doc: &EditingDoc) -> Vec<u8> {
    let mut base = state_digest(&doc.yrs_doc().transact()).to_vec();
    base.extend(doc.encode_state_vector_v1());
    base
}

#[cfg(test)]
mod tests {
    use super::*;
    use yrs::{Any, Map};

    #[test]
    fn r2_checkpoint_update_cap() {
        {
            let doc = EditingDoc::new(1);
            let base = base_bytes(&doc);
            let map = doc.yrs_doc().get_or_insert_map("checkpoint-test");
            map.insert(
                &mut doc.yrs_doc().transact_mut(),
                "payload",
                Any::Buffer(vec![0; MAX_UPDATE_BYTES].into()),
            );
            assert!(matches!(
                doc.checkpoint(&base),
                Err(EditError::InvalidUpdate(message))
                    if message == format!("update exceeds {MAX_UPDATE_BYTES} bytes")
            ));
        }

        let doc = EditingDoc::new(1);
        let base = base_bytes(&doc);
        let vector = doc.encode_state_vector_v1();
        let mut checkpoint = doc.checkpoint(&base).unwrap();
        checkpoint.update = vec![0; MAX_UPDATE_BYTES + 1];
        assert!(matches!(
            doc.restore_checkpoint(&checkpoint),
            Err(EditError::InvalidUpdate(message))
                if message == format!("update exceeds {MAX_UPDATE_BYTES} bytes")
        ));
        assert_eq!(doc.encode_state_vector_v1(), vector);
    }
}
