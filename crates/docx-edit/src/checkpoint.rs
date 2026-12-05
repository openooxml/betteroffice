use std::collections::BTreeMap;
use std::sync::Arc;

use yrs::updates::decoder::Decode;
use yrs::{ReadTxn, StateVector, Transact};

use crate::identity::SeenIds;
use crate::provenance::Provenance;
use crate::session_ids::SessionIds;
use crate::{EditError, EditResult, EditingDoc, deterministic};

/// A replica's edits since a base state, with the identity allocation and edit provenance they
/// left, to continue on another replica that holds that base. Owned, so `Send + Sync`.
pub struct SessionCheckpoint {
    client_id: u64,
    source_session: Option<(String, String)>,
    base: StateVector,
    update: Vec<u8>,
    ids: BTreeMap<u64, Arc<SessionIds>>,
    saved_revision_ids: Option<BTreeMap<u32, u64>>,
    seen: Option<SeenIds>,
    provenance: Provenance,
}

impl EditingDoc {
    /// Captures this replica's edits since `base`, an encoded state vector it held.
    #[doc(hidden)]
    pub fn checkpoint(&self, base: &[u8]) -> EditResult<SessionCheckpoint> {
        let vector = StateVector::decode_v1(base)
            .map_err(|error| EditError::InvalidStateVector(error.to_string()))?;
        let update = {
            let txn = self.yrs_doc().transact();
            if txn.has_missing_updates() {
                return Err(EditError::InvalidUpdate(
                    "a replica holding unintegrated updates cannot be checkpointed".to_owned(),
                ));
            }
            deterministic::encode_diff_v1(&txn, &vector)
        };
        let ids = SessionIds::new(self.client_id);
        ids.adopt(&self.ids);
        let mut clients = self.checkpoint_ids.lock().unwrap().clone();
        clients.insert(self.client_id, Arc::new(ids));
        Ok(SessionCheckpoint {
            client_id: self.client_id,
            source_session: self.checkpoint_source_session(),
            base: vector,
            update,
            ids: clients,
            saved_revision_ids: self
                .saved_revision_ids
                .lock()
                .unwrap()
                .as_ref()
                .filter(|(version, _)| *version == self.version())
                .map(|(_, ids)| ids.clone()),
            seen: self.seen_ids(),
            provenance: self.provenance_checkpoint(),
        })
    }

    /// Continues from `checkpoint` on a replica holding its base state.
    #[doc(hidden)]
    pub fn restore_checkpoint(&self, checkpoint: &SessionCheckpoint) -> EditResult<()> {
        if (checkpoint.client_id != self.client_id
            && (checkpoint.source_session.is_none()
                || checkpoint.source_session != self.checkpoint_source_session()))
            || self.yrs_doc().transact().state_vector() != checkpoint.base
        {
            return Err(EditError::InvalidUpdate(
                "the replica does not hold the checkpoint's base state".to_owned(),
            ));
        }
        self.apply_verbatim_v1(&checkpoint.update)?;
        if let Some(ids) = checkpoint.ids.get(&self.client_id) {
            self.ids.adopt(ids);
        }
        *self.checkpoint_ids.lock().unwrap() = checkpoint.ids.clone();
        if let Some(seen) = &checkpoint.seen {
            self.reserve_seen(seen);
        }
        self.restore_provenance(checkpoint.provenance.clone());
        *self.saved_revision_ids.lock().unwrap() = checkpoint
            .saved_revision_ids
            .clone()
            .map(|ids| (self.version(), ids));
        Ok(())
    }

    fn checkpoint_source_session(&self) -> Option<(String, String)> {
        let source = self.source_index()?;
        Some((source.package_digest().to_owned(), self.session_id()))
    }
}
