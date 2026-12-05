use std::collections::BTreeMap;
use std::sync::Arc;

use yrs::updates::decoder::Decode;
use yrs::{ReadTxn, StateVector, Transact};

use crate::identity::SeenIds;
use crate::provenance::{Provenance, state_digest};
use crate::session_ids::SessionIds;
use crate::{
    EditError, EditResult, EditingDoc, MAX_UPDATE_BYTES, check_peer_update_size, deterministic,
};

pub(super) struct CheckpointBase {
    epoch: u64,
    vector: StateVector,
    digest: Option<[u8; 32]>,
}

/// A replica's edits since a base state, with the identity allocation and edit provenance they
/// left, to continue on another replica that holds that base. Owned, so `Send + Sync`.
pub struct SessionCheckpoint {
    client_id: u64,
    source_session: Option<(String, String)>,
    base: StateVector,
    base_digest: [u8; 32],
    update: Vec<u8>,
    ids: BTreeMap<u64, Arc<SessionIds>>,
    saved_revision_ids: Option<BTreeMap<u32, u64>>,
    seen: Option<SeenIds>,
    provenance: Provenance,
}

impl EditingDoc {
    /// Captures edits since the latest state vector this replica encoded.
    #[doc(hidden)]
    pub fn checkpoint(&self, base: &[u8]) -> EditResult<SessionCheckpoint> {
        let vector = StateVector::decode_v1(base)
            .map_err(|error| EditError::InvalidStateVector(error.to_string()))?;
        let (base_digest, update) = {
            let txn = self.yrs_doc().transact();
            if txn.has_missing_updates() {
                return Err(EditError::InvalidUpdate(
                    "a replica holding unintegrated updates cannot be checkpointed".to_owned(),
                ));
            }
            let digest = self
                .checkpoint_base
                .lock()
                .unwrap()
                .as_ref()
                .filter(|base| base.vector == vector)
                .and_then(|base| base.digest)
                .ok_or_else(|| {
                    EditError::InvalidUpdate("the checkpoint base state is unknown".to_owned())
                })?;
            (digest, deterministic::encode_diff_v1(&txn, &vector))
        };
        check_peer_update_size(update.len())?;
        let seen = self.checkpoint_seen_ids(MAX_UPDATE_BYTES)?;
        let ids = SessionIds::new(self.client_id);
        ids.adopt(&self.ids);
        let mut clients = self.checkpoint_ids.lock().unwrap().clone();
        clients.insert(self.client_id, Arc::new(ids));
        Ok(SessionCheckpoint {
            client_id: self.client_id,
            source_session: self.checkpoint_source_session(),
            base: vector,
            base_digest,
            update,
            ids: clients,
            saved_revision_ids: self
                .saved_revision_ids
                .lock()
                .unwrap()
                .as_ref()
                .filter(|(version, _)| *version == self.version())
                .map(|(_, ids)| ids.clone()),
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
                || self.checkpoint_base_digest(&txn) != checkpoint.base_digest
            {
                return Err(EditError::InvalidUpdate(
                    "the replica does not hold the checkpoint's base state".to_owned(),
                ));
            }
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

    pub(super) fn remember_checkpoint_base(&self, txn: &impl ReadTxn, vector: &StateVector) {
        let mut slot = self.checkpoint_base.lock().unwrap();
        let epoch = self.committed_epoch();
        if slot.as_ref().is_some_and(|base| base.epoch == epoch) {
            return;
        }
        let digest = (!txn.has_missing_updates()).then(|| state_digest(txn));
        let ambiguous = slot
            .as_ref()
            .is_some_and(|base| base.vector == *vector && base.digest != digest);
        *slot = Some(CheckpointBase {
            epoch,
            vector: vector.clone(),
            digest: if ambiguous { None } else { digest },
        });
    }

    fn checkpoint_base_digest(&self, txn: &impl ReadTxn) -> [u8; 32] {
        self.checkpoint_base
            .lock()
            .unwrap()
            .as_ref()
            .filter(|base| base.epoch == self.committed_epoch())
            .and_then(|base| base.digest)
            .unwrap_or_else(|| state_digest(txn))
    }

    fn checkpoint_source_session(&self) -> Option<(String, String)> {
        let source = self.source_index()?;
        Some((source.package_digest().to_owned(), self.session_id()))
    }
}
