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
    base: Vec<u8>,
    update: Vec<u8>,
    ids: SessionIds,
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
        Ok(SessionCheckpoint {
            client_id: self.client_id,
            base: base.to_vec(),
            update,
            ids,
            seen: self.seen_ids(),
            provenance: self.provenance_checkpoint(),
        })
    }

    /// Continues from `checkpoint` on this replica, which must hold exactly its base state under
    /// the same client id and source.
    #[doc(hidden)]
    pub fn restore_checkpoint(&self, checkpoint: &SessionCheckpoint) -> EditResult<()> {
        if checkpoint.client_id != self.client_id
            || self.encode_state_vector_v1() != checkpoint.base
        {
            return Err(EditError::InvalidUpdate(
                "the replica does not hold the checkpoint's base state".to_owned(),
            ));
        }
        self.apply_verbatim_v1(&checkpoint.update)?;
        self.ids.adopt(&checkpoint.ids);
        if let Some(seen) = &checkpoint.seen {
            self.reserve_seen(seen);
        }
        self.restore_provenance(checkpoint.provenance.clone());
        Ok(())
    }
}
