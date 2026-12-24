use serde::{Deserialize, Serialize};

/// What applying an edit batch would do.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DryRun<C, R> {
    pub base_version: String,
    /// False when no step changes anything.
    pub would_apply: bool,
    pub changes: Vec<C>,
    /// One per step. New ids in them hold only until the document changes.
    pub receipts: Vec<R>,
}
