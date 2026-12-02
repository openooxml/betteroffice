//! Edit versions, refusals, outcomes and proposal ids shared by the format editors.

mod failure;
mod proposal;
mod summary;
mod version;

pub use failure::{
    EditFailure, EditFailureCode, EditRefusal, EditValidation, NoReason, outcome_json,
};
pub use proposal::{NoDetail, ProposalIds, STALE_PROPOSAL_CODE, StaleProposal};
pub use summary::{
    ChangeCounts, ChangeItem, ChangeItemKind, ChangeSummary, MAX_SUMMARY_ITEMS,
    MAX_SUMMARY_LOCATIONS, SummaryBuilder, SummaryOptions, changed_span, clip,
};
pub use version::{
    DocumentVersion, EditHistory, EditSource, TargetEdge, mint_nonce, version_token,
};

/// Most steps one batch holds.
pub const MAX_STEPS: usize = 128;
/// Largest encoded state a batch stages a copy of.
pub const MAX_STAGING_BYTES: usize = 256 * 1024 * 1024;
/// Largest JSON request the `*_json` entry points decode.
pub const MAX_REQUEST_BYTES: usize = 16 * 1024 * 1024;
/// Most proposals pending at once.
pub const MAX_PENDING_PROPOSALS: usize = 64;
/// Most edits one proposal holds.
pub const MAX_PROPOSAL_EDITS: usize = 256;
