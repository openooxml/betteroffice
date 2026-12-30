use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Anchor {
    /// A `sheet:N` ID from an earlier result or an exact sheet name.
    pub sheet: String,
    /// An A1 cell or rectangle without a sheet prefix.
    pub range: String,
}
