use serde::{Deserialize, Serialize};

const MAX_DIFFERENCES: usize = 256;

/// Who signs the requests of a comparison.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CompareOptions {
    pub author: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note: Option<String>,
}

/// What another version of a file has that this one has not.
#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Comparison<R, A> {
    pub version: String,
    /// Not proposed yet. Propose and accept them one after the other, in this order.
    pub requests: Vec<R>,
    /// What no request carries.
    pub differences: Vec<Difference<A>>,
    /// There is more of either: accept the requests and compare again. Without requests, only
    /// differences past the first 256 were left out.
    pub truncated: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Difference<A> {
    pub code: String,
    /// The place in this file, where it has one.
    pub anchor: Option<A>,
    pub message: String,
}

impl<R, A> Comparison<R, A> {
    pub(crate) fn new(version: String) -> Self {
        Self {
            version,
            requests: Vec::new(),
            differences: Vec::new(),
            truncated: false,
        }
    }

    pub(crate) fn differs(&mut self, code: &str, anchor: Option<A>, message: impl Into<String>) {
        if self.differences.len() < MAX_DIFFERENCES {
            self.differences.push(Difference {
                code: code.into(),
                anchor,
                message: message.into(),
            });
        } else {
            self.truncated = true;
        }
    }
}
