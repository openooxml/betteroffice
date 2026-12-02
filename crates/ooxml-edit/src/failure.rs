use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::DocumentVersion;

/// Why a request was refused. Each format emits only the codes it documents.
#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum EditFailureCode {
    StaleVersion,
    MissingTarget,
    AmbiguousTarget,
    ContentMismatch,
    OverlappingSteps,
    LockedTarget,
    TrackedRevisionConflict,
    Unsupported,
    InvalidStep,
    LimitExceeded,
}

/// The reason of a format whose failures carry none; it has no values.
#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
pub enum NoReason {}

/// A refused request as data, with the failing step and target when there is one.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    rename_all = "camelCase",
    bound(deserialize = "Target: Deserialize<'de>, Reason: Deserialize<'de>")
)]
pub struct EditFailure<Target, Reason = NoReason> {
    pub code: EditFailureCode,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub reason: Option<Reason>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub step_index: Option<u32>,
    /// The earlier step an `overlapping-steps` failure conflicts with.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub conflicting_step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target: Option<Target>,
    pub message: String,
}

impl<Target, Reason> EditFailure<Target, Reason> {
    pub fn new(code: EditFailureCode, message: String, target: Option<Target>) -> Self {
        Self {
            code,
            reason: None,
            step_index: None,
            conflicting_step_index: None,
            target,
            message,
        }
    }

    pub fn at(mut self, step_index: u32) -> Self {
        self.step_index = Some(step_index);
        self
    }

    pub fn because(mut self, reason: Reason) -> Self {
        self.reason = Some(reason);
        self
    }
}

/// A policy refusal; the document is untouched at `version`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditRefusal<Failure> {
    pub version: DocumentVersion,
    pub failure: Failure,
}

/// What a batch would do at `base_version`. It reserves nothing.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditValidation<Preview> {
    pub base_version: DocumentVersion,
    pub would_apply: bool,
    pub previews: Vec<Preview>,
}

/// JSON of a policy outcome: the success body or the refusal, tagged with `ok`.
pub fn outcome_json<T: Serialize, R: Serialize>(
    outcome: &Result<T, R>,
) -> serde_json::Result<String> {
    let mut value = match outcome {
        Ok(body) => serde_json::to_value(body)?,
        Err(refusal) => serde_json::to_value(refusal)?,
    };
    if let Value::Object(object) = &mut value {
        object.insert("ok".to_owned(), Value::Bool(outcome.is_ok()));
    }
    serde_json::to_string(&value)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
    #[serde(rename_all = "kebab-case")]
    enum Reason {
        InvalidText,
    }

    #[test]
    fn failures_omit_what_they_lack() {
        let failure: EditFailure<u32> =
            EditFailure::new(EditFailureCode::StaleVersion, "stale".to_owned(), None);
        let refusal = EditRefusal {
            version: DocumentVersion::from("v-1"),
            failure,
        };
        assert_eq!(
            serde_json::to_string(&refusal).unwrap(),
            r#"{"version":"v-1","failure":{"code":"stale-version","message":"stale"}}"#
        );
        assert_eq!(
            outcome_json::<(), _>(&Err(refusal)).unwrap(),
            r#"{"failure":{"code":"stale-version","message":"stale"},"ok":false,"version":"v-1"}"#
        );
    }

    #[test]
    fn reasons_follow_the_code() {
        let failure = EditFailure::new(EditFailureCode::InvalidStep, "bad".to_owned(), Some(7))
            .because(Reason::InvalidText)
            .at(2);
        let json = serde_json::to_string(&failure).unwrap();
        assert_eq!(
            json,
            r#"{"code":"invalid-step","reason":"invalid-text","stepIndex":2,"target":7,"message":"bad"}"#
        );
        assert_eq!(
            serde_json::from_str::<EditFailure<u32, Reason>>(&json).unwrap(),
            failure
        );
    }
}
