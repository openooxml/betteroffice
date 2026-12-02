use serde::{Deserialize, Serialize};

use crate::DocumentVersion;

/// Most text changes a dry run lists per step.
pub const MAX_STEP_CHANGES: u32 = 100;

/// What a dry run computes. Defaults: text and calculation on, save report off.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", default, deny_unknown_fields)]
pub struct DryRunOptions {
    /// Before and after text per step.
    pub text: bool,
    /// XLSX: the dependents whose value would change.
    pub calculation: bool,
    /// The report applying and saving would produce, where a format has one.
    pub save_report: bool,
    /// Text changes listed per step, at most [`MAX_STEP_CHANGES`].
    pub max_changes: u32,
}

impl Default for DryRunOptions {
    fn default() -> Self {
        Self {
            text: true,
            calculation: true,
            save_report: false,
            max_changes: MAX_STEP_CHANGES,
        }
    }
}

impl DryRunOptions {
    /// The listing cap, clamped to [`MAX_STEP_CHANGES`].
    pub fn change_cap(&self) -> usize {
        self.max_changes.min(MAX_STEP_CHANGES) as usize
    }
}

/// One place a step changes text.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextChange<Anchor> {
    pub anchor: Anchor,
    pub before: String,
    pub after: String,
}

/// What one step would do: how many places it touches and the first changes.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct StepOutcome<Anchor> {
    pub step_index: u32,
    pub matches: u32,
    pub changes: Vec<TextChange<Anchor>>,
    /// Whether `changes` stops short of every change.
    pub truncated: bool,
}

impl<Anchor> StepOutcome<Anchor> {
    /// A step touching `matches` places whose `changes` are cut to `cap`.
    pub fn capped(
        step_index: u32,
        matches: u32,
        mut changes: Vec<TextChange<Anchor>>,
        cap: usize,
    ) -> Self {
        let truncated = changes.len() > cap;
        changes.truncate(cap);
        Self {
            step_index,
            matches,
            changes,
            truncated,
        }
    }
}

/// A part of a [`DryRun`] a format does not produce; it has no values.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
pub enum Absent {}

/// What applying a batch would produce, computed on a staged copy that is then discarded.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    rename_all = "camelCase",
    bound(
        serialize = "Anchor: Serialize, Area: Serialize, Calculation: Serialize, Report: Serialize",
        deserialize = "Anchor: Deserialize<'de>, Area: Deserialize<'de>, Calculation: Deserialize<'de>, Report: Deserialize<'de>"
    )
)]
pub struct DryRun<Anchor, Area = Anchor, Calculation = Absent, Report = Absent> {
    pub base_version: DocumentVersion,
    pub would_apply: bool,
    pub steps: Vec<StepOutcome<Anchor>>,
    /// The areas the batch touches.
    pub affected: Vec<Area>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub calculation: Option<Calculation>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub save_report: Option<Report>,
}

/// The `limit-exceeded` message of a step matching more places than its `max_matches`.
pub fn too_many_matches(step_index: u32, matches: u32, max_matches: u32) -> String {
    format!(
        "step {step_index} matches {matches} places, more than its max_matches of {max_matches}"
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn options_default_and_clamp() {
        let options: DryRunOptions = serde_json::from_str("{}").unwrap();
        assert_eq!(options, DryRunOptions::default());
        let wide: DryRunOptions = serde_json::from_str(r#"{"maxChanges":9999}"#).unwrap();
        assert_eq!(wide.change_cap(), MAX_STEP_CHANGES as usize);
    }

    #[test]
    fn outcomes_cap_their_changes() {
        let change = |n: u32| TextChange {
            anchor: n,
            before: "a".into(),
            after: "b".into(),
        };
        let outcome = StepOutcome::capped(0, 3, vec![change(1), change(2), change(3)], 2);
        assert!(outcome.truncated);
        assert_eq!(outcome.changes.len(), 2);
        assert_eq!(
            serde_json::to_string(&outcome.changes[0]).unwrap(),
            r#"{"anchor":1,"before":"a","after":"b"}"#
        );
    }
}
