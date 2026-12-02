//! A dry run of an edit batch: what applying it would write, on a staged copy.

use std::collections::BTreeSet;

use ooxml_edit::{DryRunOptions, StepOutcome, TextChange};

use super::{
    DeckSession, EditRefusal, EditRequest, EditResult, EditTarget, Effect, Plan, Planned,
    SlideTarget,
};

/// What a PPTX batch would produce: text per step, and the slides it touches.
pub type DryRun = ooxml_edit::DryRun<EditTarget, SlideTarget>;
pub type DryRunOutcome = Result<DryRun, EditRefusal>;

/// The text a step writes in place of its target's, when it writes text.
fn written(effect: &Effect) -> Option<&str> {
    match effect {
        Effect::Insert { text, .. } | Effect::Replace { text, .. } | Effect::Notes(text) => {
            Some(text)
        }
        Effect::Delete { .. } => Some(""),
        _ => None,
    }
}

fn outcome(
    planned: &Planned,
    would_apply: bool,
    options: &DryRunOptions,
) -> StepOutcome<EditTarget> {
    let effect = planned.effect.as_ref().filter(|_| would_apply);
    let change = effect
        .and_then(written)
        .filter(|_| options.text)
        .map(|after| TextChange {
            anchor: planned.target.clone(),
            before: match effect {
                Some(Effect::Insert { .. }) => String::new(),
                _ => planned.before.clone(),
            },
            after: after.to_owned(),
        });
    StepOutcome::capped(
        planned.index,
        u32::from(effect.is_some()),
        change.into_iter().collect(),
        options.change_cap(),
    )
}

impl DeckSession {
    /// Plans and stages a batch like [`DeckSession::apply_edits`], then discards it: the version,
    /// history, id allocation and collaborators are untouched. `Err` is an internal failure.
    ///
    /// `save_report` is not produced: PPTX has no save report to predict.
    pub fn dry_run(
        &self,
        request: &EditRequest,
        options: &DryRunOptions,
    ) -> EditResult<DryRunOutcome> {
        let plan: Plan = match self.plan(request)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let would_apply = plan.would_apply()
            && match self.stage_plan(&plan)? {
                Ok(staged) => staged.is_some(),
                Err(refusal) => return Ok(Err(refusal)),
            };
        let affected = plan
            .steps
            .iter()
            .filter(|planned| would_apply && planned.effect.is_some())
            .map(|planned| planned.slide_id.as_str())
            .collect::<BTreeSet<_>>()
            .into_iter()
            .map(|slide_id| SlideTarget {
                slide_id: slide_id.to_owned(),
            })
            .collect();
        Ok(Ok(DryRun {
            steps: plan
                .steps
                .iter()
                .map(|planned| outcome(planned, would_apply, options))
                .collect(),
            base_version: plan.base_version,
            would_apply,
            affected,
            calculation: None,
            save_report: None,
        }))
    }
}
