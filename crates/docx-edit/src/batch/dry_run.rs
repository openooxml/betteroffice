//! A dry run of an edit batch: what applying it would write, on a staged copy.

use std::collections::BTreeSet;

use ooxml_edit::{DryRunOptions, StepOutcome, TextChange};

use super::{EditRefusal, EditRequest, EditTarget, EditingDoc};
use crate::EditResult;

/// What a DOCX batch would produce: text per step, and the stories it touches.
pub type DryRun = ooxml_edit::DryRun<EditTarget, String>;

impl EditingDoc {
    /// Plans and stages a batch like [`EditingDoc::apply_edits`], then discards it: nothing
    /// changes and no ids are reserved. `Err` means an internal failure.
    pub fn dry_run(
        &self,
        request: &EditRequest,
        options: &DryRunOptions,
    ) -> EditResult<Result<DryRun, EditRefusal>> {
        let (plan, base) = match self.plan(request, true) {
            Ok(planned) => planned,
            Err(refusal) => return Ok(Err(refusal)),
        };
        if let Some(base) = base
            && let Err(refusal) = self.stage(&plan, base)?
        {
            return Ok(Err(refusal));
        }
        let changing = |index: u32| {
            plan.steps
                .iter()
                .any(|planned| planned.index == index && planned.effect.is_some())
        };
        let steps = plan
            .steps
            .iter()
            .filter(|planned| !planned.companion)
            .map(|planned| {
                let changes: Vec<_> = planned
                    .text_changes
                    .iter()
                    .filter(|_| options.text && planned.effect.is_some())
                    .map(|(before, after)| TextChange {
                        anchor: planned.target.clone(),
                        before: before.clone(),
                        after: after.clone(),
                    })
                    .collect();
                let matches = match planned.text_changes.len() {
                    _ if planned.effect.is_none() => 0,
                    0 => u32::from(changing(planned.index)),
                    count => count as u32,
                };
                StepOutcome::capped(planned.index, matches, changes, options.change_cap())
            })
            .collect();
        let affected = plan
            .steps
            .iter()
            .filter(|planned| planned.effect.is_some())
            .flat_map(|planned| [Some(&planned.story), planned.also_changes.as_ref()])
            .flatten()
            .cloned()
            .collect::<BTreeSet<_>>()
            .into_iter()
            .collect();
        Ok(Ok(DryRun {
            base_version: plan.base_version,
            would_apply: plan.steps.iter().any(|planned| planned.effect.is_some()),
            steps,
            affected,
            calculation: None,
            save_report: None,
        }))
    }
}
