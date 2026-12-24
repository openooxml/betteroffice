use std::collections::{BTreeMap, BTreeSet};

use betteroffice_docx::{Document, EditApplication};
use docx_edit::{EditOperation, EditStep, EditingDoc};

use super::{Error, ProposalChange, Result};
use crate::docx::changes::{ModelId, Story, story_changes};

#[derive(Clone, Default)]
pub(super) struct Baseline {
    sums: BTreeMap<(String, String), (u128, bool)>,
    spans: Vec<(String, Vec<String>, bool)>,
}

pub(super) struct Current<'a> {
    doc: &'a EditingDoc,
    ids: &'a ModelId<'a>,
    stories: BTreeMap<String, Story>,
}

impl<'a> Current<'a> {
    pub(super) fn new(doc: &'a EditingDoc, ids: &'a ModelId<'a>) -> Self {
        Self {
            doc,
            ids,
            stories: BTreeMap::new(),
        }
    }

    fn story(&mut self, story: &str) -> Result<&Story> {
        if !self.stories.contains_key(story) {
            let mut state = Story::read(self.doc, self.ids, story)?;
            state.project(self.doc, self.ids, story, None)?;
            self.stories.insert(story.to_owned(), state);
        }
        Ok(&self.stories[story])
    }
}

impl Baseline {
    fn guard(&mut self, story: &str, state: &Story, id: &str) {
        let mut record = |id: &str| {
            if let Some(&sum) = state.sums.get(id) {
                let stamp = (sum, state.joined.contains_key(id));
                self.sums.insert((story.to_owned(), id.to_owned()), stamp);
            }
        };
        if let Some(&(first, last)) = state.joined.get(id) {
            for member in &state.order[first..=last] {
                record(member);
            }
        } else {
            record(id);
        }
    }

    pub(super) fn stale(&self, current: &mut Current<'_>) -> Result<Vec<String>> {
        let mut stale = BTreeSet::new();
        for ((story, id), (sum, joined)) in &self.sums {
            let state = current.story(story)?;
            if state.sums.get(id) != Some(sum) || state.joined.contains_key(id) != *joined {
                stale.insert(id.clone());
            }
        }
        for (story, reviewed, whole_story) in &self.spans {
            let state = current.story(story)?;
            let now = if *whole_story {
                state.order.as_slice()
            } else {
                state.span(&reviewed[0], &reviewed[reviewed.len() - 1])
            };
            if now != reviewed.as_slice() {
                let was: BTreeSet<_> = reviewed.iter().collect();
                let is: BTreeSet<_> = now.iter().collect();
                if was == is {
                    stale.extend(reviewed.iter().cloned());
                } else {
                    stale.extend(was.symmetric_difference(&is).copied().cloned());
                }
            }
        }
        Ok(stale.into_iter().collect())
    }
}

pub(super) fn stage(
    document: &Document,
    fork: Document,
    steps: &[EditStep],
    application: &EditApplication,
) -> Result<(Baseline, Vec<ProposalChange>)> {
    document.with_session(|doc, ids| {
        let mut current = Current::new(doc, ids);
        let mut baseline = Baseline::default();
        let mut changes = Vec::new();
        fork.with_session(|staged, staged_ids| -> Result<()> {
            for story in &application.changed_stories {
                let (before, after, found) =
                    story_changes((doc, ids), (staged, staged_ids), story)?;
                changes.extend(found);
                for id in &before.order {
                    if before.sums.get(id) != after.sums.get(id) {
                        baseline.guard(story, &before, id);
                    }
                }
                current.stories.insert(story.clone(), before);
            }
            Ok(())
        })?;
        drop(fork);
        for receipt in &application.receipts {
            let operation = &steps[receipt.step_index as usize].operation;
            match operation {
                EditOperation::DeleteParagraphs {
                    story,
                    first_para_id,
                    last_para_id,
                } => {
                    let state = current.story(story)?;
                    let span = state.span(first_para_id, last_para_id);
                    if span.is_empty() {
                        return Err(Error::engine("The deleted span is missing."));
                    }
                    baseline.spans.push((story.clone(), span.to_vec(), false));
                    for id in span {
                        baseline.guard(story, state, id);
                    }
                }
                EditOperation::InsertParagraphs { target, .. }
                | EditOperation::SetParagraphStyle { target, .. }
                | EditOperation::InsertPageBreakAfter { target } => {
                    let state = current.story(&target.story)?;
                    baseline.guard(&target.story, state, &target.para_id);
                }
                EditOperation::InsertSectionBreakAfter { .. }
                | EditOperation::SetSectionProperties { .. } => {
                    return Err(Error::new(
                        "UNSUPPORTED",
                        "Section edits cannot be proposed.",
                    ));
                }
                _ => {
                    let range = receipt
                        .range
                        .as_ref()
                        .ok_or_else(|| Error::engine("The resolved edit range is missing."))?;
                    let story = &range.story;
                    let state = current.story(story)?;
                    let block = receipt
                        .control
                        .as_ref()
                        .is_some_and(|c| &c.control_id == story);
                    let span = if block {
                        baseline
                            .spans
                            .push((story.clone(), state.order.clone(), true));
                        &state.order[..]
                    } else {
                        state.span(&range.start.para_id, &range.end.para_id)
                    };
                    if span.is_empty() {
                        return Err(Error::engine("The resolved paragraph is missing."));
                    }
                    for id in span {
                        baseline.guard(story, state, id);
                    }
                }
            }
        }
        if changes.is_empty() {
            return Err(Error::new("NO_CHANGE", "The edits change nothing."));
        }
        Ok((baseline, changes))
    })
}

#[cfg(test)]
mod tests {
    use docx_edit::{EditCtx, FormatPolicy, MergeDirection, Position, StoryRange};

    use super::*;

    fn current(doc: &EditingDoc) -> Current<'_> {
        fn identity(_: &str, id: &str) -> String {
            id.to_owned()
        }
        Current::new(doc, &identity)
    }

    fn paragraphs() -> (EditingDoc, String, String) {
        let doc = EditingDoc::new(101);
        doc.create_story("body", "HelloWorld", "Normal", "left")
            .unwrap();
        let split = doc
            .split_paragraph(&EditCtx::local("A", ""), Position::new("body", 5), None)
            .unwrap();
        (doc, split.first_para_id, split.second_para_id)
    }

    fn guard(doc: &EditingDoc, id: &str) -> Baseline {
        let mut baseline = Baseline::default();
        baseline.guard("body", current(doc).story("body").unwrap(), id);
        baseline
    }

    #[test]
    fn comments_elsewhere_and_on_the_target_leave_it_fresh() {
        let (doc, _, second) = paragraphs();
        let baseline = guard(&doc, &second);
        for start in [1, 7] {
            let range = StoryRange::new("body", start, start + 2);
            doc.add_comment(&[range], "A", "2026-01-01", "Note".into())
                .unwrap();
            assert!(baseline.stale(&mut current(&doc)).unwrap().is_empty());
        }
    }

    #[test]
    fn a_missing_story_makes_its_targets_stale() {
        let (doc, first, _) = paragraphs();
        let baseline = guard(&doc, &first);
        let empty = EditingDoc::new(102);
        let mut now = current(&empty);
        assert_eq!(baseline.stale(&mut now).unwrap(), [first]);
    }

    #[test]
    fn splitting_a_target_changes_its_digest() {
        let (doc, first, second) = paragraphs();
        let left = guard(&doc, &first);
        let right = guard(&doc, &second);
        doc.split_paragraph(&EditCtx::local("A", ""), Position::new("body", 2), None)
            .unwrap();
        let mut now = current(&doc);
        assert_eq!(left.stale(&mut now).unwrap(), [first]);
        assert!(right.stale(&mut now).unwrap().is_empty());
    }

    #[test]
    fn a_join_changes_both_targets_and_guards_both_halves() {
        let (doc, first, second) = paragraphs();
        let left = guard(&doc, &first);
        let right = guard(&doc, &second);
        let ctx = EditCtx::local("A", "2026-01-01");
        doc.merge_paragraphs(&ctx.clone().suggesting(), &first, MergeDirection::Forward)
            .unwrap();
        assert_eq!(left.stale(&mut current(&doc)).unwrap(), [first.as_str()]);
        assert_eq!(right.stale(&mut current(&doc)).unwrap(), [second.as_str()]);
        let joined = guard(&doc, &second);
        assert!(joined.stale(&mut current(&doc)).unwrap().is_empty());
        for offset in [1, 9] {
            let before = guard(&doc, &first);
            doc.insert_text(
                &ctx,
                Position::new("body", offset),
                "!",
                FormatPolicy::Plain,
            )
            .unwrap();
            let expected = if offset == 1 { &first } else { &second };
            assert_eq!(
                before.stale(&mut current(&doc)).unwrap(),
                [expected.as_str()]
            );
        }
    }
}
