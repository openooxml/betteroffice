use std::collections::{BTreeMap, BTreeSet, HashMap};

use betteroffice_docx::Error as DocxError;
use docx_edit::{
    EditTextView, EditingDoc, ParagraphText, ReadParagraphsRequest, ReadStoriesRequest,
    SegmentContent, StorySelection, StoryText, segments_digest,
};
use unicode_segmentation::UnicodeSegmentation;

use super::proposals::{ProposalChange, ProposalChangeKind};
use crate::{DocumentToolError as Error, Result};

pub(super) type ModelId<'a> = dyn Fn(&str, &str) -> String + 'a;

/// The paragraphs of one story at one state, empty for a story that is not there.
#[derive(Default)]
pub(super) struct Story {
    pub(super) order: Vec<String>,
    pub(super) sums: BTreeMap<String, u128>,
    texts: BTreeMap<String, (usize, String, bool)>,
    /// The first and last place of a paragraph's group, where a tracked join reads as one.
    pub(super) joined: BTreeMap<String, (usize, usize)>,
    /// By place in `order`: the ID of the session, which stands once, and the sum.
    lines: Vec<(String, u128)>,
    /// The last place of each paragraph as it reads.
    ends: Vec<usize>,
}

impl Story {
    pub(super) fn read(doc: &EditingDoc, ids: &ModelId<'_>, story: &str) -> Result<Self> {
        let mut state = Self::default();
        let units = match doc.story_segment_units(story).map_err(DocxError::Edit) {
            Ok(units) => units,
            Err(error) => {
                let error = Error::from(error);
                return if error.code == "UNKNOWN_STORY" {
                    Ok(state)
                } else {
                    Err(error)
                };
            }
        };
        for unit in units {
            if let Some(SegmentContent::Pilcrow(mark)) = unit.last().map(|s| &s.content) {
                let id = ids(story, &mark.para_id);
                let sum = segments_digest(&unit);
                state.lines.push((mark.para_id.clone(), sum));
                state.sums.insert(id.clone(), sum);
                state.order.push(id);
            }
        }
        Ok(state)
    }

    /// The sum of each paragraph, where a tracked join reads as one of all its parts. An ID that
    /// stands more than once has one of all its paragraphs.
    pub(super) fn sums_as_read(&self) -> HashMap<String, u128> {
        let mut sums = HashMap::new();
        let mut first = 0;
        let read = self.ends.last().map_or(0, |last| last + 1);
        for last in self.ends.iter().copied().chain(read..self.order.len()) {
            let parts = self.lines[first..=last].iter();
            let sum = parts.fold(0, |sum: u128, (_, part)| {
                sum.wrapping_mul(31).wrapping_add(*part)
            });
            for id in &self.order[first..=last] {
                let held: &mut u128 = sums.entry(id.clone()).or_default();
                *held = held.wrapping_mul(31).wrapping_add(sum);
            }
            first = last + 1;
        }
        sums
    }

    pub(super) fn span(&self, first: &str, last: &str) -> &[String] {
        let position = |id: &str| self.order.iter().position(|candidate| candidate == id);
        match (position(first), position(last)) {
            (Some(first), Some(last)) if first <= last => &self.order[first..=last],
            _ => &[],
        }
    }

    pub(super) fn project(
        &mut self,
        doc: &EditingDoc,
        ids: &ModelId<'_>,
        story: &str,
        other: Option<&Self>,
    ) -> Result<()> {
        if self.order.is_empty() {
            return Ok(());
        }
        let read = doc.read_paragraphs(&ReadParagraphsRequest {
            story: Some(story.to_owned()),
            para_ids: None,
            view: EditTextView::Accepted,
        })?;
        self.project_text(read.paragraphs, ids, story, other)
    }

    pub(super) fn project_text(
        &mut self,
        paragraphs: Vec<ParagraphText>,
        ids: &ModelId<'_>,
        story: &str,
        other: Option<&Self>,
    ) -> Result<()> {
        let mut first = 0;
        for (index, paragraph) in paragraphs.into_iter().enumerate() {
            let id = ids(story, &paragraph.para_id);
            let mut lines = self.lines[first..].iter();
            let Some(offset) = lines.position(|(line, _)| *line == paragraph.para_id) else {
                return Err(Error::engine("Paragraph projection is out of order."));
            };
            let last = first + offset;
            self.ends.push(last);
            let group = &self.order[first..=last];
            if group.len() > 1 {
                for key in group {
                    self.joined.insert(key.clone(), (first, last));
                }
            }
            if let Some(other) = other {
                let changed = group
                    .iter()
                    .any(|key| self.sums.get(key) != other.sums.get(key));
                self.texts.insert(id, (index + 1, paragraph.text, changed));
            }
            first = last + 1;
        }
        Ok(())
    }
}

pub(super) fn document_changes(
    (old, old_ids): (&EditingDoc, &ModelId<'_>),
    (new, new_ids): (&EditingDoc, &ModelId<'_>),
) -> Result<(Vec<ProposalChange>, Vec<String>)> {
    let names = |doc: &EditingDoc| {
        let stories = doc.list_stories().stories.into_iter();
        stories.map(|info| info.story).collect::<BTreeSet<_>>()
    };
    let (was, is) = (names(old), names(new));
    let mut changed = Vec::new();
    for name in is.iter().chain(was.difference(&is)) {
        let mut before = Story::default();
        let mut after = Story::default();
        if was.contains(name) {
            before = Story::read(old, old_ids, name)?;
        }
        if is.contains(name) {
            after = Story::read(new, new_ids, name)?;
        }
        if before.sums != after.sums || before.order != after.order {
            changed.push((name.as_str(), before, after));
        }
    }
    let mut refused = BTreeSet::new();
    let before = changed.iter_mut().map(|(name, a, b)| (*name, a, &*b));
    project_all(old, old_ids, before, &mut refused)?;
    let after = changed.iter_mut().map(|(name, a, b)| (*name, b, &*a));
    project_all(new, new_ids, after, &mut refused)?;
    let (mut changes, mut skipped) = (Vec::new(), Vec::new());
    for (name, before, after) in changed {
        if refused.contains(name) {
            skipped.push(name.to_owned());
        } else {
            changes.extend(compare(name, &before, &after));
        }
    }
    Ok((changes, skipped))
}

fn project_all<'a>(
    doc: &EditingDoc,
    ids: &ModelId<'_>,
    stories: impl Iterator<Item = (&'a str, &'a mut Story, &'a Story)>,
    refused: &mut BTreeSet<String>,
) -> Result<()> {
    let mut pending: BTreeMap<_, _> = stories
        .filter(|(_, state, _)| !state.order.is_empty())
        .map(|(name, state, other)| (name, (state, other)))
        .collect();
    while !pending.is_empty() {
        let names = pending.keys().copied().map(str::to_owned).collect();
        let read = doc.read_stories(&ReadStoriesRequest {
            stories: Some(StorySelection::Listed(names)),
            by_root: false,
            view: EditTextView::Accepted,
            expect_version: None,
        })?;
        let count = pending.len();
        for entry in read.stories {
            match entry {
                StoryText::Read { story, paragraphs } => {
                    if let Some((state, other)) = pending.remove(story.as_str()) {
                        state.project_text(paragraphs, ids, &story, Some(other))?;
                    }
                }
                StoryText::Refused { story, .. } => {
                    pending.remove(story.as_str());
                    refused.insert(story);
                }
            }
        }
        if !pending.is_empty() && (!read.truncated || pending.len() == count) {
            return Err(Error::engine("Story read was incomplete."));
        }
    }
    Ok(())
}

/// What `after` changes in `story`, with both states as read: changed and new paragraphs in their
/// new order, then the deleted ones.
pub(super) fn story_changes(
    (doc, ids): (&EditingDoc, &ModelId<'_>),
    (staged, staged_ids): (&EditingDoc, &ModelId<'_>),
    story: &str,
) -> Result<(Story, Story, Vec<ProposalChange>)> {
    let mut before = Story::read(doc, ids, story)?;
    let mut after = Story::read(staged, staged_ids, story)?;
    before.project(doc, ids, story, Some(&after))?;
    after.project(staged, staged_ids, story, Some(&before))?;
    let changes = compare(story, &before, &after);
    Ok((before, after, changes))
}

fn compare(story: &str, before: &Story, after: &Story) -> Vec<ProposalChange> {
    let (old, new) = (&before.texts, &after.texts);
    let mut changes = Vec::new();
    for id in &after.order {
        if let Some((index, text, changed)) = new.get(id) {
            let prior = old.get(id);
            if !changed
                && let Some((_, previous, false)) = prior
                && previous == text
            {
                continue;
            }
            let index = prior.map_or(*index, |(index, ..)| *index);
            let prior = prior.map(|(_, text, _)| text.as_str());
            changes.push(change(story, id, index, prior, Some(text)));
        }
    }
    for id in &before.order {
        if let Some((index, text, _)) = old.get(id)
            && !new.contains_key(id)
        {
            changes.push(change(story, id, *index, Some(text), None));
        }
    }
    changes
}

fn change(
    story: &str,
    id: &str,
    paragraph: usize,
    old: Option<&str>,
    new: Option<&str>,
) -> ProposalChange {
    let kind = match (old, new) {
        (None, _) => ProposalChangeKind::Inserted,
        (_, None) => ProposalChangeKind::Deleted,
        (Some(old), Some(new)) if old == new => ProposalChangeKind::Formatted,
        _ => ProposalChangeKind::Changed,
    };
    let (old, new) = (old.unwrap_or_default(), new.unwrap_or_default());
    let left: usize = old
        .graphemes(true)
        .zip(new.graphemes(true))
        .take_while(|(a, b)| a == b)
        .map(|(a, _)| a.len())
        .sum();
    let right: usize = old[left..]
        .graphemes(true)
        .rev()
        .zip(new[left..].graphemes(true).rev())
        .take_while(|(a, b)| a == b)
        .map(|(a, _)| a.len())
        .sum();
    ProposalChange {
        reference: id.to_owned(),
        revision: None,
        kind,
        story: story.to_owned(),
        paragraph,
        start: old[..left].encode_utf16().count(),
        old_text: old[left..old.len() - right].to_owned(),
        new_text: new[left..new.len() - right].to_owned(),
    }
}

#[test]
fn newly_inserted_tracked_cells_are_named_as_skipped() {
    use docx_edit::{EditCtx, Position};

    let (old, new) = (EditingDoc::new(1), EditingDoc::new(1));
    for doc in [&old, &new] {
        doc.create_story("body", "Text", "Normal", "left").unwrap();
    }
    let ctx = EditCtx::local("Editor", "2026-01-01").suggesting();
    let table = new
        .insert_table(&ctx, Position::new("body", 0), 1, 1)
        .unwrap();
    let ids = |_: &str, id: &str| id.to_owned();
    let (_, skipped) = document_changes((&old, &ids), (&new, &ids)).unwrap();
    assert_eq!(skipped, table.created_story_ids);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn equal_lines_do_not_cancel_each_other_in_the_sum() {
        let sum = |same: bool, part: u128, last: u128| {
            let id = |at: usize| {
                if same {
                    "a".to_owned()
                } else {
                    format!("a{at}")
                }
            };
            let story = Story {
                order: (0..256).map(id).collect(),
                lines: (0..256)
                    .map(|at| (at.to_string(), if at == 255 { last } else { part }))
                    .collect(),
                ends: vec![255],
                ..Default::default()
            };
            story.sums_as_read()[&id(0)]
        };
        for same in [false, true] {
            assert_ne!(sum(same, 7, 7), sum(same, 8, 8));
            assert_ne!(sum(same, 7, 7), sum(same, 7, 8));
        }
    }
}
