use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::sync::Arc;

use ooxml_edit::{
    ChangeItem, ChangeItemKind, ChangeSummary, SummaryBuilder, SummaryOptions, changed_span, clip,
};
use serde::{Deserialize, Serialize};

use crate::batch::{DocumentVersion, EditFailureCode, EditRefusal, failure, refusal};
use crate::{DeckSession, DeckSnapshot, EditResult, ShapeSnapshot};

const MAX_BATCHES: u64 = 8;
const EMU_PER_INCH: f64 = 914_400.0;
const LABEL_CHARS: usize = 40;

/// Where a change is: a slide, and a shape of it unless the slide itself changed.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeAnchor {
    pub slide_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_id: Option<String>,
}

/// The decks around the last `MAX_BATCHES` applied batches, newest last, each with the newest
/// batch that used it.
#[derive(Default)]
pub(crate) struct ChangeLog {
    batches: u64,
    snapshots: VecDeque<(DocumentVersion, Arc<DeckSnapshot>, u64)>,
}

impl ChangeLog {
    fn remember(&mut self, version: DocumentVersion, deck: DeckSnapshot) {
        let batch = self.batches;
        match self
            .snapshots
            .iter_mut()
            .find(|(held, ..)| *held == version)
        {
            Some(held) => held.2 = batch,
            None => self.snapshots.push_back((version, Arc::new(deck), batch)),
        }
    }

    fn retire(&mut self) {
        let batches = self.batches;
        self.snapshots
            .retain(|(_, _, batch)| batch + MAX_BATCHES > batches);
    }
}

impl DeckSession {
    /// Keeps the decks before and after an applied batch under their versions.
    pub(crate) fn remember_states(
        &self,
        base: DocumentVersion,
        before: DeckSnapshot,
        version: DocumentVersion,
        after: DeckSnapshot,
    ) {
        let mut log = self.change_log.borrow_mut();
        log.batches += 1;
        log.remember(base, before);
        log.remember(version, after);
        log.retire();
    }

    /// The slide and shape changes from the deck at `version` to now: text, position and size
    /// per shape, and slides and shapes added or removed. The version must be the base or the
    /// result of one of the last 8 applied batches; otherwise the request is refused as stale.
    pub fn changes_since(
        &self,
        version: &DocumentVersion,
        options: &SummaryOptions,
    ) -> EditResult<Result<ChangeSummary<ShapeAnchor>, EditRefusal>> {
        let before = self
            .change_log
            .borrow()
            .snapshots
            .iter()
            .find(|(held, ..)| held == version)
            .map(|(_, deck, _)| Arc::clone(deck));
        let Some(before) = before else {
            return Ok(Err(refusal(
                self.version(),
                failure(
                    EditFailureCode::StaleVersion,
                    "the version is not one this deck can summarise from",
                    None,
                ),
            )));
        };
        Ok(Ok(diff(&before, &self.snapshot()?, options)))
    }
}

struct Place<'a> {
    slide_id: &'a str,
    slide_label: String,
    shape: &'a ShapeSnapshot,
    label: String,
}

fn text_of(shape: &ShapeSnapshot) -> String {
    shape
        .text_stories
        .iter()
        .map(|story| story.plain_text())
        .collect::<Vec<_>>()
        .join("\n")
}

fn flatten<'a>(
    slide_id: &'a str,
    slide_label: &str,
    shapes: &'a [ShapeSnapshot],
    output: &mut BTreeMap<(&'a str, &'a str), Place<'a>>,
) {
    for shape in shapes {
        let title = shape.placeholder.as_ref().is_some_and(|placeholder| {
            matches!(
                placeholder.placeholder_type.as_deref(),
                Some("title" | "ctrTitle")
            )
        });
        let label = if title {
            format!("{slide_label} title")
        } else {
            format!("{slide_label}, {}", clip(shape.name.trim(), LABEL_CHARS))
        };
        output.insert(
            (slide_id, shape.id.as_str()),
            Place {
                slide_id,
                slide_label: slide_label.to_owned(),
                shape,
                label,
            },
        );
        flatten(slide_id, slide_label, &shape.children, output);
    }
}

fn places<'a>(deck: &'a DeckSnapshot) -> BTreeMap<(&'a str, &'a str), Place<'a>> {
    let mut output = BTreeMap::new();
    for (index, slide) in deck.slides.iter().enumerate() {
        flatten(
            &slide.id,
            &format!("Slide {}", index + 1),
            &slide.shapes,
            &mut output,
        );
    }
    output
}

fn inches(emu: i64) -> String {
    let value = emu as f64 / EMU_PER_INCH;
    format!("{}", (value * 10_000.0).round() / 10_000.0)
}

fn moved(before: &ShapeSnapshot, after: &ShapeSnapshot) -> bool {
    (before.x, before.y, before.width, before.height)
        != (after.x, after.y, after.width, after.height)
        || before.rotation_deg != after.rotation_deg
}

fn geometry(shape: &ShapeSnapshot) -> String {
    format!(
        "at ({}, {}) in, {} x {} in, {}°",
        inches(shape.x),
        inches(shape.y),
        inches(shape.width),
        inches(shape.height),
        (shape.rotation_deg * 100.0).round() / 100.0
    )
}

fn diff(
    before: &DeckSnapshot,
    after: &DeckSnapshot,
    options: &SummaryOptions,
) -> ChangeSummary<ShapeAnchor> {
    let mut builder = SummaryBuilder::new(options);
    let item = |kind, slide: &str, shape: Option<&str>, location: String, left, right| ChangeItem {
        kind,
        anchor: ShapeAnchor {
            slide_id: slide.to_owned(),
            shape_id: shape.map(str::to_owned),
        },
        location,
        before: left,
        after: right,
        author: None,
        client_id: None,
        tracked: false,
    };
    let slide_title = |slide: &crate::SlideSnapshot| slide.title.clone().unwrap_or_default();
    let old_slides: BTreeMap<&str, &crate::SlideSnapshot> = before
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide))
        .collect();
    let kept: BTreeSet<&str> = after.slides.iter().map(|slide| slide.id.as_str()).collect();
    for (index, slide) in after.slides.iter().enumerate() {
        let label = format!("Slide {}", index + 1);
        match old_slides.get(slide.id.as_str()) {
            None => builder.push(item(
                ChangeItemKind::Added,
                &slide.id,
                None,
                label,
                None,
                Some(slide_title(slide)),
            )),
            Some(old) if old.hidden != slide.hidden => builder.push(item(
                ChangeItemKind::Modified,
                &slide.id,
                None,
                label,
                Some(visibility(old)),
                Some(visibility(slide)),
            )),
            Some(_) => {}
        }
    }
    for (index, slide) in before.slides.iter().enumerate() {
        if !kept.contains(slide.id.as_str()) {
            builder.push(item(
                ChangeItemKind::Removed,
                &slide.id,
                None,
                format!("Slide {}", index + 1),
                Some(slide_title(slide)),
                None,
            ));
        }
    }
    let (old, new) = (places(before), places(after));
    for (key, place) in &new {
        let Some(previous) = old.get(key) else {
            if old_slides.contains_key(place.slide_id) {
                builder.push(item(
                    ChangeItemKind::Added,
                    place.slide_id,
                    Some(&place.shape.id),
                    place.label.clone(),
                    None,
                    Some(text_of(place.shape)),
                ));
            }
            continue;
        };
        let (left, right) = (text_of(previous.shape), text_of(place.shape));
        if left != right {
            let (a, b) = changed_span(&left, &right);
            builder.push(item(
                ChangeItemKind::Modified,
                place.slide_id,
                Some(&place.shape.id),
                place.label.clone(),
                Some(a.to_owned()),
                Some(b.to_owned()),
            ));
        }
        if moved(previous.shape, place.shape) {
            builder.push(item(
                ChangeItemKind::Modified,
                place.slide_id,
                Some(&place.shape.id),
                format!("{} (position)", place.label),
                Some(geometry(previous.shape)),
                Some(geometry(place.shape)),
            ));
        }
    }
    for (key, place) in &old {
        if !new.contains_key(key) && kept.contains(place.slide_id) {
            builder.push(item(
                ChangeItemKind::Removed,
                place.slide_id,
                Some(&place.shape.id),
                format!("{}, {}", place.slide_label, place.shape.name),
                Some(text_of(place.shape)),
                None,
            ));
        }
    }
    builder.finish()
}

fn visibility(slide: &crate::SlideSnapshot) -> String {
    if slide.hidden == Some(true) {
        "hidden"
    } else {
        "shown"
    }
    .to_owned()
}
