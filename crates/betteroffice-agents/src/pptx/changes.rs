use std::collections::{HashMap, HashSet};

use betteroffice_pptx::{DeckSnapshot, ShapeSnapshot, SlideSnapshot};
use pptx_edit::{DeckSession, links::SlideLinks};

use super::{ProposalChange, ProposalChangeKind as Kind};
use crate::order::moved;

type Placed<'a> = (usize, &'a SlideSnapshot);

pub(super) struct Snapshot {
    deck: DeckSnapshot,
    links: Vec<SlideLinks>,
}

impl Snapshot {
    pub(super) fn read(session: &DeckSession) -> betteroffice_pptx::Result<Self> {
        let deck = session.snapshot()?;
        let links = deck
            .slides
            .iter()
            .map(|slide| session.slide_links(slide))
            .collect::<Result<_, _>>()?;
        Ok(Self { deck, links })
    }
}

/// What `after` changes: its slides in order, then the deleted ones, and on each slide its shapes
/// in drawing order, then the deleted ones. Comments and the slide size are not compared.
pub(super) fn deck_changes(before: &Snapshot, after: &Snapshot) -> Vec<ProposalChange> {
    let old: HashMap<_, _> = slide_ids(&before.deck).zip(0..).collect();
    let new: HashSet<_> = slide_ids(&after.deck).collect();
    let moved = moved(slide_ids(&before.deck), slide_ids(&after.deck));
    let mut changes = Vec::new();
    for (index, slide) in after.deck.slides.iter().enumerate() {
        let prior = old.get(slide.id.as_str()).copied();
        let links = prior.map(|at| (&before.links[at], &after.links[index]));
        let prior = prior.map(|at| (at, &before.deck.slides[at]));
        let moved = moved.contains(slide.id.as_str());
        slide_changes(prior, Some((index, slide)), links, moved, &mut changes);
    }
    for (index, slide) in before.deck.slides.iter().enumerate() {
        if !new.contains(slide.id.as_str()) {
            slide_changes(Some((index, slide)), None, None, false, &mut changes);
        }
    }
    changes
}

fn slide_ids(deck: &DeckSnapshot) -> impl Iterator<Item = &str> {
    deck.slides.iter().map(|slide| slide.id.as_str())
}

fn slide_changes(
    old: Option<Placed<'_>>,
    new: Option<Placed<'_>>,
    links: Option<(&SlideLinks, &SlideLinks)>,
    has_moved: bool,
    changes: &mut Vec<ProposalChange>,
) {
    let Some((index, slide)) = new.or(old) else {
        return;
    };
    let change = |reference: &str, kind, old_text, new_text| ProposalChange {
        reference: reference.to_owned(),
        slide: index + 1,
        story: String::new(),
        start: 0,
        old_text,
        new_text,
        kind,
        slide_id: slide.id.clone(),
        before_index: None,
        after_index: None,
    };
    let notes = |side: Option<Placed<'_>>| side.map(|(_, slide)| slide.notes.clone());
    let place = match (old, new) {
        (None, _) => Some(Kind::Inserted),
        (_, None) => Some(Kind::Deleted),
        _ => has_moved.then_some(Kind::Moved),
    };
    if place.is_some() {
        let (old_text, new_text) = match place {
            Some(Kind::Moved) => Default::default(),
            _ => (notes(old), notes(new)),
        };
        changes.push(ProposalChange {
            before_index: Some(old.map(|(index, _)| index)),
            after_index: Some(new.map(|(index, _)| index)),
            ..change(
                &slide.id,
                place,
                old_text.unwrap_or_default(),
                new_text.unwrap_or_default(),
            )
        });
    }
    if let (Some((_, old)), Some((_, new))) = (old, new) {
        let restyled = look(old) != look(new);
        if restyled || old.notes != new.notes {
            let kind = restyled.then_some(Kind::Content);
            changes.push(change(
                &slide.id,
                kind,
                old.notes.clone(),
                new.notes.clone(),
            ));
        }
    }

    let (was, is) = (shapes(old), shapes(new));
    let reordered = moved(shape_ids(&was), shape_ids(&is));
    let prior: HashMap<_, _> = shape_ids(&was).zip(&was).collect();
    for shape in &is {
        let Some(old) = prior.get(shape.id.as_str()) else {
            let inserted = Some(Kind::Inserted);
            changes.push(change(&shape.id, inserted, String::new(), text(shape)));
            continue;
        };
        let moved = reordered.contains(shape.id.as_str());
        let relinked = || links.is_some_and(|(a, b)| links_changed(shape, a, b));
        if moved || !same(old, shape) || relinked() {
            let kind = moved.then_some(Kind::Content);
            changes.push(change(&shape.id, kind, text(old), text(shape)));
        }
    }
    let kept: HashSet<_> = shape_ids(&is).collect();
    for shape in &was {
        if !kept.contains(shape.id.as_str()) {
            let deleted = Some(Kind::Deleted);
            changes.push(change(&shape.id, deleted, text(shape), String::new()));
        }
    }
}

fn shape_ids<'a>(shapes: &[&'a ShapeSnapshot]) -> impl Iterator<Item = &'a str> {
    shapes.iter().map(|shape| shape.id.as_str())
}

/// A slide without its notes and shapes, and without what is read from its shapes.
fn look(slide: &SlideSnapshot) -> impl PartialEq + '_ {
    (
        (&slide.name, slide.hidden, &slide.layout),
        (&slide.layout_part_path, &slide.background),
        slide.background_edited,
    )
}

/// Every shape of the slide in drawing order, a group before its members.
fn shapes(side: Option<Placed<'_>>) -> Vec<&ShapeSnapshot> {
    fn collect<'a>(shapes: &'a [ShapeSnapshot], found: &mut Vec<&'a ShapeSnapshot>) {
        for shape in shapes {
            found.push(shape);
            collect(&shape.children, found);
        }
    }
    let mut found = Vec::new();
    if let Some((_, slide)) = side {
        collect(&slide.shapes, &mut found);
    }
    found
}

/// Whether nothing of the shape itself differs. A group's members are compared on their own.
fn same(old: &ShapeSnapshot, new: &ShapeSnapshot) -> bool {
    let own = |shape: &ShapeSnapshot| ShapeSnapshot {
        children: Vec::new(),
        ..shape.clone()
    };
    old == new || !(old.children.is_empty() && new.children.is_empty()) && own(old) == own(new)
}

fn links_changed(shape: &ShapeSnapshot, before: &SlideLinks, after: &SlideLinks) -> bool {
    shape.text_stories.iter().any(|story| {
        (0..story.paragraphs.len())
            .any(|i| before.paragraph(&story.id, i) != after.paragraph(&story.id, i))
    })
}

fn text(shape: &ShapeSnapshot) -> String {
    let stories = shape.text_stories.iter().map(|story| story.plain_text());
    stories.collect::<Vec<_>>().join("\n")
}
