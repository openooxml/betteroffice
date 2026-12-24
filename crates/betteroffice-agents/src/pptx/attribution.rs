use betteroffice_pptx::{
    CommentSnapshot, DeckSnapshot, ProposalChange as Change, ProposalChangeKind as Kind,
    ShapeSnapshot,
};

use super::PptxAgentPresentation;
use super::compare::rect;
use crate::proposals::AcceptResult;
use crate::{DocumentToolError, Result};

impl PptxAgentPresentation {
    /// Accepts a proposal and leaves a comment of its author at every change on a slide that stays.
    /// Setting the layout or background a slide has already can count as a change of the slide.
    /// One undo takes back both. `date` has an offset, such as `2024-01-31T09:30:00Z`, and is
    /// written in UTC.
    pub fn accept_attributed(&mut self, id: &str, date: &str) -> Result<AcceptResult> {
        let date = docx_edit::compare::normalize_date(date)
            .map_err(|message| DocumentToolError::new("INVALID_ARGUMENT", message))?;
        let author = self.proposals.get(id)?.value.author.clone();
        self.accept_by(id, |deck, engine| {
            let before = deck.snapshot()?;
            deck.accept_proposal_commented(engine, |changes, after| {
                comments(changes, (&before, after), &author, &date)
            })?;
            Ok(())
        })
    }
}

fn comments(
    changes: &[Change],
    (before, after): (&DeckSnapshot, &DeckSnapshot),
    author: &str,
    date: &str,
) -> Vec<CommentSnapshot> {
    let comments = changes.iter().filter_map(|change| {
        let slide = after.slides.iter().find(|s| s.id == change.slide_id)?;
        let of_slide = change.kind == Some(Kind::Content) && change.shape_id.is_none();
        if of_slide && before.slides.iter().any(|s| s == slide) {
            return None;
        }
        // A shape inside a group has its place in the coordinates of the group.
        let top = slide.shapes.iter().find(|shape| {
            let id = change.shape_id.as_deref();
            id.is_some_and(|id| holds(shape, id))
        });
        let place = top.or(change.before.as_ref()).map(rect);
        Some(CommentSnapshot {
            id: String::new(),
            slide_id: change.slide_id.clone(),
            author: author.to_owned(),
            initials: initials(author),
            text: text(change)?,
            created: Some(date.to_owned()),
            x_emu: place.map_or(0, |place| place.x),
            y_emu: place.map_or(0, |place| place.y),
            parent_id: None,
            resolved: false,
        })
    });
    comments.collect()
}

fn holds(shape: &ShapeSnapshot, id: &str) -> bool {
    shape.id == id || shape.children.iter().any(|child| holds(child, id))
}

fn initials(author: &str) -> String {
    let words = author.split(|c: char| !c.is_alphanumeric());
    let first = words.filter_map(|word| word.chars().next()).take(3);
    first.flat_map(char::to_uppercase).collect()
}

/// What a change did, or nothing where it did nothing.
fn text(change: &Change) -> Option<String> {
    let shape = change.after.as_ref().or(change.before.as_ref());
    let name = shape.map_or("the slide".into(), |shape| {
        format!("\"{}\"", cut(&shape.name, 0))
    });
    match change.kind {
        Some(Kind::Inserted) => return Some(format!("Added {name}")),
        Some(Kind::Deleted) => return Some(format!("Removed {name}")),
        _ => {}
    }
    let mut parts = Vec::new();
    if change.kind == Some(Kind::Moved) {
        parts.push(format!("Moved {name}"));
    }
    if change.old_text != change.new_text {
        let (old, new) = (&change.old_text, &change.new_text);
        let prefix = old
            .chars()
            .zip(new.chars())
            .take_while(|(a, b)| a == b)
            .count();
        let length = old.chars().count().max(new.chars().count());
        let start = prefix
            .saturating_sub(QUOTE / 2)
            .min(length.saturating_sub(QUOTE));
        let (old, new) = (cut(old, start), cut(new, start));
        parts.push(format!("Changed \"{old}\" to \"{new}\""));
    }
    if let (Some(old), Some(new)) = (&change.before, &change.after) {
        let (from, to) = (rect(old), rect(new));
        if (from.x, from.y) != (to.x, to.y) {
            parts.push(format!("Moved {name}"));
        }
        if (from.width, from.height) != (to.width, to.height) {
            parts.push(format!("Resized {name}"));
        }
    }
    if parts.is_empty() && (change.kind.is_some() || change.before != change.after) {
        parts.push(format!("Changed {name}"));
    }
    (!parts.is_empty()).then(|| parts.join("; "))
}

const QUOTE: usize = 120;

fn cut(text: &str, start: usize) -> String {
    let mut chars = text.chars().skip(start);
    let mut short = String::new();
    if start > 0 {
        short.push('…');
    }
    short.extend(chars.by_ref().take(QUOTE));
    if chars.next().is_some() {
        short.push('…');
    }
    short
}
