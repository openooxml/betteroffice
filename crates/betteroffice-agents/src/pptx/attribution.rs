use std::collections::HashSet;

use betteroffice_pptx::{
    CommentFlavor, CommentSnapshot, DeckSnapshot, ProposalChange as Change,
    ProposalChangeKind as Kind, ShapeSnapshot,
};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use pptx_parse::{PptxPackage, relationship_types};

use super::PptxAgentPresentation;
use super::compare::rect;
use super::proposals::AcceptResult;
use crate::attribution::{changed, cut};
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
        let initials = self.initials(&author, "", None)?;
        self.accept_by(id, |deck, engine| {
            let before = deck.snapshot()?;
            let accepted = deck.accept_proposal_commented(engine, |changes, after| {
                comments(changes, (&before, after), (&author, &initials), &date)
            })?;
            Ok(accepted.applied)
        })
    }

    /// The initials for a comment of `author` in the thread that `first` starts, or in a new one.
    /// A deck knows its authors by name and initials: they are `asked`, else those the author has
    /// in the thread, else in the deck, else made from the name, but never those of an account with
    /// that name.
    pub(super) fn initials(
        &self,
        author: &str,
        first: &str,
        asked: Option<&str>,
    ) -> Result<String> {
        let comments = self.presentation.comments()?;
        let package = self.presentation.package();
        let (listed, older) = (&package.comment_authors, older_accounts(package));
        let account = |initials: &str| {
            listed.iter().any(|one| {
                (&*one.name, &*one.initials) == (author, initials)
                    && (is_account(one.provider_id.as_deref())
                        || older.as_ref().is_none_or(|ids| ids.contains(&one.id)))
            })
        };
        let own = comments.iter().filter(|one| one.author == author);
        let in_thread = own
            .clone()
            .filter(|one| one.id == first || one.parent_id.as_deref() == Some(first));
        let in_deck = listed.iter().filter(|one| one.name == author);
        let found = (asked.into_iter())
            .chain(in_thread.map(|one| &*one.initials))
            .chain(in_deck.map(|one| &*one.initials))
            .chain(own.map(|one| &*one.initials))
            .find(|initials| !account(initials));
        if let Some(found) = found {
            return Ok(found.to_owned());
        }
        let name = made(author);
        let numbered = (2..).map(|number| format!("{name}{number}"));
        let mut free = std::iter::once(name.clone()).chain(numbered);
        Ok(free.find(|initials| !account(initials)).unwrap_or_default())
    }
}

fn comments(
    changes: &[Change],
    (before, after): (&DeckSnapshot, &DeckSnapshot),
    (author, initials): (&str, &str),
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
            initials: initials.to_owned(),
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

fn is_account(provider: Option<&str>) -> bool {
    !matches!(provider.unwrap_or_default(), "" | "None")
}

/// The IDs of the authors with an account in the list of an older deck, which has it in an
/// extension. `None` if the list cannot be read, and any of them may have one.
fn older_accounts(package: &PptxPackage) -> Option<HashSet<String>> {
    if package.comment_flavor != Some(CommentFlavor::Legacy) {
        return Some(HashSet::new());
    }
    let relationships = package.relationships.get(&package.presentation.part_path)?;
    let list = relationships
        .iter()
        .find(|one| one.is_type(relationship_types::COMMENT_AUTHORS))?;
    let path = list.resolved_target.as_deref()?;
    let limits = ParseLimits::default();
    let parsed = parse_xml(
        package.part_bytes(path)?,
        path,
        &mut ParseBudget::new(&limits),
    );
    let parsed = parsed.ok()?;
    let authors = parsed.root()?.children_by_local_name("cmAuthor");
    let accounts = authors.filter(|author| has_account(author));
    Some(
        accounts
            .filter_map(|author| author.attribute(None, "id").map(str::to_owned))
            .collect(),
    )
}

fn has_account(element: &XmlElement) -> bool {
    let own = element.local_name() == "presenceInfo";
    own && is_account(element.attribute(None, "providerId"))
        || element.child_elements().any(has_account)
}

fn made(author: &str) -> String {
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
        parts.push(changed(&change.old_text, &change.new_text));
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
