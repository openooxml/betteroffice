use std::collections::HashMap;
use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::EditingDoc;

#[derive(Clone, Debug, Default, PartialEq, Deserialize, Serialize)]
#[serde(from = "AppearanceWire", into = "AppearanceWire")]
pub enum TrackedChangeAppearance {
    #[default]
    Default,
    Word(Option<Arc<HashMap<String, usize>>>),
}

#[derive(Clone, Copy, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
enum AppearanceWire {
    Default,
    Word,
}

impl From<AppearanceWire> for TrackedChangeAppearance {
    fn from(value: AppearanceWire) -> Self {
        match value {
            AppearanceWire::Default => Self::Default,
            AppearanceWire::Word => Self::Word(None),
        }
    }
}

impl From<TrackedChangeAppearance> for AppearanceWire {
    fn from(value: TrackedChangeAppearance) -> Self {
        if value.is_word() {
            Self::Word
        } else {
            Self::Default
        }
    }
}

impl TrackedChangeAppearance {
    pub(super) fn is_default(&self) -> bool {
        matches!(self, Self::Default)
    }

    pub(crate) fn is_word(&self) -> bool {
        matches!(self, Self::Word(_))
    }

    pub(crate) fn with_source(&self, doc: &EditingDoc) -> Self {
        match self {
            Self::Word(None) => Self::word_for_doc(doc),
            _ => self.clone(),
        }
    }

    pub(crate) fn word_for_doc(doc: &EditingDoc) -> Self {
        Self::Word(Some(Arc::new(story_revision_authors(doc))))
    }

    pub(super) fn author_color(&self, author: Option<&str>) -> &'static str {
        author_color(self.authors(), author)
    }

    pub(super) fn renumbering_color(&self) -> &'static str {
        renumbering_color(self.authors())
    }

    fn authors(&self) -> Option<&HashMap<String, usize>> {
        match self {
            Self::Default => None,
            Self::Word(authors) => authors.as_deref(),
        }
    }
}

fn story_revision_authors(doc: &EditingDoc) -> HashMap<String, usize> {
    author_slots(
        doc.list_revisions()
            .unwrap_or_default()
            .into_iter()
            .map(|revision| revision.change.author),
    )
}

fn author_slots(authors: impl IntoIterator<Item = String>) -> HashMap<String, usize> {
    let mut slots = HashMap::new();
    for author in authors {
        let author = if author.trim().is_empty() {
            "Unknown".to_owned()
        } else {
            author
        };
        let next = slots.len();
        slots.entry(author).or_insert(next);
    }
    slots
}

/// Word's 20 by-author colors, taken in the order authors first appear.
const AUTHOR_PALETTE: [&str; 20] = [
    "#D13438", "#0078D4", "#5C2E91", "#498205", "#CC3595", "#7160E8", "#038387", "#6D5700",
    "#CF0F1F", "#4E6AED", "#B146C2", "#394146", "#0B6A0B", "#CA5010", "#750B1C", "#5D5A58",
    "#881798", "#69797E", "#005B70", "#8E562E",
];

pub(super) const MOVE_COLOR: &str = "#2C6234";

fn author_color(authors: Option<&HashMap<String, usize>>, author: Option<&str>) -> &'static str {
    let author = author
        .filter(|name| !name.trim().is_empty())
        .unwrap_or("Unknown");
    let index = authors
        .and_then(|authors| authors.get(author).copied())
        .unwrap_or_else(|| {
            authors.map_or(0, HashMap::len) + fnv1a(author) as usize % AUTHOR_PALETTE.len()
        });
    AUTHOR_PALETTE[index % AUTHOR_PALETTE.len()]
}

/// Word attributes list renumbering to "Unknown", registered after the document's authors.
fn renumbering_color(authors: Option<&HashMap<String, usize>>) -> &'static str {
    let index = authors.map_or(0, |authors| {
        authors.get("Unknown").copied().unwrap_or(authors.len())
    });
    AUTHOR_PALETTE[index % AUTHOR_PALETTE.len()]
}

fn fnv1a(text: &str) -> u32 {
    text.bytes().fold(0x811c_9dc5, |hash, byte| {
        (hash ^ u32::from(byte)).wrapping_mul(0x0100_0193)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn authors_take_palette_slots_in_order_and_cycle() {
        let authors = author_slots((0..21).map(|index| format!("A{index}")));
        assert_eq!(author_color(Some(&authors), Some("A0")), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("A1")), "#0078D4");
        assert_eq!(author_color(Some(&authors), Some("A19")), "#8E562E");
        assert_eq!(author_color(Some(&authors), Some("A20")), "#D13438");
    }

    #[test]
    fn missing_and_unlisted_authors_resolve_stably() {
        let authors = author_slots(["Unknown", "B"].map(str::to_owned));
        assert_eq!(author_color(Some(&authors), None), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("")), "#D13438");
        assert_eq!(author_color(Some(&authors), Some("Zed")), "#5C2E91");
    }

    #[test]
    fn renumbering_takes_the_slot_after_the_document_authors() {
        assert_eq!(
            renumbering_color(Some(&author_slots(["A".to_owned()]))),
            "#0078D4"
        );
        assert_eq!(
            renumbering_color(Some(&author_slots(["Unknown", "A"].map(str::to_owned)))),
            "#D13438"
        );
    }
}
