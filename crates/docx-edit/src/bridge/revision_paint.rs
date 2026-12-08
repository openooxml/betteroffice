use std::collections::HashSet;
use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::EditingDoc;

#[derive(Clone, Debug, Default, PartialEq, Deserialize, Serialize)]
#[serde(from = "AppearanceWire", into = "AppearanceWire")]
pub enum TrackedChangeAppearance {
    #[default]
    Default,
    Word(Option<Arc<[String]>>),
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
            Self::Word(None) => {
                let authors = doc.source_index().map_or_else(
                    || story_revision_authors(doc),
                    |index| index.revision_authors(),
                );
                Self::Word(Some(authors))
            }
            _ => self.clone(),
        }
    }

    pub(super) fn author_color(&self, author: Option<&str>) -> &'static str {
        author_color(self.authors(), author)
    }

    pub(super) fn renumbering_color(&self) -> &'static str {
        renumbering_color(self.authors())
    }

    fn authors(&self) -> &[String] {
        match self {
            Self::Default | Self::Word(None) => &[],
            Self::Word(Some(authors)) => authors,
        }
    }
}

fn story_revision_authors(doc: &EditingDoc) -> Arc<[String]> {
    let mut seen = HashSet::new();
    doc.list_revisions()
        .unwrap_or_default()
        .into_iter()
        .map(|revision| {
            let author = revision.change.author;
            if author.trim().is_empty() {
                "Unknown".to_owned()
            } else {
                author
            }
        })
        .filter(|author| seen.insert(author.clone()))
        .collect::<Vec<_>>()
        .into()
}

/// Word's 20 by-author colors, taken in the order authors first appear.
const AUTHOR_PALETTE: [&str; 20] = [
    "#D13438", "#0078D4", "#5C2E91", "#498205", "#CC3595", "#7160E8", "#038387", "#6D5700",
    "#CF0F1F", "#4E6AED", "#B146C2", "#394146", "#0B6A0B", "#CA5010", "#750B1C", "#5D5A58",
    "#881798", "#69797E", "#005B70", "#8E562E",
];

pub(super) const MOVE_COLOR: &str = "#2C6234";

fn author_color(authors: &[String], author: Option<&str>) -> &'static str {
    let author = author.filter(|name| !name.trim().is_empty()).unwrap_or("Unknown");
    let index = authors
        .iter()
        .position(|listed| listed == author)
        .unwrap_or_else(|| authors.len() + fnv1a(author) as usize % AUTHOR_PALETTE.len());
    AUTHOR_PALETTE[index % AUTHOR_PALETTE.len()]
}

/// Word attributes list renumbering to "Unknown", registered after the document's authors.
fn renumbering_color(authors: &[String]) -> &'static str {
    if authors.iter().any(|author| author == "Unknown") {
        author_color(authors, Some("Unknown"))
    } else {
        AUTHOR_PALETTE[authors.len() % AUTHOR_PALETTE.len()]
    }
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
        let authors: Vec<String> = (0..21).map(|index| format!("A{index}")).collect();
        assert_eq!(author_color(&authors, Some("A0")), "#D13438");
        assert_eq!(author_color(&authors, Some("A1")), "#0078D4");
        assert_eq!(author_color(&authors, Some("A19")), "#8E562E");
        assert_eq!(author_color(&authors, Some("A20")), "#D13438");
    }

    #[test]
    fn missing_and_unlisted_authors_resolve_stably() {
        let authors = vec!["Unknown".to_owned(), "B".to_owned()];
        assert_eq!(author_color(&authors, None), "#D13438");
        assert_eq!(author_color(&authors, Some("")), "#D13438");
        assert_eq!(
            author_color(&authors, Some("Zed")),
            author_color(&authors, Some("Zed"))
        );
    }

    #[test]
    fn renumbering_takes_the_slot_after_the_document_authors() {
        assert_eq!(renumbering_color(&["A".to_owned()]), "#0078D4");
        assert_eq!(
            renumbering_color(&["Unknown".to_owned(), "A".to_owned()]),
            "#D13438"
        );
    }
}
