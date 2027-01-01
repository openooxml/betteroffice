use std::collections::{HashMap, HashSet};
use std::sync::{MutexGuard, PoisonError};

use betteroffice_docx::{ParagraphTarget, TextPosition, TextRange};
use docx_edit::{EditOperation, EditStep, EditTextView, StoryText, TargetEdge, TextTarget};
use serde::de::Error as _;
use serde::ser::Error as _;
use serde::{Deserialize, Deserializer, Serialize, Serializer};
use serde_json::{Value, from_value, json, to_value};

use super::DocxAgentDocument;
use super::changes::Story;
use super::proposals::{ProposalChange, ProposalChangeKind};
use super::reading::{session, texts};
use crate::reading::{byte_at, utf16};
use crate::{DocumentToolError as Error, Result};

pub use crate::proposals::MatchEdit;

const MAX_TEXT: usize = 16_000;

/// Other text in the place of `old_text`, in a paragraph as `read` or `grep` gave it.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ExactTextEdit {
    #[serde(rename = "ref")]
    pub reference: String,
    pub revision: u32,
    pub old_text: String,
    pub new_text: String,
    /// Where `old_text` begins, in UTF-16 units. Needed where it stands more than once.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start: Option<usize>,
}

/// Text for an empty paragraph, which a search cannot find.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ParagraphTextEdit {
    /// Its `ref`.
    pub paragraph: String,
    pub revision: u32,
    pub new_text: String,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Edit {
    Match(MatchEdit),
    Text(ExactTextEdit),
    Paragraph(ParagraphTextEdit),
    Step(EditStep),
}

impl From<EditStep> for Edit {
    fn from(step: EditStep) -> Self {
        Self::Step(step)
    }
}

impl Serialize for Edit {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        let step = match self {
            Self::Match(edit) => return edit.serialize(serializer),
            Self::Text(edit) => return edit.serialize(serializer),
            Self::Paragraph(edit) => return edit.serialize(serializer),
            Self::Step(step) => step,
        };
        let mut op = to_value(&step.operation).map_err(S::Error::custom)?;
        let omit_text = |value: &mut Value| {
            if let Some(fields) = value.as_object_mut()
                && fields.contains_key("runs")
            {
                fields.remove("text");
            }
        };
        omit_text(&mut op);
        if let Some(paragraphs) = op.get_mut("paragraphs").and_then(Value::as_array_mut) {
            paragraphs.iter_mut().for_each(omit_text);
        }
        if let Some(expect) = &step.expect {
            op["expect"] = json!(expect);
        }
        if let Some(suggest) = &step.suggest {
            op["suggest"] = json!(suggest);
        }
        op.serialize(serializer)
    }
}

impl<'de> Deserialize<'de> for Edit {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> std::result::Result<Self, D::Error> {
        let edit = Value::deserialize(deserializer)?;
        let has = |name| edit.get("op").is_none() && edit.get(name).is_some();
        let read = if has("match") {
            from_value(edit).map(Self::Match)
        } else if has("ref") {
            from_value(edit).map(Self::Text)
        } else if has("paragraph") {
            from_value(edit).map(Self::Paragraph)
        } else {
            from_value(edit).map(Self::Step)
        };
        read.map_err(D::Error::custom)
    }
}

/// A match that `grep` gave.
#[derive(Clone)]
pub(super) struct Found {
    pub story: String,
    pub reference: String,
    pub revision: u32,
    pub start: usize,
    pub text: String,
}

/// How often reading found the paragraphs of each story changed.
#[derive(Default)]
pub(super) struct Revisions {
    version: String,
    /// The stories that were read at this version.
    read: HashSet<String>,
    /// By story and paragraph, each with its sum when it was read last.
    counts: HashMap<String, HashMap<String, (u32, u128)>>,
}

impl Revisions {
    /// After a change that leaves the version, as by hand.
    pub fn forget_version(&mut self) {
        self.read.clear();
    }
}

fn refused(code: &str, message: &str, reference: &str) -> Error {
    Error {
        details: Some(json!({ "ref": reference })),
        ..Error::new(code, message)
    }
}

impl DocxAgentDocument {
    /// Brings the counts of `stories` up to this version, all in one session.
    pub(super) fn read_revisions<'a>(
        &self,
        stories: impl IntoIterator<Item = &'a str>,
    ) -> Result<()> {
        self.counted(stories).map(drop)
    }

    fn counted<'a>(
        &self,
        stories: impl IntoIterator<Item = &'a str>,
    ) -> Result<MutexGuard<'_, Revisions>> {
        let mut held = self
            .revisions
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        let version = self.document.version().to_string();
        if held.version != version {
            held.version = version;
            held.read.clear();
        }
        let stories = stories.into_iter();
        let missing: HashSet<_> = stories
            .filter(|story| !held.read.contains(*story))
            .collect();
        if missing.is_empty() {
            return Ok(held);
        }
        let missing: Vec<_> = missing.into_iter().collect();
        let read = session(&self.document, |doc, ids| {
            let texts = texts(doc, &missing)?;
            let read = missing.iter().zip(texts).map(|(&story, text)| {
                let mut state = Story::read(doc, ids, story)?;
                if let StoryText::Read { paragraphs, .. } = text {
                    state.project_text(paragraphs, ids, story, None)?;
                }
                Ok((story, state.sums_as_read()))
            });
            read.collect::<Result<Vec<_>>>()
        })?;
        for (story, sums) in read {
            let counts = held.counts.entry(story.to_owned()).or_default();
            counts.retain(|id, _| sums.contains_key(id));
            for (id, sum) in sums {
                let (count, last) = counts.entry(id).or_insert((1, sum));
                if *last != sum {
                    (*count, *last) = (*count + 1, sum);
                }
            }
            held.read.insert(story.to_owned());
        }
        Ok(held)
    }

    /// Counted from 1: how often reading found this paragraph with other content.
    pub(super) fn revision(&self, story: &str, paragraph: &str) -> Result<u32> {
        let held = self.counted([story])?;
        let count = held.counts.get(story).and_then(|held| held.get(paragraph));
        Ok(count.map_or(1, |(count, _)| *count))
    }

    /// The step an edit stands for, and for one that names its text what it changes. `units` is
    /// the length of all their texts.
    pub(super) fn step(
        &self,
        edit: Edit,
        units: &mut usize,
    ) -> Result<(EditStep, Option<ProposalChange>)> {
        let empty = matches!(edit, Edit::Paragraph(_));
        let (story, reference, revision, start, old, new) = match edit {
            Edit::Step(step) => return Ok((step, None)),
            Edit::Match(edit) => {
                let found = self.matches.get(&edit.found).ok_or_else(|| {
                    let message = "No such match in this document, or it is too long ago. Copy `match` from grep.";
                    Error::new("UNKNOWN_MATCH", message).at("/match".to_owned())
                })?;
                let Found {
                    story,
                    reference,
                    revision,
                    start,
                    text,
                } = found;
                (
                    Some(story),
                    reference,
                    revision,
                    Some(start),
                    text,
                    edit.new_text,
                )
            }
            Edit::Text(edit) => {
                let ExactTextEdit {
                    reference,
                    revision,
                    old_text,
                    new_text,
                    start,
                } = edit;
                (None, reference, revision, start, old_text, new_text)
            }
            Edit::Paragraph(edit) => (
                None,
                edit.paragraph,
                edit.revision,
                Some(0),
                String::new(),
                edit.new_text,
            ),
        };
        let (read, number) = self.paragraph(&reference, story.as_deref())?;
        if self.revision(&read.story, &reference)? != revision {
            return Err(Error {
                details: Some(json!({ "refs": [reference] })),
                ..Error::new("STALE_TARGET", "The paragraph changed. Read it again.")
            });
        }
        if empty && !read.text.is_empty() {
            let message = "This paragraph holds text. Search for the text to change.";
            return Err(refused("TEXT_MISMATCH", message, &reference));
        }
        let control = |c: char| {
            c < ' ' && c != '\t' || ('\u{fffc}'..='\u{ffff}').contains(&c) && c != '\u{fffd}'
        };
        let separator = |c| empty && matches!(c, '\u{2028}' | '\u{2029}');
        if new.contains(|c| control(c) || separator(c)) {
            let message = "newText must be plain text in one paragraph.";
            return Err(Error::new("INVALID_ARGUMENT", message).at("/newText".to_owned()));
        }
        *units += utf16(&old) + utf16(&new);
        if *units > MAX_TEXT {
            let message = "All old and new texts together may have up to 16000 characters.";
            return Err(Error::new("EDIT_LIMIT", message));
        }
        let text = &read.text;
        let mismatch = || {
            let message = "oldText does not stand there. Search for it and use its match.";
            refused("TEXT_MISMATCH", message, &reference)
        };
        let start = match (start, old.chars().next()) {
            (Some(start), _) => start,
            (None, None) => {
                let message = "An insertion needs start, from read or grep.";
                return Err(Error::new("INVALID_ARGUMENT", message).at("/start".to_owned()));
            }
            (None, Some(first)) => {
                let at = text.find(&old).ok_or_else(mismatch)?;
                if text[at + first.len_utf8()..].contains(&old) {
                    let message = "oldText stands there more than once. Say where it starts.";
                    return Err(refused("AMBIGUOUS_TEXT", message, &reference));
                }
                utf16(&text[..at])
            }
        };
        if start > utf16(text) {
            return Err(mismatch());
        }
        let from = byte_at(text, start);
        if utf16(&text[..from]) != start {
            let message = "Text ranges must not split a Unicode character.";
            return Err(Error::new("INVALID_RANGE", message));
        }
        if !text[from..].starts_with(&old) {
            return Err(mismatch());
        }
        if old == new {
            return Err(Error::new("NO_CHANGE", "The edit changes nothing."));
        }
        if old.contains('\u{fffc}') {
            let message = "This range contains an embed. Choose an ordinary text range.";
            return Err(Error::new("PROTECTED_CONTENT", message));
        }
        let position = |offset| TextPosition {
            para_id: reference.clone(),
            offset: offset as u32,
        };
        let operation = if empty {
            EditOperation::InsertText {
                target: TextTarget::Paragraph(ParagraphTarget {
                    story: read.story.clone(),
                    para_id: reference.clone(),
                }),
                at: TargetEdge::Start,
                text: new.clone(),
                runs: None,
            }
        } else {
            EditOperation::ReplaceText {
                target: TextTarget::Range(TextRange {
                    story: read.story.clone(),
                    start: position(start),
                    end: position(start + utf16(&old)),
                    view: EditTextView::Accepted,
                }),
                text: new.clone(),
                runs: None,
            }
        };
        let change = ProposalChange {
            reference,
            revision: Some(revision),
            kind: ProposalChangeKind::Changed,
            story: read.story,
            paragraph: number,
            start,
            old_text: old,
            new_text: new,
        };
        Ok((EditStep::new(operation), Some(change)))
    }
}

#[cfg(test)]
mod tests {
    use serde_json::{from_value, json};

    use crate::docx::reading::{READS, SESSIONS};
    use crate::open_docx;

    /// A document with a table of 100 cells.
    fn table() -> Vec<u8> {
        let cell = "<w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc>";
        let row = format!("<w:tr>{}</w:tr>", cell.repeat(10));
        let grid = r#"<w:gridCol w:w="900"/>"#.repeat(10);
        let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
        let rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let package = "http://schemas.openxmlformats.org/package/2006";
        let parts = [
            (
                "[Content_Types].xml",
                format!(
                    r#"<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/></Types>"#
                ),
            ),
            (
                "_rels/.rels",
                format!(
                    r#"<Relationships xmlns="{package}/relationships"><Relationship Id="r1" Type="{rels}/officeDocument" Target="word/document.xml"/></Relationships>"#
                ),
            ),
            (
                "word/document.xml",
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblGrid>{grid}</w:tblGrid>{}</w:tbl><w:p/></w:body></w:document>"#,
                    row.repeat(10)
                ),
            ),
        ];
        let parts = parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn a_page_and_a_proposal_read_all_their_cells_in_one_session() {
        let mut document = open_docx(&table()).unwrap();
        let count = || (SESSIONS.replace(0), READS.replace(0));
        count();
        let options = from_value(json!({ "query": "cell", "limit": 36 })).unwrap();
        let found = document.grep(&options).unwrap();
        // A session for the text and one for the revisions, which reads the cells at once.
        assert_eq!((found.matches.len(), count()), (36, (2, 1)));
        let other = open_docx(&table()).unwrap();
        count();
        let options = from_value(json!({ "limit": 100 })).unwrap();
        other.list(&options).unwrap();
        // One more for the sections.
        assert_eq!(count(), (3, 1));
        let request = |from: usize, to: usize| {
            let found = found.matches[from..to].iter();
            let edits = found.map(|one| json!({ "match": one.found, "newText": "more" }));
            from_value(json!({ "author": "Agent", "edits": edits.collect::<Vec<_>>() })).unwrap()
        };
        let first = document.propose(request(0, 1)).unwrap().id;
        document.accept(&first, &Default::default()).unwrap();
        count();
        document.propose(request(1, 33)).unwrap();
        assert_eq!(count(), (2, 2));
    }
}
