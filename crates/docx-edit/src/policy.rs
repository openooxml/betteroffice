//! Edit policy read from actual owner references: which block control or table cell owns a
//! story, whether a control locks its content, and whether tracked structure owns it.

use std::collections::hash_map::Entry;
use std::collections::{HashMap, HashSet};

use yrs::types::text::YChange;
use yrs::{Any, Map, Out, ReadTxn, Text};

use crate::batch::EditFailureCode;
use crate::ops::ChunkKind;
use crate::{DEL, EditingDoc, INS, KIND_KEY, map_string};

/// Owner links followed before a story's ancestry counts as unbounded.
pub(crate) const MAX_OWNERSHIP_DEPTH: usize = docx_parse::nesting::MAX_NESTING_CEILING;

/// The embed owning one child story.
pub(crate) struct Owner {
    pub parent: String,
    /// A table cell owns the story, else a block content control.
    pub cell: bool,
    /// The `w:lock` value of an owning block content control.
    pub lock: Option<String>,
    /// The owning block content control is a group control.
    pub group: bool,
    /// The owning embed, row or table carries a pending revision.
    pub revision: bool,
}

impl Owner {
    pub fn content_locked(&self) -> bool {
        locks_content(self.lock.as_deref())
    }
}

/// Whether a `w:lock` value locks the contents of its control.
fn locks_content(lock: Option<&str>) -> bool {
    matches!(lock, Some("contentLocked" | "sdtContentLocked"))
}

pub(crate) struct Ownership {
    owners: HashMap<String, Owner>,
    /// Child stories that more than one container references.
    shared: HashSet<String>,
}

fn active(value: Option<&Any>) -> bool {
    value.is_some_and(|value| !matches!(value, Any::Null | Any::Undefined))
}

impl Ownership {
    pub fn build<T: ReadTxn>(doc: &EditingDoc, txn: &T) -> Self {
        let mut ownership = Self {
            owners: HashMap::new(),
            shared: HashSet::new(),
        };
        let Some(stories) = txn.get_map(crate::STORIES) else {
            return ownership;
        };
        for (story_id, value) in crate::live_stories(&stories, txn) {
            let Out::YText(story) = value else {
                continue;
            };
            for chunk in doc.chunk_snapshot(story_id, &story, txn).iter() {
                let ChunkKind::Embed(Some(map)) = &chunk.kind else {
                    continue;
                };
                let revision = chunk.attr_active(INS) || chunk.attr_active(DEL);
                match map_string(map, txn, KIND_KEY).as_deref() {
                    Some("table") => {
                        let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                            continue;
                        };
                        for row in rows.iter() {
                            let Any::Map(row) = row else { continue };
                            let row_revision = match row.get("trPr") {
                                Some(Any::Map(properties)) => {
                                    active(properties.get("trIns"))
                                        || active(properties.get("trDel"))
                                }
                                _ => false,
                            };
                            let Some(Any::Array(cells)) = row.get("cells") else {
                                continue;
                            };
                            for cell in cells.iter() {
                                let Any::Map(cell) = cell else { continue };
                                if let Some(Any::String(child)) = cell.get("story") {
                                    ownership.record(
                                        child.to_string(),
                                        Owner {
                                            parent: story_id.to_owned(),
                                            cell: true,
                                            lock: None,
                                            group: false,
                                            revision: revision || row_revision,
                                        },
                                    );
                                }
                            }
                        }
                    }
                    Some("blockSdt") => {
                        if let Some(child) = map_string(map, txn, "story") {
                            ownership.record(
                                child,
                                Owner {
                                    parent: story_id.to_owned(),
                                    cell: false,
                                    lock: map_string(map, txn, "lock"),
                                    group: map_string(map, txn, "sdtType").as_deref()
                                        == Some("group"),
                                    revision,
                                },
                            );
                        }
                    }
                    _ => {}
                }
            }
        }
        ownership
    }

    fn record(&mut self, child: String, owner: Owner) {
        match self.owners.entry(child) {
            Entry::Occupied(entry) => {
                self.shared.insert(entry.key().clone());
            }
            Entry::Vacant(entry) => {
                entry.insert(owner);
            }
        }
    }

    /// The first container recorded as owning `story`.
    pub fn owner(&self, story: &str) -> Option<&Owner> {
        self.owners.get(story)
    }

    /// Whether an embed of another story owns `story`.
    pub fn owns(&self, story: &str) -> bool {
        self.owners.contains_key(story)
    }

    /// The owners of `story`, nearest first; errors on a cycle, excessive nesting, or when
    /// more than one container references `story` or a story owning it.
    pub fn chain(&self, story: &str) -> Result<Vec<&Owner>, (EditFailureCode, String)> {
        let mut chain = Vec::new();
        let mut seen = HashSet::new();
        let mut current = story;
        while let Some(owner) = self.owners.get(current) {
            if self.shared.contains(current) {
                return Err((
                    EditFailureCode::Unsupported,
                    format!(
                        "story {current:?} is referenced by more than one table cell or content control"
                    ),
                ));
            }
            if chain.len() == MAX_OWNERSHIP_DEPTH || !seen.insert(current) {
                return Err((
                    EditFailureCode::LimitExceeded,
                    format!(
                        "story {story:?} is nested more than {MAX_OWNERSHIP_DEPTH} levels deep"
                    ),
                ));
            }
            chain.push(owner);
            current = &owner.parent;
        }
        Ok(chain)
    }
}

/// Whether a content control around `story` locks its contents. Only the stories around it are read
/// while each one holds the story that is named after it, and every story of the document otherwise.
pub(crate) fn content_locked_around<T: ReadTxn>(doc: &EditingDoc, txn: &T, story: &str) -> bool {
    let mut current = story;
    while !is_root(current) {
        let owner = named_parent(current)
            .and_then(|(parent, kind)| Some((parent, lock_in_parent(txn, parent, kind, current)?)));
        match owner {
            Some((_, true)) => return true,
            Some((parent, false)) => current = parent,
            None => {
                return Ownership::build(doc, txn)
                    .chain(current)
                    .is_ok_and(|chain| chain.iter().any(|owner| owner.content_locked()));
            }
        }
    }
    false
}

/// Whether `story` is the body, a header, a footer or a note itself, which no container owns.
fn is_root(story: &str) -> bool {
    story == "body"
        || ["hf:", "fn:", "en:"]
            .iter()
            .any(|kind| story.strip_prefix(kind).is_some_and(|id| !id.contains(':')))
}

/// The story that `story` is named after and the kind of container there: `body` and a content
/// control for `body:sdt0`, `body` and a table for `body:t0:r0c0`. A story can lie elsewhere, a
/// copied one for example.
fn named_parent(story: &str) -> Option<(&str, &'static str)> {
    let (parent, last) = story.rsplit_once(':')?;
    if last.starts_with("sdt") {
        return Some((parent, "blockSdt"));
    }
    let (parent, table) = parent.rsplit_once(':')?;
    (last.starts_with('r') && table.starts_with('t')).then_some((parent, "table"))
}

/// Whether the container of this `kind` in `parent` that holds `child` locks its contents, and `None`
/// when no such container does. Only a content control can.
fn lock_in_parent<T: ReadTxn>(txn: &T, parent: &str, kind: &str, child: &str) -> Option<bool> {
    let text = crate::story_ref(txn, parent).ok()?;
    text.diff(txn, YChange::identity)
        .into_iter()
        .find_map(|part| {
            let Out::YMap(map) = part.insert else {
                return None;
            };
            if map_string(&map, txn, KIND_KEY).as_deref() != Some(kind) {
                return None;
            }
            if kind == "blockSdt" {
                return (map_string(&map, txn, "story").as_deref() == Some(child))
                    .then(|| locks_content(map_string(&map, txn, "lock").as_deref()));
            }
            let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                return None;
            };
            cell_stories(&rows)
                .any(|story| story == child)
                .then_some(false)
        })
}

/// The stories that the cells of a table's `rows` name.
fn cell_stories(rows: &[Any]) -> impl Iterator<Item = &str> {
    rows.iter()
        .filter_map(|row| match row {
            Any::Map(row) => row.get("cells"),
            _ => None,
        })
        .filter_map(|cells| match cells {
            Any::Array(cells) => Some(cells.iter()),
            _ => None,
        })
        .flatten()
        .filter_map(|cell| match cell {
            Any::Map(cell) => match cell.get("story") {
                Some(Any::String(story)) => Some(story.as_ref()),
                _ => None,
            },
            _ => None,
        })
}

#[cfg(test)]
mod tests {
    use yrs::Transact;

    use super::*;
    use crate::{EditCtx, RawOp};

    fn put(doc: &EditingDoc, story: &str, kind: &str, payload: Vec<(String, Any)>) {
        let embed = RawOp::InsertEmbed {
            index: 0,
            kind: kind.to_owned(),
            payload,
            attrs: Default::default(),
        };
        let ctx = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
        doc.apply_raw_ops(story, vec![embed], &ctx).unwrap();
    }

    fn control(doc: &EditingDoc, story: &str, child: &str, lock: &str) {
        let payload = [("story", child), ("lock", lock)];
        let payload = payload.map(|(key, value)| (key.to_owned(), Any::from(value)));
        put(doc, story, "blockSdt", payload.into());
    }

    fn table(doc: &EditingDoc, story: &str, cell: &str) {
        let rows = format!(
            r#"[{{"trPr":{{}},"cells":[{{"tcPr":{{"rowspan":1,"colspan":1}},"story":"{cell}"}}]}}]"#
        );
        let payload = [("tblPr", "{}"), ("grid", "[2000]"), ("rows", &rows)];
        let payload = payload.map(|(key, json)| (key.to_owned(), Any::from_json(json).unwrap()));
        put(doc, story, "table", payload.into());
    }

    /// Copied and moved stories keep names that do not say where they lie.
    #[test]
    fn a_lock_around_a_story_is_found_wherever_the_story_lies() {
        let stories = [
            ("body", false),
            ("body:t0:r0c0", false),
            ("body:sdt0", true),
            ("body:sdt0:t0:r0c0", true),
            ("body:sdt0:t0:r0c0:sdt0", true),
            ("body:sdt1", false),
            ("body:repeat:7", true),
            ("body:repeat:8", true),
            ("body:sdt2", true),
            ("body:t9:r0c0", true),
            ("hf:rId1", false),
            ("hf:rId1:sdt0", true),
            ("fn:2", false),
            ("fn:2:t0:r0c0", false),
        ];
        let doc = EditingDoc::new(5);
        for (story, _) in stories {
            doc.create_story(story, "", "Normal", "left").unwrap();
        }
        table(&doc, "body", "body:t0:r0c0");
        control(&doc, "body", "body:sdt0", "contentLocked");
        table(&doc, "body:sdt0", "body:sdt0:t0:r0c0");
        control(
            &doc,
            "body:sdt0:t0:r0c0",
            "body:sdt0:t0:r0c0:sdt0",
            "unlocked",
        );
        control(&doc, "body", "body:sdt1", "sdtLocked");
        control(&doc, "body:sdt1", "body:repeat:7", "sdtContentLocked");
        table(&doc, "body:repeat:7", "body:repeat:8");
        control(&doc, "body", "body:sdt2", "contentLocked");
        table(&doc, "body:sdt2", "body:t9:r0c0");
        control(&doc, "hf:rId1", "hf:rId1:sdt0", "contentLocked");
        table(&doc, "fn:2", "fn:2:t0:r0c0");
        let txn = doc.yrs_doc().transact();
        let every_story = Ownership::build(&doc, &txn);
        for (story, locked) in stories {
            assert_eq!(content_locked_around(&doc, &txn, story), locked, "{story}");
            let chain = every_story.chain(story).unwrap();
            let owned = chain.iter().any(|owner| owner.content_locked());
            assert_eq!(owned, locked, "{story}, by every story");
        }
    }
}
