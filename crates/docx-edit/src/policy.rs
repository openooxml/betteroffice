//! Edit policy read from actual owner references: which block control or table cell owns a
//! story, whether a control locks its content, and whether tracked structure owns it.

use std::collections::hash_map::Entry;
use std::collections::{HashMap, HashSet};

use crate::reading_order::StoryText as _;
use yrs::types::text::YChange;
use yrs::{Any, Map, MapRef, Out, ReadTxn, Transact};

use crate::batch::EditFailureCode;
use crate::content_controls::lock_state;
use crate::ops::ChunkKind;
use crate::{DEL, EditingDoc, INS, KIND_KEY, OpError, OpResult, map_string};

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
    /// The owning block content control is an item of a repeating section.
    pub item: bool,
    /// The owning embed, row or table carries a pending revision.
    pub revision: bool,
}

impl Owner {
    pub fn content_locked(&self) -> bool {
        locks_content(self.lock.as_deref())
    }

    /// Whether this owner settles if its contents are locked. A table cell leaves that to the
    /// control around its table, and an item without such a lock to its repeating section.
    fn decides(&self) -> bool {
        !self.cell && control_locks_contents(self.lock.as_deref(), self.item).is_some()
    }
}

/// The owner in `chain`, nearest first, whose lock holds for the story: the nearest content control,
/// so that an unlocked control inside a locked one can be edited.
fn deciding<'a>(chain: &[&'a Owner]) -> Option<&'a Owner> {
    chain.iter().copied().find(|owner| owner.decides())
}

/// Whether the control type or an element of the captured properties names an item of a repeating
/// section. An alias or a tag can hold the same word.
fn is_section_item(control_type: Option<&str>, properties: Option<&str>) -> bool {
    const ITEM: &str = "repeatingSectionItem";
    control_type == Some(ITEM)
        || properties.is_some_and(|xml| {
            xml.match_indices(ITEM).any(|(at, _)| {
                let prefix = xml[..at].rsplit('<').next().unwrap_or_default();
                !prefix.contains([' ', '"', '\'', '='])
            })
        })
}

/// Whether a `w:lock` value locks the contents of its control.
fn locks_content(lock: Option<&str>) -> bool {
    matches!(lock, Some("contentLocked" | "sdtContentLocked"))
}

/// Whether a content control with this `w:lock` value locks its contents, and `None` for an `item`
/// without such a lock, which leaves that to its repeating section.
#[doc(hidden)]
pub fn control_locks_contents(lock: Option<&str>, item: bool) -> Option<bool> {
    let locked = locks_content(lock);
    (locked || !item).then_some(locked)
}

/// Whether the embed `map` is a content control locked against deletion, `sdtLocked` or
/// `sdtContentLocked` (ECMA-376 Part 1, 17.5.2.23), or holds one, however deep.
pub(crate) fn undeletable<T: ReadTxn>(txn: &T, map: &MapRef) -> bool {
    let mut held = Vec::new();
    locked_against_deletion(txn, map, &mut held) || hold_undeletable(txn, held)
}

/// Whether one of `stories`, or of those that they hold, has a content control locked against
/// deletion.
pub(crate) fn hold_undeletable<T: ReadTxn>(txn: &T, mut stories: Vec<String>) -> bool {
    let mut seen = HashSet::new();
    while let Some(story) = stories.pop() {
        let Some(text) = crate::story_text(txn, &story) else {
            continue;
        };
        if !seen.insert(story) {
            continue;
        }
        let locked = text
            .diff(txn, YChange::identity)
            .into_iter()
            .any(|part| match part.insert {
                Out::YMap(map) => locked_against_deletion(txn, &map, &mut stories),
                _ => false,
            });
        if locked {
            return true;
        }
    }
    false
}

/// Whether the embed `map` is such a control itself. The stories that it holds are added to `held`.
fn locked_against_deletion<T: ReadTxn>(txn: &T, map: &MapRef, held: &mut Vec<String>) -> bool {
    let locked = || lock_state(map_string(map, txn, "lock").as_deref()).1;
    match map_string(map, txn, KIND_KEY).as_deref() {
        Some("sdt") => {
            locked()
                || matches!(map.get(txn, "content"), Some(Out::Any(content)) if holds_locked_control(&content))
        }
        Some("blockSdt") => {
            held.extend(map_string(map, txn, "story"));
            locked()
        }
        Some("table") => {
            if let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") {
                held.extend(cell_stories(&rows).map(str::to_owned));
            }
            false
        }
        _ => false,
    }
}

/// Whether an inline control's frozen content holds a control locked against deletion.
fn holds_locked_control(content: &Any) -> bool {
    let Any::Array(items) = content else {
        return false;
    };
    items.iter().any(|item| {
        let Any::Map(item) = item else {
            return false;
        };
        let Some(Any::Map(payload)) = item.get("payload") else {
            return false;
        };
        item.get("kind") == Some(&Any::from("sdt"))
            && (matches!(payload.get("lock"), Some(Any::String(lock)) if lock_state(Some(lock)).1)
                || payload.get("content").is_some_and(holds_locked_control))
    })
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
                                            item: false,
                                            revision: revision || row_revision,
                                        },
                                    );
                                }
                            }
                        }
                    }
                    Some("blockSdt") => {
                        if let Some(child) = map_string(map, txn, "story") {
                            ownership.record(child, control(map, txn, story_id, revision));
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

    /// Whether the nearest content control around `story` locks its contents, and `None` where the
    /// owners cannot be told.
    pub fn locks(&self, story: &str) -> Option<bool> {
        let chain = self.chain(story).ok()?;
        Some(deciding(&chain).is_some_and(Owner::content_locked))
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

/// The owner that the block content control `map` in `parent` is to the story it holds.
fn control<T: ReadTxn>(map: &MapRef, txn: &T, parent: &str, revision: bool) -> Owner {
    let kind = map_string(map, txn, "sdtType");
    let properties = map_string(map, txn, "rawPropertiesXml");
    Owner {
        parent: parent.to_owned(),
        cell: false,
        lock: map_string(map, txn, "lock"),
        group: kind.as_deref() == Some("group"),
        item: is_section_item(kind.as_deref(), properties.as_deref()),
        revision,
    }
}

/// Whether what the block embed `map` holds is locked: a content control settles it, and leaves it
/// as it is `around` the embed otherwise, as a table does.
pub(crate) fn locks_contents<T: ReadTxn>(map: &MapRef, txn: &T, around: bool) -> bool {
    if map_string(map, txn, KIND_KEY).as_deref() != Some("blockSdt") {
        return around;
    }
    let owner = control(map, txn, "", false);
    if owner.decides() {
        owner.content_locked()
    } else {
        around
    }
}

/// Whether the nearest content control around `story` locks its contents, which settles whether
/// they can be changed. Only the stories around it are read while each one holds the story
/// that is named after it, and every story of the document otherwise.
pub(crate) fn content_locked_around<T: ReadTxn>(doc: &EditingDoc, txn: &T, story: &str) -> bool {
    let mut current = story;
    while !is_root(current) {
        let owner = named_parent(current)
            .and_then(|(parent, kind)| Some((parent, owner_in(txn, parent, kind, current)?)));
        match owner {
            Some((_, owner)) if owner.decides() => return owner.content_locked(),
            Some((parent, _)) => current = parent,
            None => {
                return Ownership::build(doc, txn).locks(current) == Some(true);
            }
        }
    }
    false
}

/// Whether the contents of each story asked for are locked, for one
/// [`crate::StoryRevisions::table_structure`].
#[derive(Default)]
pub(crate) struct ContentLocks {
    structure: u64,
    answers: HashMap<String, bool>,
}

impl EditingDoc {
    /// [`content_locked_around`] in the committed document. Typing asks for every letter, so the
    /// answer is kept until a table, a control or a lock changes.
    pub(crate) fn contents_locked(&self, story: &str) -> bool {
        !is_root(story) && self.contents_locked_in(&self.yrs_doc().transact(), story)
    }

    /// [`Self::contents_locked`] at the start of a change, whose transaction has written nothing.
    pub(crate) fn contents_locked_in<T: ReadTxn>(&self, txn: &T, story: &str) -> bool {
        if is_root(story) {
            return false;
        }
        let structure = self.story_revisions.lock().unwrap().table_structure;
        let mut locks = self.content_locks.lock().unwrap();
        if locks.structure != structure {
            *locks = ContentLocks {
                structure,
                answers: HashMap::new(),
            };
        }
        if let Some(locked) = locks.answers.get(story) {
            return *locked;
        }
        let locked = content_locked_around(self, txn, story);
        // The cells of a table share the answer, and a selection of them asks for each.
        for cell in cells_beside(txn, story) {
            locks.answers.insert(cell, locked);
        }
        locks.answers.insert(story.to_owned(), locked);
        locked
    }

    /// Refuses a change of the contents of `story` when a content control locks them.
    pub(crate) fn refuse_locked<T: ReadTxn>(&self, txn: &T, story: &str) -> OpResult<()> {
        if content_locked_around(self, txn, story) {
            return Err(OpError::LockedSdt);
        }
        Ok(())
    }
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

/// The container of this `kind` in `parent` that holds `child`, and `None` when none does. A change
/// of the container itself is not read.
fn owner_in<T: ReadTxn>(txn: &T, parent: &str, kind: &str, child: &str) -> Option<Owner> {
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
                    .then(|| control(&map, txn, parent, false));
            }
            let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                return None;
            };
            cell_stories(&rows)
                .any(|story| story == child)
                .then(|| Owner {
                    parent: parent.to_owned(),
                    cell: true,
                    lock: None,
                    group: false,
                    item: false,
                    revision: false,
                })
        })
}

/// The cells of the table that is named in the name of `story` and holds it.
fn cells_beside<T: ReadTxn>(txn: &T, story: &str) -> Vec<String> {
    let Some((parent, "table")) = named_parent(story) else {
        return Vec::new();
    };
    let Ok(text) = crate::story_ref(txn, parent) else {
        return Vec::new();
    };
    text.diff(txn, YChange::identity)
        .into_iter()
        .find_map(|part| {
            let Out::YMap(map) = part.insert else {
                return None;
            };
            if map_string(&map, txn, KIND_KEY).as_deref() != Some("table") {
                return None;
            }
            let Some(Out::Any(Any::Array(rows))) = map.get(txn, "rows") else {
                return None;
            };
            let cells: Vec<String> = cell_stories(&rows).map(str::to_owned).collect();
            cells.iter().any(|cell| cell == story).then_some(cells)
        })
        .unwrap_or_default()
}

/// The stories that the cells of a table's `rows` name.
pub(crate) fn cell_stories(rows: &[Any]) -> impl Iterator<Item = &str> {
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
    use super::*;
    use crate::{CellLoc, ChangeTarget, EditCtx, FormatPolicy, Position, RawOp, TableLocator};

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
        typed_control(doc, story, child, lock, "richText");
    }

    fn typed_control(doc: &EditingDoc, story: &str, child: &str, lock: &str, kind: &str) {
        let payload = [("story", child), ("lock", lock), ("sdtType", kind)];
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

    fn assert_locks(doc: &EditingDoc, stories: &[(&str, bool)]) {
        let txn = doc.yrs_doc().transact();
        let every_story = Ownership::build(doc, &txn);
        for (story, locked) in stories {
            assert_eq!(content_locked_around(doc, &txn, story), *locked, "{story}");
            assert_eq!(doc.contents_locked(story), *locked, "{story}, as kept");
            let chain = every_story.chain(story).unwrap();
            let owned = deciding(&chain).is_some_and(Owner::content_locked);
            assert_eq!(owned, *locked, "{story}, by every story");
        }
    }

    fn with_stories(stories: &[(&str, bool)]) -> EditingDoc {
        let doc = EditingDoc::new(5);
        for (story, _) in stories {
            doc.create_story(*story, "", "Normal", "left").unwrap();
        }
        doc
    }

    const CELL: &str = "body:sdt0:t0:r0c0";

    fn local() -> EditCtx {
        EditCtx::local("Ada", "2026-01-01T00:00:00Z")
    }

    fn raw(doc: &EditingDoc, story: &str, op: RawOp) {
        doc.apply_raw_ops(story, vec![op], &local()).unwrap();
    }

    fn set_lock(doc: &EditingDoc, index: u32, lock: &str) {
        let (key, value) = ("lock".to_owned(), Any::from(lock));
        raw(doc, "body", RawOp::SetEmbedAttr { index, key, value });
    }

    fn type_into(doc: &EditingDoc, story: &str) -> OpResult<()> {
        doc.insert_text(
            &local(),
            Position::new(story, 0),
            "x",
            FormatPolicy::Inherit,
        )
        .map(drop)
    }

    fn exchange(left: &EditingDoc, right: &EditingDoc) {
        right
            .apply_update_v1(&left.encode_state_as_update_v1())
            .unwrap();
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
    }

    /// A control that locks its contents, and one that does not with a table in it.
    fn two_controls() -> EditingDoc {
        let stories = ["body", "body:sdt0", CELL, "body:sdt1", "body:sdt0:sdt0"];
        let doc = with_stories(&stories.map(|story| (story, false)));
        control(&doc, "body", "body:sdt0", "sdtLocked");
        table(&doc, "body:sdt0", CELL);
        control(&doc, "body", "body:sdt1", "contentLocked");
        doc
    }

    fn suggest_deletion(doc: &EditingDoc) -> ChangeTarget {
        let table = TableLocator::new("body:sdt0", 0);
        let receipt = doc.delete_table(&local().suggesting(), &table).unwrap();
        ChangeTarget::Revision(receipt.revision_ids[0].clone())
    }

    /// The kept answer for every story is the one that is read now.
    fn assert_kept_answers(doc: &EditingDoc, case: &str) {
        let txn = doc.yrs_doc().transact();
        let stories = txn.get_map(crate::STORIES).unwrap();
        for (story, _) in crate::live_stories(&stories, &txn) {
            let now = content_locked_around(doc, &txn, story);
            assert_eq!(doc.contents_locked(story), now, "{case}: {story}");
        }
    }

    #[test]
    fn an_equation_stays_out_of_locked_contents() {
        let doc = two_controls();
        let equation = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
        let equation = docx_parse::equation::Equation::parse(equation).unwrap();
        let put = |story: &str| {
            let range = crate::StoryRange::new(story, 0, 0);
            doc.insert_equation(&local(), range, &equation)
        };
        assert!(matches!(put("body:sdt1"), Err(crate::OpError::LockedSdt)));
        put(CELL).unwrap();
    }

    #[test]
    fn the_answer_about_a_lock_is_kept_while_text_is_typed() {
        let doc = two_controls();
        type_into(&doc, CELL).unwrap();
        type_into(&doc, CELL).unwrap();
        assert!(!doc.contents_locked("body:sdt0"));
        let kept = doc.content_locks.lock().unwrap().answers.len();
        assert_eq!(kept, 2, "the answer from before the letters is there");
    }

    #[test]
    fn the_cells_of_a_table_are_asked_about_once() {
        let cells = [
            "body:sdt1:t0:r0c0",
            "body:sdt1:t0:r1c0",
            "body:sdt1:t0:r2c0",
        ];
        let doc = two_controls();
        for cell in cells {
            doc.create_story(cell, "", "Normal", "left").unwrap();
        }
        let rows = cells.map(|cell| format!(r#"{{"cells":[{{"tcPr":{{}},"story":"{cell}"}}]}}"#));
        let rows = Any::from_json(&format!("[{}]", rows.join(","))).unwrap();
        put(&doc, "body:sdt1", "table", vec![("rows".to_owned(), rows)]);
        assert!(doc.contents_locked(cells[1]));
        let kept = doc.content_locks.lock().unwrap().answers.clone();
        assert!(cells.iter().all(|cell| kept.get(*cell) == Some(&true)));
        assert_kept_answers(&doc, "the cells of a table");
    }

    #[test]
    fn a_kept_answer_about_a_lock_follows_what_the_control_is() {
        const HELD: &str = "body:sdt0:sdt0";
        // An item without a lock leaves it to its section.
        for (key, item, other) in [
            ("sdtType", "repeatingSectionItem", "richText"),
            ("rawPropertiesXml", "<w15:repeatingSectionItem/>", "<w:id/>"),
        ] {
            let doc = with_stories(&["body", "body:sdt0", HELD].map(|story| (story, false)));
            control(&doc, "body", "body:sdt0", "contentLocked");
            control(&doc, "body:sdt0", HELD, "");
            for (value, locked) in [(item, true), (other, false), (item, true)] {
                let (key, value) = (key.to_owned(), Any::from(value));
                let index = 0;
                raw(&doc, "body:sdt0", RawOp::SetEmbedAttr { index, key, value });
                assert_eq!(doc.contents_locked(HELD), locked);
                assert_kept_answers(&doc, "what the control is");
            }
        }
    }

    #[test]
    fn a_kept_answer_about_a_lock_does_not_outlive_what_it_was_read_from() {
        type Change = fn(&EditingDoc, &EditingDoc);
        fn move_table(doc: &EditingDoc, to: &str) {
            raw(doc, "body:sdt0", RawOp::Delete { index: 0, len: 1 });
            table(doc, to, CELL);
        }
        let changes: [(&str, bool, Change); 15] = [
            ("locked here", true, |doc, _| {
                set_lock(doc, 1, "contentLocked")
            }),
            ("locked by someone else", true, |doc, peer| {
                set_lock(peer, 1, "sdtContentLocked");
                exchange(doc, peer);
            }),
            ("locked and unlocked by someone else", false, |doc, peer| {
                set_lock(peer, 1, "contentLocked");
                exchange(doc, peer);
                assert_kept_answers(doc, "locked by someone else");
                set_lock(peer, 1, "");
                exchange(doc, peer);
            }),
            ("locked and undone", false, |doc, _| {
                let mut undo = doc.undo_manager();
                set_lock(doc, 1, "contentLocked");
                assert_kept_answers(doc, "locked before an undo");
                assert!(undo.undo());
            }),
            ("locked, undone and redone", true, |doc, _| {
                let mut undo = doc.undo_manager();
                set_lock(doc, 1, "contentLocked");
                assert!(undo.undo());
                assert_kept_answers(doc, "undone before a redo");
                assert!(undo.redo());
            }),
            ("moved into the locked control", true, |doc, _| {
                move_table(doc, "body:sdt1");
            }),
            ("a locked control put around the table", true, |doc, _| {
                move_table(doc, "body:sdt0:sdt0");
                control(doc, "body:sdt0", "body:sdt0:sdt0", "contentLocked");
            }),
            (
                "the table moved out and back by someone else",
                false,
                |doc, peer| {
                    move_table(peer, "body:sdt1");
                    exchange(doc, peer);
                    assert_kept_answers(doc, "moved out");
                    raw(peer, "body:sdt1", RawOp::Delete { index: 0, len: 1 });
                    table(peer, "body:sdt0", CELL);
                    exchange(doc, peer);
                },
            ),
            (
                "a suggested deletion of the table accepted",
                false,
                |doc, _| {
                    let id = suggest_deletion(doc);
                    assert_kept_answers(doc, "a deletion suggested");
                    doc.accept_change(&local(), &id).unwrap();
                },
            ),
            (
                "a suggested deletion rejected under a new lock",
                true,
                |doc, _| {
                    let id = suggest_deletion(doc);
                    set_lock(doc, 1, "contentLocked");
                    assert_kept_answers(doc, "a lock beside a suggestion");
                    doc.reject_change(&local(), &id).unwrap();
                },
            ),
            ("a table pasted into the cell", false, |doc, _| {
                doc.insert_table(&local(), Position::new(CELL, 0), 1, 2)
                    .unwrap();
            }),
            (
                "a table pasted into the cell and then locked",
                true,
                |doc, _| {
                    doc.insert_table(&local(), Position::new(CELL, 0), 1, 2)
                        .unwrap();
                    assert_kept_answers(doc, "pasted");
                    set_lock(doc, 1, "contentLocked");
                },
            ),
            ("the cell split", false, |doc, _| {
                let cell = CellLoc::new("body:sdt0", 0, 0, 0);
                doc.split_cell_grid(&local(), &cell, Some(1), Some(2))
                    .unwrap();
            }),
            ("a locked control put into the cell", false, |doc, _| {
                doc.create_story("body:sdt0:t0:r0c0:sdt0", "", "Normal", "left")
                    .unwrap();
                control(doc, CELL, "body:sdt0:t0:r0c0:sdt0", "contentLocked");
                assert!(doc.contents_locked("body:sdt0:t0:r0c0:sdt0"));
            }),
            ("the table deleted and brought back", false, |doc, _| {
                let mut undo = doc.undo_manager();
                let table = TableLocator::new("body:sdt0", 0);
                doc.delete_table(&local(), &table).unwrap();
                assert_kept_answers(doc, "the table deleted");
                assert!(undo.undo());
            }),
        ];
        for (case, locked, change) in changes {
            let (doc, peer) = (two_controls(), EditingDoc::new(6));
            exchange(&doc, &peer);
            assert_kept_answers(&doc, "before");
            assert!(type_into(&doc, CELL).is_ok(), "{case}");
            exchange(&doc, &peer);
            change(&doc, &peer);
            assert_kept_answers(&doc, case);
            assert_eq!(doc.contents_locked(CELL), locked, "{case}");
            let refused = matches!(type_into(&doc, CELL), Err(OpError::LockedSdt));
            assert_eq!(refused, locked, "{case}: the next key");
            let opened_again = EditingDoc::new(7);
            exchange(&doc, &opened_again);
            assert_kept_answers(&opened_again, case);
            assert_eq!(
                opened_again.contents_locked(CELL),
                locked,
                "{case}, opened again"
            );
        }
    }

    /// Copied and moved stories keep names that do not say where they lie.
    #[test]
    fn a_lock_around_a_story_is_found_wherever_the_story_lies() {
        let stories = [
            ("body", false),
            ("body:t0:r0c0", false),
            ("body:sdt0", true),
            ("body:sdt0:t0:r0c0", true),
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
        let doc = with_stories(&stories);
        table(&doc, "body", "body:t0:r0c0");
        control(&doc, "body", "body:sdt0", "contentLocked");
        table(&doc, "body:sdt0", "body:sdt0:t0:r0c0");
        control(&doc, "body", "body:sdt1", "sdtLocked");
        control(&doc, "body:sdt1", "body:repeat:7", "sdtContentLocked");
        table(&doc, "body:repeat:7", "body:repeat:8");
        control(&doc, "body", "body:sdt2", "contentLocked");
        table(&doc, "body:sdt2", "body:t9:r0c0");
        control(&doc, "hf:rId1", "hf:rId1:sdt0", "contentLocked");
        table(&doc, "fn:2", "fn:2:t0:r0c0");
        assert_locks(&doc, &stories);
    }

    #[test]
    fn the_nearest_control_decides_whether_contents_are_locked() {
        for outer in ["richText", "group"] {
            let stories = [
                ("body:sdt0", true),
                ("body:sdt0:t0:r0c0", true),
                // An open field in the locked cell, a table in it, and a locked control in that.
                ("body:sdt0:t0:r0c0:sdt0", false),
                ("body:sdt0:t0:r0c0:sdt0:t0:r0c0", false),
                ("body:sdt0:t0:r0c0:sdt0:sdt0", true),
                // Only the control itself cannot be removed.
                ("body:sdt0:sdt0", false),
            ];
            let doc = with_stories(&stories);
            doc.create_story("body", "", "Normal", "left").unwrap();
            typed_control(&doc, "body", "body:sdt0", "contentLocked", outer);
            table(&doc, "body:sdt0", "body:sdt0:t0:r0c0");
            let field = "body:sdt0:t0:r0c0:sdt0";
            control(&doc, "body:sdt0:t0:r0c0", field, "unlocked");
            table(&doc, field, "body:sdt0:t0:r0c0:sdt0:t0:r0c0");
            control(
                &doc,
                field,
                "body:sdt0:t0:r0c0:sdt0:sdt0",
                "sdtContentLocked",
            );
            control(&doc, "body:sdt0", "body:sdt0:sdt0", "sdtLocked");
            assert_locks(&doc, &stories);
        }
    }

    #[test]
    fn the_item_of_a_repeating_section_leaves_the_lock_to_its_section() {
        for (section, item, beside) in [
            ("contentLocked", "unlocked", true),
            ("unlocked", "unlocked", false),
            ("unlocked", "contentLocked", true),
            ("sdtLocked", "sdtLocked", false),
        ] {
            let stories = [
                ("body:sdt0:sdt0", beside),
                ("body:sdt0:sdt0:t0:r0c0", beside),
                ("body:sdt0:sdt0:sdt0", false),
                ("body:sdt0:sdt0:sdt0:t0:r0c0", false),
                // An added item and the field in it.
                ("body:sdt0:repeat:4", beside),
                ("body:sdt0:repeat:5", false),
            ];
            let doc = with_stories(&stories);
            for story in ["body", "body:sdt0"] {
                doc.create_story(story, "", "Normal", "left").unwrap();
            }
            typed_control(&doc, "body", "body:sdt0", section, "repeatingSection");
            for (held, field) in [
                ("body:sdt0:sdt0", "body:sdt0:sdt0:sdt0"),
                ("body:sdt0:repeat:4", "body:sdt0:repeat:5"),
            ] {
                typed_control(&doc, "body:sdt0", held, item, "repeatingSectionItem");
                control(&doc, held, field, "unlocked");
            }
            table(&doc, "body:sdt0:sdt0", "body:sdt0:sdt0:t0:r0c0");
            table(&doc, "body:sdt0:sdt0:sdt0", "body:sdt0:sdt0:sdt0:t0:r0c0");
            assert_locks(&doc, &stories);
        }
    }
}
