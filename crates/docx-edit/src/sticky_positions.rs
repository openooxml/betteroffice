#![cfg_attr(not(feature = "wasm"), allow(dead_code))]

use std::cell::OnceCell;
use std::collections::HashMap;

use crate::reading_order::{StoryPlace as _, StoryText as _};
use yrs::branch::{Branch, BranchPtr};
use yrs::updates::decoder::Decode;
use yrs::{
    Assoc, ID, IndexScope, Offset, Out, ReadTxn, StateVector, StickyIndex, TextRef, Transact,
    Transaction,
};

use crate::update_chunks::pieces_since;
use crate::{EditError, EditingDoc, story_text};

const POSITIONS_PER_STORY: usize = 32;

fn branch_of(text: &TextRef) -> BranchPtr {
    BranchPtr::from(<TextRef as AsRef<Branch>>::as_ref(text))
}

/// Whether `offset` is the embed of a live table that names `story` as a cell.
fn at_naming_table<T: ReadTxn>(txn: &T, story: &str, offset: &Offset) -> bool {
    crate::empty_cells::naming_table(txn, story, &mut |parent, index| {
        index == offset.index && branch_of(parent) == offset.branch
    })
    .is_some()
}

/// Whether `offset` lies in the text of a live story.
fn in_live_story<T: ReadTxn>(txn: &T, offset: &Offset) -> bool {
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return false;
    };
    for (_, value) in crate::live_stories(&stories, txn) {
        if let Out::YText(text) = value
            && branch_of(&text) == offset.branch
        {
            return true;
        }
    }
    false
}

pub(crate) fn sticky_index<T: ReadTxn>(
    text: &TextRef,
    txn: &T,
    index: u32,
    assoc: Assoc,
) -> Option<StickyIndex> {
    #[cfg(test)]
    STICKY_INDEX_WALKS.with(|walks| walks.set(walks.get() + 1));
    text.sticky_index(txn, index, assoc)
}

pub(crate) fn sticky_offset<T: ReadTxn>(position: &StickyIndex, txn: &T) -> Option<Offset> {
    #[cfg(test)]
    STICKY_OFFSET_WALKS.with(|walks| walks.set(walks.get() + 1));
    position.reading_offset(txn)
}

#[derive(Default)]
pub(super) struct StickyPositions {
    epoch: u64,
    stories: HashMap<String, StoryPositions>,
}

#[derive(Default)]
struct StoryPositions {
    indexes: HashMap<(u32, Assoc), Option<StickyIndex>>,
    offsets: HashMap<StickyIndex, Option<u32>>,
}

impl StickyPositions {
    fn story(&mut self, story: &str, epoch: u64) -> &mut StoryPositions {
        if self.epoch != epoch {
            self.stories.clear();
            self.epoch = epoch;
        }
        self.stories.entry(story.to_owned()).or_default()
    }
}

impl EditingDoc {
    /// The pilcrow at `index` of `story`, from a paragraph index already built for this epoch:
    /// a sticky index after it names its item.
    fn indexed_pilcrow_id(&self, story: &str, index: u32) -> Option<ID> {
        self.paragraph_indexes
            .lock()
            .unwrap()
            .get(story, self.committed_epoch())?
            .pilcrow_id_at(index)
    }

    pub(crate) fn cached_sticky_index(
        &self,
        story: &str,
        index: u32,
        assoc: Assoc,
    ) -> Result<Option<StickyIndex>, String> {
        let txn = self
            .yrs_doc()
            .try_transact()
            .map_err(|error| error.to_string())?;
        let Some(text) = story_text(&txn, story) else {
            return match crate::empty_cells::naming_table(&txn, story, &mut |_, _| true) {
                Some((parent, table)) => Ok(sticky_index(&parent, &txn, table, Assoc::After)),
                None => Err(EditError::StoryNotFound(story.to_owned()).to_string()),
            };
        };
        if assoc == Assoc::After
            && let Some(id) = self.indexed_pilcrow_id(story, index)
        {
            return Ok(Some(StickyIndex::new(IndexScope::Relative(id), assoc)));
        }
        let mut cache = self.sticky_positions.lock().unwrap();
        let cache = cache.story(story, self.committed_epoch());
        let key = (index, assoc);
        if let Some(position) = cache.indexes.get(&key) {
            return Ok(position.clone());
        }
        let position = sticky_index(&text, &txn, index, assoc);
        if cache.indexes.len() >= POSITIONS_PER_STORY {
            cache.indexes.clear();
        }
        cache.indexes.insert(key, position.clone());
        Ok(position)
    }

    /// The offset of `position` in `story`. A position at the embed of a live table that names
    /// `story` as a cell is offset 0 of that cell: the caret of a cell without its story sits
    /// there, and so is a position into the cell's former text or one that no longer resolves.
    /// A position in another live story is refused.
    pub(crate) fn cached_sticky_offset(
        &self,
        story: &str,
        position: &StickyIndex,
    ) -> Result<Option<u32>, String> {
        let txn = self
            .yrs_doc()
            .try_transact()
            .map_err(|error| error.to_string())?;
        let Some(text) = story_text(&txn, story) else {
            if !crate::empty_cells::named_by_live_table(&txn, story) {
                return Err(EditError::StoryNotFound(story.to_owned()).to_string());
            }
            return match sticky_offset(position, &txn) {
                Some(offset) if at_naming_table(&txn, story, &offset) => Ok(Some(0)),
                Some(offset) if in_live_story(&txn, &offset) => {
                    Err("selection sticky index belongs to another story".to_owned())
                }
                _ => Ok(Some(0)),
            };
        };
        let mut cache = self.sticky_positions.lock().unwrap();
        let cache = cache.story(story, self.committed_epoch());
        if let Some(index) = cache.offsets.get(position) {
            return Ok(*index);
        }
        let offset = sticky_offset(position, &txn);
        if let Some(offset) = offset.as_ref()
            && offset.branch != branch_of(&text)
        {
            if at_naming_table(&txn, story, offset) {
                return Ok(Some(0));
            }
            return Err("selection sticky index belongs to another story".to_owned());
        }
        let index = offset.map(|offset| offset.index);
        if cache.offsets.len() >= POSITIONS_PER_STORY {
            cache.offsets.clear();
        }
        cache.offsets.insert(position.clone(), index);
        Ok(index)
    }

    pub(crate) fn resolve_cached_sticky_position(
        &self,
        story: &str,
        position: &[u8],
    ) -> Result<u32, String> {
        let position = StickyIndex::decode_v1(position).map_err(|error| error.to_string())?;
        self.cached_sticky_offset(story, &position)?
            .ok_or_else(|| "selection anchor no longer resolves".to_owned())
    }

    pub(crate) fn resolve_cached_sticky_selection(
        &self,
        story: &str,
        anchor: &StickyIndex,
        head: &StickyIndex,
    ) -> Result<(u32, u32), String> {
        let anchor_index = self.cached_sticky_offset(story, anchor);
        let head_index = if anchor == head {
            anchor_index.clone()
        } else {
            self.cached_sticky_offset(story, head)
        };
        match (anchor_index, head_index) {
            (Ok(None), _) => Err("selection anchor no longer resolves".to_owned()),
            (_, Ok(None)) => Err("selection head no longer resolves".to_owned()),
            (Ok(Some(anchor)), Ok(Some(head))) => Ok((anchor, head)),
            (Err(error), _) | (_, Err(error)) => Err(error),
        }
    }

    /// What is left of the range from `from` to `to`: from its first to its last unit that stood
    /// there when it was chosen, with what was written here right beside them. Where none of them
    /// stands, all but what others wrote at its edges. `later` tells a unit that came since, which
    /// is one that the document has beyond `known`.
    pub(crate) fn range_left(
        &self,
        story: &str,
        (from, to): (u32, u32),
        known: impl Fn(&Transaction) -> StateVector,
        later: impl Fn(ID) -> Option<Later>,
    ) -> Result<(u32, u32), String> {
        let txn = self
            .yrs_doc()
            .try_transact()
            .map_err(|error| error.to_string())?;
        let pieces = OnceCell::new();
        // The first clock of the piece that a unit is written in, and the one behind it.
        let piece = |id: ID| {
            let pieces = pieces.get_or_init(|| pieces_since(&txn, &known(&txn)));
            let all = pieces.get(&id.client).map_or(&[][..], Vec::as_slice);
            let at = all.partition_point(|piece| piece.end <= id.clock);
            let piece = all.get(at).filter(|piece| piece.contains(&id.clock));
            piece.cloned().unwrap_or(id.clock..id.clock + 1)
        };
        // How many units to leave off at one edge, where a unit that stood there is met and where not.
        let edge = |back: bool| -> Result<(Option<u32>, u32), String> {
            let (mut steps, mut others, mut others_only) = (0, 0, 0);
            while steps < to - from {
                let at = if back { to - 1 - steps } else { from + steps };
                let unit = self.cached_sticky_index(story, at, Assoc::After)?;
                let Some((id, by)) = unit
                    .as_ref()
                    .and_then(StickyIndex::id)
                    .and_then(|id| Some((*id, later(*id)?)))
                else {
                    return Ok((Some(others), others_only));
                };
                let only = others_only == steps;
                let piece = piece(id);
                steps += if back {
                    id.clock + 1 - piece.start
                } else {
                    piece.end - id.clock
                };
                if by == Later::Elsewhere {
                    others = steps;
                    if only {
                        others_only = steps;
                    }
                }
            }
            Ok((None, others_only.min(to - from)))
        };
        Ok(match (edge(false)?, edge(true)?) {
            ((Some(before), _), (Some(behind), _)) => (from + before, to - behind),
            ((_, before), (_, behind)) => (from + before, (from + before).max(to - behind)),
        })
    }
}

/// Where a unit was written that came after a range was chosen.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Later {
    Here,
    Elsewhere,
}

#[cfg(test)]
thread_local! {
    pub(crate) static STICKY_INDEX_WALKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static STICKY_OFFSET_WALKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeMap;

    use yrs::updates::encoder::Encode;
    use yrs::{Any, ClientID, ID, Map};

    use crate::{EditCtx, FormatPolicy, Position, RawOp, StoryRange, story_ref};

    fn resolve_uncached_sticky_position(
        doc: &EditingDoc,
        story: &str,
        bytes: &[u8],
    ) -> Result<u32, String> {
        let position = StickyIndex::decode_v1(bytes).map_err(|error| error.to_string())?;
        let txn = doc.yrs_doc().transact();
        let text = story_ref(&txn, story).map_err(|error| error.to_string())?;
        let offset = position
            .reading_offset(&txn)
            .ok_or_else(|| "selection anchor no longer resolves".to_owned())?;
        if offset.branch != BranchPtr::from(<TextRef as AsRef<Branch>>::as_ref(&text)) {
            return Err("selection sticky index belongs to another story".to_owned());
        }
        Ok(offset.index)
    }

    fn assert_matches_uncached(doc: &EditingDoc, story: &str) {
        assert_matches_yrs(doc, story);
        if doc.paragraph_index(story).is_ok() {
            assert_matches_yrs(doc, story);
        }
    }

    fn assert_matches_yrs(doc: &EditingDoc, story: &str) {
        let txn = doc.yrs_doc().transact();
        let text = story_ref(&txn, story).unwrap();
        for index in 0..=text.len(&txn) + 1 {
            for assoc in [Assoc::Before, Assoc::After] {
                let expected = text.sticky_index(&txn, index, assoc);
                for _ in 0..2 {
                    let actual = doc.cached_sticky_index(story, index, assoc).unwrap();
                    assert_eq!(
                        actual.as_ref().map(|position| position.encode_v1()),
                        expected.as_ref().map(|position| position.encode_v1()),
                        "{story} at {index}, {assoc:?}"
                    );
                    if let Some(position) = actual {
                        assert_eq!(
                            doc.cached_sticky_offset(story, &position).unwrap(),
                            position.reading_offset(&txn).map(|offset| offset.index)
                        );
                        let bytes = position.encode_v1();
                        assert_eq!(
                            doc.resolve_cached_sticky_position(story, &bytes),
                            resolve_uncached_sticky_position(doc, story, &bytes)
                        );
                    }
                }
            }
        }
    }

    fn assert_retained_positions(doc: &EditingDoc, story: &str, positions: &[StickyIndex]) {
        for position in positions {
            let bytes = position.encode_v1();
            for _ in 0..2 {
                assert_eq!(
                    doc.resolve_cached_sticky_position(story, &bytes),
                    resolve_uncached_sticky_position(doc, story, &bytes)
                );
            }
        }
    }

    #[test]
    fn transaction_positions_bypass_cached_epoch() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        let position = doc
            .cached_sticky_index("body", 3, Assoc::After)
            .unwrap()
            .unwrap();
        assert_eq!(
            doc.cached_sticky_offset("body", &position).unwrap(),
            Some(3)
        );
        let epoch = doc.committed_epoch();
        STICKY_INDEX_WALKS.with(|walks| walks.set(0));
        STICKY_OFFSET_WALKS.with(|walks| walks.set(0));
        let mut txn = doc.yrs_doc().transact_mut();
        assert!(doc.cached_sticky_index("body", 3, Assoc::After).is_err());
        assert!(doc.cached_sticky_index("body", 2, Assoc::Before).is_err());
        assert!(doc.cached_sticky_offset("body", &position).is_err());
        let text = story_ref(&txn, "body").unwrap();
        text.insert(&mut txn, 0, "x");
        assert_eq!(doc.committed_epoch(), epoch);
        assert_eq!(sticky_offset(&position, &txn).unwrap().index, 4);
        assert_ne!(
            sticky_index(&text, &txn, 3, Assoc::After).unwrap(),
            position
        );
        STICKY_INDEX_WALKS.with(|walks| assert_eq!(walks.get(), 1));
        STICKY_OFFSET_WALKS.with(|walks| assert_eq!(walks.get(), 1));
        drop(txn);
        assert_eq!(
            doc.cached_sticky_offset("body", &position).unwrap(),
            Some(4)
        );
    }

    #[test]
    fn cached_positions_invalidate_after_forced_gc() {
        let doc = EditingDoc::new(1);
        doc.keep_deleted();
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        let position = doc
            .cached_sticky_index("body", 3, Assoc::After)
            .unwrap()
            .unwrap();
        doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 1, 5))
            .unwrap();
        assert_matches_uncached(&doc, "body");
        assert_retained_positions(&doc, "body", std::slice::from_ref(&position));
        let epoch = doc.committed_epoch();
        let before = doc.encode_state_as_update_v1();
        {
            let mut txn = doc.yrs_doc().transact_mut();
            txn.gc(None);
        }
        assert_eq!(doc.committed_epoch(), epoch);
        assert_ne!(doc.encode_state_as_update_v1(), before);
        doc.invalidate_projections();
        assert_eq!(doc.committed_epoch(), epoch + 1);
        let txn = doc.yrs_doc().transact();
        let text = story_ref(&txn, "body").unwrap();
        let expected = text.sticky_index(&txn, 1, Assoc::After);
        let expected_offset = position.reading_offset(&txn).map(|offset| offset.index);
        drop(txn);
        STICKY_INDEX_WALKS.with(|walks| walks.set(0));
        STICKY_OFFSET_WALKS.with(|walks| walks.set(0));
        assert_eq!(
            doc.cached_sticky_index("body", 1, Assoc::After).unwrap(),
            expected
        );
        assert_eq!(
            doc.cached_sticky_offset("body", &position).unwrap(),
            expected_offset
        );
        STICKY_INDEX_WALKS.with(|walks| assert_eq!(walks.get(), 1));
        STICKY_OFFSET_WALKS.with(|walks| assert_eq!(walks.get(), 1));
        assert_matches_uncached(&doc, "body");
        assert_retained_positions(&doc, "body", &[position]);
    }

    fn pilcrow_indexes(doc: &EditingDoc, story: &str) -> Vec<u32> {
        let paragraphs = doc.paragraph_index(story).unwrap();
        (0..paragraphs.para_count())
            .filter_map(|slot| paragraphs.pilcrow_at(slot))
            .collect()
    }

    #[test]
    fn paragraph_end_positions_name_their_pilcrow_without_walking_the_story() {
        let ctx = EditCtx::local("", "");
        let doc = EditingDoc::new(1);
        doc.create_story("body", &"abcdefgh ".repeat(200), "Normal", "left")
            .unwrap();
        for at in (1..120).rev() {
            doc.split_paragraph(&ctx, Position::new("body", at * 15), None)
                .unwrap();
        }
        let peer = EditingDoc::new(2);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let bold = crate::format::InlineFormatDelta {
            bold: crate::format::Patch::Set(true),
            ..Default::default()
        };
        let edits: Vec<Box<dyn Fn(&EditingDoc)>> = vec![
            Box::new(|doc| {
                doc.insert_text(
                    &ctx,
                    Position::new("body", 40),
                    "typed",
                    FormatPolicy::Plain,
                )
                .unwrap();
            }),
            Box::new(|doc| {
                doc.delete_range(&ctx, StoryRange::new("body", 41, 43))
                    .unwrap();
            }),
            Box::new(|doc| {
                let pilcrow = pilcrow_indexes(doc, "body")[3];
                doc.delete_range(&ctx, StoryRange::new("body", pilcrow - 2, pilcrow + 2))
                    .unwrap();
            }),
            Box::new(|doc| {
                doc.split_paragraph(&ctx, Position::new("body", 70), None)
                    .unwrap();
            }),
            Box::new(|doc| {
                let pilcrow = pilcrow_indexes(doc, "body")[6];
                doc.format_range(
                    &ctx,
                    StoryRange::new("body", pilcrow - 3, pilcrow + 3),
                    &bold,
                )
                .unwrap();
            }),
            Box::new(|doc| {
                peer.insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", 5),
                    "remote",
                    FormatPolicy::Plain,
                )
                .unwrap();
                doc.apply_update_v1(&peer.encode_state_as_update_v1())
                    .unwrap();
            }),
        ];
        for edit in &edits {
            edit(&doc);
            let pilcrows = pilcrow_indexes(&doc, "body");
            assert!(pilcrows.len() > 100);
            let txn = doc.yrs_doc().transact();
            let text = story_ref(&txn, "body").unwrap();
            let expected: Vec<_> = pilcrows
                .iter()
                .map(|&index| {
                    text.sticky_index(&txn, index, Assoc::After)
                        .unwrap()
                        .encode_v1()
                })
                .collect();
            drop(txn);
            STICKY_INDEX_WALKS.with(|walks| walks.set(0));
            let actual: Vec<_> = pilcrows
                .iter()
                .map(|&index| {
                    doc.cached_sticky_index("body", index, Assoc::After)
                        .unwrap()
                        .unwrap()
                        .encode_v1()
                })
                .collect();
            STICKY_INDEX_WALKS.with(|walks| assert_eq!(walks.get(), 0));
            assert_eq!(actual, expected);
            assert_matches_uncached(&doc, "body");
        }
    }

    #[test]
    fn cached_positions_match_yrs_for_both_associations_and_story_boundaries() {
        let long = "abcdefgh".repeat(12);
        for initial in ["", "abc", "A😀e\u{301}中Z", long.as_str()] {
            let doc = EditingDoc::new(1);
            for story in ["body", "header:rId7", "body:table:cell"] {
                doc.create_story(story, initial, "Normal", "left").unwrap();
            }
            for story in ["body", "header:rId7", "body:table:cell"] {
                assert_matches_uncached(&doc, story);
            }
        }
    }

    #[test]
    fn cached_positions_match_yrs_with_formatting_embeds_and_deleted_items() {
        for keep_deleted in [false, true] {
            let doc = EditingDoc::new(1);
            if keep_deleted {
                doc.keep_deleted();
            }
            doc.create_story("body", "ab😀cdef", "Normal", "left")
                .unwrap();
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 1),
                "XY",
                FormatPolicy::Explicit(BTreeMap::from([("bold".into(), Any::Bool(true))])),
            )
            .unwrap();
            doc.split_paragraph(&EditCtx::local("", ""), Position::new("body", 3), None)
                .unwrap();
            doc.apply_raw_ops(
                "body",
                vec![RawOp::InsertEmbed {
                    index: 1,
                    kind: "break".into(),
                    payload: Vec::new(),
                    attrs: Default::default(),
                }],
                &EditCtx::local("", ""),
            )
            .unwrap();
            assert_matches_uncached(&doc, "body");
            let positions: Vec<_> = [Assoc::Before, Assoc::After]
                .into_iter()
                .map(|assoc| doc.cached_sticky_index("body", 2, assoc).unwrap().unwrap())
                .collect();
            assert_retained_positions(&doc, "body", &positions);
            doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 1, 3))
                .unwrap();
            assert_retained_positions(&doc, "body", &positions);
            assert_matches_uncached(&doc, "body");
        }
    }

    #[test]
    fn cached_positions_invalidate_after_local_remote_and_other_story_edits() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        doc.create_story("header:rId7", "abcdef", "Normal", "left")
            .unwrap();
        let peer = EditingDoc::new(2);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let positions: Vec<_> = [Assoc::Before, Assoc::After]
            .into_iter()
            .map(|assoc| doc.cached_sticky_index("body", 3, assoc).unwrap().unwrap())
            .collect();
        assert_retained_positions(&doc, "body", &positions);
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 3),
            "L",
            FormatPolicy::Plain,
        )
        .unwrap();
        assert_eq!(
            doc.cached_sticky_offset("body", &positions[0]).unwrap(),
            Some(3)
        );
        assert_eq!(
            doc.cached_sticky_offset("body", &positions[1]).unwrap(),
            Some(4)
        );
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
        peer.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 1),
            "R😀",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
        peer.insert_text(
            &EditCtx::local("", ""),
            Position::new("header:rId7", 0),
            "H",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
        assert_matches_uncached(&doc, "header:rId7");
    }

    #[test]
    fn cached_positions_invalidate_after_undo_and_redo() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        let mut undo = doc.undo_manager();
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 3),
            "XY",
            FormatPolicy::Plain,
        )
        .unwrap();
        let positions: Vec<_> = [Assoc::Before, Assoc::After]
            .into_iter()
            .map(|assoc| doc.cached_sticky_index("body", 4, assoc).unwrap().unwrap())
            .collect();
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
        assert!(undo.undo());
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
        assert!(undo.redo());
        assert_retained_positions(&doc, "body", &positions);
        assert_matches_uncached(&doc, "body");
    }

    #[test]
    fn cached_positions_preserve_resolution_errors_and_story_identity() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        doc.create_story("header:rId7", "abcdef", "Normal", "left")
            .unwrap();
        let position = doc
            .cached_sticky_index("body", 3, Assoc::After)
            .unwrap()
            .unwrap();
        let unknown = StickyIndex::from_id(ID::new(ClientID::new(999), 0), Assoc::After);
        for bytes in [position.encode_v1(), unknown.encode_v1(), vec![], vec![255]] {
            for story in ["body", "header:rId7", "missing"] {
                for _ in 0..2 {
                    assert_eq!(
                        doc.resolve_cached_sticky_position(story, &bytes),
                        resolve_uncached_sticky_position(&doc, story, &bytes)
                    );
                }
            }
        }
        doc.delete_story("body").unwrap();
        assert_retained_positions(&doc, "body", std::slice::from_ref(&position));
        assert!(doc.cached_sticky_index("body", 3, Assoc::After).is_err());
        doc.create_story("body", "replacement", "Normal", "left")
            .unwrap();
        assert_retained_positions(&doc, "body", &[position]);
        assert_matches_uncached(&doc, "body");
    }

    fn resolve_raw_marks_per_mark(doc: &EditingDoc) -> Vec<crate::ResolvedRawMark> {
        let txn = doc.yrs_doc().transact();
        let marks = txn.get_map(crate::RAW_INLINES).unwrap();
        let mut resolved: Vec<_> = marks
            .iter(&txn)
            .filter_map(|(_, value)| {
                let Out::Any(Any::Map(mark)) = value else {
                    return None;
                };
                let text = |key: &str| match mark.get(key) {
                    Some(Any::String(value)) => Some(value.to_string()),
                    _ => None,
                };
                let story = text("story")?;
                let xml = text("xml")?;
                let Some(Any::Buffer(at)) = mark.get("at") else {
                    return None;
                };
                let Some(Any::Number(ordinal)) = mark.get("ordinal") else {
                    return None;
                };
                story_ref(&txn, &story).ok()?;
                let offset = StickyIndex::decode_v1(at).ok()?.reading_offset(&txn)?.index;
                Some(crate::ResolvedRawMark {
                    story,
                    offset,
                    ordinal: *ordinal as u32,
                    xml,
                })
            })
            .collect();
        resolved.sort_by(|left, right| {
            (&left.story, left.offset, left.ordinal).cmp(&(
                &right.story,
                right.offset,
                right.ordinal,
            ))
        });
        resolved
    }

    fn mark_every_unit(doc: &EditingDoc, story: &str, round: &str) {
        let len = doc.story_len(story).unwrap();
        let ops = (0..=len)
            .flat_map(move |at| {
                [Assoc::Before, Assoc::After]
                    .into_iter()
                    .enumerate()
                    .filter(move |(_, assoc)| at < len || *assoc == Assoc::Before)
                    .map(move |(side, assoc)| RawOp::SetRawMark {
                        id: format!("{story}-{round}-{at}-{side}"),
                        at,
                        assoc,
                        ordinal: at * 2 + side as u32,
                        xml: format!("<w:bookmarkEnd w:id=\"{at}\"/>"),
                    })
            })
            .collect();
        doc.apply_raw_ops(story, ops, &EditCtx::local("", ""))
            .unwrap();
    }

    fn assert_raw_marks_match_per_mark(doc: &EditingDoc) {
        let expected = resolve_raw_marks_per_mark(doc);
        assert!(!expected.is_empty());
        assert_eq!(doc.resolve_raw_marks(), expected);
    }

    #[test]
    fn raw_marks_resolve_as_each_mark_alone() {
        for keep_deleted in [false, true] {
            let doc = EditingDoc::new(1);
            if keep_deleted {
                doc.keep_deleted();
            }
            let long = "abcdefgh".repeat(6);
            doc.create_story("body", &format!("ab😀cdef{long}"), "Normal", "left")
                .unwrap();
            doc.create_story("header:rId7", "", "Normal", "left")
                .unwrap();
            doc.create_story("footer:rId8", "x", "Normal", "left")
                .unwrap();
            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 1),
                "XY",
                FormatPolicy::Explicit(BTreeMap::from([("bold".into(), Any::Bool(true))])),
            )
            .unwrap();
            doc.split_paragraph(&EditCtx::local("", ""), Position::new("body", 9), None)
                .unwrap();
            doc.apply_raw_ops(
                "body",
                vec![
                    RawOp::InsertEmbed {
                        index: 0,
                        kind: "break".into(),
                        payload: Vec::new(),
                        attrs: Default::default(),
                    },
                    RawOp::InsertEmbed {
                        index: 5,
                        kind: "break".into(),
                        payload: Vec::new(),
                        attrs: Default::default(),
                    },
                ],
                &EditCtx::local("", ""),
            )
            .unwrap();
            for story in ["body", "header:rId7", "footer:rId8"] {
                mark_every_unit(&doc, story, "seed");
            }
            assert_raw_marks_match_per_mark(&doc);

            doc.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 20),
                "inside a run",
                FormatPolicy::Plain,
            )
            .unwrap();
            assert_raw_marks_match_per_mark(&doc);
            doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 2, 4))
                .unwrap();
            assert_raw_marks_match_per_mark(&doc);
            doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 14, 23))
                .unwrap();
            assert_raw_marks_match_per_mark(&doc);
            doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
                .unwrap();
            assert_raw_marks_match_per_mark(&doc);

            let peer = EditingDoc::new(2);
            peer.apply_update_v1(&doc.encode_state_as_update_v1())
                .unwrap();
            peer.insert_text(
                &EditCtx::local("", ""),
                Position::new("body", 3),
                "R😀",
                FormatPolicy::Plain,
            )
            .unwrap();
            peer.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 10, 14))
                .unwrap();
            doc.apply_update_v1(&peer.encode_state_as_update_v1())
                .unwrap();
            assert_raw_marks_match_per_mark(&doc);

            mark_every_unit(&doc, "body", "late");
            assert_raw_marks_match_per_mark(&doc);
            let len = doc.story_len("body").unwrap();
            doc.delete_range(
                &EditCtx::local("", ""),
                StoryRange::new("body", len - 6, len - 2),
            )
            .unwrap();
            assert_raw_marks_match_per_mark(&doc);

            doc.delete_story("footer:rId8").unwrap();
            assert_raw_marks_match_per_mark(&doc);
            doc.create_story("footer:rId8", "replacement", "Normal", "left")
                .unwrap();
            assert_raw_marks_match_per_mark(&doc);
            mark_every_unit(&doc, "footer:rId8", "replaced");
            assert_raw_marks_match_per_mark(&doc);
        }
    }

    #[test]
    fn raw_marks_follow_undone_and_redone_deletions() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdefghijklmnop", "Normal", "left")
            .unwrap();
        mark_every_unit(&doc, "body", "seed");
        let mut undo = doc.undo_manager();
        doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 3, 9))
            .unwrap();
        assert_raw_marks_match_per_mark(&doc);
        assert!(undo.undo());
        assert_raw_marks_match_per_mark(&doc);
        assert!(undo.redo());
        assert_raw_marks_match_per_mark(&doc);
        assert!(undo.undo());
        assert_raw_marks_match_per_mark(&doc);
    }

    #[test]
    fn repeated_positions_walk_once_per_document_version() {
        let doc = EditingDoc::new(1);
        doc.create_story("body", "abcdef", "Normal", "left")
            .unwrap();
        doc.create_story("header:rId7", "header", "Normal", "left")
            .unwrap();
        let peer = EditingDoc::new(2);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        STICKY_INDEX_WALKS.with(|walks| walks.set(0));
        STICKY_OFFSET_WALKS.with(|walks| walks.set(0));
        let read = |expected_walks| {
            for _ in 0..5 {
                let position = doc
                    .cached_sticky_index("body", 3, Assoc::After)
                    .unwrap()
                    .unwrap();
                let bytes = position.encode_v1();
                assert_eq!(
                    doc.resolve_cached_sticky_position("body", &bytes).unwrap(),
                    3
                );
                assert_eq!(
                    doc.cached_sticky_offset("body", &position).unwrap(),
                    Some(3)
                );
            }
            STICKY_INDEX_WALKS.with(|walks| assert_eq!(walks.get(), expected_walks));
            STICKY_OFFSET_WALKS.with(|walks| assert_eq!(walks.get(), expected_walks));
        };
        read(1);
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("header:rId7", 0),
            "H",
            FormatPolicy::Plain,
        )
        .unwrap();
        read(2);
        peer.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 5),
            "R",
            FormatPolicy::Plain,
        )
        .unwrap();
        doc.apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        read(3);
    }
}
