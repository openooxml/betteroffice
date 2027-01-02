//! Turning a table into the text of its cells, and text into a table.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use docx_parse::nesting::MAX_NESTING_CEILING;
use yrs::types::Attrs;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, MapPrelim, MapRef, Out, ReadTxn, StickyIndex, Text, TextRef, TransactionMut};

use super::{
    CellAnchor, MAX_FRAGMENT_CELLS, MAX_FRAGMENT_ROWS, MergedComment, MergedCommentRange,
    StoryChunk, StoryInsert, TR_DEL, TR_INS, TableData, TableLocator, TableReceipt, anchors,
    create_cell_story, fresh_table_slot, insert_chunk, insert_table_embed, merged_comments,
    read_table, receipt, remove_story_exact, story_chunk, story_ids, to_any_array,
};
use crate::bridge::value_number;
use crate::format::{PROTECTED_ATTRS, RPR_CHANGE, STRUCTURAL_ATTRS};
use crate::identity::IdAllocator;
use crate::list_definitions::{self, numbered_level};
use crate::list_marker::ListState;
use crate::op::{OpError, OpResult};
use crate::ops::{
    After,
    bookmarks::BOOKMARKS,
    paragraph::{direct_indent, inherited_indents},
    past_leading_blocks, remove_units, snapshot_range, utf16_len,
};
use crate::seed::StyleResolver;
use crate::segments::is_block_embed;
use crate::sticky_positions::{sticky_index, sticky_offset};
use crate::structured::source::TableLayout;
use crate::{
    DEL, EditCtx, EditingDoc, INS, KIND_KEY, PARA_ID, PILCROW_KIND, PPR_CHANGE, PPR_DEL, PPR_INS,
    ParagraphIdOrigin, RAW_INLINES, STORIES, insertion_attrs, is_identity_key, map_string, out_len,
    story_ref,
};

/// The blocks that a conversion put this table or paragraph in place of, so that saving knows where
/// a bookmark around them belongs.
pub(crate) const REPLACED_BLOCKS: &str = "replacedBlocks";

/// The most columns a table can have, as in Word.
const MAX_COLUMNS: usize = 63;

/// What stands between two cells in text: a paragraph mark, or one character.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum Separator {
    Paragraph,
    Character(char),
}

impl Separator {
    /// `name` is `paragraph`, `tab` or one character that XML can hold.
    pub(crate) fn parse(name: &str) -> Option<Self> {
        let mut chars = name.chars();
        match (name, chars.next(), chars.next()) {
            ("paragraph", ..) => Some(Self::Paragraph),
            ("tab", ..) => Some(Self::Character('\t')),
            (_, Some(separator), None)
                if !separator.is_control() && !matches!(separator, '\u{fffe}' | '\u{ffff}') =>
            {
                Some(Self::Character(separator))
            }
            _ => None,
        }
    }
}

/// Where units stand in the document before the conversion.
#[derive(Clone)]
struct Origin {
    story: Arc<str>,
    at: u32,
}

#[derive(Clone)]
struct Piece {
    chunk: StoryChunk,
    from: Option<Origin>,
}

struct Paragraph {
    content: Vec<Piece>,
    /// The paragraph mark, without its identity and bookmarks.
    mark: Piece,
    /// The mark's bookmark entries; their offsets count from the content after leading blocks.
    bookmarks: Vec<HashMap<String, Any>>,
}

fn refused(reason: &'static str) -> OpError {
    OpError::ConversionRefused(reason)
}

fn entry<'a>(chunk: &'a StoryChunk, key: &str) -> Option<&'a Any> {
    let StoryInsert::Embed(entries) = &chunk.insert else {
        return None;
    };
    let found = entries.iter().find(|(name, _)| name == key);
    found
        .map(|(_, value)| value)
        .filter(|value| **value != Any::Null)
}

fn embed_kind(chunk: &StoryChunk) -> Option<&str> {
    match entry(chunk, KIND_KEY) {
        Some(Any::String(kind)) => Some(kind),
        _ => None,
    }
}

fn is_block(piece: &Piece) -> bool {
    embed_kind(&piece.chunk).is_some_and(is_block_embed)
}

fn chunk_len(chunk: &StoryChunk) -> u32 {
    match &chunk.insert {
        StoryInsert::Text(text) => utf16_len(text),
        StoryInsert::Embed(_) => 1,
    }
}

fn is_list_item(mark: &StoryChunk) -> bool {
    entry(mark, "numPr").is_some_and(|numbering| {
        let values = BTreeMap::from([("numPr".to_owned(), numbering.clone())]);
        numbered_level(&values).is_some()
    })
}

impl Paragraph {
    fn blank() -> Self {
        Self {
            content: Vec::new(),
            mark: Piece {
                chunk: StoryChunk {
                    insert: StoryInsert::Embed(Vec::new()),
                    attrs: insertion_attrs(None, None),
                },
                from: None,
            },
            bookmarks: Vec::new(),
        }
    }

    fn len(&self) -> u32 {
        let content = self.content.iter().map(|piece| chunk_len(&piece.chunk));
        content.sum::<u32>() + 1
    }

    fn has_pending_mark(&self) -> bool {
        [PPR_INS, PPR_DEL, PPR_CHANGE]
            .iter()
            .any(|key| entry(&self.mark.chunk, key).is_some())
    }

    /// Whether the mark ends a section, which no paragraph of a cell can.
    fn ends_section(&self) -> bool {
        ["sectPr", "_sectionProperties", "sectionBreakType"]
            .iter()
            .any(|key| entry(&self.mark.chunk, key).is_some())
    }

    /// Appends `next` after `separator`. The mark of `next` goes, so what only it holds is refused.
    fn join(&mut self, separator: char, next: Self) -> OpResult<()> {
        if next.content.first().is_some_and(is_block) {
            return Err(refused("unsupported-content"));
        }
        if is_list_item(&next.mark.chunk) {
            return Err(refused("list-item"));
        }
        if next.has_pending_mark() {
            return Err(refused("pending-revisions"));
        }
        let text = |piece: &&Piece| matches!(piece.chunk.insert, StoryInsert::Text(_));
        let mut attrs = insertion_attrs(None, None);
        if let Some(near) =
            (self.content.iter().rev().find(text)).or_else(|| next.content.iter().find(text))
        {
            // Only the look: the separator belongs to no field, link or tracked change.
            let format = (near.chunk.attrs.iter()).filter(|(key, _)| {
                !PROTECTED_ATTRS.contains(&key.as_ref())
                    && !STRUCTURAL_ATTRS.contains(&key.as_ref())
            });
            attrs.extend(format.map(|(key, value)| (key.clone(), value.clone())));
        }
        self.content.push(Piece {
            chunk: StoryChunk {
                insert: StoryInsert::Text(separator.to_string()),
                attrs,
            },
            from: std::mem::replace(&mut self.mark.from, next.mark.from),
        });
        if !next.bookmarks.is_empty() {
            let inline = self.content.iter().filter(|piece| !is_block(piece));
            let shift: u32 = inline.map(|piece| chunk_len(&piece.chunk)).sum();
            for mut bookmark in next.bookmarks {
                if let Some(offset) = bookmark_offset(&bookmark) {
                    bookmark.insert("offset".to_owned(), Any::from(offset + shift));
                }
                self.bookmarks.push(bookmark);
            }
        }
        self.content.extend(next.content);
        Ok(())
    }

    /// One paragraph for each stretch between separators; a list numbers only the first. A
    /// separator in deleted text or in the result of a field is text. One with a pending change of
    /// its own is refused, as the change would go with it.
    fn split(self, separator: char, lists: &Lists<'_>) -> OpResult<Vec<Self>> {
        let blank = || Self {
            content: Vec::new(),
            mark: Piece {
                chunk: self.mark.chunk.clone(),
                from: None,
            },
            bookmarks: Vec::new(),
        };
        let listed = is_list_item(&self.mark.chunk);
        let mut parts = vec![blank()];
        // Where each part starts in this paragraph.
        let mut starts = vec![0];
        let mut at = 0;
        for piece in self.content {
            let has = |key: &str| !matches!(piece.chunk.attrs.get(key), None | Some(Any::Null));
            let whole = has(DEL) || has("fieldResult");
            let pending = has(INS) || has(RPR_CHANGE);
            let StoryInsert::Text(text) = &piece.chunk.insert else {
                at += 1;
                parts.last_mut().expect("one part").content.push(piece);
                continue;
            };
            let mut within = 0;
            let mut rest = Some(text.as_str());
            while let Some(text) = rest {
                let cut = text.split_once(separator).filter(|_| !whole);
                let (text, after) = cut.map_or((text, None), |(text, after)| (text, Some(after)));
                if !text.is_empty() {
                    parts.last_mut().expect("one part").content.push(Piece {
                        chunk: StoryChunk {
                            insert: StoryInsert::Text(text.to_owned()),
                            attrs: piece.chunk.attrs.clone(),
                        },
                        from: piece.from.clone().map(|from| Origin {
                            at: from.at + within,
                            ..from
                        }),
                    });
                    within += utf16_len(text);
                }
                if after.is_some() {
                    if pending {
                        return Err(refused("pending-revisions"));
                    }
                    within += separator.len_utf16() as u32;
                    let mut part = blank();
                    if listed {
                        lists.leave(&mut part.mark.chunk);
                    }
                    parts.push(part);
                    starts.push(at + within);
                }
                rest = after;
            }
            at += within;
        }
        for mut entry in self.bookmarks {
            let offset = bookmark_offset(&entry);
            let part = starts.partition_point(|start| *start <= offset.unwrap_or(0)) - 1;
            if let Some(offset) = offset {
                entry.insert("offset".to_owned(), Any::from(offset - starts[part]));
            }
            parts[part].bookmarks.push(entry);
        }
        parts.last_mut().expect("one part").mark.from = self.mark.from;
        Ok(parts)
    }
}

/// What takes a paragraph off its list: the styles and the lists of the document.
struct Lists<'a> {
    styles: Option<Cow<'a, StyleResolver>>,
    state: ListState,
}

impl Lists<'_> {
    /// Takes a paragraph mark off its list, along with the indents that the list level gave it.
    fn leave(&self, mark: &mut StoryChunk) {
        let StoryInsert::Embed(entries) = &mut mark.insert else {
            return;
        };
        let mut values: BTreeMap<String, Any> = std::mem::take(entries).into_iter().collect();
        let (left, first) = self.state.level_indent(&values);
        let original = values.get("_originalFormatting");
        let from_level = |key: &str, indent: Option<f64>| {
            indent.is_some()
                && value_number(values.get(key)) == indent
                && !direct_indent(original, key)
        };
        let left = from_level("indentLeft", left);
        let first = from_level("indentFirstLine", first.map(|(first, _)| first));
        let style = match values.get("pStyle") {
            Some(Any::String(style)) => Some(style.clone()),
            _ => None,
        };
        let styles = self.styles.as_deref();
        let by_style =
            styles.is_some_and(|styles| styles.paragraph_style_numbers(style.as_deref()));
        list_definitions::leave_list(&mut values, by_style);
        if let Some(styles) = styles.filter(|_| left || first) {
            let numbering =
                (values.get("numPr")).and_then(|value| serde_json::to_value(value).ok());
            for (key, value) in inherited_indents(styles, style.as_deref(), numbering.as_ref()) {
                let ours = match key {
                    "indentLeft" => left,
                    "indentFirstLine" | "hangingIndent" => first,
                    _ => false,
                };
                if !ours {
                    continue;
                }
                match value {
                    Some(value) => values.insert(key.to_owned(), value),
                    None => values.remove(key),
                };
            }
        }
        entries.extend(values);
    }
}

fn bookmark_offset(entry: &HashMap<String, Any>) -> Option<u32> {
    u32::try_from(entry.get("offset")?.clone()).ok()
}

/// How a table's cells become paragraphs.
struct Unrolling {
    separator: Separator,
    nested: bool,
    /// Cell stories whose content the text takes over.
    emptied: Vec<String>,
    /// Tables around the one being unrolled.
    depth: usize,
}

impl Unrolling {
    fn table<T: ReadTxn>(&mut self, txn: &T, table: &MapRef) -> OpResult<Vec<Paragraph>> {
        // A field shows this table as its result.
        if map_string(table, txn, "blockId").is_some() {
            return Err(refused("unsupported-content"));
        }
        let data = read_table(table, txn)?;
        if has_pending_cells(&data) {
            return Err(refused("pending-revisions"));
        }
        let (cells, _) = anchors(&data)?;
        let mut cells = cells.iter().peekable();
        let mut open: Vec<&CellAnchor> = Vec::new();
        let mut paragraphs = Vec::new();
        for row in 0..data.rows.len() {
            open.retain(|cell| cell.row + cell.rowspan > row);
            while let Some(cell) = cells.next_if(|cell| cell.row == row) {
                open.push(cell);
            }
            open.sort_by_key(|cell| cell.column);
            let mut line: Vec<Paragraph> = Vec::new();
            for anchor in &open {
                let cell = if anchor.row == row {
                    self.cell(txn, &anchor.cell.story)?
                } else {
                    vec![Paragraph::blank()]
                };
                let mut cell = cell.into_iter();
                if let (Separator::Character(separator), Some(last)) =
                    (self.separator, line.last_mut())
                {
                    last.join(separator, cell.next().unwrap_or_else(Paragraph::blank))?;
                }
                line.extend(cell);
            }
            paragraphs.extend(line);
        }
        Ok(paragraphs)
    }

    fn cell<T: ReadTxn>(&mut self, txn: &T, story_id: &str) -> OpResult<Vec<Paragraph>> {
        self.emptied.push(story_id.to_owned());
        let story = story_ref(txn, story_id)?;
        let mut paragraphs = read_paragraphs(txn, story_id, &story, (0, u32::MAX), |table| {
            if !self.nested {
                return Ok(None);
            }
            if self.depth == MAX_NESTING_CEILING {
                return Err(refused("unsupported-content"));
            }
            self.depth += 1;
            let paragraphs = self.table(txn, table)?;
            self.depth -= 1;
            Ok(Some(paragraphs))
        })?;
        // In the body, a section that a cell cannot start would start.
        if paragraphs.iter().any(Paragraph::ends_section) {
            return Err(refused("unsupported-content"));
        }
        if paragraphs.is_empty() {
            paragraphs.push(Paragraph::blank());
        }
        Ok(paragraphs)
    }
}

/// The paragraphs of `[start, end)`. `unroll` turns a table into paragraphs, or leaves it whole.
fn read_paragraphs<T: ReadTxn>(
    txn: &T,
    story_id: &str,
    story: &TextRef,
    (start, end): (u32, u32),
    mut unroll: impl FnMut(&MapRef) -> OpResult<Option<Vec<Paragraph>>>,
) -> OpResult<Vec<Paragraph>> {
    let source: Arc<str> = Arc::from(story_id);
    let mut paragraphs = Vec::new();
    let mut content = Vec::new();
    let mut next = 0;
    for diff in story.diff(txn, YChange::identity) {
        let at = next;
        next += out_len(&diff.insert);
        if at < start {
            continue;
        }
        if at >= end {
            break;
        }
        if let Out::YMap(map) = &diff.insert
            && map_string(map, txn, KIND_KEY).as_deref() == Some("table")
            && let Some(unrolled) = unroll(map)?
        {
            // A block before the table belongs to the paragraph after it.
            if !content.is_empty() {
                return Err(refused("unsupported-content"));
            }
            paragraphs.extend(unrolled);
            continue;
        }
        let chunk = story_chunk(diff, txn).map_err(|_| refused("unsupported-content"))?;
        // The field goes on in paragraphs it names by their ids, which are about to change.
        if matches!(entry(&chunk, "fieldSpanBlocks"), Some(Any::Array(ids)) if !ids.is_empty()) {
            return Err(refused("unsupported-content"));
        }
        let ends = embed_kind(&chunk) == Some(PILCROW_KIND);
        let mut piece = Piece {
            chunk,
            from: Some(Origin {
                story: source.clone(),
                at,
            }),
        };
        if ends {
            let bookmarks = take_bookmarks(&mut piece.chunk);
            paragraphs.push(Paragraph {
                content: std::mem::take(&mut content),
                mark: piece,
                bookmarks,
            });
        } else {
            content.push(piece);
        }
    }
    // Only a paragraph carries content, so a block that ends the range has nowhere to go.
    if !content.is_empty() {
        return Err(refused("unsupported-content"));
    }
    Ok(paragraphs)
}

/// Whether a tracked change of the table, its rows or its cells is pending.
fn has_pending_cells(data: &TableData) -> bool {
    let pending = |properties: &HashMap<String, Any>, keys: &[&str]| {
        keys.iter().any(|key| match properties.get(*key) {
            None | Some(Any::Null) => false,
            Some(Any::Array(changes)) => !changes.is_empty(),
            Some(_) => true,
        })
    };
    pending(&data.tbl_pr, &["tblPrChange"])
        || data.rows.iter().any(|row| {
            pending(&row.tr_pr, &[TR_INS, TR_DEL, "trPrChange"])
                || (row.cells.iter())
                    .any(|cell| pending(&cell.tc_pr, &["cellMarker", "tcPrChange"]))
        })
}

/// The blocks that `block` stands in place of.
fn replaced_blocks<T: ReadTxn>(txn: &T, block: &MapRef) -> Vec<Any> {
    match block.get(txn, REPLACED_BLOCKS) {
        Some(Out::Any(Any::Array(blocks))) => blocks.to_vec(),
        _ => Vec::new(),
    }
}

/// The ids of the blocks that `block` stands in place of.
fn replaced_ids<T: ReadTxn>(txn: &T, block: &MapRef) -> impl Iterator<Item = String> + use<T> {
    let blocks = replaced_blocks(txn, block).into_iter();
    blocks.filter_map(|block| match block {
        Any::String(block) => Some(block.to_string()),
        _ => None,
    })
}

/// Takes the bookmarks off a paragraph mark, and its identity, which the new paragraph gets anew.
fn take_bookmarks(mark: &mut StoryChunk) -> Vec<HashMap<String, Any>> {
    let mut bookmarks = Vec::new();
    if let StoryInsert::Embed(entries) = &mut mark.insert {
        entries.retain(|(key, value)| {
            if key == BOOKMARKS
                && let Any::Array(values) = value
            {
                bookmarks.extend(values.iter().filter_map(|value| match value {
                    Any::Map(entry) => Some((**entry).clone()),
                    _ => None,
                }));
            }
            key != BOOKMARKS && key != REPLACED_BLOCKS && !is_identity_key(key)
        });
    }
    bookmarks
}

/// Whether a kept raw mark stands where `moves`, given its story and offset, says that text goes
/// elsewhere, which would strand it. The offset of a mark that does not decode is unknown.
fn holds_raw_marks<T: ReadTxn>(txn: &T, moves: impl Fn(&str, Option<u32>) -> bool) -> bool {
    let Some(marks) = txn.get_map(RAW_INLINES) else {
        return false;
    };
    marks.iter(txn).any(|(_, value)| {
        let Out::Any(Any::Map(mark)) = value else {
            return false;
        };
        let Some(Any::String(story)) = mark.get("story") else {
            return false;
        };
        let at = match mark.get("at") {
            Some(Any::Buffer(at)) => StickyIndex::decode_v1(at).ok(),
            _ => None,
        };
        match at.map(|at| sticky_offset(&at, txn)) {
            Some(None) => false,
            at => moves(story, at.flatten().map(|at| at.index)),
        }
    })
}

/// Whether a field of `story` goes on over one of the paragraphs and tables `blocks`.
fn field_spans<T: ReadTxn>(txn: &T, story: &TextRef, blocks: &HashSet<String>) -> bool {
    story.diff(txn, YChange::identity).iter().any(|diff| {
        matches!(&diff.insert, Out::YMap(map)
            if matches!(map.get(txn, "fieldSpanBlocks"), Some(Out::Any(Any::Array(ids)))
                if ids.iter().any(|id| matches!(id, Any::String(id) if blocks.contains(id.as_ref())))))
    })
}

/// Units `span` of one story that the conversion puts in story `to` at `at`.
struct StoryMove {
    span: (u32, u32),
    to: Arc<str>,
    at: u32,
}

/// Where the content of each story went.
type Moves = HashMap<Arc<str>, Vec<StoryMove>>;

/// Anchors `comments`, read with offsets into their own stories, where their text went.
/// Those of a story that held none go to `at` of `story`.
fn move_comments(
    txn: &mut TransactionMut<'_>,
    (story, at): (&str, u32),
    comments: Vec<MergedComment>,
    mut moves: Moves,
) {
    for steps in moves.values_mut() {
        steps.sort_unstable_by_key(|step| step.span.0);
    }
    let mut ids = BTreeSet::new();
    for mut comment in comments {
        for range in &comment.ranges {
            let (id, start, end) = match moves.get(range.story.as_str()) {
                Some(steps) => moved_range(steps, (range.start, range.end)),
                None => (story, at, at),
            };
            let story = story_ref(txn, id).expect("moved text lies in a live story");
            let start = sticky_index(&story, txn, start, range.start_assoc)
                .expect("moved comment start lies in moved text");
            let end = sticky_index(&story, txn, end, range.end_assoc)
                .expect("moved comment end lies in moved text");
            comment.anchors[range.index] = crate::anchor_value(id, &start, &end);
        }
        let anchors = to_any_array(comment.anchors);
        comment.comment.insert(txn, "anchors", anchors);
        ids.insert(comment.id);
    }
    if !ids.is_empty() {
        crate::comment_references::reconcile(txn, &ids, true);
    }
}

/// Where `[from, to)` ended up, or the nearest moved text when its own went nowhere. A range
/// whose text went to several stories stays in the first of them, as one that opening reads.
fn moved_range(steps: &[StoryMove], (from, to): (u32, u32)) -> (&str, u32, u32) {
    let first = steps.partition_point(|step| step.span.1 <= from);
    let near = &steps[first.min(steps.len() - 1)];
    let place =
        |step: &StoryMove, at: u32| step.at + at.clamp(step.span.0, step.span.1) - step.span.0;
    let covered = (steps[first..].iter())
        .take_while(|step| step.span.0 < to)
        .filter(|step| step.to == near.to);
    let ranges = covered.map(|step| (place(step, from), place(step, to)));
    let (start, end) = ranges
        .reduce(|(low, high), (start, end)| (low.min(start), high.max(end)))
        .unwrap_or_else(|| (place(near, from), place(near, from)));
    (&near.to, start, end)
}

/// What a story holds in and beside the text that becomes a table.
#[derive(Default)]
struct Surroundings {
    /// The ids of the paragraphs in the text.
    paragraphs: HashSet<String>,
    /// Those ids, and the blocks that the paragraphs stand in place of.
    replaced: BTreeSet<String>,
    /// How many tables stand before it.
    ordinal: u32,
    table_before: bool,
    table_after: bool,
}

impl Surroundings {
    fn read<T: ReadTxn>(txn: &T, story: &TextRef, (start, end): (u32, u32)) -> Self {
        let mut found = Self::default();
        let mut at = 0;
        for diff in story.diff(txn, YChange::identity) {
            if at > end {
                break;
            }
            if let Out::YMap(map) = &diff.insert {
                match map_string(map, txn, KIND_KEY).as_deref() {
                    Some("table") if at < start => {
                        found.ordinal += 1;
                        found.table_before = at + 1 == start;
                    }
                    Some("table") => found.table_after = at == end,
                    Some(PILCROW_KIND) if (start..end).contains(&at) => {
                        let id = map_string(map, txn, PARA_ID);
                        found.replaced.extend(id.clone());
                        found.replaced.extend(replaced_ids(txn, map));
                        found.paragraphs.extend(id);
                    }
                    _ => {}
                }
            }
            at += out_len(&diff.insert);
        }
        found
    }
}

impl EditingDoc {
    /// Replaces a table with the text of its cells: a paragraph for each row with `separator`
    /// between the cells, or with the paragraph mark, the paragraphs of every cell. `nested`
    /// also unrolls the tables inside cells, which a separator character always does. Refuses,
    /// before any write, content the text could not keep. Always a plain local edit.
    pub(crate) fn table_to_text(
        &self,
        locator: &TableLocator,
        separator: Separator,
        nested: bool,
    ) -> OpResult<TableReceipt> {
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(&EditCtx::local("", ""));
        let (parent, table, offset) = self.table_to_change(&txn, locator)?;
        let mut unrolling = Unrolling {
            separator,
            nested: nested || separator != Separator::Paragraph,
            emptied: Vec::new(),
            depth: 0,
        };
        let mut paragraphs = unrolling.table(&txn, &table)?;
        let emptied = unrolling.emptied;
        let stories: HashSet<&str> = emptied.iter().map(String::as_str).collect();
        // Also in a nested table that stays whole, which is saved anew in its other place.
        let inside = |id: &str| {
            let mut rest = emptied
                .iter()
                .filter_map(|cell| id.strip_prefix(cell.as_str()));
            rest.any(|rest| rest.is_empty() || rest.starts_with(':'))
        };
        if self.source_table(inside, |table| table.revisions) {
            return Err(refused("pending-revisions"));
        }
        let table_id = emptied.first().and_then(|cell| cell.rsplit_once(":r"));
        let table_id = table_id.map(|(table, _)| table.to_owned());
        if holds_raw_marks(&txn, |story, _| stories.contains(story))
            || self.source_holds_more(inside)
            || field_spans(&txn, &parent, &table_id.iter().cloned().collect())
        {
            return Err(refused("unsupported-content"));
        }
        let offsets = emptied.iter().map(|story| (story.clone(), 0)).collect();
        let comments = merged_comments(&txn, &offsets)?;
        let mut replaced = replaced_blocks(&txn, &table);
        replaced.extend(table_id.map(Any::from));
        let replaced = to_any_array(replaced);
        // The ends say where the whole text stands.
        let last = paragraphs.len().saturating_sub(1);
        for at in BTreeSet::from([0, last]) {
            if let Some(paragraph) = paragraphs.get_mut(at)
                && let StoryInsert::Embed(entries) = &mut paragraph.mark.chunk.insert
            {
                entries.push((REPLACED_BLOCKS.to_owned(), replaced.clone()));
            }
        }

        let len = parent.len(&txn);
        let mut ids = IdAllocator::new(self, &txn);
        let mut moves = Moves::new();
        let to = (locator.story.as_str(), offset);
        let new_para_ids = self.place(&mut txn, &mut ids, to, paragraphs, &mut moves);
        let at = offset + parent.len(&txn) - len;
        let around = snapshot_range(&parent, &txn, at.saturating_sub(1), at + 2);
        remove_units(&mut txn, &parent, at, 1, &around, After::Changed);
        move_comments(&mut txn, to, comments, moves);
        let mut deleted = Vec::new();
        for story in &emptied {
            remove_story_exact(&mut txn, story, &mut deleted);
        }
        receipt(locator.clone(), None, Vec::new(), deleted, new_para_ids)
    }

    /// Whether the source of the cells `of` holds content they do not: XML between their
    /// paragraphs, bookmarks between the cells, or anything in a cell that a vertical merge hides.
    fn source_holds_more(&self, of: impl Fn(&str) -> bool) -> bool {
        let raw = self.source_metadata().is_some_and(|source| {
            let blocks = &source.read().provenance.raw_blocks;
            blocks.keys().any(|story| of(story))
        });
        raw || self.source_table(of, |table| {
            let mut cells = table.rows.iter().flat_map(|row| &row.cells);
            table.bookmarks
                || cells.any(|cell| cell.story.is_none() && (cell.content || cell.hides))
        })
    }

    /// Whether `holds` for the source of a table that has one of the cell stories `of`.
    fn source_table(
        &self,
        of: impl Fn(&str) -> bool,
        holds: impl Fn(&TableLayout) -> bool,
    ) -> bool {
        self.source_metadata().is_some_and(|source| {
            source.read().provenance.tables.values().any(|table| {
                let mut cells = table.rows.iter().flat_map(|row| &row.cells);
                cells.any(|cell| cell.story.as_deref().is_some_and(&of)) && holds(table)
            })
        })
    }

    /// Replaces the paragraphs whose marks stand at `first..=last` with a table: a row for each,
    /// a cell for each stretch between separators, or with the paragraph mark as separator, a
    /// cell for each paragraph. `columns` fixes the column count, longer rows going on in the
    /// next; without it the longest row sets it. Refuses, before any write, content that a cell
    /// could not keep. Always a plain local edit.
    pub(crate) fn text_to_table(
        &self,
        story_id: &str,
        (first, last): (u32, u32),
        separator: Separator,
        columns: Option<usize>,
    ) -> OpResult<TableReceipt> {
        self.refuse_cell_write(story_id)?;
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(&EditCtx::local("", ""));
        if crate::policy::content_locked_around(self, &txn, story_id) {
            return Err(OpError::LockedSdt);
        }
        let story = story_ref(&txn, story_id)?;
        let (start, end) = (past_leading_blocks(&story, &txn, first), last + 1);
        let around = Surroundings::read(&txn, &story, (start, end));
        let paragraphs = read_paragraphs(&txn, story_id, &story, (start, end), |_| {
            Err(refused("table-in-selection"))
        })?;
        if paragraphs.iter().any(Paragraph::has_pending_mark) {
            return Err(refused("pending-revisions"));
        }
        if paragraphs.is_empty()
            || (paragraphs.iter())
                .any(|paragraph| paragraph.ends_section() || paragraph.content.iter().any(is_block))
            || holds_raw_marks(&txn, |story, at| {
                story == story_id && at.is_none_or(|at| (start..=last).contains(&at))
            })
            || field_spans(&txn, &story, &around.paragraphs)
        {
            return Err(refused("unsupported-content"));
        }
        self.refuse_raw_between(&txn, (story_id, &story), (start, last))?;
        let (lines, widest) = match separator {
            Separator::Paragraph => (vec![paragraphs], 1),
            Separator::Character(separator) => {
                let source = self.source_metadata();
                let source = source.as_deref();
                let lists = Lists {
                    styles: source.map(|source| source.story_styles(story_id)),
                    state: list_definitions::effective_list_state(source, &txn),
                };
                let lines = (paragraphs.into_iter())
                    .map(|line| line.split(separator, &lists))
                    .collect::<OpResult<Vec<Vec<Paragraph>>>>()?;
                let widest = lines.iter().map(Vec::len).max().unwrap_or(1);
                (lines, widest)
            }
        };
        let columns = columns.unwrap_or(widest);
        if !(1..=MAX_COLUMNS).contains(&columns) {
            return Err(refused("table-too-large"));
        }
        let rows: usize = lines.iter().map(|line| line.len().div_ceil(columns)).sum();
        if rows > MAX_FRAGMENT_ROWS || rows * columns > MAX_FRAGMENT_CELLS {
            return Err(refused("table-too-large"));
        }
        let len = story.len(&txn);
        let mut comments = merged_comments(&txn, &HashMap::from([(story_id.to_owned(), 0)]))?;
        comments.retain_mut(|comment| {
            let touched = |range: &MergedCommentRange| range.start <= end && range.end >= start;
            comment.ranges.retain(touched);
            !comment.ranges.is_empty()
        });

        let mut used = story_ids(&txn);
        let slot = fresh_table_slot(&used, story_id, around.ordinal as usize);
        let base = format!("{story_id}:t{slot}");
        let data = self.blank_table(&mut used, &base, (rows, columns), None)?;
        let mut ids = IdAllocator::new(self, &txn);
        let mut new_para_ids = Vec::new();
        // A paragraph keeps the new table apart from a table beside it, and closes the story.
        let blank_after = around.table_after || end == len;
        let source: Arc<str> = Arc::from(story_id);
        let mut unmoved = Moves::new();
        if blank_after {
            let blank = vec![Paragraph::blank()];
            new_para_ids.extend(self.place(
                &mut txn,
                &mut ids,
                (story_id, end),
                blank,
                &mut unmoved,
            ));
        }
        let mut at = start;
        if around.table_before {
            let blank = vec![Paragraph::blank()];
            new_para_ids.extend(self.place(
                &mut txn,
                &mut ids,
                (story_id, at),
                blank,
                &mut unmoved,
            ));
            at += 1;
        }
        let mut moves = Moves::new();
        let mut table_rows = data.rows.iter();
        for line in lines {
            let mut line = line.into_iter().peekable();
            while line.peek().is_some() {
                let row = table_rows.next().expect("a row for each stretch of cells");
                for cell in &row.cells {
                    let Some(paragraph) = line.next() else {
                        let id = create_cell_story(self, &mut txn, &mut ids, &cell.story)?;
                        new_para_ids.push(id);
                        continue;
                    };
                    let stories = txn
                        .get_map(STORIES)
                        .expect("stories root is declared by EditingDoc::new");
                    crate::insert_story(&mut txn, &stories, cell.story.as_str());
                    let to = (cell.story.as_str(), 0);
                    let placed = self.place(&mut txn, &mut ids, to, vec![paragraph], &mut moves);
                    new_para_ids.extend(placed);
                }
            }
        }
        let table = insert_table_embed(&mut txn, &story, at, &data);
        let replaced = around.replaced.into_iter().map(Any::from).collect();
        table.insert(&mut txn, REPLACED_BLOCKS, to_any_array(replaced));
        let left = at + 1;
        let chunks = snapshot_range(&story, &txn, at, left + end - start + 1);
        remove_units(&mut txn, &story, left, end - start, &chunks, After::Changed);
        // Comments reaching past the converted text keep that part.
        let kept = [((0, start), 0), ((end, len), left + u32::from(blank_after))];
        let kept = kept.into_iter().filter(|((from, to), _)| from < to);
        moves
            .entry(source.clone())
            .or_default()
            .extend(kept.map(|(span, at)| StoryMove {
                span,
                to: source.clone(),
                at,
            }));
        move_comments(&mut txn, (story_id, at), comments, moves);
        let created = data.rows.iter().flat_map(|row| &row.cells);
        receipt(
            TableLocator::new(story_id, around.ordinal),
            Some(&data),
            created.map(|cell| cell.story.clone()).collect(),
            Vec::new(),
            new_para_ids,
        )
    }

    /// Refuses raw XML of the file, such as where a bookmark starts or ends, between the paragraphs
    /// at `first..=last`: a save could only put it beside their table. It stands before the next
    /// block of the file that is still there.
    fn refuse_raw_between<T: ReadTxn>(
        &self,
        txn: &T,
        (story_id, story): (&str, &TextRef),
        (first, last): (u32, u32),
    ) -> OpResult<()> {
        let Some(source) = self.source_metadata() else {
            return Ok(());
        };
        let provenance = &source.read().provenance;
        let order = provenance.block_order.get(story_id);
        let (Some(order), Some(raw)) = (order, provenance.raw_blocks.get(story_id)) else {
            return Ok(());
        };
        let mut places = HashMap::new();
        let mut at = 0;
        for diff in story.diff(txn, YChange::identity) {
            if let Out::YMap(map) = &diff.insert {
                let id = map_string(map, txn, PARA_ID);
                for id in id.into_iter().chain(replaced_ids(txn, map)) {
                    places.entry(id).or_insert(at);
                }
            }
            at += out_len(&diff.insert);
        }
        // Blocks stand at their marks, so what comes before the first paragraph's is not between.
        let inside =
            |at: u32| places.values().any(|&mark| first <= mark && mark < at) && at <= last;
        let mut raw = raw.iter().rev();
        let mut next = None;
        for block in order.iter().rev() {
            if let Some(id) = block {
                next = places.get(id).copied().or(next);
                continue;
            }
            let name = raw.next().map_or("", String::as_str);
            if next.is_some_and(inside) {
                return Err(refused(match name {
                    "w:bookmarkStart" | "w:bookmarkEnd" => "bookmark-in-selection",
                    _ => "unsupported-content",
                }));
            }
        }
        Ok(())
    }

    /// Writes `paragraphs` at `at` of `story` under new ids, which it returns, and notes where
    /// the units went. The last goes in first, so that yrs never walks over text already written.
    fn place(
        &self,
        txn: &mut TransactionMut<'_>,
        ids: &mut IdAllocator,
        (story_id, at): (&str, u32),
        paragraphs: Vec<Paragraph>,
        moves: &mut Moves,
    ) -> Vec<String> {
        let story = &story_ref(txn, story_id).expect("text goes to a live story");
        let to: Arc<str> = Arc::from(story_id);
        let new_ids: Vec<String> = (paragraphs.iter())
            .map(|_| ids.session_key(self, txn))
            .collect();
        let mut end = at + paragraphs.iter().map(Paragraph::len).sum::<u32>();
        let mut note = |from: Option<Origin>, at: u32, len: u32| {
            if let Some(from) = from {
                moves.entry(from.story).or_default().push(StoryMove {
                    span: (from.at, from.at + len),
                    to: to.clone(),
                    at,
                });
            }
        };
        for (paragraph, id) in paragraphs.into_iter().zip(&new_ids).rev() {
            let start = end - paragraph.len();
            let mut written = 0;
            for piece in paragraph.content {
                let len = insert_chunk(txn, story, at + written, &piece.chunk);
                note(piece.from, start + written, len);
                written += len;
            }
            let attrs: Attrs = paragraph.mark.chunk.attrs;
            let mark =
                story.insert_embed_with_attributes(txn, at + written, MapPrelim::default(), attrs);
            mark.insert(txn, KIND_KEY, PILCROW_KIND);
            mark.insert(txn, PARA_ID, id.as_str());
            if let StoryInsert::Embed(entries) = paragraph.mark.chunk.insert {
                for (key, value) in entries {
                    mark.insert(txn, key, value);
                }
            }
            if !paragraph.bookmarks.is_empty() {
                let bookmarks = paragraph.bookmarks.into_iter();
                let bookmarks = bookmarks.map(|entry| Any::Map(Arc::new(entry))).collect();
                mark.insert(txn, BOOKMARKS, Any::Array(bookmarks));
            }
            ids.bind(txn, &mark, id, ParagraphIdOrigin::Authored);
            note(paragraph.mark.from, start + written, 1);
            end = start;
        }
        new_ids
    }
}

#[cfg(test)]
mod tests {
    use super::Separator;
    use crate::op::OpResult;
    use crate::seed::fixture::Package;
    use crate::{
        CellLoc, EditCtx, EditingDoc, SegmentContent, StoryRange, TableLocator, TableReceipt,
    };
    use serde_json::Value;
    use yrs::Any;

    fn doc(body: &str) -> EditingDoc {
        let doc = EditingDoc::new(77);
        crate::seed_from_docx(&doc, &Package::new(body).bytes()).unwrap();
        doc
    }

    /// The story as text, `¶` for a mark and `[a|b/c]` for a table of two rows.
    fn text(doc: &EditingDoc, story: &str) -> String {
        let mut tables = 0;
        let segments = doc.story_segments(story).unwrap().into_iter();
        let parts = segments.map(|segment| match segment.content {
            SegmentContent::Text(text) => text,
            SegmentContent::Pilcrow(_) => "¶".to_owned(),
            SegmentContent::OtherEmbed { kind, .. } if kind == "table" => {
                let table = TableLocator::new(story, tables);
                tables += 1;
                let payload = doc.table_payload(&table).unwrap();
                let rows = serde_json::to_value(&payload["rows"]).unwrap();
                let rows = rows.as_array().unwrap().iter().map(|row| {
                    let cells = row["cells"].as_array().unwrap().iter();
                    let cells = cells.map(|cell| text(doc, cell["story"].as_str().unwrap()));
                    cells.collect::<Vec<_>>().join("|")
                });
                format!("[{}]", rows.collect::<Vec<_>>().join("/"))
            }
            SegmentContent::OtherEmbed { kind, .. } => format!("<{kind}>"),
        });
        parts.collect()
    }

    fn p(text: &str) -> String {
        format!(r#"<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#)
    }

    fn tc(merge: &str, content: &str) -> String {
        format!("<w:tc><w:tcPr>{merge}</w:tcPr>{content}</w:tc>")
    }

    fn tbl(rows: &[String]) -> String {
        let rows = rows.iter().map(|row| format!("<w:tr>{row}</w:tr>"));
        let rows: String = rows.collect();
        format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{rows}</w:tbl>"#
        )
    }

    fn block_control(text: &str) -> String {
        let content = p(text);
        format!("<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>")
    }

    fn convert(doc: &EditingDoc, separator: &str, nested: bool) -> OpResult<TableReceipt> {
        let separator = Separator::parse(separator).unwrap();
        doc.table_to_text(&TableLocator::new("body", 0), separator, nested)
    }

    /// Asserts that converting with `separator` is refused for `reason` and writes nothing.
    fn refuses(doc: &EditingDoc, separator: &str, reason: &str) {
        let before = doc.encode_state_as_update_v1();
        let error = convert(doc, separator, true).unwrap_err().to_string();
        assert_eq!(error, format!("table conversion refused: {reason}"));
        assert!(
            doc.encode_state_as_update_v1() == before,
            "a refused conversion wrote to the document"
        );
    }

    #[test]
    fn separators_are_a_paragraph_a_tab_or_one_character() {
        assert_eq!(Separator::parse("paragraph"), Some(Separator::Paragraph));
        assert_eq!(Separator::parse("tab"), Some(Separator::Character('\t')));
        assert_eq!(Separator::parse(";"), Some(Separator::Character(';')));
        for name in ["", ";;", "\n", "\u{0}", "\u{fffe}", "\u{ffff}"] {
            assert_eq!(Separator::parse(name), None);
        }
    }

    #[test]
    fn a_table_becomes_a_paragraph_per_row_with_the_separator_between_cells() {
        let merge = r#"<w:vMerge w:val="restart"/>"#;
        let two = p("b1") + &p("b2");
        let table = tbl(&[
            tc(merge, &p("a")) + &tc("", &two),
            tc("<w:vMerge/>", "<w:p/>") + &tc("", &p("c")),
            tc(r#"<w:gridSpan w:val="2"/>"#, &p("wide")),
        ]);
        let body = p("Before") + &table + &p("After");
        for (separator, expected) in [
            (";", "Before¶a;b1¶b2¶;c¶wide¶After¶"),
            ("tab", "Before¶a\tb1¶b2¶\tc¶wide¶After¶"),
            ("paragraph", "Before¶a¶b1¶b2¶¶c¶wide¶After¶"),
        ] {
            let doc = doc(&body);
            let receipt = convert(&doc, separator, true).unwrap();
            assert_eq!(text(&doc, "body"), expected);
            let ids = doc.paragraphs("body").unwrap();
            let ids: Vec<_> = ids.into_iter().map(|paragraph| paragraph.para_id).collect();
            assert_eq!(receipt.new_para_ids, ids[1..ids.len() - 1]);
        }
    }

    #[test]
    fn a_nested_table_is_unrolled_or_kept_whole() {
        let inner = tbl(&[tc("", &p("x")) + &tc("", &p("y"))]);
        let body = tbl(&[tc("", &p("a")) + &tc("", &(inner + &p("z")))]) + &p("End");
        for (separator, nested, expected) in [
            ("paragraph", false, "a¶[x¶|y¶]z¶End¶"),
            ("paragraph", true, "a¶x¶y¶z¶End¶"),
            (",", false, "a,x,y¶z¶End¶"),
        ] {
            let doc = doc(&body);
            convert(&doc, separator, nested).unwrap();
            assert_eq!(text(&doc, "body"), expected);
        }
    }

    #[test]
    fn formatting_bookmarks_and_comments_follow_their_text() {
        let bold = r#"<w:p><w:bookmarkStart w:id="1" w:name="total"/><w:r><w:rPr><w:b/></w:rPr><w:t>12</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
        let table = tbl(&[tc("", &p("name")) + &tc("", bold)]);
        let doc = doc(&(p("Before") + &table + &p("End")));
        let story = |column| format!("body:t0:r0c{column}");
        let ranges = [(0, 2, 4), (1, 0, 1), (1, 1, 2)]
            .map(|(column, start, end)| StoryRange::new(story(column), start, end));
        let comment = doc
            .add_comment(&ranges, "Ada", "2026-10-21", Any::from("note"))
            .unwrap();
        convert(&doc, ";", true).unwrap();
        assert_eq!(text(&doc, "body"), "Before¶name;12¶End¶");
        let anchors = doc.resolve_comment(&comment).unwrap().into_iter();
        let anchors: Vec<_> = anchors
            .map(|anchor| (anchor.story, anchor.start, anchor.end))
            .collect();
        let at = |start, end| ("body".to_owned(), start, end);
        assert_eq!(anchors, [at(9, 11), at(12, 13), at(13, 14)]);

        let segments = doc.story_segments("body").unwrap();
        let marks = segments
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::Pilcrow(properties) => properties.values.get("bookmarks"),
                _ => None,
            });
        let marks: Vec<_> = marks
            .map(|mark| serde_json::to_value(mark).unwrap())
            .collect();
        let offsets = |mark: &Value| [0, 1].map(|at| mark[at]["offset"].as_u64());
        assert_eq!(
            marks.iter().map(offsets).collect::<Vec<_>>(),
            [[Some(5), Some(7)]]
        );
        let bold = segments
            .iter()
            .filter(|segment| segment.attributes.get("bold") == Some(&Any::Bool(true)));
        let bold = bold.filter_map(|segment| match &segment.content {
            SegmentContent::Text(text) => Some(text.as_str()),
            _ => None,
        });
        assert_eq!(bold.collect::<String>(), "12");
    }

    #[test]
    fn a_separator_stands_outside_the_result_of_a_field_beside_it() {
        let char = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let field = format!(
            "<w:p>{}<w:r><w:instrText> REF total </w:instrText></w:r>{}<w:r><w:rPr><w:b/></w:rPr><w:t>12</w:t></w:r>{}</w:p>",
            char("begin"),
            char("separate"),
            char("end")
        );
        for cells in [
            tc("", "<w:p/>") + &tc("", &field),
            tc("", &field) + &tc("", "<w:p/>"),
        ] {
            let doc = doc(&(tbl(&[cells]) + &p("End")));
            convert(&doc, ";", true).unwrap();
            let segments = doc.story_segments("body").unwrap();
            let separator = segments.iter().find(
                |segment| matches!(&segment.content, SegmentContent::Text(text) if text == ";"),
            );
            assert!(!separator.unwrap().attributes.contains_key("fieldResult"));
        }
    }

    #[test]
    fn a_conversion_removes_its_own_table_after_a_content_control() {
        let cells = |first: &str| tbl(&[tc("", first) + &tc("", &p("x"))]);
        let body = cells(&(block_control("in") + &p("after"))) + &p("Mid") + &p("End");
        let later = body.clone() + &tbl(&[tc("", &p("KEEP")) + &tc("", &p("ME"))]) + &p("Last");
        for (body, expected) in [
            (body, "<blockSdt>after¶x¶Mid¶End¶"),
            (later, "<blockSdt>after¶x¶Mid¶End¶[KEEP¶|ME¶]Last¶"),
        ] {
            let doc = doc(&body);
            convert(&doc, "paragraph", true).unwrap();
            assert_eq!(text(&doc, "body"), expected);
        }
    }

    #[test]
    fn a_list_item_only_a_paragraph_separator_keeps_is_refused() {
        let item = |text: &str| {
            format!(
                r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
            )
        };
        let first = doc(&(tbl(&[tc("", &item("a")) + &tc("", &p("b"))]) + &p("End")));
        convert(&first, ";", true).unwrap();
        assert_eq!(text(&first, "body"), "a;b¶End¶");
        let second = doc(&(tbl(&[tc("", &p("a")) + &tc("", &item("b"))]) + &p("End")));
        refuses(&second, ";", "list-item");
        convert(&second, "paragraph", true).unwrap();
        let segments = second.story_segments("body").unwrap().into_iter();
        let numbered = segments.filter(|segment| {
            matches!(&segment.content, SegmentContent::Pilcrow(properties)
                if matches!(properties.values.get("numPr"), Some(Any::Map(_))))
        });
        assert_eq!(numbered.count(), 1);
    }

    #[test]
    fn content_the_text_cannot_keep_is_refused_before_any_change() {
        let inner = tbl(&[tc("", &p("x")) + &tc("", &p("y"))]);
        let section = r#"<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>s</w:t></w:r></w:p>"#;
        let raw = r#"<x:block xmlns:x="urn:x"/>"#;
        for cell in [
            block_control("in"),
            p("first") + &block_control("in"),
            block_control("in") + &inner + &p("z"),
            section.to_owned(),
            raw.to_owned() + &p("z"),
        ] {
            let row = tc("", &p("b")) + &tc("", &p("y"));
            for cells in [
                tc("", &cell) + &tc("", &p("x")),
                tc("", &p("x")) + &tc("", &cell),
            ] {
                let doc = doc(&(tbl(&[cells, row.clone()]) + &p("End")));
                refuses(&doc, "paragraph", "unsupported-content");
                refuses(&doc, ";", "unsupported-content");
            }
        }
        for hidden in [
            "<w:r><w:t>hidden</w:t></w:r>",
            r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#,
            r#"<w:bookmarkStart w:id="4" w:name="b"/><w:bookmarkEnd w:id="4"/>"#,
        ] {
            let hidden = tbl(&[
                tc(r#"<w:vMerge w:val="restart"/>"#, &p("a")) + &tc("", &p("b")),
                tc("<w:vMerge/>", &format!("<w:p>{hidden}</w:p>")) + &tc("", &p("c")),
            ]);
            let doc = doc(&(hidden + &p("End")));
            refuses(&doc, ";", "unsupported-content");
            refuses(&doc, "paragraph", "unsupported-content");
        }
        let marks = [
            r#"<w:bookmarkStart w:id="1" w:name="x"/>"#,
            r#"<w:bookmarkEnd w:id="1"/>"#,
        ];
        let row = tc("", &p("a")) + &tc("", &p("b"));
        let cells = format!("{}{}{}", marks[0], tc("", &p("a")), marks[1]);
        for table in [
            tbl(&[cells + &tc("", &p("b"))]),
            tbl(&[row.clone(), row]).replacen("<w:tr>", &(marks.concat() + "<w:tr>"), 1),
        ] {
            refuses(&doc(&(table + &p("End"))), ";", "unsupported-content");
        }
    }

    #[test]
    fn what_only_the_file_holds_of_a_nested_table_is_refused_also_when_it_stays_whole() {
        let marks = [
            r#"<w:bookmarkStart w:id="1" w:name="x"/>"#,
            r#"<w:bookmarkEnd w:id="1"/>"#,
        ];
        let merged = |hidden: &str| {
            tbl(&[
                tc(r#"<w:vMerge w:val="restart"/>"#, &p("a")) + &tc("", &p("b")),
                tc("<w:vMerge/>", hidden) + &tc("", &p("c")),
            ])
        };
        let within = |table: &str| tbl(&[tc("", &p("o")) + &tc("", &(table.to_owned() + &p("z")))]);
        let bookmark = format!("<w:p>{}</w:p>", marks.concat());
        let row = tc("", &p("a")) + &tc("", &p("b"));
        for nested in [
            merged(&p("hidden")),
            merged(&bookmark),
            within(&merged(&p("hidden"))),
            tbl(&[row.clone(), row.clone()]).replacen("<w:tr>", &(marks.concat() + "<w:tr>"), 1),
            tbl(&[tc("", &(p("a") + &marks.concat() + &p("b")))]),
        ] {
            let body = within(&nested) + &p("End");
            for nested in [false, true] {
                let doc = doc(&body);
                let before = text(&doc, "body");
                let error = convert(&doc, "paragraph", nested).unwrap_err().to_string();
                assert!(error.ends_with("unsupported-content"), "{error}: {body}");
                assert_eq!(text(&doc, "body"), before);
            }
        }
        let kept = doc(&(within(&merged("<w:p/>")) + &p("End")));
        convert(&kept, "paragraph", false).unwrap();
        assert_eq!(text(&kept, "body"), "o¶[a¶|b¶/c¶]z¶End¶");
    }

    #[test]
    fn a_pending_row_is_refused() {
        let doc = doc(&(tbl(&[tc("", &p("a")) + &tc("", &p("b"))]) + &p("End")));
        let ctx = EditCtx::local("Ada", "2026-07-14T10:00:00Z").suggesting();
        doc.insert_row(&ctx, &CellLoc::new("body", 0, 0, 0), true)
            .unwrap();
        refuses(&doc, "paragraph", "pending-revisions");
    }

    #[test]
    fn a_pending_property_change_is_refused() {
        let by = r#"w:id="9" w:author="Ada" w:date="2026-07-14T10:00:00Z""#;
        let cell = format!("<w:tcPrChange {by}><w:tcPr><w:noWrap/></w:tcPr></w:tcPrChange>");
        let row = format!(
            "<w:trPr><w:trPrChange {by}><w:trPr><w:cantSplit/></w:trPr></w:trPrChange></w:trPr>"
        );
        let table = format!(
            r#"<w:tblPr><w:tblPrChange {by}><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange></w:tblPr>"#
        );
        let plain = tbl(&[tc("", &p("a")) + &tc("", &p("b"))]);
        let grid = r#"<w:tblGridChange w:id="9"><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid></w:tblGridChange></w:tblGrid>"#;
        let exceptions = format!(
            "<w:tblPrEx><w:tblPrExChange {by}><w:tblPrEx><w:jc w:val=\"center\"/></w:tblPrEx></w:tblPrExChange></w:tblPrEx>"
        );
        let hidden = tbl(&[
            tc(r#"<w:vMerge w:val="restart"/>"#, &p("a")) + &tc("", &p("b")),
            tc(&format!("<w:vMerge/>{cell}"), "<w:p/>") + &tc("", &p("c")),
        ]);
        let nested = plain.replace("</w:tblGrid>", grid) + &p("z");
        let nested = tbl(&[tc("", &nested) + &tc("", &p("b"))]);
        let kept = doc(&(nested.clone() + &p("End")));
        let error = convert(&kept, "paragraph", false).unwrap_err().to_string();
        assert!(error.ends_with("pending-revisions"), "{error}");
        for changed in [
            plain.replace("</w:tblGrid>", grid),
            plain.replace("<w:tr>", &format!("<w:tr>{exceptions}")),
            nested.clone(),
            hidden,
            tbl(&[tc(&cell, &p("a")) + &tc("", &p("b"))]),
            plain.replace("<w:tr>", &format!("<w:tr>{row}")),
            plain.replace("<w:tblGrid>", &format!("{table}<w:tblGrid>")),
        ] {
            let doc = doc(&(changed + &p("End")));
            refuses(&doc, "paragraph", "pending-revisions");
            refuses(&doc, ";", "pending-revisions");
        }
    }

    #[test]
    fn one_undo_brings_the_table_back() {
        let doc = doc(&(tbl(&[tc("", &p("a")) + &tc("", &p("b"))]) + &p("End")));
        let mut history = doc.undo_manager();
        convert(&doc, ";", true).unwrap();
        assert!(history.undo());
        assert_eq!(text(&doc, "body"), "[a¶|b¶]End¶");
        assert!(history.redo());
        assert_eq!(text(&doc, "body"), "a;b¶End¶");
    }

    /// Converts the body paragraphs `first..=last`.
    fn to_table(
        doc: &EditingDoc,
        (first, last): (usize, usize),
        separator: &str,
        columns: Option<usize>,
    ) -> OpResult<TableReceipt> {
        let index = doc.paragraph_index("body").unwrap();
        let ids = doc.paragraphs("body").unwrap();
        let start = index.para_span(&ids[first].para_id).unwrap().0;
        let end = index.para_span(&ids[last].para_id).unwrap().1;
        let separator = Separator::parse(separator).unwrap();
        doc.text_to_table("body", (start, end), separator, columns)
    }

    #[test]
    fn paragraphs_become_rows_and_uneven_ones_get_empty_cells() {
        let body = p("Before") + &p("a;b;c") + &p("d") + &p("After");
        for (range, separator, columns, expected) in [
            ((1, 2), ";", None, "Before¶[a¶|b¶|c¶/d¶|¶|¶]After¶"),
            ((1, 2), ";", Some(2), "Before¶[a¶|b¶/c¶|¶/d¶|¶]After¶"),
            ((0, 2), "paragraph", None, "[Before¶/a;b;c¶/d¶]After¶"),
            ((0, 2), "paragraph", Some(2), "[Before¶|a;b;c¶/d¶|¶]After¶"),
        ] {
            let doc = doc(&body);
            let mut history = doc.undo_manager();
            let before = text(&doc, "body");
            let receipt = to_table(&doc, range, separator, columns).unwrap();
            assert_eq!(text(&doc, "body"), expected);
            assert_eq!(receipt.table, TableLocator::new("body", 0));
            assert!(history.undo());
            assert_eq!(text(&doc, "body"), before);
            assert!(history.redo());
            assert_eq!(text(&doc, "body"), expected);
        }
    }

    #[test]
    fn a_paragraph_keeps_the_new_table_from_the_end_and_from_its_neighbours() {
        let table = tbl(&[tc("", &p("x")) + &tc("", &p("y"))]);
        let last = doc(&(table.clone() + &p("a;b")));
        to_table(&last, (0, 0), ";", None).unwrap();
        assert_eq!(text(&last, "body"), "[x¶|y¶]¶[a¶|b¶]¶");
        let between = doc(&(table.clone() + &p("a;b") + &table + &p("End")));
        to_table(&between, (0, 0), ";", None).unwrap();
        assert_eq!(text(&between, "body"), "[x¶|y¶]¶[a¶|b¶]¶[x¶|y¶]End¶");
    }

    #[test]
    fn formatting_bookmarks_and_comments_go_to_their_cells() {
        let body = concat!(
            r#"<w:p><w:r><w:t>name;</w:t></w:r><w:bookmarkStart w:id="1" w:name="total"/>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>12</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#
        );
        let doc = doc(&(body.to_owned() + &p("After")));
        let comment = |start, end| {
            let range = [StoryRange::new("body", start, end)];
            doc.add_comment(&range, "Ada", "2026-10-21", Any::from("note"))
                .unwrap()
        };
        let [inside, past, beside] = [comment(2, 7), comment(6, 10), comment(9, 11)];
        let anchors = |comment: &str| -> Vec<(String, u32, u32)> {
            let anchors = doc.resolve_comment(comment).unwrap().into_iter();
            anchors
                .map(|anchor| (anchor.story, anchor.start, anchor.end))
                .collect()
        };
        let receipt = to_table(&doc, (0, 0), ";", None).unwrap();
        let [name, total] = receipt.created_story_ids.as_slice() else {
            panic!("two cells");
        };
        let (name, total, body) = (name.clone(), total.clone(), "body".to_owned());
        assert_eq!(anchors(&inside), [(name.clone(), 2, 4)]);
        assert_eq!(anchors(&past), [(total.clone(), 1, 3)]);
        assert_eq!(anchors(&beside), [(body, 2, 4)]);

        let marks = |story: &str| {
            let segments = doc.story_segments(story).unwrap().into_iter();
            let mut marks = segments.filter_map(|segment| match segment.content {
                SegmentContent::Pilcrow(properties) => properties.values.get("bookmarks").cloned(),
                _ => None,
            });
            marks.next().map(|marks| {
                let marks = serde_json::to_value(marks).unwrap();
                [0, 1].map(|at| marks[at]["offset"].as_u64())
            })
        };
        assert_eq!(
            [marks(&name), marks(&total)],
            [None, Some([Some(0), Some(2)])]
        );
        let cell = doc.story_segments(&total).unwrap();
        assert_eq!(cell[0].attributes.get("bold"), Some(&Any::Bool(true)));
    }

    #[test]
    fn content_a_cell_cannot_keep_is_refused_before_any_change() {
        let table = tbl(&[tc("", &p("a")) + &tc("", &p("b"))]);
        let section = r#"<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>s</w:t></w:r></w:p>"#;
        let field = concat!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
        );
        let body = p("a") + &table + &p("b") + section + &block_control("in") + &p("c") + field;
        let doc = doc(&(body + &p("End")));
        for (range, columns, reason) in [
            ((0, 1), None, "table-in-selection"),
            ((2, 2), None, "unsupported-content"),
            ((2, 3), None, "unsupported-content"),
            ((4, 4), None, "unsupported-content"),
            ((5, 5), None, "unsupported-content"),
            ((0, 0), Some(64), "table-too-large"),
        ] {
            let before = doc.encode_state_as_update_v1();
            let error = to_table(&doc, range, ";", columns).unwrap_err();
            assert_eq!(
                error.to_string(),
                format!("table conversion refused: {reason}"),
                "{range:?}"
            );
            assert!(
                doc.encode_state_as_update_v1() == before,
                "a refused conversion wrote to the document"
            );
        }
    }

    #[test]
    fn a_bookmark_that_starts_or_ends_between_the_paragraphs_is_refused() {
        let start = r#"<w:bookmarkStart w:id="4" w:name="b"/>"#;
        let end = r#"<w:bookmarkEnd w:id="4"/>"#;
        let foreign = r#"<x:note xmlns:x="urn:x"/>"#;
        let [a, b, c] = ["a;b", "c;d", "End"].map(p);
        let inline = p("a;b").replace("<w:r>", &format!("{start}<w:r>"));
        let bookmark = Some("bookmark-in-selection");
        for (body, range, reason) in [
            (format!("{start}{a}{end}{b}{c}"), (0, 1), bookmark),
            (format!("{a}{start}{b}{end}{c}"), (0, 1), bookmark),
            (format!("{inline}{end}{b}{c}"), (0, 1), bookmark),
            (
                format!("{a}{foreign}{b}{c}"),
                (0, 1),
                Some("unsupported-content"),
            ),
            (format!("{start}{a}{end}{b}{c}"), (0, 0), None),
            (format!("{a}{start}{b}{end}{c}"), (1, 1), None),
            (format!("{start}{a}{b}{end}{c}"), (0, 1), None),
        ] {
            let doc = doc(&body);
            let before = doc.encode_state_as_update_v1();
            let refused = to_table(&doc, range, ";", None).err();
            let expected = reason.map(|reason| format!("table conversion refused: {reason}"));
            assert_eq!(refused.map(|error| error.to_string()), expected, "{body}");
            assert_eq!(
                doc.encode_state_as_update_v1() == before,
                reason.is_some(),
                "{body}"
            );
        }
    }

    #[test]
    fn a_separator_with_a_pending_change_is_refused() {
        let by = r#"w:id="43" w:author="Ada" w:date="2026-07-14T10:00:00Z""#;
        let run = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let inserted = |text: &str| format!("<w:ins {by}>{}</w:ins>", run(text));
        let reformatted = format!(
            "<w:r><w:rPr><w:b/><w:rPrChange {by}><w:rPr/></w:rPrChange></w:rPr><w:t>;</w:t></w:r>"
        );
        for separator in [inserted(";"), reformatted] {
            let text = run("a") + &separator + &run("b");
            let doc = doc(&(format!("<w:p>{text}</w:p>") + &p("End")));
            let before = doc.encode_state_as_update_v1();
            let error = to_table(&doc, (0, 0), ";", None).unwrap_err();
            assert_eq!(
                error.to_string(),
                "table conversion refused: pending-revisions"
            );
            assert!(doc.encode_state_as_update_v1() == before);
            to_table(&doc, (0, 0), "tab", None).unwrap();
        }
        let doc = doc(&(format!("<w:p>{}{}</w:p>", inserted("a"), run(";b")) + &p("End")));
        to_table(&doc, (0, 0), ";", None).unwrap();
        assert_eq!(text(&doc, "body"), "[a¶|b¶]End¶");
    }

    #[test]
    fn a_field_stays_whole_in_one_cell() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let run = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let field = mark("begin")
            + r#"<w:r><w:instrText xml:space="preserve"> REF Area \h </w:instrText></w:r>"#
            + &mark("separate")
            + &format!(
                r#"<w:hyperlink w:anchor="Area">{}</w:hyperlink>"#,
                run("x;y")
            )
            + &mark("end");
        let body = format!("<w:p>{}{field}{}</w:p>", run("a;"), run(";b"));
        let doc = doc(&(body + &p("End")));
        let receipt = to_table(&doc, (0, 0), ";", None).unwrap();
        let cells = receipt.created_story_ids.iter();
        let cells: Vec<String> = cells.map(|cell| text(&doc, cell)).collect();
        assert_eq!(cells.len(), 3);
        assert!(cells[1].starts_with("x;y"), "{cells:?}");
    }

    #[test]
    fn text_with_a_pending_paragraph_mark_is_refused() {
        let doc = doc(&(p("ab") + &p("End")));
        let ctx = EditCtx::local("Ada", "2026-07-14T10:00:00Z").suggesting();
        doc.split_paragraph(&ctx, crate::Position::new("body", 1), None)
            .unwrap();
        let error = to_table(&doc, (0, 1), ";", None).unwrap_err();
        assert_eq!(
            error.to_string(),
            "table conversion refused: pending-revisions"
        );
    }
}
