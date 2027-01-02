//! Turning a table into the text of its cells.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use docx_parse::nesting::MAX_NESTING_CEILING;
use yrs::types::Attrs;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, MapPrelim, MapRef, Out, ReadTxn, StickyIndex, Text, TextRef, TransactionMut};

use super::{
    CellAnchor, MergedComment, StoryChunk, StoryInsert, TR_DEL, TR_INS, TableData, TableLocator,
    TableReceipt, anchors, insert_chunk, merged_comments, read_table, receipt, remove_story_exact,
    story_chunk, to_any_array,
};
use crate::format::{PROTECTED_ATTRS, STRUCTURAL_ATTRS};
use crate::identity::IdAllocator;
use crate::list_definitions::numbered_level;
use crate::op::{OpError, OpResult};
use crate::ops::{After, bookmarks::BOOKMARKS, remove_units, snapshot_range, utf16_len};
use crate::segments::is_block_embed;
use crate::sticky_positions::{sticky_index, sticky_offset};
use crate::structured::source::TableLayout;
use crate::{
    EditCtx, EditingDoc, KIND_KEY, PARA_ID, PILCROW_KIND, PPR_CHANGE, PPR_DEL, PPR_INS,
    ParagraphIdOrigin, RAW_INLINES, insertion_attrs, is_identity_key, map_string, out_len,
    story_ref,
};

/// The blocks that a conversion put this table or paragraph in place of, so that saving knows where
/// a bookmark around them belongs.
const REPLACED_BLOCKS: &str = "replacedBlocks";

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

    /// Appends `next` after `separator`. The mark of `next` goes, so what only it holds is refused.
    fn join(&mut self, separator: char, next: Self) -> OpResult<()> {
        if next.content.first().is_some_and(is_block) {
            return Err(refused("unsupported-content"));
        }
        if is_list_item(&next.mark.chunk) {
            return Err(refused("list-item"));
        }
        if [PPR_INS, PPR_DEL, PPR_CHANGE]
            .iter()
            .any(|key| entry(&next.mark.chunk, key).is_some())
        {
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
        let source: Arc<str> = Arc::from(story_id);
        let mut paragraphs = Vec::new();
        let mut content = Vec::new();
        let mut at = 0;
        for diff in story.diff(txn, YChange::identity) {
            let from = Origin {
                story: source.clone(),
                at,
            };
            at += out_len(&diff.insert);
            if self.nested
                && let Out::YMap(map) = &diff.insert
                && map_string(map, txn, KIND_KEY).as_deref() == Some("table")
            {
                // A block before the table belongs to the paragraph after it.
                if !content.is_empty() {
                    return Err(refused("unsupported-content"));
                }
                if self.depth == MAX_NESTING_CEILING {
                    return Err(refused("unsupported-content"));
                }
                self.depth += 1;
                paragraphs.extend(self.table(txn, map)?);
                self.depth -= 1;
                continue;
            }
            let chunk = story_chunk(diff, txn).map_err(|_| refused("unsupported-content"))?;
            // The field goes on in paragraphs it names by their ids, which are about to change.
            if matches!(entry(&chunk, "fieldSpanBlocks"), Some(Any::Array(ids)) if !ids.is_empty())
            {
                return Err(refused("unsupported-content"));
            }
            let ends = embed_kind(&chunk) == Some(PILCROW_KIND);
            let mut piece = Piece {
                chunk,
                from: Some(from),
            };
            if ends {
                // In the body, a section that a cell cannot start would start.
                if (["sectPr", "_sectionProperties", "sectionBreakType"].iter())
                    .any(|key| entry(&piece.chunk, key).is_some())
                {
                    return Err(refused("unsupported-content"));
                }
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
        // Only a paragraph carries content, so a block that ends the cell has nowhere to go.
        if !content.is_empty() {
            return Err(refused("unsupported-content"));
        }
        if paragraphs.is_empty() {
            paragraphs.push(Paragraph::blank());
        }
        Ok(paragraphs)
    }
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

/// Whether a kept raw mark stands in one of `stories`; moving the text would strand it.
fn holds_raw_marks<T: ReadTxn>(txn: &T, stories: &HashSet<&str>) -> bool {
    let Some(marks) = txn.get_map(RAW_INLINES) else {
        return false;
    };
    marks.iter(txn).any(|(_, value)| {
        let Out::Any(Any::Map(mark)) = value else {
            return false;
        };
        let placed = match mark.get("at") {
            Some(Any::Buffer(at)) => StickyIndex::decode_v1(at)
                .ok()
                .is_none_or(|at| sticky_offset(&at, txn).is_some()),
            _ => true,
        };
        placed
            && matches!(mark.get("story"), Some(Any::String(id)) if stories.contains(id.as_ref()))
    })
}

/// Whether a field of `story` goes on over the table whose first cell is `cell`.
fn field_spans_table<T: ReadTxn>(txn: &T, story: &TextRef, cell: &str) -> bool {
    let Some((table, _)) = cell.rsplit_once(":r") else {
        return false;
    };
    let table = Any::from(table);
    story.diff(txn, YChange::identity).iter().any(|diff| {
        matches!(&diff.insert, Out::YMap(map)
            if matches!(map.get(txn, "fieldSpanBlocks"), Some(Out::Any(Any::Array(ids))) if ids.contains(&table)))
    })
}

/// Units `span` of one story that the conversion puts at `at` of the table's story.
struct StoryMove {
    span: (u32, u32),
    at: u32,
}

/// Where the content of each cell story went, in the order it had there.
type Moves = HashMap<Arc<str>, Vec<StoryMove>>;

/// Anchors `comments`, read with offsets into their own stories, where their text went, or at
/// `at` when their story held none.
fn move_comments(
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    story_id: &str,
    at: u32,
    comments: Vec<MergedComment>,
    moves: &Moves,
) {
    let mut ids = BTreeSet::new();
    for mut comment in comments {
        for range in &comment.ranges {
            let (start, end) = match moves.get(range.story.as_str()) {
                Some(steps) => moved_range(steps, (range.start, range.end)),
                None => (at, at),
            };
            let start = sticky_index(story, txn, start, range.start_assoc)
                .expect("moved comment start lies in moved text");
            let end = sticky_index(story, txn, end, range.end_assoc)
                .expect("moved comment end lies in moved text");
            comment.anchors[range.index] = crate::anchor_value(story_id, &start, &end);
        }
        let anchors = to_any_array(comment.anchors);
        comment.comment.insert(txn, "anchors", anchors);
        ids.insert(comment.id);
    }
    if !ids.is_empty() {
        crate::comment_references::reconcile(txn, &ids, true);
    }
}

/// Where `[from, to)` ended up, or the nearest moved text when its own went nowhere.
fn moved_range(steps: &[StoryMove], (from, to): (u32, u32)) -> (u32, u32) {
    let first = steps.partition_point(|step| step.span.1 <= from);
    let covered = steps[first..].iter().take_while(|step| step.span.0 < to);
    let ranges = covered.map(|step| {
        let place = |at: u32| step.at + at.clamp(step.span.0, step.span.1) - step.span.0;
        (place(from), place(to))
    });
    let joined = ranges.reduce(|(low, high), (start, end)| (low.min(start), high.max(end)));
    joined.unwrap_or_else(|| {
        let near = &steps[first.min(steps.len() - 1)];
        let at = near.at + from.clamp(near.span.0, near.span.1) - near.span.0;
        (at, at)
    })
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
        if holds_raw_marks(&txn, &stories)
            || self.source_holds_more(inside)
            || (emptied.first()).is_some_and(|cell| field_spans_table(&txn, &parent, cell))
        {
            return Err(refused("unsupported-content"));
        }
        let offsets = emptied.iter().map(|story| (story.clone(), 0)).collect();
        let comments = merged_comments(&txn, &offsets)?;
        let mut replaced = replaced_blocks(&txn, &table);
        let id = emptied.first().and_then(|cell| cell.rsplit_once(":r"));
        replaced.extend(id.map(|(table, _)| Any::from(table)));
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
        let (new_para_ids, moves) = self.place(&mut txn, &parent, offset, paragraphs);
        let at = offset + parent.len(&txn) - len;
        let around = snapshot_range(&parent, &txn, at.saturating_sub(1), at + 2);
        remove_units(&mut txn, &parent, at, 1, &around, After::Changed);
        move_comments(&mut txn, &parent, &locator.story, offset, comments, &moves);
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

    /// Writes `paragraphs` at `at` of `story` under new ids, which it returns with where the
    /// units went. The last goes in first, so that yrs never walks over text already written.
    fn place(
        &self,
        txn: &mut TransactionMut<'_>,
        story: &TextRef,
        at: u32,
        paragraphs: Vec<Paragraph>,
    ) -> (Vec<String>, Moves) {
        let mut ids = IdAllocator::new(self, txn);
        let new_ids: Vec<String> = (paragraphs.iter())
            .map(|_| ids.session_key(self, txn))
            .collect();
        let mut end = at + paragraphs.iter().map(Paragraph::len).sum::<u32>();
        let mut moves = Moves::new();
        let mut note = |from: Option<Origin>, at: u32, len: u32| {
            if let Some(from) = from {
                moves.entry(from.story).or_default().push(StoryMove {
                    span: (from.at, from.at + len),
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
        for steps in moves.values_mut() {
            steps.sort_unstable_by_key(|step| step.span.0);
        }
        (new_ids, moves)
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
}
