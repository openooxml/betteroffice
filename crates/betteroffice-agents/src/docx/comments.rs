use std::collections::HashMap;

use betteroffice_docx::{Error as DocxError, TextPosition, TextRange};
use docx_edit::structured::{
    Anchor as Location, Block, BlockKind, BreakType, CachedResult, ExportOptions, Inline,
    InlineKind, MAX_BLOCKS_LIMIT, MAX_BYTES_LIMIT, RevisionView, StorySelection,
};
use docx_edit::{EditTextView, EditingDoc, Loc, LocRange, ParagraphText};
use serde::Serialize;

use super::reading::{ModelId, limit, session};
use super::{Anchor, DocxAgentDocument};
use crate::comments::{Written, list, quote, threads};
use crate::reading::utf16;
use crate::{CommentList, CommentOptions, CommentReply, Result};

/// What a comment is about.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentPlace {
    /// The words the comment is on. Absent for a comment on a point between two words, when the
    /// words are gone, and where [`DocxAgentDocument::grep`] cannot read, such as in a tracked
    /// table row.
    pub anchor: Option<Anchor>,
    /// Those words, a line for each paragraph. Where `grep` cannot read, a line whose end is
    /// deleted as a suggestion is still one of its own.
    pub quote: String,
    pub quote_truncated: bool,
}

/// The comments as the file and the session have them, with their first range. Its lines are those
/// of the session, before a tracked deletion of a line's end joins two.
pub(super) fn written(doc: &EditingDoc) -> Result<Vec<Written<Option<TextRange>>>> {
    let options = ExportOptions {
        stories: Some(vec![StorySelection::Comments]),
        max_blocks: Some(MAX_BLOCKS_LIMIT),
        max_bytes: Some(MAX_BYTES_LIMIT),
        ..ExportOptions::new(RevisionView::Accepted)
    };
    let content = doc
        .export_structured(&options)
        .map_err(|error| DocxError::Export(error.failure))?
        .content;
    if content.truncated {
        return Err(limit());
    }
    let comments = content.stories.into_iter().filter_map(|story| {
        let comment = story.comment?;
        let range = comment.anchors.into_iter().find_map(|anchor| match anchor {
            Location::Range(range) => Some(range),
            _ => None,
        });
        let mut lines = Vec::new();
        blocks(&story.blocks, &mut lines);
        Some(Written {
            parent: comment.parent_id,
            comment: CommentReply {
                id: comment.id,
                author: comment.author.unwrap_or_default(),
                date: comment.date,
                text: lines.join("\n"),
            },
            resolved: comment.resolved,
            place: range.filter(|range| range.start != range.end),
        })
    });
    Ok(comments.collect())
}

/// A line of a story in the session.
struct Line {
    id: String,
    /// The paragraph of the index it reads in: its own, or that of the next line with one, where a
    /// tracked deletion of its end joins the two.
    read: Option<usize>,
    /// The first line that reads in the same paragraph.
    first: usize,
}

struct Story {
    lines: Vec<Line>,
    at: HashMap<String, usize>,
}

impl Story {
    /// `lines` are the IDs in order, each with its own paragraph of the index if it has one.
    fn new(lines: Vec<(String, Option<usize>)>) -> Self {
        let mut first = 0;
        let mut lines: Vec<Line> = (lines.into_iter().enumerate())
            .map(|(at, (id, read))| {
                let line = Line { id, read, first };
                if read.is_some() {
                    first = at + 1;
                }
                line
            })
            .collect();
        let mut next = None;
        for line in lines.iter_mut().rev() {
            next = line.read.or(next);
            line.read = next;
        }
        let at = lines.iter().enumerate();
        let at = at.map(|(at, line)| (line.id.clone(), at)).collect();
        Self { lines, at }
    }
}

pub(super) struct Lines<'a> {
    doc: &'a EditingDoc,
    ids: &'a ModelId<'a>,
    read: &'a [ParagraphText],
    places: HashMap<(&'a str, &'a str), usize>,
    stories: HashMap<String, Story>,
}

impl<'a> Lines<'a> {
    pub(super) fn new(
        doc: &'a EditingDoc,
        ids: &'a ModelId<'a>,
        read: &'a [ParagraphText],
    ) -> Self {
        let places = read.iter().enumerate();
        let places = places.map(|(at, p)| ((p.story.as_str(), p.para_id.as_str()), at));
        Self {
            doc,
            ids,
            read,
            places: places.collect(),
            stories: HashMap::new(),
        }
    }

    /// The ID of the paragraph of the index that a line reads in, by the ID of the line in the
    /// session.
    pub(super) fn reads_in(&mut self, story: &str, line: &str) -> Option<String> {
        let at = *self.story(story).at.get(line)?;
        self.numbered(story, at)
    }

    /// The same by the place of the line in its story, counted from 0.
    pub(super) fn numbered(&mut self, story: &str, at: usize) -> Option<String> {
        let read = self.story(story).lines.get(at)?.read?;
        Some(self.read[read].para_id.clone())
    }

    fn story(&mut self, name: &str) -> &Story {
        if !self.stories.contains_key(name) {
            let lines = self
                .doc
                .paragraphs(name)
                .unwrap_or_default()
                .into_iter()
                .map(|line| {
                    let id = (self.ids)(name, &line.para_id);
                    let place = self.places.get(&(name, id.as_str())).copied();
                    (line.para_id, place)
                });
            let story = Story::new(lines.collect());
            self.stories.insert(name.to_owned(), story);
        }
        &self.stories[name]
    }

    /// Where a comment stands among the others: those the index cannot read come late.
    fn order(&mut self, range: &TextRange) -> (usize, usize, u32) {
        let story = self.story(&range.story);
        let at = story
            .at
            .get(&range.start.para_id)
            .copied()
            .unwrap_or(usize::MAX);
        let read = story.lines.get(at).and_then(|line| line.read);
        (read.unwrap_or(usize::MAX), at, range.start.offset)
    }

    /// The paragraph of the index that `place` reads in, with the offset there.
    fn shown(&mut self, name: &str, place: &TextPosition) -> Option<(usize, u32)> {
        let story = self.story(name);
        let at = *story.at.get(&place.para_id)?;
        let (shown, first) = (story.lines[at].read?, story.lines[at].first);
        if first == at {
            return Some((shown, place.offset));
        }
        let start = Loc::new(name.to_owned(), story.lines[first].id.clone(), 0);
        let end = Loc::new(name.to_owned(), place.para_id.clone(), 0);
        #[cfg(test)]
        tests::BUILT.set(tests::BUILT.get() + 1);
        let ahead = self
            .doc
            .selection_text(&LocRange { start, end }, EditTextView::Accepted);
        let ahead = ahead.ok()?.selected_text.replace('\n', "");
        // A page number in a link reads otherwise there, and then the offset is not sure.
        let sure = self.read[shown].text.starts_with(&ahead);
        sure.then(|| (shown, utf16(&ahead) as u32 + place.offset))
    }

    /// The range as it reads, and its words. The words alone where the index has no such place.
    fn place(&mut self, id: &str, range: &TextRange) -> (Option<TextRange>, String) {
        let start = self.shown(&range.story, &range.start);
        let end = self.shown(&range.story, &range.end);
        let (Some((first, start)), Some((last, end))) = (start, end) else {
            let range = self.doc.find_comment_range(id).ok();
            let words = range
                .and_then(|range| self.doc.selection_text(&range, EditTextView::Accepted).ok());
            return (
                None,
                words.map_or(String::new(), |words| words.selected_text),
            );
        };
        let position = |at: usize, offset| TextPosition {
            para_id: self.read[at].para_id.clone(),
            offset,
        };
        let range = TextRange {
            story: range.story.clone(),
            start: position(first, start),
            end: position(last, end),
            view: EditTextView::Accepted,
        };
        // All its words, and the ends of its lines, can be deleted as suggestions.
        if range.start == range.end {
            return (None, String::new());
        }
        let words = words(&range, self.read, first, last);
        (Some(range), words)
    }
}

fn blocks(blocks: &[Block], lines: &mut Vec<String>) {
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { paragraph }
            | BlockKind::Heading { paragraph, .. }
            | BlockKind::ListItem { paragraph, .. } => {
                let mut line = String::new();
                inlines(&paragraph.inlines, &mut line);
                lines.push(line);
            }
            BlockKind::Table { table } => {
                let cells = table.rows.iter().flat_map(|row| &row.cells);
                cells.for_each(|cell| self::blocks(&cell.blocks, lines));
            }
            BlockKind::ContentControl { blocks, .. } => self::blocks(blocks, lines),
            _ => {}
        }
    }
}

fn inlines(all: &[Inline], line: &mut String) {
    for inline in all {
        match &inline.content {
            InlineKind::Text { text, .. } | InlineKind::Equation { text, .. } => {
                line.push_str(text)
            }
            InlineKind::Tab => line.push('\t'),
            InlineKind::Break {
                break_type: BreakType::Line,
            } => line.push('\x0b'),
            InlineKind::ContentControl { inlines, .. }
            | InlineKind::Field {
                cached_result: CachedResult::Inline { inlines },
                ..
            } => self::inlines(inlines, line),
            _ => {}
        }
    }
}

/// The bytes of `text` between two UTF-16 offsets.
fn between(text: &str, start: usize, end: usize) -> String {
    let units: Vec<u16> = text.encode_utf16().collect();
    let end = end.min(units.len());
    String::from_utf16_lossy(&units[start.min(end)..end])
}

fn words(range: &TextRange, paragraphs: &[ParagraphText], first: usize, last: usize) -> String {
    let lines = (first..=last).map(|at| {
        let start = if at == first {
            range.start.offset as usize
        } else {
            0
        };
        let end = if at == last {
            range.end.offset as usize
        } else {
            usize::MAX
        };
        between(&paragraphs[at].text, start, end)
    });
    lines.collect::<Vec<_>>().join("\n")
}

impl DocxAgentDocument {
    /// The comments of the document with their replies, in the order in which [`Self::grep`] goes
    /// through the text. Those without a place in it come last.
    pub fn comments(&self, options: &CommentOptions) -> Result<CommentList<CommentPlace>> {
        let mut cache = self.reading();
        let version = cache.version.clone();
        let read = &cache.index(&self.document, None)?.paragraphs;
        session(&self.document, |doc, ids| {
            let mut lines = Lines::new(doc, ids, read);
            let mut found = threads(written(doc)?);
            found.sort_by_cached_key(|thread| {
                let place = thread.place.as_ref().map(|range| lines.order(range));
                (place.is_none(), place)
            });
            let (found, end) = options.page(found)?;
            let placed = found[options.offset..end].iter().map(|thread| {
                let place = thread.place.as_ref();
                let (range, words) = place.map_or((None, String::new()), |range| {
                    lines.place(&thread.id, range)
                });
                let (quote, quote_truncated) = quote(&words)?;
                Ok(thread.placed(CommentPlace {
                    anchor: range.map(Anchor::Range),
                    quote,
                    quote_truncated,
                }))
            });
            list(version.clone(), options.offset, found.len(), placed)
        })
    }
}

#[cfg(test)]
mod tests {
    use std::cell::Cell;

    use crate::{CommentOptions, open_docx};

    thread_local! {
        /// How often a story was built anew to place a comment.
        pub(super) static BUILT: Cell<usize> = const { Cell::new(0) };
    }

    const LINES: usize = 1_000;

    fn joined() -> Vec<u8> {
        let names = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
        let (mut body, mut comments) = (String::new(), String::new());
        for id in 0..LINES {
            let gone = r#"<w:pPr><w:rPr><w:del w:id="9000" w:author="Cleo" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
            let gone = if id + 1 < LINES { gone } else { "" };
            body += &format!(
                r#"<w:p w14:paraId="1D{id:06}">{gone}<w:commentRangeStart w:id="{id}"/><w:r><w:t xml:space="preserve">w{id} </w:t></w:r><w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r></w:p>"#
            );
            comments += &format!(
                r#"<w:comment w:id="{id}" w:author="Ann Lee"><w:p w14:paraId="1E{id:06}"><w:r><w:t>C{id}</w:t></w:r></w:p></w:comment>"#
            );
        }
        let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
        let rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let package = "http://schemas.openxmlformats.org/package/2006";
        let parts = [
            (
                "[Content_Types].xml",
                format!(
                    r#"<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="{word}.comments+xml"/></Types>"#
                ),
            ),
            (
                "_rels/.rels",
                format!(
                    r#"<Relationships xmlns="{package}/relationships"><Relationship Id="r1" Type="{rels}/officeDocument" Target="word/document.xml"/></Relationships>"#
                ),
            ),
            (
                "word/_rels/document.xml.rels",
                format!(
                    r#"<Relationships xmlns="{package}/relationships"><Relationship Id="r1" Type="{rels}/comments" Target="comments.xml"/></Relationships>"#
                ),
            ),
            (
                "word/document.xml",
                format!("<w:document {names}><w:body>{body}<w:sectPr/></w:body></w:document>"),
            ),
            (
                "word/comments.xml",
                format!("<w:comments {names}>{comments}</w:comments>"),
            ),
        ];
        let parts = parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn only_the_comments_of_the_page_cost_a_reading_of_their_line() {
        let document = open_docx(&joined()).unwrap();
        for (offset, limit) in [(0, 1), (LINES - 1, 1), (LINES / 2, 100)] {
            BUILT.set(0);
            let options = CommentOptions {
                offset,
                limit: Some(limit),
                ..Default::default()
            };
            let list = document.comments(&options).unwrap();
            assert_eq!(list.total, LINES);
            for (at, thread) in list.threads.iter().enumerate() {
                let at = offset + at;
                assert_eq!(
                    (thread.text.as_str(), thread.place.quote.as_str()),
                    (&*format!("C{at}"), &*format!("w{at} "))
                );
            }
            assert!(
                !list.threads.is_empty() && BUILT.get() <= 2 * limit,
                "{}",
                BUILT.get()
            );
        }
    }
}
