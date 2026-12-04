use docx_edit::structured::{
    Anchor, Block, BlockKind, DocxStructuredContent, ExportOptions, Inline, InlineKind,
    MAX_BLOCKS_LIMIT, MAX_BYTES_LIMIT, MarkdownOptions, ParagraphData, RevisionView, StoryKind,
    StorySelection, render_docx_markdown,
};
use docx_edit::{
    AllStories, EditFailure, EditFailureCode, EditRefusal, EditTextView, ReadStoriesRequest,
    SearchScope, StoryText, TextPosition, TextRange,
};
use ooxml_edit::{FindQuery, FindResult, Found};
use ooxml_edit::{
    Location, NoDetail, Outline, OutlineEntry, OutlineKind, OutlineOptions, Piece, ReadFormat,
    ReadRange, ReadResult, ReadSource, context_around, utf16_offset,
};
use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use super::Document;
use crate::Result;

const BODY: &str = "body";
const CAPTION_CHARS: usize = 80;

/// What an outline counts beyond its entries.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxOutlineSummary {
    pub sections: u32,
    pub comments: u32,
}

/// Headings, tables and images of the body, each with the anchor [`Document::read`] accepts.
pub type DocxOutline = Outline<Anchor, NoDetail, DocxOutlineSummary>;

type Refused<T> = std::result::Result<T, EditRefusal>;

impl Document {
    /// The body's headings, tables and images in document order, with the section and comment
    /// counts. Anchors address the current version. `page_or_slide` is left empty: pages need a
    /// layout.
    pub fn outline(&self, options: &OutlineOptions) -> Result<Refused<DocxOutline>> {
        let limit = match options.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let content = self.export_structured(&read_export())?;
        let comments = self.export_structured(&ExportOptions {
            stories: Some(vec![StorySelection::Comments]),
            ..read_export()
        })?;
        let mut entries = Vec::new();
        let mut truncated = content.truncated;
        if let Some(story) = content.stories.first() {
            let mut walk = OutlineWalk {
                max_level: options.max_level,
                limit,
                entries: &mut entries,
                truncated: &mut truncated,
            };
            walk.blocks(&story.blocks);
        }
        Ok(Ok(Outline {
            version: self.version(),
            summary: DocxOutlineSummary {
                sections: self.structure().sections as u32,
                comments: comments
                    .stories
                    .iter()
                    .filter(|story| story.kind == StoryKind::Comment)
                    .count() as u32,
            },
            entries,
            truncated,
        }))
    }

    /// Reads the body from `request.from` (the start when absent) up to, not including, the unit
    /// at `request.to`, at most `request.budget` unless one unit is larger, which is then
    /// returned whole. `next` continues the read. Anchors address the current version.
    pub fn read(&self, request: &ReadRange<Anchor>) -> Result<Refused<ReadResult<Anchor>>> {
        let source = self
            .read_cache
            .get_or_build(&self.version(), request.format, || {
                self.read_source(request.format, &read_export())
            })?;
        let Some(range) = self.bounds(&source.pieces, request) else {
            return Ok(Err(self.bad_anchor(request)));
        };
        let range = match range {
            Ok(range) => range,
            Err(refusal) => return Ok(Err(refusal)),
        };
        Ok(Ok(source.page(range, request.budget)))
    }

    fn read_source(
        &self,
        format: ReadFormat,
        export: &ExportOptions,
    ) -> Result<ReadSource<Anchor>> {
        let content = self.export_structured(export)?;
        let (pieces, cut) = match format {
            ReadFormat::Text => (text_pieces(&content), content.truncated),
            ReadFormat::Structured => (structured_pieces(&content), content.truncated),
            ReadFormat::Markdown => {
                let markdown = render_docx_markdown(
                    &content,
                    &MarkdownOptions {
                        max_bytes: export.max_bytes,
                    },
                )?;
                (
                    markdown_pieces(&markdown.markdown, &markdown.anchors),
                    markdown.truncated,
                )
            }
        };
        Ok(ReadSource {
            version: self.version(),
            format,
            pieces,
            cut,
        })
    }

    /// Finds `query.text` in the stories `query.within` names (every story when absent),
    /// paragraph by paragraph, as projected text of the accepted view. Each match is an
    /// [`Anchor::Range`] usable as a `TextTarget::Range`. `page_or_slide` is left empty.
    pub fn find(&self, query: &FindQuery<SearchScope>) -> Result<Refused<FindResult<Anchor>>> {
        let limit = match query.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let matcher = match query.matcher() {
            Ok(matcher) => matcher,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let stories = match &query.within {
            None => docx_edit::StorySelection::All(AllStories::All),
            Some(SearchScope::Story { story }) => {
                docx_edit::StorySelection::Listed(vec![story.clone()])
            }
            Some(SearchScope::Paragraph(target)) => {
                docx_edit::StorySelection::Listed(vec![target.story.clone()])
            }
            Some(_) => return Ok(Err(self.invalid("the search scope is not supported".into()))),
        };
        let only = match &query.within {
            Some(SearchScope::Paragraph(target)) => Some(target.para_id.as_str()),
            _ => None,
        };
        let read = match self.read_session(|doc| Ok(doc.read_stories(&read_stories(stories)))) {
            Ok(Ok(read)) => read,
            Ok(Err(refusal)) => return Ok(Err(self.refusal(refusal.failure))),
            Err(error) => return Err(error),
        };
        let mut matches = Vec::new();
        let mut truncated = read.truncated;
        'stories: for story in &read.stories {
            let StoryText::Read { story, paragraphs } = story else {
                continue;
            };
            for paragraph in paragraphs {
                if only.is_some_and(|id| id != paragraph.para_id) {
                    continue;
                }
                for range in matcher.ranges(&paragraph.text) {
                    if matches.len() == limit {
                        truncated = true;
                        break 'stories;
                    }
                    let position = |byte| TextPosition {
                        para_id: paragraph.para_id.clone(),
                        offset: utf16_offset(&paragraph.text, byte),
                    };
                    matches.push(Found {
                        anchor: Anchor::Range(TextRange {
                            story: story.clone(),
                            start: position(range.start),
                            end: position(range.end),
                            view: EditTextView::Accepted,
                        }),
                        text: paragraph.text[range.clone()].to_owned(),
                        context: context_around(&paragraph.text, range),
                        page_or_slide: None,
                    });
                }
            }
        }
        Ok(Ok(FindResult {
            version: self.version(),
            matches,
            truncated,
        }))
    }

    /// The anchor of `location`: an [`Location::Offset`] is an empty [`Anchor::Range`] at that
    /// offset of the story's text, usable as a `TextTarget::Range`. Other locations are
    /// refused as unsupported: pages need a layout, and slides and cells are not DOCX.
    pub fn anchor_at(&self, location: &Location) -> Result<Refused<Anchor>> {
        let Location::Offset { story, offset } = location else {
            return Ok(Err(self.refusal(EditFailure::new(
                EditFailureCode::Unsupported,
                "a document is located by a story offset".to_owned(),
                None,
            ))));
        };
        let story = story.as_deref().unwrap_or(BODY).to_owned();
        let read = match self.read_session(|doc| {
            Ok(
                doc.read_stories(&read_stories(docx_edit::StorySelection::Listed(vec![
                    story.clone(),
                ]))),
            )
        }) {
            Ok(Ok(read)) => read,
            Ok(Err(refusal)) => return Ok(Err(self.refusal(refusal.failure))),
            Err(error) => return Err(error),
        };
        let mut start = 0_u32;
        for text in &read.stories {
            let StoryText::Read { paragraphs, .. } = text else {
                continue;
            };
            for paragraph in paragraphs {
                let length = paragraph.text.encode_utf16().count() as u32;
                if *offset <= start + length {
                    let position = TextPosition {
                        para_id: paragraph.para_id.clone(),
                        offset: offset - start,
                    };
                    return Ok(Ok(Anchor::Range(TextRange {
                        story,
                        start: position.clone(),
                        end: position,
                        view: EditTextView::Accepted,
                    })));
                }
                start += length + 1;
            }
        }
        Ok(Err(self.refusal(EditFailure::new(
            EditFailureCode::MissingTarget,
            format!("story {story:?} has no text at offset {offset}"),
            None,
        ))))
    }

    fn invalid(&self, message: String) -> EditRefusal {
        self.refusal(EditFailure::new(
            EditFailureCode::InvalidStep,
            message,
            None,
        ))
    }

    fn bad_anchor(&self, request: &ReadRange<Anchor>) -> EditRefusal {
        let anchor = request.from.as_ref().or(request.to.as_ref());
        self.refusal(EditFailure::new(
            EditFailureCode::MissingTarget,
            format!("no body content is anchored at {anchor:?}"),
            None,
        ))
    }

    /// The pieces `request` covers; `None` when its anchors name no piece of `pieces`.
    fn bounds(
        &self,
        pieces: &[Piece<Anchor>],
        request: &ReadRange<Anchor>,
    ) -> Option<Refused<std::ops::Range<usize>>> {
        let locate = |anchor: &Anchor| {
            let key = unit_key(anchor)?;
            pieces.iter().position(|piece| piece.anchor == key)
        };
        let start = match &request.from {
            Some(anchor) => locate(anchor)?,
            None => 0,
        };
        let end = match &request.to {
            Some(anchor) => locate(anchor)?,
            None => pieces.len(),
        };
        if end < start {
            return Some(Err(
                self.invalid("`to` comes before `from` in the document".to_owned())
            ));
        }
        Some(Ok(start..end))
    }
}

fn read_export() -> ExportOptions {
    ExportOptions {
        max_blocks: Some(MAX_BLOCKS_LIMIT),
        max_bytes: Some(MAX_BYTES_LIMIT),
        ..ExportOptions::new(RevisionView::Accepted)
    }
}

fn read_stories(stories: docx_edit::StorySelection) -> ReadStoriesRequest {
    ReadStoriesRequest {
        stories: Some(stories),
        by_root: false,
        view: EditTextView::Accepted,
        expect_version: None,
    }
}

/// The anchor a piece of read content is found by, or `None` when `anchor` locates no content.
fn unit_key(anchor: &Anchor) -> Option<Anchor> {
    match anchor {
        Anchor::Range(range) => Some(Anchor::Paragraph {
            story: range.story.clone(),
            para_id: range.start.para_id.clone(),
        }),
        Anchor::Paragraph { .. } | Anchor::Table { .. } | Anchor::Control { .. } => {
            Some(anchor.clone())
        }
        Anchor::SourcePart { .. } | Anchor::Unlocated { .. } => None,
    }
}

/// Pieces that each start at an anchor no earlier piece has; a block without one, such as a
/// section break sharing its paragraph's anchor, joins the piece before it.
struct Pieces {
    pieces: Vec<Piece<Anchor>>,
    seen: HashSet<String>,
    joiner: &'static str,
}

impl Pieces {
    fn new(joiner: &'static str) -> Self {
        Self {
            pieces: Vec::new(),
            seen: HashSet::new(),
            joiner,
        }
    }

    fn starts(&mut self, anchor: &Anchor) -> bool {
        unit_key(anchor).is_some_and(|key| self.seen.insert(format!("{key:?}")))
    }

    fn push(&mut self, anchor: &Anchor, text: String) {
        let starts = self.starts(anchor);
        match self.pieces.last_mut() {
            Some(last) if !starts => {
                last.text.push_str(self.joiner);
                last.text.push_str(&text);
            }
            _ => self.pieces.push(Piece {
                anchor: anchor.clone(),
                text,
            }),
        }
    }
}

fn text_pieces(content: &DocxStructuredContent) -> Vec<Piece<Anchor>> {
    let mut pieces = Pieces::new("");
    if let Some(story) = content.stories.first() {
        block_pieces(&story.blocks, &mut pieces);
    }
    pieces.pieces
}

fn block_pieces(blocks: &[Block], pieces: &mut Pieces) {
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { paragraph } => {
                pieces.push(&block.anchor, paragraph_text(paragraph, None));
            }
            BlockKind::Heading { paragraph, .. } => {
                pieces.push(&block.anchor, paragraph_text(paragraph, None));
            }
            BlockKind::ListItem {
                paragraph, list, ..
            } => {
                let marker = list
                    .marker
                    .as_deref()
                    .filter(|marker| !list.marker_hidden && !marker.is_empty());
                pieces.push(&block.anchor, paragraph_text(paragraph, marker));
            }
            BlockKind::Table { table } => {
                let mut text = String::new();
                for row in &table.rows {
                    let cells: Vec<String> = row
                        .cells
                        .iter()
                        .map(|cell| cell_text(&cell.blocks))
                        .collect();
                    text.push_str(&cells.join("\t"));
                    text.push('\n');
                }
                pieces.push(&block.anchor, text);
            }
            BlockKind::ContentControl { blocks, .. } => block_pieces(blocks, pieces),
            BlockKind::SectionBreak { .. }
            | BlockKind::Break { .. }
            | BlockKind::Unsupported { .. } => {}
        }
    }
}

fn paragraph_text(paragraph: &ParagraphData, marker: Option<&str>) -> String {
    let mut text = marker
        .map(|marker| format!("{marker} "))
        .unwrap_or_default();
    inlines_text(&paragraph.inlines, &mut text);
    text.push('\n');
    text
}

fn cell_text(blocks: &[Block]) -> String {
    let mut pieces = Pieces::new("");
    block_pieces(blocks, &mut pieces);
    pieces
        .pieces
        .iter()
        .map(|piece| piece.text.trim_end_matches('\n').replace('\n', " "))
        .collect::<Vec<_>>()
        .join(" ")
}

fn inlines_text(inlines: &[Inline], out: &mut String) {
    for inline in inlines {
        match &inline.content {
            InlineKind::Text { text } => out.push_str(text),
            InlineKind::Tab => out.push('\t'),
            InlineKind::Break { .. } => out.push('\n'),
            InlineKind::Field { cached_result, .. } => {
                if let docx_edit::structured::CachedResult::Inline { inlines } = cached_result {
                    inlines_text(inlines, out);
                }
            }
            InlineKind::Image { alt_text, .. } => {
                if let Some(alt) = alt_text {
                    out.push_str(alt);
                }
            }
            InlineKind::ContentControl { inlines, .. } => inlines_text(inlines, out),
            InlineKind::NoteReference { .. }
            | InlineKind::CommentReference { .. }
            | InlineKind::Unsupported { .. } => {}
        }
    }
}

fn structured_pieces(content: &DocxStructuredContent) -> Vec<Piece<Anchor>> {
    let mut pieces = Pieces::new(",");
    if let Some(story) = content.stories.first() {
        for block in &story.blocks {
            if let Ok(text) = serde_json::to_string(block) {
                pieces.push(&block.anchor, text);
            }
        }
    }
    pieces.pieces
}

/// The Markdown split before each root block marker, so the pieces joined are the whole text.
fn markdown_pieces(
    markdown: &str,
    anchors: &[docx_edit::structured::MarkdownAnchor],
) -> Vec<Piece<Anchor>> {
    let mut starts: Vec<(usize, &Anchor)> = Vec::new();
    let mut seen = Pieces::new("");
    let mut from = 0;
    for entry in anchors {
        let marker = format!("<!-- {} -->", entry.marker);
        let Some(found) = markdown[from..].find(&marker) else {
            continue;
        };
        let at = from + found;
        from = at + marker.len();
        let at_line_start = at == 0 || markdown.as_bytes()[at - 1] == b'\n';
        if at_line_start && seen.starts(&entry.anchor) {
            starts.push((at, &entry.anchor));
        }
    }
    let mut pieces = Vec::with_capacity(starts.len());
    for (index, (at, anchor)) in starts.iter().enumerate() {
        let begin = if index == 0 { 0 } else { *at };
        let end = starts.get(index + 1).map_or(markdown.len(), |next| next.0);
        pieces.push(Piece {
            anchor: (*anchor).clone(),
            text: markdown[begin..end].to_owned(),
        });
    }
    pieces
}

struct OutlineWalk<'a> {
    max_level: Option<u8>,
    limit: usize,
    entries: &'a mut Vec<OutlineEntry<Anchor, NoDetail>>,
    truncated: &'a mut bool,
}

impl OutlineWalk<'_> {
    fn push(&mut self, entry: OutlineEntry<Anchor, NoDetail>) {
        if self.entries.len() == self.limit {
            *self.truncated = true;
        } else {
            self.entries.push(entry);
        }
    }

    fn blocks(&mut self, blocks: &[Block]) {
        for block in blocks {
            match &block.content {
                BlockKind::Heading { paragraph, heading }
                | BlockKind::ListItem {
                    paragraph,
                    heading: Some(heading),
                    ..
                } => {
                    let level = heading.outline_level + 1;
                    if self.max_level.is_none_or(|max| level <= max) {
                        let mut text = String::new();
                        inlines_text(&paragraph.inlines, &mut text);
                        self.push(OutlineEntry {
                            kind: OutlineKind::Heading,
                            level: Some(level),
                            text,
                            anchor: block.anchor.clone(),
                            page_or_slide: None,
                            detail: NoDetail::default(),
                        });
                    }
                    self.images(&paragraph.inlines);
                }
                BlockKind::Paragraph { paragraph } | BlockKind::ListItem { paragraph, .. } => {
                    self.images(&paragraph.inlines);
                }
                BlockKind::Table { table } => {
                    let caption = table
                        .rows
                        .first()
                        .and_then(|row| row.cells.first())
                        .map(|cell| cell_text(&cell.blocks))
                        .unwrap_or_default();
                    self.push(OutlineEntry {
                        kind: OutlineKind::Table,
                        level: None,
                        text: caption.chars().take(CAPTION_CHARS).collect(),
                        anchor: block.anchor.clone(),
                        page_or_slide: None,
                        detail: NoDetail::default(),
                    });
                }
                BlockKind::ContentControl { blocks, .. } => self.blocks(blocks),
                BlockKind::SectionBreak { .. }
                | BlockKind::Break { .. }
                | BlockKind::Unsupported { .. } => {}
            }
        }
    }

    fn images(&mut self, inlines: &[Inline]) {
        for inline in inlines {
            match &inline.content {
                InlineKind::Image { alt_text, .. } => self.push(OutlineEntry {
                    kind: OutlineKind::Image,
                    level: None,
                    text: alt_text.clone().unwrap_or_default(),
                    anchor: inline.anchor.clone(),
                    page_or_slide: None,
                    detail: NoDetail::default(),
                }),
                InlineKind::ContentControl { inlines, .. } => self.images(inlines),
                _ => {}
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn document(paragraphs: usize) -> Document {
        let body: String = (0..paragraphs)
            .map(|index| {
                format!(r#"<w:p w14:paraId="1A{index:06X}"><w:r><w:t>P{index}</w:t></w:r></w:p>"#)
            })
            .collect();
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#
        );
        let parts = [
            ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned()),
            ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
            ("word/document.xml", xml),
        ];
        let parts: Vec<_> = parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect();
        Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
    }

    #[test]
    fn following_pages_reuse_the_read_source_of_the_version() {
        let mut document = document(3);
        let read = |document: &Document, format| {
            document
                .read(&ReadRange {
                    format,
                    ..ReadRange::default()
                })
                .unwrap()
                .unwrap()
        };
        read(&document, ReadFormat::Markdown);
        let cached = document.read_cache.get_or_build::<()>(
            &document.version(),
            ReadFormat::Markdown,
            || panic!("the source of this version is cached"),
        );
        assert!(cached.is_ok());

        document.model_mut();
        let rebuilt = std::cell::Cell::new(false);
        document
            .read_cache
            .get_or_build::<()>(&document.version(), ReadFormat::Markdown, || {
                rebuilt.set(true);
                Err(())
            })
            .unwrap_err();
        assert!(rebuilt.get());
    }

    #[test]
    fn reads_an_export_limit_cut_short_end_truncated() {
        let document = document(5);
        let capped = ExportOptions {
            max_blocks: Some(2),
            ..read_export()
        };
        for format in [
            ReadFormat::Text,
            ReadFormat::Structured,
            ReadFormat::Markdown,
        ] {
            let source = document.read_source(format, &capped).unwrap();
            assert!(source.cut, "{format:?}");
            let page = source.page(0..source.pieces.len(), ooxml_edit::Budget::Chars(1_000));
            assert!(page.truncated && page.next.is_none(), "{format:?}");
            let whole = document.read_source(format, &read_export()).unwrap();
            assert!(!whole.cut, "{format:?}");
        }
    }
}
