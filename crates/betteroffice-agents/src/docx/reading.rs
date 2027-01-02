use std::collections::{HashMap, HashSet};
use std::ops::Range;
use std::sync::{MutexGuard, PoisonError};

use betteroffice_docx::{Document, Error as DocxError, ParagraphTarget, TextPosition, TextRange};
use docx_edit::structured::{
    Anchor as Location, Block, BlockKind, CachedResult, ExportOptions, ExportStory, Inline,
    InlineKind, MAX_BLOCKS_LIMIT, MAX_BYTES_LIMIT, MarkdownContent, RevisionView, StorySelection,
};
use docx_edit::{
    EditFailureCode, EditTextView, EditingDoc, ParagraphText, ReadStoriesRequest, SegmentContent,
    StoryInfoKind, StoryText,
};
use serde::{Deserialize, Serialize};
use serde_json::json;

use super::edits::Found;
use super::{Anchor, DocxAgentDocument};
use crate::reading::{Search, bounded, invalid, portion, window};
use crate::{
    DocumentToolError as Error, GrepOptions, GrepResult, Hit, Portion, ReadFormat, ReadFrom,
    ReadOptions, Result, TextWindow,
};

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct OutlineOptions {
    pub offset: usize,
    pub limit: Option<usize>,
    pub max_level: Option<u8>,
    pub story: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Outline {
    pub version: String,
    pub items: Vec<OutlineItem>,
    pub total: usize,
    pub next_offset: Option<usize>,
    pub sections: usize,
    pub comments: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum OutlineKind {
    Heading,
    Table,
    Image,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OutlineItem {
    #[serde(rename = "ref")]
    pub reference: String,
    pub story: String,
    pub anchor: Anchor,
    pub kind: OutlineKind,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub level: Option<u8>,
    pub text: String,
    pub length: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GrepMatch {
    /// For an edit of `propose`, until its paragraph changes.
    #[serde(rename = "match")]
    pub found: String,
    #[serde(rename = "ref")]
    pub reference: String,
    /// Goes up when the paragraph changes.
    pub revision: u32,
    pub story: String,
    /// Counted from 1 in its story.
    pub paragraph: usize,
    pub anchor: Anchor,
    #[serde(flatten)]
    pub hit: Hit,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadResult {
    pub version: String,
    #[serde(rename = "ref")]
    pub reference: String,
    /// Goes up when the paragraph changes.
    pub revision: u32,
    pub story: String,
    /// Counted from 1 in its story.
    pub paragraph: usize,
    pub anchor: Anchor,
    pub style: Option<String>,
    #[serde(flatten)]
    pub window: TextWindow,
}

fn unknown_ref(reference: &str) -> Error {
    missing_ref(
        reference,
        "Paragraph missing. Use outline or grep to find a current ref.",
    )
}

fn missing_ref(reference: &str, message: &str) -> Error {
    Error {
        details: Some(json!({ "ref": reference })),
        ..Error::new("UNKNOWN_REF", message)
    }
}

fn unknown_story(story: &str) -> Error {
    Error {
        details: Some(json!({ "story": story })),
        ..Error::new("UNKNOWN_STORY", "Story missing.")
    }
}

fn unseen() -> Error {
    Error::new(
        "UNSUPPORTED",
        "The place lies in content that cannot be shown, such as a tracked or merged table cell.",
    )
}

pub(super) fn limit() -> Error {
    Error::new("LIMIT_EXCEEDED", "Document exceeds the Word read limits.")
}

pub(super) type ModelId<'a> = dyn Fn(&str, &str) -> String + 'a;

#[cfg(test)]
thread_local! {
    /// How often a session was asked for.
    pub(super) static SESSIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    /// How often the engine was asked for the texts of stories by name.
    pub(super) static READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The accepted texts of `stories`, which differ, in their order. The limits of a read hold for
/// each story, not for all of them together.
pub(super) fn texts(doc: &EditingDoc, stories: &[&str]) -> Result<Vec<StoryText>> {
    let mut all = Vec::new();
    while all.len() < stories.len() {
        #[cfg(test)]
        READS.set(READS.get() + 1);
        let rest = stories[all.len()..].iter().map(|story| (*story).to_owned());
        let read = doc.read_stories(&ReadStoriesRequest {
            stories: Some(docx_edit::StorySelection::Listed(rest.collect())),
            by_root: false,
            view: EditTextView::Accepted,
            expect_version: None,
        })?;
        // A kind of story, such as `header`, stands for none where the document has none.
        if read.stories.is_empty() {
            let missing = || unknown_story(stories[all.len()]);
            return Err(if read.truncated { limit() } else { missing() });
        }
        all.extend(read.stories);
    }
    Ok(all)
}

/// Runs `read` on an editing session. A model changed by hand has none; its saved form does.
pub(super) fn session<T>(
    document: &Document,
    read: impl Fn(&EditingDoc, &ModelId<'_>) -> Result<T>,
) -> Result<T> {
    #[cfg(test)]
    SESSIONS.set(SESSIONS.get() + 1);
    match document.with_session::<_, DocxError>(|doc, ids| Ok(read(doc, ids))) {
        Err(DocxError::SessionConflict) => Document::open(&document.save()?)?.with_session(read),
        result => result?,
    }
}

fn range(p: &ParagraphText, start: usize, end: usize) -> Anchor {
    let position = |offset| TextPosition {
        para_id: p.para_id.clone(),
        offset: offset as u32,
    };
    Anchor::Range(TextRange {
        story: p.story.clone(),
        start: position(start),
        end: position(end),
        view: EditTextView::Accepted,
    })
}

/// Puts the cells of a story behind it, by table, row and column. The engine sorts by ID: there the
/// tenth cell comes before the second, and a new row after all others.
fn sort(doc: &EditingDoc, stories: &mut [StoryText]) {
    let infos = doc.list_stories().stories;
    let cells = infos.iter().filter(|s| s.kind == StoryInfoKind::TableCell);
    let holders: HashSet<_> = cells.filter_map(|cell| cell.parent.as_deref()).collect();
    let mut places = HashMap::new();
    for holder in holders {
        let segments = doc.story_segments(holder).unwrap_or_default();
        let tables = segments
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::OtherEmbed { kind, payload } if kind == "table" => {
                    payload.get("rows")
                }
                _ => None,
            });
        for (table, rows) in tables.enumerate() {
            for (row, held) in json!(rows).as_array().into_iter().flatten().enumerate() {
                let cells = held["cells"].as_array().into_iter().flatten();
                for (column, cell) in cells.enumerate() {
                    if let Some(story) = cell["story"].as_str() {
                        places.insert(story.to_owned(), (holder, [table, row, column]));
                    }
                }
            }
        }
    }
    stories.sort_by_cached_key(|entry| {
        let (StoryText::Read { story, .. } | StoryText::Refused { story, .. }) = entry;
        let (mut root, mut path) = (story.as_str(), Vec::new());
        while let Some((holder, place)) = places.get(root)
            && path.len() < places.len()
        {
            path.push(*place);
            root = holder;
        }
        path.reverse();
        (root.to_owned(), path)
    });
}

#[derive(Default)]
pub(super) struct Cache {
    pub(super) version: String,
    index: Option<Index>,
    source: Option<Source>,
}

#[derive(Default)]
pub(super) struct Index {
    scoped: bool,
    pub(super) paragraphs: Vec<ParagraphText>,
    stories: HashMap<String, Range<usize>>,
    refs: HashMap<String, usize>,
    /// Of the paragraphs that are items of a list.
    pub(super) list_levels: HashMap<usize, u8>,
    /// Stories the engine does not read: cells of a tracked row, a tracked control.
    skipped: HashSet<String>,
}

impl Index {
    fn load(doc: &EditingDoc, ids: &ModelId<'_>, scope: Option<&[&str]>) -> Result<Self> {
        let stories = if let Some(stories) = scope {
            texts(doc, stories)?
        } else {
            let read = doc.read_stories(&ReadStoriesRequest {
                stories: None,
                by_root: false,
                view: EditTextView::Accepted,
                expect_version: None,
            })?;
            if read.truncated {
                return Err(limit());
            }
            let mut stories = read.stories;
            sort(doc, &mut stories);
            stories
        };
        let mut index = Self {
            scoped: scope.is_some(),
            ..Self::default()
        };
        for entry in stories {
            let (story, paragraphs) = match entry {
                StoryText::Read { story, paragraphs } => (story, paragraphs),
                StoryText::Refused { story, failure } => match failure.code {
                    EditFailureCode::LimitExceeded => return Err(limit()),
                    EditFailureCode::MissingTarget => return Err(unknown_story(&story)),
                    _ => {
                        index.skipped.insert(story);
                        continue;
                    }
                },
            };
            let start = index.paragraphs.len();
            for mut p in paragraphs {
                p.para_id = ids(&story, &p.para_id);
                p.atoms = Vec::new();
                let at = index.paragraphs.len();
                if let Some(list) = p.list.take() {
                    index.list_levels.insert(at, list.level);
                }
                index.refs.entry(p.para_id.clone()).or_insert(at);
                index.paragraphs.push(p);
            }
            index.stories.insert(story, start..index.paragraphs.len());
        }
        Ok(index)
    }

    fn story(&self, story: &str) -> Result<&[ParagraphText]> {
        Ok(&self.paragraphs[self.span(story)?])
    }

    /// The places of a story's paragraphs.
    pub(super) fn span(&self, story: &str) -> Result<Range<usize>> {
        match self.stories.get(story) {
            Some(span) => Ok(span.clone()),
            None if self.skipped.contains(story) => Err(Error::new(
                "UNSUPPORTED",
                "The story lies in a tracked table row or control. Use read_from.",
            )),
            None => Err(unknown_story(story)),
        }
    }

    /// The place of a paragraph in its story, counted from 1.
    pub(super) fn number(&self, at: usize) -> usize {
        let story = self.stories.get(&self.paragraphs[at].story);
        at + 1 - story.map_or(0, |span| span.start)
    }
}

impl Cache {
    pub(super) fn index(&mut self, document: &Document, scope: Option<&str>) -> Result<&Index> {
        self.index_of(document, scope.as_ref().map(std::slice::from_ref))
    }

    /// An index that has `stories`, or all where none are named.
    pub(super) fn index_of(
        &mut self,
        document: &Document,
        stories: Option<&[&str]>,
    ) -> Result<&Index> {
        let has = |index: &Index, story: &str| {
            index.stories.contains_key(story) || index.skipped.contains(story)
        };
        let enough = |index: &Index| {
            !index.scoped || stories.is_some_and(|all| all.iter().all(|story| has(index, story)))
        };
        if !self.index.as_ref().is_some_and(enough) {
            self.index = Some(session(document, |doc, ids| {
                Index::load(doc, ids, stories)
            })?);
        }
        Ok(self.index.as_ref().unwrap())
    }

    fn source(
        &mut self,
        document: &Document,
        story: &str,
        format: Option<ReadFormat>,
    ) -> Result<&Source> {
        if self.source.as_ref().is_none_or(|s| {
            !s.stories.contains_key(story) && !s.twins.contains_key(story)
                || format.is_some_and(|f| f != s.format)
        }) {
            self.source = Some(Source::load(document, story, format.unwrap_or_default())?);
        }
        Ok(self.source.as_ref().unwrap())
    }

    /// The unit that shows a place. A paragraph the export shows inside another one, or under
    /// another story of the same part, is found by its order.
    fn position(&mut self, document: &Document, anchor: &Anchor) -> Result<usize> {
        let (story, id) = key(anchor);
        let source = self.source.as_ref().unwrap();
        let unit = source.positions.get(story).and_then(|units| units.get(id));
        if let Some(unit) = unit {
            return Ok(*unit);
        }
        if source.other_stories.contains(story) {
            return Err(invalid("from and to must belong to the same story."));
        }
        let twin = source.twins.contains_key(story);
        self.index(document, (!twin).then_some(story))?;
        let (index, source) = (self.index.as_ref().unwrap(), self.source.as_ref().unwrap());
        let own = index.story(story)?;
        let at = own
            .iter()
            .position(|p| p.para_id == id)
            .ok_or_else(|| unknown_ref(id))?;
        let shown = source.shown(story);
        let there = index.story(shown)?;
        let units = source.positions.get(shown).ok_or_else(unseen)?;
        let mut near = there.iter().take(at + 1).rev().chain(there.iter().skip(at));
        near.find_map(|p| units.get(&p.para_id))
            .copied()
            .ok_or_else(unseen)
    }
}

impl DocxAgentDocument {
    pub(super) fn reading(&self) -> MutexGuard<'_, Cache> {
        let mut cache = self.reading.lock().unwrap_or_else(PoisonError::into_inner);
        let version = self.document.version().to_string();
        if cache.version != version {
            *cache = Cache {
                version,
                ..Default::default()
            };
        }
        cache
    }

    pub fn grep(&self, options: &GrepOptions) -> Result<GrepResult<GrepMatch>> {
        if options.query.contains('\u{fffc}') {
            return Err(invalid(
                "query cannot contain an object replacement character.",
            ));
        }
        let mut cache = self.reading();
        let search = Search::new(options, cache.version.clone(), false)?;
        let index = cache.index(&self.document, options.story.as_deref())?;
        let (first, paragraphs) = match options.story.as_deref() {
            Some(story) => (index.stories.get(story), index.story(story)?),
            None => (None, &index.paragraphs[..]),
        };
        let first = first.map_or(0, |span| span.start);
        let units = paragraphs
            .iter()
            .enumerate()
            .skip(search.first_unit() as usize)
            .map(|(i, p)| Ok((i as u64, (first + i, p))));
        let skipped = options.story.is_none() && !index.skipped.is_empty();
        let mut page = search.page(
            units,
            |(_, p)| &p.text,
            |&(at, p), hit| {
                Ok(GrepMatch {
                    found: String::new(),
                    reference: p.para_id.clone(),
                    revision: 0,
                    story: p.story.clone(),
                    paragraph: index.number(at),
                    anchor: range(p, hit.start, hit.end),
                    hit,
                })
            },
        )?;
        self.read_revisions(page.matches.iter().map(|found| found.story.as_str()))?;
        for found in &mut page.matches {
            found.revision = self.revision(&found.story, &found.reference)?;
            found.found = self.matches.hold(Found {
                story: found.story.clone(),
                reference: found.reference.clone(),
                revision: found.revision,
                start: found.hit.start,
                text: found.hit.text.clone(),
            });
        }
        Ok(GrepResult {
            skipped_stories: skipped.then_some(index.skipped.len()),
            ..page
        })
    }

    /// A paragraph, in `story` where the reference may stand in several, and its place in its
    /// story, counted from 1.
    pub(super) fn paragraph(
        &self,
        reference: &str,
        story: Option<&str>,
    ) -> Result<(ParagraphText, usize)> {
        let mut cache = self.reading();
        if let Some(story) = story {
            let paragraphs = cache.index(&self.document, Some(story))?.story(story)?;
            let at = paragraphs.iter().position(|p| p.para_id == reference);
            let at = at.ok_or_else(|| unknown_ref(reference))?;
            return Ok((paragraphs[at].clone(), at + 1));
        }
        let scope = cache.index.as_ref().and_then(|index| {
            let at = *index.refs.get(reference)?;
            Some(index.paragraphs[at].story.clone())
        });
        let index = cache.index(&self.document, scope.as_deref())?;
        let at = index.refs.get(reference).ok_or_else(|| {
            if index.skipped.is_empty() {
                unknown_ref(reference)
            } else {
                missing_ref(
                    reference,
                    "Paragraph missing, or in a tracked table row or control: read_from shows those.",
                )
            }
        })?;
        Ok((index.paragraphs[*at].clone(), index.number(*at)))
    }

    pub fn read(&self, reference: &str, options: &ReadOptions) -> Result<ReadResult> {
        let (p, paragraph) = self.paragraph(reference, None)?;
        Ok(ReadResult {
            version: self.document.version().to_string(),
            revision: self.revision(&p.story, &p.para_id)?,
            window: window(&p.text, options)?,
            reference: p.para_id.clone(),
            story: p.story.clone(),
            paragraph,
            anchor: Anchor::Paragraph(ParagraphTarget {
                story: p.story,
                para_id: p.para_id,
            }),
            style: p.style_id,
        })
    }

    pub fn anchor_at(&self, story: Option<&str>, offset: u32) -> Result<Anchor> {
        let mut cache = self.reading();
        let mut at = offset as usize;
        let story = story.unwrap_or("body");
        for p in cache.index(&self.document, Some(story))?.story(story)? {
            let mut end = 0;
            for c in p.text.chars() {
                if end == at {
                    break;
                }
                end += c.len_utf16();
                if end > at {
                    return Err(invalid("offset splits a surrogate pair."));
                }
            }
            if end == at {
                return Ok(range(p, at, at));
            }
            at -= end + 1;
        }
        Err(invalid("offset is beyond the end of the story."))
    }

    pub fn outline(&self, options: &OutlineOptions) -> Result<Outline> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        let level = bounded(options.max_level.map(usize::from), 9, 9, "maxLevel")? as u8;
        let story = options.story.as_deref().unwrap_or("body");
        let mut cache = self.reading();
        let version = cache.version.clone();
        let source = cache.source(&self.document, story, None)?;
        let span = source.stories.get(source.shown(story)).ok_or_else(unseen)?;
        let entries = source.outline[span.clone()]
            .iter()
            .filter(|item| item.level.is_none_or(|n| n <= level));
        let total = entries.clone().count();
        let items = entries.skip(options.offset).take(limit).cloned().collect();
        let end = options.offset.saturating_add(limit);
        Ok(Outline {
            version,
            total,
            items,
            next_offset: (end < total).then_some(end),
            sections: self.document.sections().len(),
            comments: self.document.body().comments.as_ref().map_or(0, Vec::len),
        })
    }

    pub fn read_from(&self, request: &ReadFrom<Anchor>) -> Result<Portion<Anchor>> {
        let story = request
            .from
            .as_ref()
            .or(request.to.as_ref())
            .map_or("body", |a| key(a).0);
        let mut cache = self.reading();
        let version = cache.version.clone();
        cache.source(&self.document, story, Some(request.format))?;
        let mut position = |anchor: &Anchor| cache.position(&self.document, anchor);
        let from = request.from.as_ref().map(&mut position).transpose()?;
        let to = request.to.as_ref().map(&mut position).transpose()?;
        let source = cache.source.as_ref().unwrap();
        let (from, to) = (from.unwrap_or(0), to.unwrap_or(source.units.len()));
        if from > to {
            return Err(invalid("to comes before from."));
        }
        let units = source.units[from..to].iter().map(|unit| {
            Ok((
                Anchor::Paragraph(unit.target.clone()),
                source.text[unit.bytes.clone()].to_owned(),
            ))
        });
        let mut answer = portion(version, units, request.max_chars, |_, _| false)?;
        if source.units.is_empty() {
            answer.text.clone_from(&source.text);
        }
        Ok(answer)
    }
}

fn key(anchor: &Anchor) -> (&str, &str) {
    match anchor {
        Anchor::Paragraph(p) => (&p.story, &p.para_id),
        Anchor::Range(range) => (&range.story, &range.start.para_id),
    }
}

struct Unit {
    target: ParagraphTarget,
    bytes: Range<usize>,
    marker: usize,
}

#[derive(Default)]
struct Source {
    format: ReadFormat,
    text: String,
    units: Vec<Unit>,
    positions: HashMap<String, HashMap<String, usize>>,
    stories: HashMap<String, Range<usize>>,
    /// Stories of a part that the export shows once, under another story.
    twins: HashMap<String, String>,
    other_stories: HashSet<String>,
    outline: Vec<OutlineItem>,
}

impl Source {
    fn load(document: &Document, story: &str, format: ReadFormat) -> Result<Self> {
        session(document, |doc, ids| {
            let stories = doc.list_stories().stories;
            let find = |id: &str| {
                stories
                    .iter()
                    .find(|s| s.story == id)
                    .ok_or_else(|| unknown_story(id))
            };
            let root = find(&find(story)?.root)?;
            let category = match root.kind {
                StoryInfoKind::Body => StorySelection::Body,
                StoryInfoKind::Header => StorySelection::Headers,
                StoryInfoKind::Footer => StorySelection::Footers,
                StoryInfoKind::Footnote => StorySelection::Footnotes,
                StoryInfoKind::Endnote => StorySelection::Endnotes,
                _ => return Err(unknown_story(story)),
            };
            let options = ExportOptions {
                stories: Some(vec![category]),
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
            let same_part = |s: &&ExportStory| s.part.is_some() && s.part == root.part;
            let shown = content
                .stories
                .iter()
                .find(|s| s.story == root.story)
                .or_else(|| content.stories.iter().find(same_part))
                .ok_or_else(|| unknown_story(story))?;
            let mut walk = Walk {
                doc,
                ids,
                accepted: None,
                source: Source {
                    format,
                    ..Self::default()
                },
                first: None,
                marker: 0,
            };
            for block in &shown.blocks {
                let marker = walk.marker;
                let at = walk.source.text.len();
                walk.block(block)?;
                if let Some(target) = walk.first.take() {
                    let start = if walk.source.units.is_empty() { 0 } else { at };
                    walk.source.units.push(Unit {
                        target,
                        bytes: start..0,
                        marker,
                    });
                }
            }
            let mut source = walk.source;
            source
                .stories
                .insert(shown.story.clone(), 0..source.outline.len());
            let members = |root: &str| {
                let own = stories.iter().filter(move |s| s.root == root);
                own.map(|s| s.story.clone()).collect::<Vec<_>>()
            };
            let exported: HashSet<_> = content.stories.iter().map(|s| &s.story).collect();
            for twin in &stories {
                let same_part = twin.part.is_some() && twin.part == shown.part;
                if same_part && twin.kind == root.kind && !exported.contains(&twin.story) {
                    let own = members(&twin.story).into_iter();
                    source.twins.extend(own.zip(members(&shown.story)));
                }
            }
            source.other_stories = stories
                .iter()
                .filter(|s| s.root != shown.story && !source.twins.contains_key(&s.story))
                .map(|s| s.story.clone())
                .collect();
            if format == ReadFormat::Markdown {
                source.markdown(document.export_markdown(&options)?, shown)?;
            }
            let mut end = source.text.len();
            for unit in source.units.iter_mut().rev() {
                unit.bytes.end = end;
                end = unit.bytes.start;
            }
            Ok(source)
        })
    }

    /// The story that shows `story`: itself, unless another one has the same part.
    fn shown<'a>(&'a self, story: &'a str) -> &'a str {
        self.twins.get(story).map_or(story, String::as_str)
    }

    /// Takes over what the document's own Markdown says for `story`.
    fn markdown(&mut self, rendered: MarkdownContent, story: &ExportStory) -> Result<()> {
        const STORY: &str = "<!-- docx-story: ";
        const BLOCK: &str = "<!-- docx-export:";
        if rendered.truncated {
            return Err(limit());
        }
        let all = rendered.markdown;
        let missing = || Error::engine("Missing Word block marker.");
        self.text.clear();
        for unit in &mut self.units {
            unit.bytes.start = 0;
        }
        // Document text can hold the same words, but never at the start of a line.
        let heading = |from: usize, id: &str| {
            let mut found = all[from..].match_indices(STORY).map(|(at, _)| from + at);
            found.find(|&at| {
                (at == 0 || all[..at].ends_with('\n')) && all[at + STORY.len()..].starts_with(id)
            })
        };
        // Written as the export writes it into a comment.
        let name = story.story.replace('&', "&amp;").replace('<', "&lt;");
        let name = name.replace('>', "&gt;");
        let mut name = name.replace(['\r', '\n', '\u{2028}', '\u{2029}'], " ");
        while name.contains("--") {
            name = name.replace("--", "- -");
        }
        let kind = format!("{:?}", story.kind).to_lowercase();
        let start = heading(0, &format!("{name} {kind} -->")).ok_or_else(|| {
            // Left out where another note refers to it in hidden text.
            if story.note_id.is_some() {
                unseen()
            } else {
                missing()
            }
        })?;
        let end = heading(start + 1, "").unwrap_or(all.len());
        self.text = all[start..end].to_owned();
        let Some(first) = self.text.find(BLOCK) else {
            return Ok(());
        };
        let number = &self.text[first + BLOCK.len()..];
        let number = number.split(' ').next().and_then(|n| n.parse().ok());
        let number: usize = number.ok_or_else(missing)?;
        let mut start = 0;
        for unit in self.units.iter_mut().skip(1) {
            let tag = format!("{BLOCK}{} -->", number + unit.marker);
            let at = start + self.text[start..].find(&tag).ok_or_else(missing)?;
            unit.bytes.start = self.text[..at].rfind('\n').map_or(0, |line| line + 1);
            start = at + tag.len();
        }
        Ok(())
    }
}

struct Walk<'a> {
    doc: &'a EditingDoc,
    ids: &'a ModelId<'a>,
    /// The text of paragraphs the export cannot show.
    accepted: Option<Index>,
    source: Source,
    first: Option<ParagraphTarget>,
    marker: usize,
}

impl Walk<'_> {
    fn paragraph(&mut self, story: &str, para_id: String) -> ParagraphTarget {
        let target = ParagraphTarget {
            story: story.to_owned(),
            para_id,
        };
        self.source
            .positions
            .entry(story.to_owned())
            .or_default()
            .insert(target.para_id.clone(), self.source.units.len());
        self.first.get_or_insert_with(|| target.clone());
        target
    }

    fn nested(&mut self, story: Option<&str>, blocks: &[Block]) -> Result<()> {
        let start = self.source.outline.len();
        for block in blocks {
            self.block(block)?;
        }
        if let Some(story) = story {
            self.source
                .stories
                .insert(story.to_owned(), start..self.source.outline.len());
        }
        Ok(())
    }

    fn block(&mut self, block: &Block) -> Result<()> {
        self.marker += 1;
        match &block.content {
            BlockKind::Paragraph { paragraph }
            | BlockKind::Heading { paragraph, .. }
            | BlockKind::ListItem { paragraph, .. } => {
                let target = match &block.anchor {
                    Location::Paragraph { story, para_id } => {
                        Some(self.paragraph(story, (self.ids)(story, para_id)))
                    }
                    _ => None,
                };
                if let BlockKind::ListItem { list, .. } = &block.content
                    && let Some(marker) = list.marker.as_deref()
                    && !list.marker_hidden
                    && !marker.is_empty()
                {
                    self.source.text.push_str(marker);
                    self.source.text.push(' ');
                }
                let start = self.source.text.len();
                let index = self.source.outline.len();
                self.inlines(&paragraph.inlines, target.as_ref())?;
                if let BlockKind::Heading { heading, .. }
                | BlockKind::ListItem {
                    heading: Some(heading),
                    ..
                } = &block.content
                    && let Some(target) = target
                {
                    let item = item(
                        target,
                        OutlineKind::Heading,
                        Some(heading.outline_level + 1),
                        &self.source.text[start..],
                    )?;
                    self.source.outline.insert(index, item);
                }
                self.source.text.push('\n');
            }
            BlockKind::ContentControl { story, blocks, .. } => {
                self.nested(story.as_deref(), blocks)?
            }
            BlockKind::Table { table } => {
                let summary = self.source.outline.len();
                if let Some(first) = table.rows.first().and_then(|row| row.cells.first())
                    && let Some((story, id)) = first_paragraph(&first.blocks)
                {
                    let target = ParagraphTarget {
                        story: story.to_owned(),
                        para_id: (self.ids)(story, id),
                    };
                    self.source
                        .outline
                        .push(item(target, OutlineKind::Table, None, "")?);
                }
                let caption = self.source.outline.len() > summary;
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (column, cell) in row.cells.iter().enumerate() {
                        if column > 0 {
                            self.source.text.push('\t');
                        }
                        let start = self.source.text.len();
                        self.nested(cell.story.as_deref(), &cell.blocks)?;
                        let text = &mut self.source.text;
                        if text.len() > start && text.ends_with('\n') {
                            text.pop();
                        }
                        if text[start..].contains('\n') {
                            let cell = text[start..].replace('\n', " ");
                            text.truncate(start);
                            text.push_str(&cell);
                        }
                        if caption && row_index == 0 && column == 0 {
                            let preview = preview(&text[start..])?;
                            self.source.outline[summary].text = preview.text;
                            self.source.outline[summary].length = preview.length;
                        }
                    }
                    self.source.text.push('\n');
                }
            }
            BlockKind::SectionBreak { .. } | BlockKind::Break { .. } => self.source.text.push('\n'),
            BlockKind::Unsupported { element } => {
                let mut text = None;
                if element == "w:p"
                    && let Location::Paragraph { story, para_id } = &block.anchor
                {
                    let id = (self.ids)(story, para_id);
                    self.paragraph(story, id.clone());
                    if self.accepted.is_none() {
                        self.accepted = Some(Index::load(self.doc, self.ids, None)?);
                    }
                    let index = self.accepted.as_ref().unwrap();
                    text = index.refs.get(&id).map(|&at| &index.paragraphs[at].text);
                }
                match text {
                    Some(text) => self.source.text.push_str(text),
                    None => self
                        .source
                        .text
                        .push_str(&format!("[unsupported: {element}]")),
                }
                self.source.text.push('\n');
            }
        }
        Ok(())
    }

    fn inlines(&mut self, inlines: &[Inline], target: Option<&ParagraphTarget>) -> Result<()> {
        for inline in inlines {
            match &inline.content {
                InlineKind::Text { text, .. } => self.source.text.push_str(text),
                InlineKind::Tab => self.source.text.push('\t'),
                InlineKind::Break { .. } => self.source.text.push('\n'),
                InlineKind::Image { alt_text, .. } => {
                    let text = alt_text.as_deref().unwrap_or_default();
                    if let Some(target) = target {
                        self.source.outline.push(item(
                            target.clone(),
                            OutlineKind::Image,
                            None,
                            text,
                        )?);
                    }
                    self.source.text.push_str(text);
                }
                InlineKind::ContentControl { inlines, .. }
                | InlineKind::Field {
                    cached_result: CachedResult::Inline { inlines },
                    ..
                } => {
                    self.inlines(inlines, target)?;
                }
                InlineKind::Field {
                    cached_result: CachedResult::Blocks { blocks },
                    ..
                } => {
                    self.nested(None, blocks)?;
                }
                InlineKind::Unsupported {
                    alt_text: Some(text),
                    ..
                } => self.source.text.push_str(text),
                _ => self.source.text.push('\u{fffc}'),
            }
        }
        Ok(())
    }
}

fn first_paragraph(blocks: &[Block]) -> Option<(&str, &str)> {
    blocks.iter().find_map(|block| match &block.content {
        BlockKind::Table { table } => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .find_map(|cell| first_paragraph(&cell.blocks)),
        BlockKind::ContentControl { blocks, .. } => first_paragraph(blocks),
        BlockKind::Paragraph { .. } | BlockKind::Heading { .. } | BlockKind::ListItem { .. } => {
            match &block.anchor {
                Location::Paragraph { story, para_id } => Some((story.as_str(), para_id.as_str())),
                _ => None,
            }
        }
        _ => None,
    })
}

fn preview(text: &str) -> Result<TextWindow> {
    window(
        text,
        &ReadOptions {
            start: 0,
            length: Some(120),
        },
    )
}

fn item(
    target: ParagraphTarget,
    kind: OutlineKind,
    level: Option<u8>,
    text: &str,
) -> Result<OutlineItem> {
    let preview = preview(text)?;
    Ok(OutlineItem {
        reference: target.para_id.clone(),
        story: target.story.clone(),
        anchor: Anchor::Paragraph(target),
        kind,
        level,
        text: preview.text,
        length: preview.length,
    })
}
