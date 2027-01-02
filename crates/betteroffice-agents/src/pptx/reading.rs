use std::collections::HashMap;
use std::ops::Range;
use std::sync::{MutexGuard, PoisonError};

use betteroffice_pptx::{
    GraphicFrameData, PptxAnchor, PptxExportOptions, Presentation, ReadRequest, ReadResponse,
    ShapeSnapshot, ShapeTarget, SlideSnapshot, TextRange,
};
use serde::{Deserialize, Serialize};

use super::proposals::{Found, ProposalChange};
use super::{Anchor, PptxAgentPresentation};
use crate::reading::{Search, bounded, invalid, json_length, portion, window};
use crate::{
    DocumentToolError, GrepOptions, GrepResult, Hit, Portion, ReadFormat, ReadFrom, ReadOptions,
    Result, TextWindow,
};

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct OutlineOptions {
    pub offset: usize,
    pub limit: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Outline {
    pub version: String,
    pub slides: Vec<SlideSummary>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideSummary {
    pub index: usize,
    pub id: String,
    pub title: String,
    pub title_truncated: bool,
    pub layout_id: Option<String>,
    pub layout_name: Option<String>,
    pub hidden: bool,
    pub has_notes: bool,
    pub shape_count: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GrepMatch {
    /// For an edit of `propose`, until the presentation changes.
    #[serde(rename = "match")]
    pub found: String,
    #[serde(rename = "ref")]
    pub reference: String,
    pub slide: usize,
    pub slide_id: String,
    pub shape_id: String,
    pub story: String,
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
    pub slide: usize,
    pub slide_id: String,
    pub shape_id: String,
    pub story: String,
    pub anchor: Anchor,
    pub editable: bool,
    #[serde(flatten)]
    pub window: TextWindow,
}

fn unknown_shape() -> DocumentToolError {
    DocumentToolError::new("UNKNOWN_SHAPE", "The slide has no such shape.")
}

fn unknown_story() -> DocumentToolError {
    DocumentToolError::new("UNKNOWN_STORY", "No such text story.")
}

pub(super) fn shapes(slide: &SlideSnapshot) -> impl Iterator<Item = &ShapeSnapshot> {
    let mut pending: Vec<_> = slide.shapes.iter().rev().collect();
    std::iter::from_fn(move || {
        let shape = pending.pop()?;
        pending.extend(shape.children.iter().rev());
        Some(shape)
    })
}

fn has_text(shape: &ShapeSnapshot) -> bool {
    shape.text_stories.iter().any(|s| !s.paragraphs.is_empty())
        || shape.children.iter().any(has_text)
}

fn prefix(chars: impl Iterator<Item = char>, mut remaining: usize) -> (String, bool) {
    let mut text = String::new();
    for c in chars {
        if c.len_utf16() > remaining {
            return (text, true);
        }
        remaining -= c.len_utf16();
        text.push(c);
    }
    (text, false)
}

fn summary(deck: &Presentation, slide: &SlideSnapshot, index: usize) -> SlideSummary {
    let mut title = None;
    let mut first = None;
    let mut shape_count = 0;
    for shape in shapes(slide) {
        shape_count += 1;
        let placeholder = shape
            .placeholder
            .as_ref()
            .and_then(|p| p.placeholder_type.as_deref());
        if matches!(placeholder, Some("title" | "ctrTitle")) {
            title.get_or_insert(shape);
        } else if first.is_none()
            && shape
                .text_stories
                .iter()
                .flat_map(|s| &s.paragraphs)
                .flat_map(|p| &p.runs)
                .any(|run| !run.text.trim().is_empty())
        {
            first = Some(shape);
        }
    }
    let chars = title
        .or(first)
        .and_then(|shape| shape.text_stories.first())
        .and_then(|story| story.paragraphs.first())
        .into_iter()
        .flat_map(|p| &p.runs)
        .flat_map(|run| run.text.chars())
        .map(|c| if c == '\n' { '\x0b' } else { c });
    let (title, title_truncated) = prefix(chars, 160);
    let layout_name = slide
        .layout_part_path
        .as_ref()
        .and_then(|id| deck.layouts().iter().find(|layout| layout.part_path == *id))
        .and_then(|layout| layout.name.as_ref())
        .map(|name| prefix(name.chars(), 200).0);
    SlideSummary {
        index,
        id: slide.id.clone(),
        title,
        title_truncated,
        layout_id: slide.layout_part_path.clone(),
        layout_name,
        hidden: slide.hidden.unwrap_or(false),
        has_notes: !slide.notes.is_empty(),
        shape_count,
    }
}

impl PptxAgentPresentation {
    pub(super) fn selected(&self, ids: &[String]) -> Result<ReadResponse> {
        let request = ReadRequest {
            slide_ids: Some(ids.to_vec()),
        };
        Ok(self.presentation.read_command_content(&request)??.read)
    }

    pub fn outline(&self, options: &OutlineOptions) -> Result<Outline> {
        let limit = bounded(options.limit, 10, 100, "limit")?;
        let ids = self.presentation.slide_ids()?;
        let total = ids.len();
        let offset = options.offset;
        if offset > total {
            return Err(invalid(format!("offset must be from 0 to {total}.")));
        }
        let read = self.selected(&ids[offset..total.min(offset + limit)])?;
        let mut slides = Vec::new();
        let mut size = 0;
        for slide in &read.slides {
            let item = summary(&self.presentation, slide, offset + slides.len() + 1);
            size += json_length(&item)?;
            if size > 24_000 && !slides.is_empty() {
                break;
            }
            slides.push(item);
        }
        let next = offset + slides.len();
        Ok(Outline {
            version: read.version.to_string(),
            slides,
            total,
            next_offset: (next < total).then_some(next),
        })
    }

    pub fn anchor_at(&self, slide: u32, shape: &str) -> Result<Anchor> {
        let ids = self.presentation.slide_ids()?;
        let id = (slide as usize)
            .checked_sub(1)
            .and_then(|i| ids.get(i))
            .ok_or_else(|| DocumentToolError::new("UNKNOWN_SLIDE", "No such slide."))?;
        let read = self.selected(std::slice::from_ref(id))?;
        if !read.slides.iter().flat_map(shapes).any(|s| s.id == shape) {
            return Err(unknown_shape());
        }
        Ok(Anchor::Shape(ShapeTarget {
            slide_id: id.clone(),
            shape_id: shape.to_owned(),
        }))
    }

    pub(super) fn indexed(&self) -> Result<MutexGuard<'_, Cache>> {
        let mut cache = self.reading.lock().unwrap_or_else(PoisonError::into_inner);
        let version = self.presentation.version();
        if cache
            .index
            .as_ref()
            .is_none_or(|i| i.version != version.as_str())
        {
            cache.index = None;
            let read = self.presentation.read_content(&ReadRequest::default())??;
            cache.index = Some(cache.build(read)?);
        }
        Ok(cache)
    }

    /// The text of a story in UTF-16 units, as the ranges of the engine count them.
    pub(super) fn units(&self, story: &str) -> Result<Vec<u16>> {
        let cache = self.indexed()?;
        let index = cache.index.as_ref().unwrap();
        let place = index.stories.get(story).ok_or_else(unknown_story)?;
        let mut units = Vec::new();
        for p in &index.paragraphs[place.clone()] {
            units.resize(p.range.start as usize, u16::from(b'\n'));
            units.extend(p.text.encode_utf16());
        }
        Ok(units)
    }

    pub fn grep(&self, options: &GrepOptions) -> Result<GrepResult<GrepMatch>> {
        let search = Search::new(options, self.presentation.version().to_string(), false)?;
        let cache = self.indexed()?;
        let index = cache.index.as_ref().unwrap();
        let paragraphs = match &options.story {
            Some(id) => cache.story(id)?,
            None => cache.paragraphs(),
        };
        let units = paragraphs
            .iter()
            .enumerate()
            .skip(search.first_unit() as usize)
            .map(|(i, p)| Ok((i as u64, p)));
        search.page(
            units,
            |p| &p.text,
            |p, mut hit| {
                hit.context = hit.context.replace('\n', "\x0b");
                let mut range = p.range.clone();
                range.end = range.start + hit.end as u32;
                range.start += hit.start as u32;
                let reference = format!("p{}", p.number);
                let found = self.matches.hold(Found {
                    version: index.version.clone(),
                    range: range.clone(),
                    change: ProposalChange {
                        reference: reference.clone(),
                        slide: p.slide,
                        story: range.story_id.clone(),
                        start: hit.start,
                        old_text: hit.text.clone(),
                        new_text: String::new(),
                        kind: None,
                        slide_id: range.slide_id.clone(),
                        before_index: None,
                        after_index: None,
                    },
                });
                Ok(GrepMatch {
                    found,
                    reference,
                    slide: p.slide,
                    slide_id: range.slide_id.clone(),
                    shape_id: range.shape_id.clone(),
                    story: range.story_id.clone(),
                    anchor: Anchor::Text(range),
                    hit,
                })
            },
        )
    }

    pub fn read(&self, reference: &str, options: &ReadOptions) -> Result<ReadResult> {
        let cache = self.indexed()?;
        let index = cache.index.as_ref().unwrap();
        let position = index
            .addresses
            .get(reference)
            .ok_or_else(|| DocumentToolError::new("UNKNOWN_REF", "No such paragraph."))?;
        let p = &index.paragraphs[*position];
        Ok(ReadResult {
            version: index.version.clone(),
            reference: format!("p{}", p.number),
            slide: p.slide,
            slide_id: p.range.slide_id.clone(),
            shape_id: p.range.shape_id.clone(),
            story: p.range.story_id.clone(),
            anchor: Anchor::Text(p.range.clone()),
            editable: p.editable,
            window: window(&p.text, options)?,
        })
    }

    pub fn read_from(&self, options: &ReadFrom<Anchor>) -> Result<Portion<Anchor>> {
        let mut cache = self.indexed()?;
        let index = cache.index.as_mut().unwrap();
        let position = |a: &Anchor| index.position(a);
        let start = options
            .from
            .as_ref()
            .map(position)
            .transpose()?
            .unwrap_or(0);
        let end = options
            .to
            .as_ref()
            .map(position)
            .transpose()?
            .unwrap_or(index.paragraphs.len());
        if end < start {
            return Err(invalid("to comes before from."));
        }
        if index
            .output
            .as_ref()
            .is_none_or(|o| o.format != options.format)
        {
            index.output = Some(match options.format {
                ReadFormat::Text => index.plain(),
                ReadFormat::Markdown => index.markdown(&self.presentation)?,
            });
        }
        let output = index.output.as_ref().unwrap();
        let units = (start..end).map(|i| {
            let text = &output.text[output.starts[i]..output.starts[i + 1]];
            Ok((index.paragraphs[i].anchor(), text.to_owned()))
        });
        let mut page = portion(index.version.clone(), units, options.max_chars, |_, _| {
            false
        })?;
        if index.paragraphs.is_empty() {
            page.text.clone_from(&output.text);
        }
        Ok(page)
    }
}

#[derive(Default)]
pub(super) struct Cache {
    pub(super) index: Option<Index>,
    refs: HashMap<(String, String), usize>,
    next_ref: usize,
}

#[derive(Default)]
pub(super) struct Index {
    version: String,
    slides: Vec<Slide>,
    slide_ids: HashMap<String, usize>,
    stories: HashMap<String, Range<usize>>,
    addresses: HashMap<String, usize>,
    paragraphs: Vec<Paragraph>,
    output: Option<Output>,
}

struct Slide {
    units: Range<usize>,
    /// The unit that shows a shape.
    shapes: HashMap<String, usize>,
    notes: String,
}

/// One unit of reading. On a slide without text its first shape is one, without a story.
pub(super) struct Paragraph {
    pub number: usize,
    pub slide: usize,
    pub range: TextRange,
    pub editable: bool,
    pub text: String,
    separator: &'static str,
    in_table: bool,
}

impl Paragraph {
    fn anchor(&self) -> Anchor {
        if self.range.story_id.is_empty() {
            Anchor::Shape(ShapeTarget {
                slide_id: self.range.slide_id.clone(),
                shape_id: self.range.shape_id.clone(),
            })
        } else {
            Anchor::Text(self.range.clone())
        }
    }
}

struct Output {
    format: ReadFormat,
    text: String,
    starts: Vec<usize>,
}

impl Cache {
    /// All units of the index that [`PptxAgentPresentation::indexed`] holds.
    pub(super) fn paragraphs(&self) -> &[Paragraph] {
        self.index.as_ref().map_or(&[], |index| &index.paragraphs)
    }

    pub(super) fn story(&self, id: &str) -> Result<&[Paragraph]> {
        let index = self.index.as_ref();
        let span = index.and_then(|index| index.stories.get(id));
        Ok(&self.paragraphs()[span.ok_or_else(unknown_story)?.clone()])
    }

    fn build(&mut self, read: ReadResponse) -> Result<Index> {
        let mut index = Index {
            version: read.version.to_string(),
            ..Default::default()
        };
        let mut refs = HashMap::new();
        let mut stories = read.stories.into_iter();
        let inconsistent = || DocumentToolError::engine("Story and shape order disagree.");
        for (number, slide) in read.slides.into_iter().enumerate() {
            let first = index.paragraphs.len();
            let mut positions = HashMap::new();
            for shape in shapes(&slide) {
                let here = index.paragraphs.len();
                let at = here - usize::from(here > first && !has_text(shape));
                positions.insert(shape.id.clone(), at);
                let table = match &shape.graphic {
                    Some(GraphicFrameData::Table(table)) => Some(table),
                    _ => None,
                };
                let mut cells = table.iter().flat_map(|t| &t.rows).flat_map(|row| {
                    let width = row.cells.len();
                    (0..width).map(move |i| if i + 1 == width { "\n" } else { "\t" })
                });
                for source in &shape.text_stories {
                    let story = stories.next().ok_or_else(inconsistent)?;
                    if story.story_id != source.id
                        || story.paragraphs.len() != source.paragraphs.len()
                    {
                        return Err(inconsistent());
                    }
                    let separator = cells.next();
                    let start = index.paragraphs.len();
                    for (i, p) in story.paragraphs.into_iter().enumerate() {
                        let key = (source.id.clone(), p.paragraph_id.clone());
                        let reference = self.refs.get(&key).copied().unwrap_or_else(|| {
                            self.next_ref += 1;
                            self.next_ref
                        });
                        refs.insert(key, reference);
                        let at = index.paragraphs.len();
                        index.addresses.insert(format!("p{reference}"), at);
                        index.addresses.entry(p.paragraph_id).or_insert(at);
                        let runs = &source.paragraphs[i].runs;
                        index.paragraphs.push(Paragraph {
                            number: reference,
                            slide: number + 1,
                            range: TextRange {
                                slide_id: slide.id.clone(),
                                shape_id: shape.id.clone(),
                                story_id: source.id.clone(),
                                start: p.start,
                                end: p.end,
                            },
                            editable: p.editable,
                            text: runs.iter().map(|run| run.text.as_str()).collect(),
                            separator: match separator {
                                Some(_) if i + 1 < source.paragraphs.len() => " ",
                                Some(c) => c,
                                None => "\n",
                            },
                            in_table: table.is_some(),
                        });
                    }
                    index
                        .stories
                        .insert(story.story_id, start..index.paragraphs.len());
                }
            }
            if let Some(shape) = slide.shapes.first()
                && index.paragraphs.len() == first
            {
                index.paragraphs.push(Paragraph {
                    number: 0,
                    slide: number + 1,
                    range: TextRange {
                        slide_id: slide.id.clone(),
                        shape_id: shape.id.clone(),
                        story_id: String::new(),
                        start: 0,
                        end: 0,
                    },
                    editable: false,
                    text: String::new(),
                    separator: "",
                    in_table: false,
                });
            }
            index.slide_ids.insert(slide.id, number);
            index.slides.push(Slide {
                units: first..index.paragraphs.len(),
                shapes: positions,
                notes: slide.notes,
            });
        }
        self.refs = refs;
        Ok(index)
    }
}

impl Index {
    fn slide(&self, id: &str) -> Result<&Slide> {
        self.slide_ids
            .get(id)
            .map(|&i| &self.slides[i])
            .ok_or_else(|| DocumentToolError::new("UNKNOWN_SLIDE", "No such slide."))
    }

    fn position(&self, anchor: &Anchor) -> Result<usize> {
        match anchor {
            Anchor::Shape(target) => self
                .slide(&target.slide_id)?
                .shapes
                .get(&target.shape_id)
                .copied()
                .ok_or_else(unknown_shape),
            Anchor::Text(range) => self.paragraph(range),
        }
    }

    fn paragraph(&self, range: &TextRange) -> Result<usize> {
        let units = self
            .stories
            .get(&range.story_id)
            .ok_or_else(unknown_story)?;
        let i = units.start
            + self.paragraphs[units.clone()].partition_point(|p| p.range.end < range.start);
        if i < units.end {
            let owner = &self.paragraphs[i].range;
            if owner.slide_id != range.slide_id || owner.shape_id != range.shape_id {
                return Err(unknown_story());
            }
            if owner.start <= range.start && range.start <= range.end && range.end <= owner.end {
                return Ok(i);
            }
        }
        Err(invalid("The range must lie within one paragraph."))
    }

    fn plain(&self) -> Output {
        let mut starts = Vec::with_capacity(self.paragraphs.len() + 1);
        let mut text = String::new();
        for (i, slide) in self.slides.iter().enumerate() {
            let heading = text.len();
            text.push_str(&format!("[Slide {}]\n", i + 1));
            for j in slide.units.clone() {
                let p = &self.paragraphs[j];
                starts.push(if j == slide.units.start {
                    heading
                } else {
                    text.len()
                });
                if p.in_table {
                    text.extend(p.text.chars().map(|c| match c {
                        '\n' | '\r' | '\t' => ' ',
                        _ => c,
                    }));
                } else {
                    text.extend(p.text.chars().map(|c| if c == '\n' { '\x0b' } else { c }));
                }
                text.push_str(p.separator);
            }
            if !slide.notes.is_empty() {
                text.push_str("Notes: ");
                text.push_str(&slide.notes);
                text.push('\n');
            }
        }
        if let Some(first) = starts.first_mut() {
            *first = 0;
        }
        starts.push(text.len());
        Output {
            format: ReadFormat::Text,
            text,
            starts,
        }
    }

    fn markdown(&self, deck: &Presentation) -> Result<Output> {
        let export = deck
            .export_markdown(&PptxExportOptions {
                include_hidden_slides: Some(true),
                include_notes: Some(true),
                max_blocks: Some(1_000_000),
                max_bytes: Some(64 * 1024 * 1024),
                ..Default::default()
            })?
            .map_err(|e| betteroffice_pptx::Error::from(e.failure))?
            .content;
        if export.truncated {
            return Err(DocumentToolError::new(
                "LIMIT_EXCEEDED",
                "Markdown export was cut short.",
            ));
        }
        let text = export.markdown;
        let mut starts = vec![text.len(); self.paragraphs.len() + 1];
        let mut cursor = 0;
        for entry in export.anchors {
            let marker = format!("<!-- {} -->", entry.marker);
            let offset = text[cursor..]
                .find(&marker)
                .ok_or_else(|| DocumentToolError::engine("Missing Markdown marker."))?;
            let at = cursor + offset;
            cursor = at + marker.len();
            match entry.anchor {
                PptxAnchor::Slide { slide_id } => {
                    let slide = self.slide(&slide_id)?;
                    if !slide.units.is_empty() {
                        starts[slide.units.start] = at;
                    }
                }
                PptxAnchor::Shape { slide_id, shape_id } => {
                    if let Some(&i) = self.slide(&slide_id)?.shapes.get(&shape_id)
                        && self
                            .paragraphs
                            .get(i)
                            .is_some_and(|p| p.range.shape_id == shape_id)
                    {
                        starts[i] = starts[i].min(at);
                    }
                }
                PptxAnchor::Notes { slide_id, .. } => {
                    if let Some(i) = self.slide(&slide_id)?.units.clone().next_back() {
                        starts[i] = starts[i].min(at);
                    }
                }
                PptxAnchor::Range(range) => {
                    let i = self.paragraph(&range)?;
                    let line = text[..at].trim_end_matches(' ');
                    let begin = if line.ends_with('\n') { line.len() } else { at };
                    starts[i] = starts[i].min(begin);
                }
                _ => {}
            }
        }
        // Empty paragraphs have no Markdown marker.
        for i in (0..self.paragraphs.len()).rev() {
            starts[i] = starts[i].min(starts[i + 1]);
        }
        starts[0] = 0;
        Ok(Output {
            format: ReadFormat::Markdown,
            text,
            starts,
        })
    }
}
