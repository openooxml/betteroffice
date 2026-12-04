use ooxml_edit::{
    FindQuery, FindResult, Found, Location, Outline, OutlineEntry, OutlineKind, OutlineOptions,
    Piece, ReadFormat, ReadRange, ReadResult, ReadSource, context_around, utf16_offset,
};
use pptx_edit::structured::{
    ExportFailureCode, ExportRefusal, ExportRunKind, ExportShape, ExportSlide, MarkdownAnchor,
    PptxAnchor, PptxExportOptions, PptxMarkdownOptions, PptxStructuredContent,
    render_pptx_markdown,
};
use pptx_edit::{
    EditFailure, EditFailureCode, EditRefusal, FindScope, ReadRequest, ShapeSnapshot,
    SlideSnapshot, TextRange,
};
use serde::{Deserialize, Serialize};

use crate::{Presentation, Result};

type Refused<T> = std::result::Result<T, EditRefusal>;

/// What an outline line reports about a slide.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxSlideOutline {
    pub layout: Option<String>,
    pub shape_count: u32,
    pub has_notes: bool,
    pub hidden: bool,
}

/// One entry per slide, anchored by [`PptxAnchor::Slide`].
pub type PptxOutline = Outline<PptxAnchor, PptxSlideOutline>;

impl Presentation {
    /// The slides in deck order: title (else the first text), layout, shape count and whether
    /// notes exist. `page_or_slide` is the 1-based slide number.
    pub fn outline(&self, options: &OutlineOptions) -> Result<Refused<PptxOutline>> {
        let limit = match options.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let snapshot = self.snapshot()?;
        let mut entries = Vec::new();
        let mut truncated = false;
        for (index, slide) in snapshot.slides.iter().enumerate() {
            if entries.len() == limit {
                truncated = true;
                break;
            }
            entries.push(OutlineEntry {
                kind: OutlineKind::Slide,
                level: None,
                text: slide_title(slide),
                anchor: PptxAnchor::Slide {
                    slide_id: slide.id.clone(),
                },
                page_or_slide: Some(index as u32 + 1),
                detail: PptxSlideOutline {
                    layout: slide.layout.as_ref().and_then(|layout| layout.name.clone()),
                    shape_count: count_shapes(&slide.shapes),
                    has_notes: !slide.notes.is_empty(),
                    hidden: slide.hidden.unwrap_or(false),
                },
            });
        }
        Ok(Ok(Outline {
            version: self.version(),
            summary: Default::default(),
            entries,
            truncated,
        }))
    }

    /// Reads the deck from `request.from` (the start when absent) up to, not including, the unit
    /// at `request.to`, at most `request.budget` unless one unit is larger, which is then
    /// returned whole. Slides, notes and tables are read in shape-tree order; hidden slides are
    /// included, hidden shapes are not. Anchors address the current version.
    pub fn read(&self, request: &ReadRange<PptxAnchor>) -> Result<Refused<ReadResult<PptxAnchor>>> {
        let built = self
            .read_cache
            .get_or_build(&self.version(), request.format, || {
                match self.read_source(request.format, &read_export()) {
                    Ok(Ok(source)) => Ok(source),
                    Ok(Err(refusal)) => Err(Ok(refusal)),
                    Err(error) => Err(Err(error)),
                }
            });
        let source = match built {
            Ok(source) => source,
            Err(Ok(refusal)) => return Ok(Err(refusal)),
            Err(Err(error)) => return Err(error),
        };
        let pieces = &source.pieces;
        let locate = |anchor: &PptxAnchor| {
            pieces
                .iter()
                .position(|piece| covers(&piece.anchor, anchor))
        };
        let start = match &request.from {
            Some(anchor) => match locate(anchor) {
                Some(index) => index,
                None => return Ok(Err(self.missing(anchor))),
            },
            None => 0,
        };
        let end = match &request.to {
            Some(anchor) => match locate(anchor) {
                Some(index) => index,
                None => return Ok(Err(self.missing(anchor))),
            },
            None => pieces.len(),
        };
        if end < start {
            return Ok(Err(
                self.invalid("`to` comes before `from` in the deck".to_owned())
            ));
        }
        Ok(Ok(source.page(start..end, request.budget)))
    }

    fn read_source(
        &self,
        format: ReadFormat,
        export: &PptxExportOptions,
    ) -> Result<Refused<ReadSource<PptxAnchor>>> {
        let read = match self.export_structured(export)? {
            Ok(read) => read,
            Err(refusal) => return Ok(Err(export_refused(refusal))),
        };
        let (pieces, cut) = match format {
            ReadFormat::Text => (text_pieces(&read.content), read.content.truncated),
            ReadFormat::Structured => (structured_pieces(&read.content), read.content.truncated),
            ReadFormat::Markdown => {
                let markdown = match render_pptx_markdown(
                    &read.content,
                    &PptxMarkdownOptions {
                        max_bytes: export.max_bytes,
                    },
                ) {
                    Ok(markdown) => markdown,
                    Err(failure) => return Ok(Err(self.invalid(failure.message))),
                };
                (
                    markdown_pieces(&markdown.markdown, &markdown.anchors),
                    markdown.truncated,
                )
            }
        };
        Ok(Ok(ReadSource {
            version: read.version,
            format,
            pieces,
            cut,
        }))
    }

    /// Finds `query.text` in the paragraphs of the deck, or of the slide, shape or story
    /// `query.within` names. Each match is a [`PptxAnchor::Range`] usable as a `TextTarget::Range`;
    /// `page_or_slide` is the 1-based slide number.
    pub fn find(&self, query: &FindQuery<FindScope>) -> Result<Refused<FindResult<PptxAnchor>>> {
        let limit = match query.limit() {
            Ok(limit) => limit,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let matcher = match query.matcher() {
            Ok(matcher) => matcher,
            Err(message) => return Ok(Err(self.invalid(message))),
        };
        let slide_ids = self.slide_ids()?;
        let read = match self.read_content(&ReadRequest {
            slide_ids: query
                .within
                .as_ref()
                .map(|scope| vec![scope.slide_id.clone()]),
        })? {
            Ok(read) => read,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let mut matches = Vec::new();
        let mut truncated = false;
        'stories: for story in &read.stories {
            if let Some(scope) = &query.within
                && (scope
                    .shape_id
                    .as_ref()
                    .is_some_and(|shape| *shape != story.shape_id)
                    || scope
                        .story_id
                        .as_ref()
                        .is_some_and(|id| *id != story.story_id))
            {
                continue;
            }
            let slide = slide_ids
                .iter()
                .position(|id| *id == story.slide_id)
                .map(|index| index as u32 + 1);
            let units: Vec<u16> = story.text.encode_utf16().collect();
            for paragraph in &story.paragraphs {
                let Some(units) = units.get(paragraph.start as usize..paragraph.end as usize)
                else {
                    continue;
                };
                let text = String::from_utf16_lossy(units);
                for range in matcher.ranges(&text) {
                    if matches.len() == limit {
                        truncated = true;
                        break 'stories;
                    }
                    matches.push(Found {
                        anchor: PptxAnchor::Range(TextRange {
                            slide_id: story.slide_id.clone(),
                            shape_id: story.shape_id.clone(),
                            story_id: story.story_id.clone(),
                            start: paragraph.start + utf16_offset(&text, range.start),
                            end: paragraph.start + utf16_offset(&text, range.end),
                        }),
                        text: text[range.clone()].to_owned(),
                        context: context_around(&text, range),
                        page_or_slide: slide,
                    });
                }
            }
        }
        Ok(Ok(FindResult {
            version: read.version,
            matches,
            truncated,
        }))
    }

    /// The anchor of a [`Location::Slide`]: the slide, or its shape when one is named, usable as
    /// a `SlideTarget` or `ShapeTarget`. Other locations are refused as unsupported.
    pub fn anchor_at(&self, location: &Location) -> Result<Refused<PptxAnchor>> {
        let Location::Slide { slide, shape } = location else {
            return Ok(Err(self.refusal(
                EditFailureCode::Unsupported,
                "a deck is located by slide and shape".to_owned(),
            )));
        };
        let slide_ids = self.slide_ids()?;
        let Some(slide_id) = (*slide as usize)
            .checked_sub(1)
            .and_then(|index| slide_ids.get(index))
        else {
            return Ok(Err(self.refusal(
                EditFailureCode::MissingTarget,
                format!("the deck has {} slides, not {slide}", slide_ids.len()),
            )));
        };
        let Some(shape_id) = shape else {
            return Ok(Ok(PptxAnchor::Slide {
                slide_id: slide_id.clone(),
            }));
        };
        let snapshot = self.snapshot()?;
        let found = snapshot
            .slides
            .iter()
            .find(|candidate| candidate.id == *slide_id)
            .is_some_and(|candidate| has_shape(&candidate.shapes, shape_id));
        Ok(if found {
            Ok(PptxAnchor::Shape {
                slide_id: slide_id.clone(),
                shape_id: shape_id.clone(),
            })
        } else {
            Err(self.refusal(
                EditFailureCode::MissingTarget,
                format!("slide {slide} has no shape {shape_id:?}"),
            ))
        })
    }

    fn refusal(&self, code: EditFailureCode, message: String) -> EditRefusal {
        EditRefusal {
            version: self.version(),
            failure: EditFailure::new(code, message, None),
        }
    }

    fn invalid(&self, message: String) -> EditRefusal {
        self.refusal(EditFailureCode::InvalidStep, message)
    }

    fn missing(&self, anchor: &PptxAnchor) -> EditRefusal {
        self.refusal(
            EditFailureCode::MissingTarget,
            format!("no deck content is anchored at {anchor:?}"),
        )
    }
}

fn read_export() -> PptxExportOptions {
    PptxExportOptions {
        include_hidden_slides: Some(true),
        include_notes: Some(true),
        max_blocks: Some(pptx_edit::structured::MAX_BLOCKS_LIMIT),
        max_bytes: Some(pptx_edit::structured::MAX_BYTES_LIMIT),
        ..PptxExportOptions::default()
    }
}

fn export_refused(refusal: ExportRefusal) -> EditRefusal {
    let code = match refusal.failure.code {
        ExportFailureCode::LimitExceeded => EditFailureCode::LimitExceeded,
        _ => EditFailureCode::InvalidStep,
    };
    EditRefusal {
        version: refusal.version,
        failure: EditFailure::new(code, refusal.failure.message, None),
    }
}

fn slide_title(slide: &SlideSnapshot) -> String {
    slide
        .title
        .clone()
        .filter(|title| !title.is_empty())
        .or_else(|| first_text(&slide.shapes))
        .unwrap_or_default()
}

fn first_text(shapes: &[ShapeSnapshot]) -> Option<String> {
    shapes.iter().find_map(|shape| {
        shape
            .text_stories
            .iter()
            .map(|story| story.plain_text())
            .find(|text| !text.is_empty())
            .or_else(|| first_text(&shape.children))
    })
}

fn count_shapes(shapes: &[ShapeSnapshot]) -> u32 {
    shapes
        .iter()
        .map(|shape| 1 + count_shapes(&shape.children))
        .sum()
}

fn has_shape(shapes: &[ShapeSnapshot], id: &str) -> bool {
    shapes
        .iter()
        .any(|shape| shape.id == id || has_shape(&shape.children, id))
}

/// Whether the piece anchored at `unit` is where `anchor` points: the same anchor, or a text
/// range inside a paragraph, or any anchor of a slide whose own unit it is.
fn covers(unit: &PptxAnchor, anchor: &PptxAnchor) -> bool {
    match (unit, anchor) {
        (PptxAnchor::Range(unit), PptxAnchor::Range(range)) => {
            unit.slide_id == range.slide_id
                && unit.shape_id == range.shape_id
                && unit.story_id == range.story_id
                && unit.start <= range.start
                && range.start <= unit.end
        }
        (
            PptxAnchor::Slide { slide_id },
            PptxAnchor::Notes {
                slide_id: other, ..
            },
        )
        | (
            PptxAnchor::Slide { slide_id },
            PptxAnchor::Comment {
                slide_id: other, ..
            },
        ) => slide_id == other,
        (unit, anchor) => unit == anchor,
    }
}

fn locatable(anchor: &PptxAnchor) -> bool {
    matches!(
        anchor,
        PptxAnchor::Slide { .. } | PptxAnchor::Shape { .. } | PptxAnchor::Range(_)
    )
}

fn push_piece(pieces: &mut Vec<Piece<PptxAnchor>>, anchor: &PptxAnchor, text: String) {
    match pieces.last_mut() {
        Some(last) if !locatable(anchor) => last.text.push_str(&text),
        _ => pieces.push(Piece {
            anchor: anchor.clone(),
            text,
        }),
    }
}

fn text_pieces(content: &PptxStructuredContent) -> Vec<Piece<PptxAnchor>> {
    let mut pieces = Vec::new();
    for slide in &content.slides {
        push_piece(
            &mut pieces,
            &slide.anchor,
            format!("[Slide {}]\n", slide.index + 1),
        );
        shape_pieces(&slide.shapes, &mut pieces);
        if let Some(notes) = &slide.notes {
            push_piece(
                &mut pieces,
                &notes.anchor,
                format!("Notes: {}\n", notes.text),
            );
        }
    }
    pieces
}

fn shape_pieces(shapes: &[ExportShape], pieces: &mut Vec<Piece<PptxAnchor>>) {
    for shape in shapes {
        for story in &shape.stories {
            for paragraph in &story.paragraphs {
                let mut text = String::new();
                for run in &paragraph.runs {
                    match &run.content {
                        ExportRunKind::Text { text: run }
                        | ExportRunKind::Field { text: run, .. } => {
                            text.push_str(run);
                        }
                        ExportRunKind::LineBreak => text.push('\n'),
                        ExportRunKind::Unsupported { .. } => {}
                    }
                }
                text.push('\n');
                push_piece(pieces, &paragraph.anchor, text);
            }
        }
        if let Some(table) = &shape.table {
            for row in &table.rows {
                let cells: Vec<_> = row.cells.iter().filter(|cell| !cell.merged).collect();
                for (index, cell) in cells.iter().enumerate() {
                    let separator = if index + 1 == cells.len() { '\n' } else { '\t' };
                    let Some(story) = &cell.story else {
                        continue;
                    };
                    for paragraph in &story.paragraphs {
                        let text: String = paragraph
                            .runs
                            .iter()
                            .map(|run| match &run.content {
                                ExportRunKind::Text { text }
                                | ExportRunKind::Field { text, .. } => text.as_str(),
                                ExportRunKind::LineBreak => " ",
                                ExportRunKind::Unsupported { .. } => "",
                            })
                            .collect();
                        push_piece(pieces, &paragraph.anchor, format!("{text}{separator}"));
                    }
                }
            }
        }
        shape_pieces(&shape.children, pieces);
    }
}

fn structured_pieces(content: &PptxStructuredContent) -> Vec<Piece<PptxAnchor>> {
    content
        .slides
        .iter()
        .filter_map(|slide: &ExportSlide| {
            serde_json::to_string(slide).ok().map(|text| Piece {
                anchor: slide.anchor.clone(),
                text,
            })
        })
        .collect()
}

/// The Markdown split before each marker that starts a line, so the pieces joined are the whole
/// text and a table row is never split.
fn markdown_pieces(markdown: &str, anchors: &[MarkdownAnchor]) -> Vec<Piece<PptxAnchor>> {
    let mut starts: Vec<(usize, &PptxAnchor)> = Vec::new();
    let mut from = 0;
    for entry in anchors {
        let marker = format!("<!-- {} -->", entry.marker);
        let Some(found) = markdown[from..].find(&marker) else {
            continue;
        };
        let at = from + found;
        from = at + marker.len();
        if (at == 0 || markdown.as_bytes()[at - 1] == b'\n') && locatable(&entry.anchor) {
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

#[cfg(test)]
mod tests {
    use super::*;

    const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

    #[test]
    fn following_pages_reuse_the_read_source_of_the_version() {
        let deck = Presentation::open(DECK).unwrap();
        deck.read(&ReadRange::default()).unwrap().unwrap();
        let cached = deck
            .read_cache
            .get_or_build::<()>(&deck.version(), ReadFormat::Text, || {
                panic!("the source of this version is cached")
            });
        assert!(cached.is_ok());
    }

    #[test]
    fn reads_an_export_limit_cut_short_end_truncated() {
        let deck = Presentation::open(DECK).unwrap();
        let capped = PptxExportOptions {
            max_blocks: Some(3),
            ..read_export()
        };
        for format in [
            ReadFormat::Text,
            ReadFormat::Structured,
            ReadFormat::Markdown,
        ] {
            let source = deck.read_source(format, &capped).unwrap().unwrap();
            assert!(source.cut, "{format:?}");
            let page = source.page(0..source.pieces.len(), ooxml_edit::Budget::Chars(1 << 20));
            assert!(page.truncated && page.next.is_none(), "{format:?}");
            let whole = deck.read_source(format, &read_export()).unwrap().unwrap();
            assert!(!whole.cut, "{format:?}");
        }
    }
}
