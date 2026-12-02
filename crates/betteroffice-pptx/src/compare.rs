//! Compares two decks into proposals on the original.

use std::collections::{BTreeSet, HashMap};

use pptx_edit::{
    DeckSnapshot, EditFailureCode, ProposalEdit, ProposalRequest, ShapeKind, ShapeRect,
    ShapeSnapshot, SlideSnapshot, StorySnapshot, TextParagraphDraft, TextRunDraft, TextStyle,
};
use serde::Serialize;

use crate::{Error, Presentation, Result};

const MIB: usize = 1024 * 1024;
const MAX_PROPOSAL_EDITS: usize = 256;
const MAX_PENDING_PROPOSALS: usize = 64;
const MAX_STORY_PARAGRAPHS: usize = 100;
const MAX_PARAGRAPH_RUNS: usize = 64;

/// Every bound a comparison enforces. The defaults are the largest values allowed; callers may
/// tighten them.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CompareLimits {
    /// Bytes of each input package.
    pub max_input_bytes: usize,
    /// Slides of each input.
    pub max_slides: usize,
    /// Shapes of each input, group members counted.
    pub max_shapes: usize,
    /// Proposal edits.
    pub max_changes: usize,
    /// Proposals registered on the result.
    pub max_proposals: usize,
    /// Diagnostics kept; the rest are counted in `diagnostics_truncated`.
    pub max_diagnostics: usize,
}

const CEILINGS: CompareLimits = CompareLimits {
    max_input_bytes: 64 * MIB,
    max_slides: 1_000,
    max_shapes: 50_000,
    max_changes: MAX_PENDING_PROPOSALS * MAX_PROPOSAL_EDITS,
    max_proposals: MAX_PENDING_PROPOSALS,
    max_diagnostics: 256,
};

impl Default for CompareLimits {
    fn default() -> Self {
        CEILINGS
    }
}

/// How [`compare_pptx`] attributes and bounds a comparison.
#[derive(Clone, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub struct CompareOptions {
    /// The `agent_id` of every proposal. Must not be blank or contain control characters.
    pub author: String,
    /// The note of every proposal.
    pub note: Option<String>,
    pub limits: CompareLimits,
}

impl CompareOptions {
    pub fn new(author: impl Into<String>) -> Self {
        Self {
            author: author.into(),
            note: None,
            limits: CompareLimits::default(),
        }
    }
}

/// A difference the proposals do not carry. `slide` and `shape` are original ids, except for
/// what only the revised deck has, which is named by its revised position and name.
#[derive(Clone, Debug, Eq, PartialEq, Serialize)]
#[serde(
    tag = "code",
    rename_all = "kebab-case",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum CompareDiagnostic {
    SlideAdded {
        index: usize,
    },
    SlideLayoutChanged {
        slide: String,
    },
    SlideBackgroundChanged {
        slide: String,
    },
    ShapeAdded {
        slide: String,
        name: String,
    },
    /// The matched shapes differ in kind, so neither is edited.
    ShapeReplaced {
        slide: String,
        shape: String,
    },
    /// Rotation or flip.
    ShapeTransformChanged {
        slide: String,
        shape: String,
    },
    /// Fill, outline, preset geometry or adjustments.
    ShapeFormattingChanged {
        slide: String,
        shape: String,
    },
    /// Run formatting, alignment, levels or bullets the text proposals do not reproduce.
    TextFormattingChanged {
        slide: String,
        shape: String,
    },
    /// A different number of text bodies.
    TextStructureChanged {
        slide: String,
        shape: String,
    },
    PictureChanged {
        slide: String,
        shape: String,
    },
    TableChanged {
        slide: String,
        shape: String,
    },
    /// A chart, diagram or other graphic frame.
    GraphicChanged {
        slide: String,
        shape: String,
    },
    /// A difference the deck refuses to propose.
    EditRefused {
        slide: String,
        message: String,
    },
}

/// The original deck with the differences registered as pending proposals.
pub struct PptxCompare {
    pub presentation: Presentation,
    /// Ids of the proposals the comparison registered: one per changed slide in deck order,
    /// then one for slide deletions and order.
    pub proposals: Vec<String>,
    pub diagnostics: Vec<CompareDiagnostic>,
    /// Diagnostics dropped past `limits.max_diagnostics`.
    pub diagnostics_truncated: usize,
}

#[derive(Clone)]
struct TextCheck {
    slide: String,
    shape: String,
    story: String,
    revised: StorySnapshot,
}

struct Context<'a> {
    original: &'a Presentation,
    revised: &'a Presentation,
    diagnostics: Vec<CompareDiagnostic>,
    dropped: usize,
    max_diagnostics: usize,
    /// Revised stories whose text is proposed, by slide, shape and story id in the original.
    text_checks: Vec<TextCheck>,
}

impl Context<'_> {
    fn diagnose(&mut self, diagnostic: CompareDiagnostic) {
        if self.diagnostics.len() < self.max_diagnostics {
            self.diagnostics.push(diagnostic);
        } else {
            self.dropped += 1;
        }
    }

    fn media<'p>(presentation: &'p Presentation, path: Option<&str>) -> Option<&'p [u8]> {
        let path = path?;
        presentation
            .media()
            .iter()
            .find(|part| part.part_path == path)
            .map(|part| part.bytes.as_slice())
    }
}

fn refused(code: EditFailureCode, message: String) -> Error {
    Error::Refused { code, message }
}

fn limit_exceeded(name: &str, message: String) -> Error {
    refused(
        EditFailureCode::LimitExceeded,
        format!("limits.{name}: {message}"),
    )
}

fn validate(options: &CompareOptions) -> Result<()> {
    let author = &options.author;
    if author.trim().is_empty() || author.chars().any(char::is_control) {
        return Err(refused(
            EditFailureCode::InvalidStep,
            "author must not be blank or contain control characters".into(),
        ));
    }
    let limits = options.limits;
    for (name, value, ceiling) in [
        (
            "maxInputBytes",
            limits.max_input_bytes,
            CEILINGS.max_input_bytes,
        ),
        ("maxSlides", limits.max_slides, CEILINGS.max_slides),
        ("maxShapes", limits.max_shapes, CEILINGS.max_shapes),
        ("maxChanges", limits.max_changes, CEILINGS.max_changes),
        ("maxProposals", limits.max_proposals, CEILINGS.max_proposals),
        (
            "maxDiagnostics",
            limits.max_diagnostics,
            CEILINGS.max_diagnostics,
        ),
    ] {
        if value == 0 || value > ceiling {
            return Err(refused(
                EditFailureCode::InvalidStep,
                format!("limits.{name} must be 1 to {ceiling}"),
            ));
        }
    }
    Ok(())
}

fn count_shapes(shapes: &[ShapeSnapshot]) -> usize {
    shapes
        .iter()
        .map(|shape| 1 + count_shapes(&shape.children))
        .sum()
}

fn check_size(snapshot: &DeckSnapshot, which: &str, limits: &CompareLimits) -> Result<()> {
    if snapshot.slides.len() > limits.max_slides {
        return Err(limit_exceeded(
            "maxSlides",
            format!(
                "the {which} deck has more than {} slides",
                limits.max_slides
            ),
        ));
    }
    let shapes: usize = snapshot
        .slides
        .iter()
        .map(|slide| count_shapes(&slide.shapes))
        .sum();
    if shapes > limits.max_shapes {
        return Err(limit_exceeded(
            "maxShapes",
            format!(
                "the {which} deck has more than {} shapes",
                limits.max_shapes
            ),
        ));
    }
    Ok(())
}

/// The `p:sldId` a session slide id ends with.
fn source_slide_id(id: &str) -> &str {
    id.rsplit(':').next().unwrap_or(id)
}

type MatchKey<'a, T> = &'a dyn Fn(&T) -> Option<String>;

/// Pairs items by a primary key, then by a fallback, each only where it is unique on both sides.
fn pair<T>(original: &[T], revised: &[T], keys: &[MatchKey<'_, T>]) -> Vec<(usize, usize)> {
    let mut pairs = Vec::new();
    let mut left: BTreeSet<usize> = (0..original.len()).collect();
    let mut right: BTreeSet<usize> = (0..revised.len()).collect();
    for key in keys {
        let unique = |items: &[T], free: &BTreeSet<usize>| {
            let mut found: HashMap<String, Option<usize>> = HashMap::new();
            for &index in free {
                if let Some(value) = key(&items[index]) {
                    found
                        .entry(value)
                        .and_modify(|at| *at = None)
                        .or_insert(Some(index));
                }
            }
            found
        };
        let before = unique(original, &left);
        let after = unique(revised, &right);
        for (value, at) in before {
            if let (Some(from), Some(Some(to))) = (at, after.get(&value)) {
                pairs.push((from, *to));
                left.remove(&from);
                right.remove(to);
            }
        }
    }
    pairs.sort_unstable();
    pairs
}

fn effective_rect(shape: &ShapeSnapshot) -> ShapeRect {
    match &shape.inherited {
        Some(inherited) => ShapeRect {
            x: inherited.x,
            y: inherited.y,
            width: inherited.width,
            height: inherited.height,
        },
        None => ShapeRect {
            x: shape.x,
            y: shape.y,
            width: shape.width,
            height: shape.height,
        },
    }
}

fn paragraph_text(paragraph: &pptx_edit::ParagraphSnapshot) -> String {
    paragraph.runs.iter().map(|run| run.text.as_str()).collect()
}

fn utf16(text: &str) -> u32 {
    text.encode_utf16().count() as u32
}

/// Replaces the changed span of each differing paragraph, last first so earlier offsets hold.
fn paragraph_edits(before: &StorySnapshot, after: &StorySnapshot) -> Option<Vec<ProposalEdit>> {
    if before.paragraphs.len() != after.paragraphs.len() {
        return None;
    }
    let mut starts = Vec::with_capacity(before.paragraphs.len());
    let mut offset = 0u32;
    for paragraph in &before.paragraphs {
        starts.push(offset);
        offset += utf16(&paragraph_text(paragraph)) + 1;
    }
    if offset != before.length {
        return None;
    }
    let mut edits = Vec::new();
    for (index, (old, new)) in before
        .paragraphs
        .iter()
        .zip(&after.paragraphs)
        .enumerate()
        .rev()
    {
        let (old, new) = (paragraph_text(old), paragraph_text(new));
        if old == new {
            continue;
        }
        let prefix: usize = old
            .chars()
            .zip(new.chars())
            .take_while(|(a, b)| a == b)
            .map(|(a, _)| a.len_utf8())
            .sum();
        let suffix: usize = old[prefix..]
            .chars()
            .rev()
            .zip(new[prefix..].chars().rev())
            .take_while(|(a, b)| a == b)
            .map(|(a, _)| a.len_utf8())
            .sum();
        let start = starts[index] + utf16(&old[..prefix]);
        edits.push(ProposalEdit::ReplaceText {
            story_id: before.id.clone(),
            start,
            end: start + utf16(&old[prefix..old.len() - suffix]),
            text: new[prefix..new.len() - suffix].to_owned(),
            style: run_style(&after.paragraphs[index], prefix, new.len() - suffix),
        });
    }
    Some(edits)
}

/// The style of the revised run holding the whole byte span, when one does.
fn run_style(
    paragraph: &pptx_edit::ParagraphSnapshot,
    start: usize,
    end: usize,
) -> Option<TextStyle> {
    if start == end {
        return None;
    }
    let mut offset = 0;
    for run in &paragraph.runs {
        let next = offset + run.text.len();
        if start >= offset && end <= next {
            return Some(run.style.clone());
        }
        offset = next;
    }
    None
}

fn story_edits(before: &StorySnapshot, after: &StorySnapshot) -> Option<Vec<ProposalEdit>> {
    if let Some(edits) = paragraph_edits(before, after) {
        return Some(edits);
    }
    if after.paragraphs.is_empty()
        || after.paragraphs.len() > MAX_STORY_PARAGRAPHS
        || after
            .paragraphs
            .iter()
            .any(|paragraph| paragraph.runs.len() > MAX_PARAGRAPH_RUNS)
    {
        return None;
    }
    Some(vec![ProposalEdit::SetStoryParagraphs {
        story_id: before.id.clone(),
        paragraphs: after
            .paragraphs
            .iter()
            .map(|paragraph| TextParagraphDraft {
                alignment: paragraph.alignment.clone(),
                bullet: None,
                runs: paragraph
                    .runs
                    .iter()
                    .map(|run| TextRunDraft {
                        text: run.text.clone(),
                        style: run.style.clone(),
                    })
                    .collect(),
            })
            .collect(),
    }])
}

fn shape_differences(
    context: &mut Context<'_>,
    slide: &str,
    before: &ShapeSnapshot,
    after: &ShapeSnapshot,
    edits: &mut Vec<ProposalEdit>,
) {
    let shape = || before.id.clone();
    if before.kind != after.kind {
        context.diagnose(CompareDiagnostic::ShapeReplaced {
            slide: slide.to_owned(),
            shape: shape(),
        });
        return;
    }
    let rect = effective_rect(after);
    if effective_rect(before) != rect {
        edits.push(ProposalEdit::SetShapeRect {
            slide_id: slide.to_owned(),
            shape_id: before.id.clone(),
            rect,
        });
    }
    if before.rotation_deg != after.rotation_deg
        || before.flip_h != after.flip_h
        || before.flip_v != after.flip_v
    {
        context.diagnose(CompareDiagnostic::ShapeTransformChanged {
            slide: slide.to_owned(),
            shape: shape(),
        });
    }
    if before.geometry != after.geometry
        || before.adjust_values != after.adjust_values
        || before.resolved_fill_color != after.resolved_fill_color
        || before.resolved_outline_color != after.resolved_outline_color
    {
        context.diagnose(CompareDiagnostic::ShapeFormattingChanged {
            slide: slide.to_owned(),
            shape: shape(),
        });
    }
    match before.kind {
        ShapeKind::Picture => {
            let old = Context::media(context.original, before.media_part_path.as_deref());
            let new = Context::media(context.revised, after.media_part_path.as_deref());
            if old != new || before.blip_effects != after.blip_effects {
                context.diagnose(CompareDiagnostic::PictureChanged {
                    slide: slide.to_owned(),
                    shape: shape(),
                });
            }
        }
        ShapeKind::GraphicFrame => {
            let texts = |shape: &ShapeSnapshot| {
                shape
                    .text_stories
                    .iter()
                    .map(StorySnapshot::plain_text)
                    .collect::<Vec<_>>()
            };
            if before.table_structure.is_some() || after.table_structure.is_some() {
                if before.table_structure != after.table_structure || texts(before) != texts(after)
                {
                    context.diagnose(CompareDiagnostic::TableChanged {
                        slide: slide.to_owned(),
                        shape: shape(),
                    });
                }
            } else if format!("{:?}", before.graphic) != format!("{:?}", after.graphic) {
                context.diagnose(CompareDiagnostic::GraphicChanged {
                    slide: slide.to_owned(),
                    shape: shape(),
                });
            }
            return;
        }
        ShapeKind::Group => {
            children(context, slide, before, after, edits);
            return;
        }
        ShapeKind::Shape => {}
    }
    if before.text_stories.len() != after.text_stories.len() {
        context.diagnose(CompareDiagnostic::TextStructureChanged {
            slide: slide.to_owned(),
            shape: shape(),
        });
        return;
    }
    for (old, new) in before.text_stories.iter().zip(&after.text_stories) {
        if old.plain_text() == new.plain_text() {
            if story_format(old) != story_format(new) {
                context.diagnose(CompareDiagnostic::TextFormattingChanged {
                    slide: slide.to_owned(),
                    shape: shape(),
                });
            }
            continue;
        }
        match story_edits(old, new) {
            Some(story) => {
                edits.extend(story);
                context.text_checks.push(TextCheck {
                    slide: slide.to_owned(),
                    shape: shape(),
                    story: old.id.clone(),
                    revised: new.clone(),
                });
            }
            None => context.diagnose(CompareDiagnostic::TextStructureChanged {
                slide: slide.to_owned(),
                shape: shape(),
            }),
        }
    }
}

/// A paragraph's formatting without its text: alignment, level, bullet and run styles in order.
type ParagraphFormat<'a> = (
    &'a Option<String>,
    u32,
    &'a Option<String>,
    Vec<&'a TextStyle>,
);

fn story_format(story: &StorySnapshot) -> Vec<ParagraphFormat<'_>> {
    story
        .paragraphs
        .iter()
        .map(|paragraph| {
            let mut styles: Vec<&TextStyle> = Vec::new();
            for run in paragraph.runs.iter().filter(|run| !run.text.is_empty()) {
                if styles.last() != Some(&&run.style) {
                    styles.push(&run.style);
                }
            }
            (
                &paragraph.alignment,
                paragraph.level,
                &paragraph.bullet_json,
                styles,
            )
        })
        .collect()
}

fn find_story<'a>(shapes: &'a [ShapeSnapshot], id: &str) -> Option<&'a StorySnapshot> {
    shapes.iter().find_map(|shape| {
        shape
            .text_stories
            .iter()
            .find(|story| story.id == id)
            .or_else(|| find_story(&shape.children, id))
    })
}

/// Reports the proposed stories on `slide` whose previewed formatting differs from the revised.
fn check_text_format(
    context: &mut Context<'_>,
    presentation: &Presentation,
    id: &str,
    slide: &str,
) {
    let checks: Vec<_> = context
        .text_checks
        .iter()
        .filter(|check| check.slide == slide)
        .cloned()
        .collect();
    if checks.is_empty() {
        return;
    }
    let Ok(preview) = presentation.preview_proposal(id) else {
        return;
    };
    for TextCheck {
        slide,
        shape,
        story,
        revised,
    } in checks
    {
        let previewed = preview
            .snapshot
            .slides
            .iter()
            .find_map(|candidate| find_story(&candidate.shapes, &story));
        if previewed.is_none_or(|story| story_format(story) != story_format(&revised)) {
            context.diagnose(CompareDiagnostic::TextFormattingChanged { slide, shape });
        }
    }
}

fn match_shapes(before: &[ShapeSnapshot], after: &[ShapeSnapshot]) -> Vec<(usize, usize)> {
    pair(
        before,
        after,
        &[
            &|shape: &ShapeSnapshot| Some(shape.source_id.to_string()),
            &|shape: &ShapeSnapshot| Some(shape.name.clone()),
        ],
    )
}

fn children(
    context: &mut Context<'_>,
    slide: &str,
    before: &ShapeSnapshot,
    after: &ShapeSnapshot,
    edits: &mut Vec<ProposalEdit>,
) {
    let pairs = match_shapes(&before.children, &after.children);
    for &(from, to) in &pairs {
        shape_differences(
            context,
            slide,
            &before.children[from],
            &after.children[to],
            edits,
        );
    }
    let matched: BTreeSet<usize> = pairs.iter().map(|(_, to)| *to).collect();
    let kept: BTreeSet<usize> = pairs.iter().map(|(from, _)| *from).collect();
    for (index, shape) in before.children.iter().enumerate() {
        if !kept.contains(&index) {
            edits.push(ProposalEdit::RemoveShape {
                slide_id: slide.to_owned(),
                shape_id: shape.id.clone(),
            });
        }
    }
    for (index, shape) in after.children.iter().enumerate() {
        if !matched.contains(&index) {
            context.diagnose(CompareDiagnostic::ShapeAdded {
                slide: slide.to_owned(),
                name: shape.name.clone(),
            });
        }
    }
}

fn slide_differences(
    context: &mut Context<'_>,
    before: &SlideSnapshot,
    after: &SlideSnapshot,
) -> Vec<ProposalEdit> {
    let slide = before.id.as_str();
    let mut edits = Vec::new();
    let mut removals = Vec::new();
    if before.layout_part_path != after.layout_part_path {
        context.diagnose(CompareDiagnostic::SlideLayoutChanged {
            slide: slide.to_owned(),
        });
    }
    if before.background != after.background {
        context.diagnose(CompareDiagnostic::SlideBackgroundChanged {
            slide: slide.to_owned(),
        });
    }
    let pairs = match_shapes(&before.shapes, &after.shapes);
    for &(from, to) in &pairs {
        shape_differences(
            context,
            slide,
            &before.shapes[from],
            &after.shapes[to],
            &mut edits,
        );
    }
    let kept: BTreeSet<usize> = pairs.iter().map(|(from, _)| *from).collect();
    let matched: BTreeSet<usize> = pairs.iter().map(|(_, to)| *to).collect();
    for (index, shape) in before.shapes.iter().enumerate() {
        if !kept.contains(&index) {
            removals.push(ProposalEdit::RemoveShape {
                slide_id: slide.to_owned(),
                shape_id: shape.id.clone(),
            });
        }
    }
    for (index, shape) in after.shapes.iter().enumerate() {
        if !matched.contains(&index) {
            context.diagnose(CompareDiagnostic::ShapeAdded {
                slide: slide.to_owned(),
                name: shape.name.clone(),
            });
        }
    }
    if before.notes != after.notes {
        edits.push(ProposalEdit::SetSlideNotes {
            slide_id: slide.to_owned(),
            text: after.notes.clone(),
        });
    }
    edits.extend(removals);
    edits
}

/// Slide deletions, then moves that put the kept slides in the revised order.
fn deck_edits(before: &DeckSnapshot, pairs: &[(usize, usize)]) -> Vec<ProposalEdit> {
    let kept: BTreeSet<usize> = pairs.iter().map(|(from, _)| *from).collect();
    let mut edits: Vec<_> = before
        .slides
        .iter()
        .enumerate()
        .filter(|(index, _)| !kept.contains(index))
        .map(|(_, slide)| ProposalEdit::DeleteSlide {
            slide_id: slide.id.clone(),
        })
        .collect();
    let mut order = pairs.to_vec();
    order.sort_by_key(|(_, to)| *to);
    if order.windows(2).any(|pair| pair[0].0 > pair[1].0) {
        let mut previous: Option<String> = None;
        for (from, _) in order {
            let slide_id = before.slides[from].id.clone();
            edits.push(ProposalEdit::MoveSlide {
                slide_id: slide_id.clone(),
                after_slide_id: previous.replace(slide_id),
            });
        }
    }
    edits
}

/// Opens `original`, matches slides by `p:sldId` then position and shapes by id then name, and
/// registers text, position, size, notes, shape removal, slide deletion and slide order
/// differences as proposals by `options.author`. Anything else is a diagnostic.
pub fn compare_pptx(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> Result<PptxCompare> {
    validate(options)?;
    let limits = options.limits;
    for (which, bytes) in [("original", original), ("revised", revised)] {
        if bytes.len() > limits.max_input_bytes {
            return Err(limit_exceeded(
                "maxInputBytes",
                format!(
                    "the {which} package is {} bytes, more than {}",
                    bytes.len(),
                    limits.max_input_bytes
                ),
            ));
        }
    }
    let presentation = Presentation::open(original)?;
    let other = Presentation::open(revised)?;
    let before = presentation.snapshot()?;
    let after = other.snapshot()?;
    check_size(&before, "original", &limits)?;
    check_size(&after, "revised", &limits)?;

    let mut context = Context {
        original: &presentation,
        revised: &other,
        diagnostics: Vec::new(),
        dropped: 0,
        max_diagnostics: limits.max_diagnostics,
        text_checks: Vec::new(),
    };
    let mut pairs = pair(
        &before.slides,
        &after.slides,
        &[&|slide: &SlideSnapshot| Some(source_slide_id(&slide.id).to_owned())],
    );
    let left: BTreeSet<usize> = pairs.iter().map(|(from, _)| *from).collect();
    let right: BTreeSet<usize> = pairs.iter().map(|(_, to)| *to).collect();
    for index in 0..before.slides.len().min(after.slides.len()) {
        if !left.contains(&index) && !right.contains(&index) {
            pairs.push((index, index));
        }
    }
    pairs.sort_unstable();
    for (index, _) in after.slides.iter().enumerate() {
        if !pairs.iter().any(|(_, to)| *to == index) {
            context.diagnose(CompareDiagnostic::SlideAdded { index });
        }
    }

    let mut batches: Vec<(String, Vec<ProposalEdit>)> = Vec::new();
    for &(from, to) in &pairs {
        let edits = slide_differences(&mut context, &before.slides[from], &after.slides[to]);
        if !edits.is_empty() {
            batches.push((before.slides[from].id.clone(), edits));
        }
    }
    let deck = deck_edits(&before, &pairs);
    if !deck.is_empty() {
        batches.push((String::new(), deck));
    }
    let changes: usize = batches.iter().map(|(_, edits)| edits.len()).sum();
    if changes > limits.max_changes {
        return Err(limit_exceeded(
            "maxChanges",
            format!(
                "the differences need {changes} edits, more than {}",
                limits.max_changes
            ),
        ));
    }
    let proposal_count: usize = batches
        .iter()
        .map(|(_, edits)| edits.len().div_ceil(MAX_PROPOSAL_EDITS))
        .sum();
    if proposal_count > limits.max_proposals {
        return Err(limit_exceeded(
            "maxProposals",
            format!(
                "the differences need {proposal_count} proposals, more than {}",
                limits.max_proposals
            ),
        ));
    }

    let request = |edits: Vec<ProposalEdit>| ProposalRequest {
        agent_id: options.author.clone(),
        note: options.note.clone(),
        edits,
    };
    let mut proposals = Vec::new();
    for (slide, edits) in batches {
        for chunk in edits.chunks(MAX_PROPOSAL_EDITS) {
            let mut accepted = chunk.to_vec();
            if presentation
                .session
                .check_proposal(&request(accepted.clone()))
                .is_err()
            {
                accepted.clear();
                for edit in chunk {
                    match presentation
                        .session
                        .check_proposal(&request(vec![edit.clone()]))
                    {
                        Ok(()) => accepted.push(edit.clone()),
                        Err(error) => context.diagnose(CompareDiagnostic::EditRefused {
                            slide: slide.clone(),
                            message: error.to_string(),
                        }),
                    }
                }
            }
            if accepted.is_empty() {
                continue;
            }
            match presentation.propose(request(accepted)) {
                Ok(proposal) => {
                    check_text_format(&mut context, &presentation, &proposal.id, &slide);
                    proposals.push(proposal.id);
                }
                Err(error) => context.diagnose(CompareDiagnostic::EditRefused {
                    slide: slide.clone(),
                    message: error.to_string(),
                }),
            }
        }
    }
    let diagnostics = std::mem::take(&mut context.diagnostics);
    let diagnostics_truncated = context.dropped;
    Ok(PptxCompare {
        presentation,
        proposals,
        diagnostics,
        diagnostics_truncated,
    })
}
