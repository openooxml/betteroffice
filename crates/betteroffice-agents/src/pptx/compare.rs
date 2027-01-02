use std::collections::{HashMap, VecDeque};
use std::hash::Hash;
use std::sync::LazyLock;

use betteroffice_pptx::{
    DeckSnapshot, ParagraphSnapshot, Presentation, ShapeRect, ShapeSnapshot, SlideSnapshot,
    StorySnapshot, TextParagraphDraft, TextRunDraft, TextStyle,
};
use pptx_edit::DeckSession;
use pptx_edit::paragraph::field_spans;
use pptx_parse::{
    GraphicFrameData, PictureFill, RunProperties, ShapeNode, Slide, SlideSource, SourceShape,
    TextParagraph, TextRun,
};

use self::differences::{Link, differences, links};
use super::{Anchor, Edit, PptxAgentPresentation, ProposalEdit, ProposeRequest};
use crate::proposals::validate;
use crate::{CompareOptions, DocumentToolError, Result};

mod differences;

pub type Comparison = crate::Comparison<ProposeRequest, Anchor>;

/// As many as can wait at a time: 64 proposals of 32.
const MAX_EDITS: usize = 2_048;
const EDITS: usize = 32;

impl PptxAgentPresentation {
    /// Finds what `revised` changed. Texts, notes, the place and size of shapes, removed shapes and
    /// slides, and the order of slides come as requests, tried on a copy first. The differences are
    /// what is left once all requests are accepted.
    ///
    /// Both decks are compared as saving writes them: slides are paired by the ID in the file,
    /// shapes by theirs. Results of fields, such as slide numbers, do not count as text. A text in
    /// which a link or field would come to stand on other words, each text of a shape with an
    /// equation, and a table with other rows or columns are only named. Not looked at are what
    /// equations say and where in a paragraph they stand, highlights, links of whole shapes, the
    /// format of notes, sections, animations, transitions, and media other than pictures. Templates
    /// whose parts another program numbered anew count as different.
    ///
    /// Slides and shapes added since the file was written get their ID there at the next saving, in
    /// order: `revised` has to come from a file saved after the last one was added.
    pub fn compare(
        &self,
        revised: &PptxAgentPresentation,
        options: &CompareOptions,
    ) -> Result<Comparison> {
        validate(&options.author, options.note.as_deref(), 1)?;
        let (deck, other) = (&self.presentation, &revised.presentation);
        let mut found = Comparison::new(deck.version().to_string());
        let session = deck.fork_session()?;
        let mut old = Side::read(deck, &session)?;
        let new = Side::read(other, &other.fork_session()?)?;
        let mut edits = edits(&old, &new).into_iter();
        let mut taken = Vec::new();
        while taken.len() < MAX_EDITS
            && let Some(edit) = edits.next()
        {
            if session.apply_proposal_edit(&edit).is_ok() {
                taken.push(edit);
            }
        }
        found.truncated = edits.len() > 0;
        if !taken.is_empty() {
            let requests = taken.chunks(EDITS).map(|edits| ProposeRequest {
                author: options.author.clone(),
                note: options.note.clone(),
                edits: edits.iter().cloned().map(Edit::Typed).collect(),
            });
            found.requests = requests.collect();
            old = Side::read(deck, &session)?;
        }
        differences(&mut found, &old, &new);
        Ok(found)
    }
}

/// A deck as it is open, which has the IDs a request names, and as saving writes it. Slides and
/// shapes stand in the same order in both.
struct Side {
    open: DeckSnapshot,
    file: Presentation,
    saved: DeckSnapshot,
}

fn same_tree(open: &[ShapeSnapshot], saved: &[ShapeSnapshot]) -> bool {
    let mut pairs = open.iter().zip(saved);
    open.len() == saved.len() && pairs.all(|(a, b)| same_tree(&a.children, &b.children))
}

#[derive(Clone, Copy)]
struct Page<'a> {
    side: &'a Side,
    /// The ID in the file.
    key: u32,
    open: &'a SlideSnapshot,
    saved: &'a SlideSnapshot,
    source: &'a Slide,
    /// What the file has that `source` leaves out.
    inventory: Option<&'a SlideSource>,
}

struct Item<'a> {
    page: Page<'a>,
    open: &'a ShapeSnapshot,
    saved: &'a ShapeSnapshot,
    node: &'a ShapeNode,
    /// What the file has that `node` leaves out.
    source: Option<&'a SourceShape>,
    parent: Option<usize>,
}

impl Side {
    fn read(deck: &Presentation, session: &DeckSession) -> Result<Self> {
        let file = Presentation::open(&deck.save_session(session)?)?;
        let open = session.snapshot().map_err(betteroffice_pptx::Error::from)?;
        let saved = file.snapshot()?;
        let slides = || open.slides.iter().zip(&saved.slides);
        if !slides().all(|(open, saved)| same_tree(&open.shapes, &saved.shapes)) {
            return Err(DocumentToolError::new(
                "UNSUPPORTED_DECK",
                "An earlier version stored this deck without its connectors. Save it, open the \
                 file and compare that.",
            ));
        }
        Ok(Self { open, file, saved })
    }

    fn pages(&self) -> Vec<Page<'_>> {
        let package = self.file.package();
        let sources = package.presentation.slides.iter().zip(&package.slides);
        let slides = self.open.slides.iter().zip(&self.saved.slides).zip(sources);
        let pages = slides.map(|((open, saved), (reference, source))| Page {
            side: self,
            key: reference.id,
            open,
            saved,
            source,
            inventory: package.slide_source(&source.part_path),
        });
        pages.collect()
    }

    fn media(&self, path: Option<&str>) -> Option<&[u8]> {
        let mut parts = self.file.media().iter();
        let part = parts.find(|part| Some(&*part.part_path) == path)?;
        Some(&part.bytes)
    }

    fn fill<'a>(&'a self, fill: &'a PictureFill) -> impl PartialEq + 'a {
        let bytes = self.media(fill.media_part_path.as_deref());
        (
            bytes,
            &fill.crop,
            &fill.fill_rect,
            &fill.tile,
            &fill.effects,
        )
    }

    fn layout<'a>(&'a self, page: &Page<'_>) -> impl PartialEq + use<'a> {
        let mut layouts = self.file.package().layouts.iter();
        let path = page.source.layout_part_path.as_ref();
        let layout = layouts.find(|layout| Some(&layout.part_path) == path);
        layout.map(|layout| (&layout.name, &layout.layout_type))
    }

    /// Where a run of a slide leads. A slide is named by its ID, other parts and pages by the
    /// target as it is written.
    fn link(&self, slide: &Slide, run: &TextRun) -> Option<(Option<String>, Option<String>)> {
        let package = self.file.package();
        let id = run.properties.hyperlink_relationship_id.as_ref();
        let relationship = id.and_then(|id| {
            let mut all = package.relationships.get(&slide.part_path)?.iter();
            all.find(|relationship| relationship.id == *id)
        });
        let target = relationship.map(|to| {
            let mut slides = package.presentation.slides.iter();
            let slide = slides.find(|slide| Some(&slide.part_path) == to.resolved_target.as_ref());
            slide.map_or_else(|| to.target.clone(), |slide| format!("#{}", slide.id))
        });
        let action = run.properties.hyperlink_action.clone();
        let action = action.filter(|action| !action.is_empty());
        (target.is_some() || action.is_some()).then_some((target, action))
    }
}

impl<'a> Page<'a> {
    /// All shapes, each group before what lies in it.
    fn items(&self) -> Vec<Item<'a>> {
        let mut all = Vec::new();
        let sources = self.inventory.map_or(&[][..], |source| &source.shapes);
        let shapes = (&*self.open.shapes, &*self.saved.shapes);
        collect(&mut all, *self, None, shapes, &self.source.shapes, sources);
        all
    }
}

fn collect<'a>(
    all: &mut Vec<Item<'a>>,
    page: Page<'a>,
    parent: Option<usize>,
    (open, saved): (&'a [ShapeSnapshot], &'a [ShapeSnapshot]),
    nodes: &'a [ShapeNode],
    sources: &'a [SourceShape],
) {
    let shapes = open.iter().zip(saved).zip(nodes).enumerate();
    for (i, ((open, saved), node)) in shapes {
        let source = sources.get(i);
        let at = all.len();
        all.push(Item {
            page,
            open,
            saved,
            node,
            source,
            parent,
        });
        if let ShapeNode::Group(group) = node {
            let children = (&*open.children, &*saved.children);
            let sources = source.map_or(&[][..], |source| &source.children);
            collect(all, page, Some(at), children, &group.children, sources);
        }
    }
}

type Omitted<'a> = (&'a str, Option<(usize, usize)>, usize);

impl<'a> Item<'a> {
    /// The texts of a shape or of the cells of a table, in the order of its stories.
    fn texts(&self) -> Vec<Text<'a>> {
        let bodies: Vec<_> = match self.node {
            ShapeNode::Shape(shape) => shape.text.iter().collect(),
            ShapeNode::GraphicFrame(frame) => match &frame.data {
                GraphicFrameData::Table(table) => {
                    let cells = table.rows.iter().flat_map(|row| &row.cells);
                    cells.map(|cell| &cell.text).collect()
                }
                _ => Vec::new(),
            },
            _ => Vec::new(),
        };
        let texts = bodies.into_iter().zip(&self.saved.text_stories);
        let texts = texts.map(|(body, saved)| {
            let mut paragraphs: Vec<_> = body.paragraphs.iter().collect();
            let exists = !paragraphs.is_empty();
            if !exists {
                paragraphs.push(&EMPTY);
            }
            Text {
                exists,
                links: links(&self.page, &paragraphs),
                paragraphs,
                saved,
            }
        });
        texts.collect()
    }

    /// How many cells each row of a table has.
    fn grid(&self) -> Vec<usize> {
        let ShapeNode::GraphicFrame(frame) = self.node else {
            return Vec::new();
        };
        let GraphicFrameData::Table(table) = &frame.data else {
            return Vec::new();
        };
        table.rows.iter().map(|row| row.cells.len()).collect()
    }

    /// Equations and the like: the element, the cell and the paragraph.
    fn omitted(&self) -> Vec<Omitted<'a>> {
        let all = self
            .source
            .into_iter()
            .flat_map(|source| &source.omitted_inlines);
        let all = all.map(|inline| (&*inline.element, inline.cell, inline.paragraph));
        all.collect()
    }

    fn inherits_place(&self) -> bool {
        self.saved.inherited.is_some()
    }

    /// The area of a group in which its shapes have their places: with another one they are drawn
    /// larger or smaller.
    fn inner(&self) -> Option<[Option<i64>; 4]> {
        let ShapeNode::Group(group) = self.node else {
            return None;
        };
        let place = &group.base.transform;
        Some([
            place.child_x,
            place.child_y,
            place.child_width,
            place.child_height,
        ])
    }
}

/// For every old key the place of the same one among the new. Keys that repeat are paired in order.
fn pair<K: Eq + Hash>(
    old: impl Iterator<Item = K>,
    new: impl Iterator<Item = K>,
) -> Vec<Option<usize>> {
    let mut places: HashMap<K, VecDeque<usize>> = HashMap::new();
    for (place, key) in new.enumerate() {
        places.entry(key).or_default().push_back(place);
    }
    old.map(|key| places.get_mut(&key)?.pop_front()).collect()
}

fn back(to: &[Option<usize>], count: usize) -> Vec<Option<usize>> {
    let mut from = vec![None; count];
    for (old, new) in to.iter().enumerate() {
        if let Some(new) = new {
            from[*new] = Some(old);
        }
    }
    from
}

/// The shapes of one slide on both sides, paired wherever they lie, in a group or not.
struct Shapes<'a> {
    old: Vec<Item<'a>>,
    new: Vec<Item<'a>>,
    to: Vec<Option<usize>>,
    from: Vec<Option<usize>>,
}

impl<'a> Shapes<'a> {
    fn new(old: &Page<'a>, new: &Page<'a>) -> Self {
        let (old, new) = (old.items(), new.items());
        let [a, b] = [&old, &new].map(|items| {
            let keys = items.iter();
            keys.map(|item| (item.saved.source_id, item.saved.kind as u8))
        });
        let to = pair(a, b);
        let from = back(&to, new.len());
        Self { old, new, to, from }
    }

    fn pairs(&self) -> impl Iterator<Item = (&Item<'a>, &Item<'a>)> {
        let pairs = self.old.iter().zip(&self.to);
        pairs.filter_map(move |(old, to)| Some((old, &self.new[(*to)?])))
    }

    /// Whether both shapes lie on the slide itself or in the same group.
    fn same_group(&self, old: &Item<'_>, new: &Item<'_>) -> bool {
        match (old.parent, new.parent) {
            (Some(old), Some(new)) => self.to[old] == Some(new),
            (old, new) => old == new,
        }
    }

    fn removed(&self) -> Vec<&Item<'a>> {
        lone(&self.old, &self.to)
    }

    fn added(&self) -> Vec<&Item<'a>> {
        lone(&self.new, &self.from)
    }
}

/// The outermost shapes that the other side does not have, nor any shape in them.
fn lone<'i, 'a>(items: &'i [Item<'a>], partners: &[Option<usize>]) -> Vec<&'i Item<'a>> {
    let mut lone: Vec<_> = partners.iter().map(Option::is_none).collect();
    for (at, item) in items.iter().enumerate().rev() {
        if let (false, Some(parent)) = (lone[at], item.parent) {
            lone[parent] = false;
        }
    }
    let items = items.iter().enumerate();
    let outermost = items.filter(|(at, item)| lone[*at] && !item.parent.is_some_and(|p| lone[p]));
    outermost.map(|(_, item)| item).collect()
}

fn edits(old: &Side, new: &Side) -> Vec<ProposalEdit> {
    let (old, new) = (old.pages(), new.pages());
    let to = pair(old.iter().map(|p| p.key), new.iter().map(|p| p.key));
    let mut edits = Vec::new();
    for (page, to) in old.iter().zip(&to) {
        let slide_id = page.open.id.clone();
        let Some(new) = to.map(|to| &new[to]) else {
            edits.push(ProposalEdit::DeleteSlide { slide_id });
            continue;
        };
        shape_edits(&mut edits, &slide_id, &Shapes::new(page, new));
        if page.saved.notes != new.saved.notes {
            let text = new.saved.notes.clone();
            edits.push(ProposalEdit::SetSlideNotes { slide_id, text });
        }
    }
    let from = back(&to, new.len());
    let wanted = || from.iter().flatten().copied();
    let kept = (0..old.len()).filter(|&at| to[at].is_some());
    let moved = crate::order::moved(kept, wanted());
    let mut before = None;
    for at in wanted() {
        let slide_id = old[at].open.id.clone();
        if moved.contains(&at) {
            edits.push(ProposalEdit::MoveSlide {
                slide_id: slide_id.clone(),
                after_slide_id: before,
            });
        }
        before = Some(slide_id);
    }
    edits
}

fn shape_edits(edits: &mut Vec<ProposalEdit>, slide_id: &str, shapes: &Shapes<'_>) {
    for item in shapes.removed() {
        // What lies in a group stays there: the engine cannot take it out.
        if item.parent.is_none() {
            edits.push(ProposalEdit::RemoveShape {
                slide_id: slide_id.to_owned(),
                shape_id: item.open.id.clone(),
            });
        }
    }
    for (old, new) in shapes.pairs() {
        let free = old.parent.is_none() && new.parent.is_none() && old.inner() == new.inner();
        let both_inherit = old.inherits_place() && new.inherits_place();
        // A new width stretches the columns that are there.
        let same_grid = old.grid() == new.grid();
        if free && same_grid && !both_inherit && rect(old.saved) != rect(new.saved) {
            edits.push(ProposalEdit::SetShapeRect {
                slide_id: slide_id.to_owned(),
                shape_id: old.open.id.clone(),
                rect: rect(new.saved),
            });
        }
        let stories = &old.open.text_stories;
        // Saving a changed paragraph moves an equation to its start.
        if !old.omitted().is_empty() || !new.omitted().is_empty() || !same_grid {
            continue;
        }
        let (old, new) = (old.texts(), new.texts());
        if stories.len() == old.len() && old.len() == new.len() {
            for (story, (old, new)) in stories.iter().zip(old.iter().zip(&new)) {
                if !old.exists {
                    continue;
                }
                if old.paragraphs.len() == new.paragraphs.len() {
                    edits.extend(paragraph_edits(story, old, new).unwrap_or_default());
                } else if !replaces_marks(old, new) {
                    edits.push(ProposalEdit::SetStoryParagraphs {
                        story_id: story.id.clone(),
                        paragraphs: new.saved.paragraphs.iter().map(draft).collect(),
                    });
                }
            }
        }
    }
}

pub(super) fn rect(shape: &ShapeSnapshot) -> ShapeRect {
    let own = (shape.x, shape.y, shape.width, shape.height);
    let inherited = shape.inherited.map(|i| (i.x, i.y, i.width, i.height));
    let (x, y, width, height) = inherited.unwrap_or(own);
    ShapeRect {
        x,
        y,
        width,
        height,
    }
}

/// What the engine shows for a table cell without a text element.
static EMPTY: LazyLock<TextParagraph> = LazyLock::new(|| TextParagraph {
    properties: Default::default(),
    runs: Vec::new(),
    end_properties: None,
});

/// A text as the file has it, and as the engine shows it.
struct Text<'a> {
    /// Whether the file has an element for it. The engine cannot save text where it has none.
    exists: bool,
    paragraphs: Vec<&'a TextParagraph>,
    links: Vec<Vec<Link>>,
    saved: &'a StorySnapshot,
}

/// A paragraph with its fields cut out: a text before each of them and one after the last.
#[derive(PartialEq)]
struct Line<'a> {
    texts: Vec<String>,
    fields: Vec<Option<&'a str>>,
}

fn is_field(run: &TextRun) -> bool {
    run.field_id.is_some() || run.field_type.is_some()
}

fn line(paragraph: &TextParagraph) -> Line<'_> {
    let (mut texts, mut fields) = (vec![String::new()], Vec::new());
    for run in &paragraph.runs {
        if is_field(run) {
            fields.push(run.field_type.as_deref());
            texts.push(String::new());
        } else if let Some(text) = texts.last_mut() {
            text.push_str(&run.text);
        }
    }
    Line { texts, fields }
}

fn lines<'a>(text: &Text<'a>) -> Vec<Line<'a>> {
    text.paragraphs.iter().copied().map(line).collect()
}

/// A stretch of a paragraph with one format, in one link or in none, or a field.
struct Piece<'a> {
    text: String,
    look: RunProperties,
    link: Option<(&'a Option<String>, &'a Option<String>)>,
    field: Option<Option<&'a str>>,
}

impl Piece<'_> {
    fn is_mark(&self) -> bool {
        self.link.is_some() || self.field.is_some()
    }
}

fn pieces(paragraph: &TextParagraph) -> Vec<Piece<'_>> {
    let mut pieces: Vec<Piece<'_>> = Vec::new();
    for run in &paragraph.runs {
        let own = &run.properties;
        let field = is_field(run).then_some(run.field_type.as_deref());
        if run.text.is_empty() && field.is_none() {
            continue;
        }
        let link = (&own.hyperlink_relationship_id, &own.hyperlink_action);
        let link = (link.0.is_some() || link.1.is_some()).then_some(link);
        let look = match pieces.last() {
            // A line break has no look of its own.
            Some(last) if run.line_break => last.look.clone(),
            _ => RunProperties {
                language: None,
                hyperlink_relationship_id: None,
                hyperlink_action: None,
                hyperlink_text_color: None,
                underline_no_fill: false,
                ..own.clone()
            },
        };
        match pieces.last_mut() {
            Some(last)
                if (last.field, field) == (None, None)
                    && last.link == link
                    && last.look == look =>
            {
                last.text.push_str(&run.text)
            }
            _ => pieces.push(Piece {
                text: run.text.clone(),
                look,
                link,
                field,
            }),
        }
    }
    pieces
}

/// Whether two paragraphs have the same formats, links and fields in the same order.
fn alike(old: &[Piece<'_>], new: &[Piece<'_>]) -> bool {
    let mut pairs = old.iter().zip(new);
    old.len() == new.len()
        && pairs.all(|(a, b)| {
            a.look == b.look && a.link.is_some() == b.link.is_some() && a.field == b.field
        })
}

fn plain(paragraph: &ParagraphSnapshot) -> String {
    let runs = paragraph.runs.iter();
    runs.map(|run| run.text.as_str()).collect()
}

fn utf16(text: &str) -> u32 {
    crate::reading::utf16(text) as u32
}

/// Replaces what changed within the paragraphs of a story, the last change first, so that the
/// offsets of the others stay right. `None` where a link or field would come to stand on other
/// words or be lost: such a text is named.
fn paragraph_edits(
    open: &StorySnapshot,
    old: &Text<'_>,
    new: &Text<'_>,
) -> Option<Vec<ProposalEdit>> {
    let saved = old.saved.paragraphs.iter().map(plain);
    let lengths = old.saved.paragraphs.iter().map(|p| utf16(&plain(p)) + 1);
    if !open.paragraphs.iter().map(plain).eq(saved) || lengths.sum::<u32>() != open.length {
        return None;
    }
    let mut edits = Vec::new();
    let mut replace = |start, end, text: &str, style| {
        edits.push(ProposalEdit::ReplaceText {
            story_id: open.id.clone(),
            start,
            end,
            text: text.to_owned(),
            style,
        });
    };
    let mut end = open.length;
    let sides = old.paragraphs.iter().zip(&new.paragraphs);
    let links = old.links.iter().zip(&new.links);
    for (((old, new), links), revised) in sides.zip(links).zip(&new.saved.paragraphs).rev() {
        let (from, to) = (pieces(old), pieces(new));
        let whole: String = from.iter().map(|piece| piece.text.as_str()).collect();
        let last = end - 1;
        let start = last - utf16(&whole);
        end = start;
        let (was, is) = (line(old), line(new));
        if was == is {
            continue;
        }
        let targets = |links: &[Link]| links.iter().map(|(.., to)| to.clone()).collect::<Vec<_>>();
        if was.fields != is.fields
            || !keeps_fields(old, &is)
            || targets(links.0) != targets(links.1)
        {
            return None;
        }
        if alike(&from, &to) {
            let mut at = last;
            for (piece, to) in from.iter().zip(&to).rev() {
                at -= utf16(&piece.text);
                let (text, new_text) = (&*piece.text, &*to.text);
                if piece.field.is_some() || text == new_text {
                    continue;
                }
                let (mut head, mut tail) = common_ends(text, new_text);
                if head + tail == text.len() && (piece.link.is_some() || from.len() > 1) {
                    // At the edge of a piece only its own characters pass on its look and link.
                    if head == 0 {
                        tail -= text.chars().next().map_or(0, char::len_utf8);
                    } else if tail == 0 {
                        head -= text.chars().next_back().map_or(0, char::len_utf8);
                    }
                }
                let range = head..text.len() - tail;
                let first = at + utf16(&text[..range.start]);
                let new_text = &new_text[head..new_text.len() - tail];
                replace(first, first + utf16(&text[range]), new_text, None);
            }
        } else if from.iter().chain(&to).any(Piece::is_mark) {
            return None;
        } else {
            let new_whole: String = to.iter().map(|piece| piece.text.as_str()).collect();
            let (head, tail) = common_ends(&whole, &new_whole);
            let first = start + utf16(&whole[..head]);
            let mut stop = last - utf16(&whole[whole.len() - tail..]);
            let (mut at, changed) = (new_whole.len(), head..new_whole.len() - tail);
            if changed.is_empty() {
                replace(first, stop, "", None);
            }
            for piece in to.iter().rev() {
                let piece_end = at.min(changed.end);
                at -= piece.text.len();
                let part = at.max(changed.start)..piece_end;
                if !part.is_empty() {
                    let style = style(revised, part.start, part.end);
                    replace(first, stop, &new_whole[part], style);
                    stop = first;
                }
            }
        }
    }
    Some(edits)
}

fn common_ends(old: &str, new: &str) -> (usize, usize) {
    let same = |pairs: &mut dyn Iterator<Item = (char, char)>| -> usize {
        let same = pairs.take_while(|(a, b)| a == b);
        same.map(|(c, _)| c.len_utf8()).sum()
    };
    let head = same(&mut old.chars().zip(new.chars()));
    let tails = old[head..].chars().rev();
    (head, same(&mut tails.zip(new[head..].chars().rev())))
}

/// Whether the fields of a paragraph stay fields with `to` around them. Saving finds a field by
/// the unchanged text before or after it, writes the others as plain text, and drops empty ones.
fn keeps_fields(old: &TextParagraph, to: &Line<'_>) -> bool {
    let mut fields = old.runs.iter().filter(|run| is_field(run));
    if fields.clone().any(|field| field.text.is_empty()) {
        return false;
    }
    let result: String = to
        .texts
        .iter()
        .flat_map(|text| [&**text, fields.next().map_or("", |field| &field.text)])
        .collect();
    field_spans(old, &result).is_some()
}

/// Whether paragraphs that a whole new story would replace have fields or links, which drafts cannot
/// carry.
fn replaces_marks(old: &Text<'_>, new: &Text<'_>) -> bool {
    let (from, to) = (&old.paragraphs, &new.paragraphs);
    let head = from.iter().zip(to).take_while(unchanged).count();
    let tails = from[head..].iter().rev().zip(to[head..].iter().rev());
    let tail = tails.take_while(unchanged).count();
    [from, to].iter().any(|all| {
        let mut changed = all[head..all.len() - tail].iter();
        changed.any(|paragraph| pieces(paragraph).iter().any(Piece::is_mark))
    })
}

fn unchanged((old, new): &(&&TextParagraph, &&TextParagraph)) -> bool {
    let (from, to) = (pieces(old), pieces(new));
    let texts = from.iter().map(|piece| &piece.text);
    old.properties == new.properties
        && alike(&from, &to)
        && texts.eq(to.iter().map(|piece| &piece.text))
}

fn draft(paragraph: &ParagraphSnapshot) -> TextParagraphDraft {
    let runs = paragraph.runs.iter().map(|run| TextRunDraft {
        text: run.text.clone(),
        style: run.style.clone(),
    });
    TextParagraphDraft {
        alignment: paragraph.alignment.clone(),
        bullet: None,
        runs: runs.collect(),
    }
}

/// The style of the run that holds a whole byte range.
fn style(paragraph: &ParagraphSnapshot, start: usize, end: usize) -> Option<TextStyle> {
    let mut to = 0;
    for run in &paragraph.runs {
        let from = to;
        to += run.text.len();
        if start < end && from <= start && end <= to {
            return Some(run.style.clone());
        }
    }
    None
}
