//! Baseline-diff write-back: the live CRDT state is compared against the
//! package's seeded baseline snapshot and only differences are written.

use std::cell::LazyCell;
#[cfg(any(feature = "engine", test))]
use std::collections::BTreeSet;
use std::collections::{BTreeMap, HashMap, HashSet};

use base64::Engine as _;
use ooxml_drawingml::{ColorValue, ShapeFill};
use pptx_parse::{
    BackgroundWrite, Bullet, CommentAuthorWrite, CommentFlavor, CommentSlide, CommentWrite,
    CommentsWrite, DeckWrite, FileLines, GraphicFrameData, GroupAdd, InheritedTransform, Letters,
    LinkTextColor, NotesWrite, ParagraphWrite, PictureAdd, PptxPackage, RunProperties, RunWrite,
    ShapeAdd, ShapeNode, ShapePatch, ShapeWrite, SlideWrite, Table, TableAdd, TableRowAdd,
    TextAutofit, TextTarget, TextWrite, TransitionWrite,
};
use yrs::Transact;

use crate::comments::{
    comment_copy_origins, copied_comment_id, derived_guid, file_comment_id, seeded_comment_id,
};
use crate::deck::{is_connector_geometry, snapshots_to_save};
use crate::inherit::{SlideContext, layout_geometry, layout_transform};
use crate::links::{self, ParagraphLinks, SlideLinks};
use crate::paragraph::find_placeholder;
use crate::source_run_properties::{PlacedLetter, letter_places};
use crate::{
    CommentSnapshot, DeckSession, DeckSnapshot, EditError, EditResult, ParagraphSnapshot,
    ShapeKind, ShapeSnapshot, SlideSnapshot, StorySnapshot, TextRunSnapshot,
};

impl DeckSession {
    /// Serializes the deck with all edits applied. Untouched slides keep their
    /// exact source part bytes; edited slides are patched at the XML level.
    pub fn save(&self) -> EditResult<Vec<u8>> {
        self.save_with_autofit(&HashMap::new())
    }

    #[doc(hidden)]
    pub fn save_with_autofit(&self, autofit: &HashMap<String, TextAutofit>) -> EditResult<Vec<u8>> {
        self.save_with_autofit_of_changes(|_, _| Ok(autofit.clone()))
    }

    #[doc(hidden)]
    pub fn save_with_autofit_resolver(
        &self,
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<Vec<u8>> {
        self.save_reading(false, resolve)
    }

    /// As `save_with_autofit_resolver`, but `resolve` gets the slides that are as the last save
    /// left them without their shapes.
    #[doc(hidden)]
    pub fn save_with_autofit_of_changes(
        &self,
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<Vec<u8>> {
        self.save_reading(true, resolve)
    }

    fn save_reading(
        &self,
        only_changed: bool,
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<Vec<u8>> {
        if !self.package.has_parts() {
            return Err(EditError::Write(
                "this session carries no source file bytes; open it from the \
                 file, or from the update plus the source file, to save"
                    .to_owned(),
            ));
        }
        let (save, decks) = self.begin_save(only_changed)?;
        let (saved, kept) = self.write_out(decks, resolve)?;
        self.keep_slides(save, kept);
        Ok(saved)
    }

    /// The file for the deck as it is and as its source has it, and the slides that are in it as in
    /// the source, each with its part.
    fn write_out(
        &self,
        (current, baseline): (DeckSnapshot, DeckSnapshot),
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<(Vec<u8>, HashMap<String, String>)> {
        if let Some(attribute) =
            crate::source_run_properties::unrecovered_attribute(&self.doc, &current)
        {
            return Err(EditError::Write(format!(
                "run {attribute} could not be recovered from the source file for some \
                 restored text, and saving now would drop it"
            )));
        }
        let (fonts, marks) = collect_run_data(self, &current)?;
        let colors = link_text_colors(self.package(), (&current, &baseline), &marks)?;
        if current == baseline && fonts.is_empty() && colors.is_empty() {
            let bytes = pptx_parse::write_pptx(&self.package)
                .map_err(|error| EditError::Write(error.to_string()))?;
            self.added_parts.replace(Vec::new());
            return Ok((bytes, parts_of(&current, |_| true)));
        }
        let moved = moved_lines(self, &current);
        let autofit = resolve(&current, &baseline)?;
        let copy_origins = comment_copy_origins(&self.doc.transact())?;
        let deck = deck_write(
            &current,
            &baseline,
            self,
            &autofit,
            &copy_origins,
            &RunData {
                fonts,
                colors,
                moved,
            },
        )?;
        let mut added = self.added_parts.take();
        let saved = pptx_parse::write_pptx_with_edits_reusing(&self.package, &deck, &mut added);
        self.added_parts.replace(added);
        let saved = saved.map_err(|error| EditError::Write(error.to_string()))?;
        let kept = parts_of(&current, |at| {
            matches!(deck.slides[at], SlideWrite::Keep { .. })
        });
        Ok((saved, kept))
    }

    /// The number of the save that begins here, and the deck as it is and as its source has it. One
    /// transaction holds all of it: what another thread changes is in this file or in the next one.
    #[cfg(any(feature = "engine", test))]
    fn begin_save(
        &self,
        only_changed: bool,
    ) -> EditResult<(Option<u64>, (DeckSnapshot, DeckSnapshot))> {
        // Without the history, or after a save that fails, the next one reads every slide.
        let _ = self.enable_history_receipts();
        let txn = self.doc.transact();
        let (last, kept) = self.kept_slides.take();
        let (save, touched) = self.mark_saved(last).unzip();
        let unread = match touched.flatten() {
            Some(touched) if only_changed => {
                unread_slides(&txn, &kept, &touched).unwrap_or_default()
            }
            _ => HashSet::new(),
        };
        Ok((save, snapshots_to_save(&txn, &self.package, &unread)?))
    }

    #[cfg(not(any(feature = "engine", test)))]
    fn begin_save(&self, _: bool) -> EditResult<(Option<u64>, (DeckSnapshot, DeckSnapshot))> {
        let decks = snapshots_to_save(&self.doc.transact(), &self.package, &HashSet::new())?;
        Ok((None, decks))
    }

    /// Remembers for the next save which slides this one left as in the source.
    #[cfg(any(feature = "engine", test))]
    fn keep_slides(&self, save: Option<u64>, kept: HashMap<String, String>) {
        if let Some(save) = save {
            self.kept_slides.replace((save, kept));
        }
    }

    #[cfg(not(any(feature = "engine", test)))]
    fn keep_slides(&self, _: Option<u64>, _: HashMap<String, String>) {}
}

/// The slides a save need not read: the one before found them as in the source, and nothing has
/// touched them since. A slide that a copy is compared with is read.
#[cfg(any(feature = "engine", test))]
fn unread_slides<T: yrs::ReadTxn>(
    txn: &T,
    kept: &HashMap<String, String>,
    touched: &BTreeSet<String>,
) -> EditResult<HashSet<String>> {
    if kept.is_empty() || crate::source_run_properties::waits_for_source(txn) {
        return Ok(HashSet::new());
    }
    let mut compared = HashSet::new();
    for id in crate::deck::live_slide_ids(txn)? {
        if !kept.contains_key(&id) {
            let slide = crate::deck::slide_ref(txn, &id)?;
            compared.extend(crate::deck::map_string(&slide, txn, "sourcePartPath"));
        }
    }
    Ok(kept
        .iter()
        .filter(|(id, part)| !touched.contains(*id) && !compared.contains(*part))
        .map(|(id, _)| id.clone())
        .collect())
}

/// The parts of the slides at the places `kept` names, by slide.
fn parts_of(deck: &DeckSnapshot, kept: impl Fn(usize) -> bool) -> HashMap<String, String> {
    let slides = deck.slides.iter().enumerate();
    slides
        .filter(|(at, _)| kept(*at))
        .filter_map(|(_, slide)| Some((slide.id.clone(), slide.source_part_path.clone()?)))
        .collect()
}

pub(crate) type EastAsianFonts = HashMap<String, Vec<Vec<Option<String>>>>;
type LinkColors = HashMap<String, Vec<Vec<LinkTextColor>>>;

#[derive(Default)]
struct RunData {
    fonts: EastAsianFonts,
    colors: LinkColors,
    moved: MovedLines,
}

/// For the lines of a story that Enter made: their letters in the runs the file has them in.
type MovedLines = HashMap<String, Vec<Option<String>>>;

/// Enter turns the letters in front of the caret into a new line, which knows no run of the file.
/// Letters that were not in the file bring nothing: new text has no language yet. A story that
/// leaves any doubt is saved without this, so it never costs a save.
fn moved_lines(session: &DeckSession, snapshot: &DeckSnapshot) -> MovedLines {
    let package = session.package();
    let mut moved = HashMap::new();
    for slide in &snapshot.slides {
        let path = slide.source_part_path.as_deref();
        let mut parts = package.slides.iter();
        let Some(part) = parts.find(|part| Some(part.part_path.as_str()) == path) else {
            continue;
        };
        let theme = LazyCell::new(|| pptx_parse::slide_theme(package, Some(&part.part_path), None));
        let mut visit = |shape: &ShapeSnapshot, story: &StorySnapshot| {
            if !story.paragraphs.iter().any(|line| made_here(story, line)) {
                return None;
            }
            let body = crate::target::slide_body(part, slide, shape, &story.id)?;
            let history = session.undo.borrow();
            let places = letter_places(&session.doc, &history, &story.id, body, &theme)?;
            let xml = session.source_paragraph_xml_from_snapshot(snapshot, &story.id);
            let lines = lines_with_runs(story, &places, &xml.ok()?)?;
            moved.insert(story.id.clone(), lines);
            Some(())
        };
        let _ = links::visit(&slide.shapes, &mut |shape, story| {
            let _ = visit(shape, story);
            Ok(())
        });
    }
    moved
}

/// Whether the session made the line and holds no text of the file for it.
fn made_here(story: &StorySnapshot, line: &ParagraphSnapshot) -> bool {
    let from_file = line.id.strip_prefix("para:").and_then(|id| {
        let id = id.strip_prefix(story.id.as_str())?;
        id.strip_prefix(':')
    });
    (line.preserved_xml.is_some() || from_file.is_none())
        && line.source_paragraphs.is_empty()
        && line.runs.iter().any(|run| !run.text.is_empty())
}

/// The writer parses the lines again, and at its limits it would refuse the whole save.
const MAX_MOVED_BYTES: usize = 8 << 20;

/// The lines the session made, their letters in the runs that `xml` has them in.
fn lines_with_runs(
    story: &StorySnapshot,
    places: &[Vec<PlacedLetter>],
    xml: &[String],
) -> Option<Vec<Option<String>>> {
    let text = |line: &ParagraphSnapshot, letters: &[PlacedLetter]| {
        let runs = line.runs.iter().flat_map(|run| run.text.chars());
        runs.eq(letters.iter().map(|(letter, _)| *letter))
    };
    if story.paragraphs.len() != places.len()
        || !story
            .paragraphs
            .iter()
            .zip(places)
            .all(|(line, letters)| text(line, letters))
    {
        return None;
    }
    let file = FileLines::parse(xml).ok()?;
    let lines = story.paragraphs.iter().zip(places).map(|(line, letters)| {
        if !made_here(story, line) {
            return None;
        }
        let mut parts: Vec<Letters> = Vec::new();
        for &(letter, place) in letters {
            match parts.last_mut().filter(|last| {
                let behind = |(line, byte)| (line, byte + last.text.len());
                last.place.map(behind) == place
            }) {
                Some(last) => last.text.push(letter),
                None => parts.push(Letters {
                    text: letter.to_string(),
                    place,
                }),
            }
        }
        file.line(line.preserved_xml.as_deref(), &parts).ok()?
    });
    let lines: Vec<Option<String>> = lines.collect();
    let length: usize = lines.iter().flatten().map(String::len).sum();
    (length <= MAX_MOVED_BYTES).then_some(lines)
}

pub(crate) fn collect_run_data(
    session: &DeckSession,
    snapshot: &DeckSnapshot,
) -> EditResult<(EastAsianFonts, Vec<SlideLinks>)> {
    let txn = session.doc.transact();
    let mut fonts = HashMap::new();
    let mut marks = Vec::new();
    for slide in &snapshot.slides {
        marks.push(SlideLinks::collect(&txn, slide)?);
        links::visit(&slide.shapes, &mut |_, story| {
            let runs = crate::story::story_east_asian_fonts_by_id(&txn, &story.id)?;
            if runs.iter().flatten().any(Option::is_some) {
                fonts.insert(story.id.clone(), runs);
            }
            Ok(())
        })?;
    }
    Ok((fonts, marks))
}

/// The links of the lines whose text changed, and of the others those that keep a colour the
/// source does not have.
fn link_text_colors(
    package: &PptxPackage,
    (snapshot, baseline): (&DeckSnapshot, &DeckSnapshot),
    marks: &[SlideLinks],
) -> EditResult<LinkColors> {
    let mut result = HashMap::new();
    let before = LazyCell::new(|| {
        let mut stories = HashMap::new();
        for slide in &baseline.slides {
            stories_by_id(&slide.shapes, &mut stories);
        }
        stories
    });
    let parts: HashMap<_, _> = package
        .slides
        .iter()
        .map(|slide| (slide.part_path.as_str(), slide))
        .collect();
    for (slide, marks) in snapshot.slides.iter().zip(marks) {
        if !marks.known() {
            continue;
        }
        let Some(part) = slide.source_part_path.as_deref().and_then(|p| parts.get(p)) else {
            continue;
        };
        links::visit(&slide.shapes, &mut |shape, story| {
            let id = &story.id;
            let source = crate::target::slide_body(part, slide, shape, id);
            let mut paragraphs = Vec::new();
            for (index, paragraph) in story.paragraphs.iter().enumerate() {
                let Some(links) = marks.paragraph(id, index) else {
                    continue;
                };
                if links.spans().is_empty() {
                    continue;
                }
                let source = source
                    .filter(|_| {
                        paragraph.preserved_xml.is_none() && paragraph.source_paragraphs.is_empty()
                    })
                    .and_then(|body| crate::paragraph::source_paragraph(body, id, &paragraph.id))
                    .filter(|source| {
                        let text = source.runs.iter().flat_map(|r| r.text.bytes());
                        text.eq(paragraph.runs.iter().flat_map(|r| r.text.bytes()))
                    });
                let changed = source.is_none()
                    && before
                        .get(id.as_str())
                        .and_then(|story: &&StorySnapshot| story.paragraphs.get(index))
                        != Some(paragraph);
                let colors = link_ranges(links, changed);
                if colors.is_empty()
                    || source.is_some_and(|source| !needs_link_color(source, &colors))
                {
                    continue;
                }
                paragraphs.resize_with(index, Vec::new);
                paragraphs.push(colors);
            }
            if !paragraphs.is_empty() {
                result.insert(id.clone(), paragraphs);
            }
            Ok(())
        })?;
    }
    Ok(result)
}

fn stories_by_id<'a>(
    shapes: &'a [ShapeSnapshot],
    stories: &mut HashMap<&'a str, &'a StorySnapshot>,
) {
    for shape in shapes {
        let own = shape.text_stories.iter();
        stories.extend(own.map(|story| (story.id.as_str(), story)));
        stories_by_id(&shape.children, stories);
    }
}

/// The links of a line, or only those that keep their text's colour.
fn link_ranges(links: &ParagraphLinks, all: bool) -> Vec<LinkTextColor> {
    let mut colors: Vec<LinkTextColor> = Vec::new();
    let mut offset = 0;
    for (length, link) in links.spans() {
        let start = offset;
        offset += length;
        let Some(link) = link.as_ref().filter(|link| all || link.keeps_color()) else {
            continue;
        };
        let (id, action) = link.target();
        if let Some(last) = colors.last_mut()
            && last.range.end == start
            && last.relationship_id.as_deref() == id
            && last.action.as_deref() == action
            && last.keeps_color == link.keeps_color()
        {
            last.range.end = offset;
        } else {
            colors.push(LinkTextColor {
                range: start..offset,
                relationship_id: id.map(str::to_owned),
                action: action.map(str::to_owned),
                keeps_color: link.keeps_color(),
            });
        }
    }
    colors
}

fn needs_link_color(source: &pptx_parse::TextParagraph, colors: &[LinkTextColor]) -> bool {
    let mut offset = 0;
    source.runs.iter().any(|run| {
        let start = offset;
        offset += run.text.len();
        LinkTextColor::ranges(colors, start, &run.text, &run.properties)
            .next()
            .is_some()
    })
}

fn shape_has_run_changes(shape: &ShapeSnapshot, data: &RunData) -> bool {
    shape
        .text_stories
        .iter()
        .any(|story| data.fonts.contains_key(&story.id) || data.colors.contains_key(&story.id))
        || shape
            .children
            .iter()
            .any(|child| shape_has_run_changes(child, data))
}

fn slide_has_run_changes(slide: &SlideSnapshot, data: &RunData) -> bool {
    slide
        .shapes
        .iter()
        .any(|shape| shape_has_run_changes(shape, data))
}

fn deck_write(
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    session: &DeckSession,
    autofit: &HashMap<String, TextAutofit>,
    copy_origins: &HashMap<String, String>,
    run_data: &RunData,
) -> EditResult<DeckWrite> {
    let package = session.package();
    let baseline_slides: HashMap<&str, &SlideSnapshot> = baseline
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide))
        .collect();
    let mut slides = Vec::with_capacity(current.slides.len());
    for slide in &current.slides {
        let context = SlideContext::new(
            package,
            slide.source_part_path.as_deref(),
            slide.layout_part_path.as_deref(),
        );
        let write = match baseline_slides.get(slide.id.as_str()) {
            Some(base) if *base == slide && !slide_has_run_changes(slide, run_data) => {
                SlideWrite::Keep {
                    part_path: source_part_path(slide)?,
                }
            }
            Some(base) => {
                let mut base = (*base).clone();
                keep_older_table_widths(&mut base.shapes, &slide.shapes, context.source_shapes);
                if base == *slide && !slide_has_run_changes(slide, run_data) {
                    SlideWrite::Keep {
                        part_path: source_part_path(slide)?,
                    }
                } else {
                    SlideWrite::Patch {
                        part_path: source_part_path(slide)?,
                        shapes: shape_writes(
                            &slide.shapes,
                            &base.shapes,
                            context.source_shapes,
                            &source_shapes(&slide.id, &base.shapes),
                            autofit,
                            &context,
                            session,
                            run_data,
                        )?,
                        background: background_write(slide, &base),
                        transition: transition_write(slide, &base),
                        layout_part_path: changed_layout(slide, &base),
                        hidden: slide.hidden_edit,
                    }
                }
            }
            None if slide.source_part_path.is_some() => {
                let mut base = baseline
                    .slides
                    .iter()
                    .find(|base| base.source_part_path == slide.source_part_path)
                    .ok_or_else(|| EditError::Write("duplicate source slide is missing".into()))?
                    .clone();
                let old_id = base.id.clone();
                for shape in &mut base.shapes {
                    rename_duplicate_shape(shape, &old_id, &slide.id);
                }
                keep_older_table_widths(&mut base.shapes, &slide.shapes, context.source_shapes);
                SlideWrite::Clone {
                    part_path: source_part_path(slide)?,
                    shapes: shape_writes(
                        &slide.shapes,
                        &base.shapes,
                        context.source_shapes,
                        &source_shapes(&slide.id, &base.shapes),
                        autofit,
                        &context,
                        session,
                        run_data,
                    )?,
                    background: background_write(slide, &base),
                    transition: transition_write(slide, &base),
                    layout_part_path: changed_layout(slide, &base),
                    hidden: slide.hidden_edit,
                }
            }
            None => SlideWrite::Add {
                name: slide.name.clone(),
                layout_part_path: slide.layout_part_path.clone(),
                shapes: shape_writes(
                    &slide.shapes,
                    &[],
                    &[],
                    &source_shapes(&slide.id, &[]),
                    autofit,
                    &context,
                    session,
                    run_data,
                )?,
                background: slide.background.clone().map(Box::new),
                hidden: slide.hidden_edit == Some(true),
                transition: slide.transition.clone(),
            },
        };
        slides.push(write);
    }
    let slide_size = (current.width_emu, current.height_emu);
    Ok(DeckWrite {
        slide_size: (slide_size != (baseline.width_emu, baseline.height_emu)).then_some(slide_size),
        slides,
        comments: comments_write(current, baseline, package, copy_origins)?,
        notes: notes_write(current, baseline),
    })
}

fn changed_layout(current: &SlideSnapshot, baseline: &SlideSnapshot) -> Option<String> {
    (current.layout_part_path != baseline.layout_part_path)
        .then(|| current.layout_part_path.clone())
        .flatten()
}

fn rename_duplicate_shape(shape: &mut ShapeSnapshot, old_slide: &str, new_slide: &str) {
    shape.id = shape.id.replacen(old_slide, new_slide, 1);
    for story in &mut shape.text_stories {
        let old_prefix = format!("para:{}:", story.id);
        story.id = story.id.replacen(old_slide, new_slide, 1);
        for paragraph in &mut story.paragraphs {
            if let Some(index) = paragraph.id.strip_prefix(&old_prefix) {
                paragraph.id = format!("para:{}:{index}", story.id);
            }
        }
    }
    for child in &mut shape.children {
        rename_duplicate_shape(child, old_slide, new_slide);
    }
}

/// The background write a slide's snapshot change needs; `None` keeps the
/// source declaration untouched.
fn background_write(current: &SlideSnapshot, baseline: &SlideSnapshot) -> Option<BackgroundWrite> {
    match &current.background {
        Some(fill) if current.background != baseline.background => {
            Some(BackgroundWrite::Set(Box::new(fill.clone())))
        }
        None if current.background_edited || baseline.background.is_some() => {
            Some(BackgroundWrite::Clear)
        }
        _ => None,
    }
}

fn transition_write(current: &SlideSnapshot, baseline: &SlideSnapshot) -> Option<TransitionWrite> {
    (current.transition != baseline.transition).then(|| match &current.transition {
        Some(transition) => TransitionWrite::Set(transition.clone()),
        None => TransitionWrite::Clear,
    })
}

fn notes_write(current: &DeckSnapshot, baseline: &DeckSnapshot) -> Option<NotesWrite> {
    let baseline_notes: HashMap<&str, &str> = baseline
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide.notes.as_str()))
        .collect();
    let mut per_slide = Vec::new();
    for (index, slide) in current.slides.iter().enumerate() {
        let changed = baseline_notes
            .get(slide.id.as_str())
            .copied()
            .or_else(|| {
                slide.source_part_path.as_ref().and_then(|path| {
                    baseline
                        .slides
                        .iter()
                        .find(|base| base.source_part_path.as_ref() == Some(path))
                        .map(|base| base.notes.as_str())
                })
            })
            .is_none_or(|base| base != slide.notes.as_str());
        if !changed {
            continue;
        }
        let target = match slide
            .source_part_path
            .clone()
            .filter(|_| baseline.slides.iter().any(|base| base.id == slide.id))
        {
            Some(part_path) => CommentSlide::Existing(part_path),
            None => CommentSlide::Added(index),
        };
        per_slide.push((target, slide.notes.clone()));
    }
    (!per_slide.is_empty()).then_some(NotesWrite { per_slide })
}

/// A comment of the opened file and its place among those of its part.
#[derive(Clone, Copy)]
struct SourceComment<'a> {
    comment: &'a pptx_parse::Comment,
    place: usize,
    /// An earlier comment of the same slide has the same ID.
    repeated: bool,
}

impl SourceComment<'_> {
    fn origin(&self) -> Option<(String, usize)> {
        Some((self.comment.slide_part_path.clone(), self.place))
    }
}

struct SourceComments<'a> {
    by_id: HashMap<String, SourceComment<'a>>,
    copies: HashMap<String, SourceComment<'a>>,
    /// Every ID of the opened file.
    ids: HashSet<&'a str>,
}

fn source_comments(
    package: &PptxPackage,
    flavor: CommentFlavor,
) -> HashMap<String, SourceComment<'_>> {
    let mut places: HashMap<&str, usize> = HashMap::new();
    let mut ids = HashSet::new();
    package
        .comments
        .iter()
        .enumerate()
        .filter(|(_, comment)| comment.flavor == flavor)
        .map(|(index, comment)| {
            let slide = comment.slide_part_path.as_str();
            let next = places.entry(slide).or_default();
            let place = *next;
            *next += 1;
            let source = SourceComment {
                comment,
                place,
                repeated: flavor == CommentFlavor::Modern
                    && !ids.insert((slide, comment.id.as_str())),
            };
            (seeded_comment_id(index, &comment.id), source)
        })
        .collect()
}

fn comments_write(
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    package: &PptxPackage,
    copy_origins: &HashMap<String, String>,
) -> EditResult<Option<CommentsWrite>> {
    let flavor = current.comment_flavor;
    let source = source_comments(package, flavor);
    let repeated: HashSet<&str> = source
        .values()
        .filter(|source| source.repeated)
        .map(|source| source.comment.slide_part_path.as_str())
        .collect();
    if repeated.is_empty()
        && current.comments == baseline.comments
        && flavor == baseline.comment_flavor
    {
        return Ok(None);
    }
    let baseline_live: Vec<&CommentSnapshot> = baseline
        .comments
        .iter()
        .filter(|comment| {
            current
                .slides
                .iter()
                .any(|slide| slide.id == comment.slide_id)
        })
        .collect();
    if repeated.is_empty()
        && !current.comments.is_empty()
        && current.comments.len() < baseline.comments.len()
        && current.comment_flavor == baseline.comment_flavor
        && current.comments.iter().eq(baseline_live)
    {
        return Ok(None);
    }
    let live: Vec<&CommentSnapshot> = current
        .comments
        .iter()
        .filter(|comment| {
            current
                .slides
                .iter()
                .any(|slide| slide.id == comment.slide_id)
        })
        .collect();

    let mut copied_sources = source.clone();
    for comment in &live {
        if copied_sources.contains_key(&comment.id) {
            continue;
        }
        if let Some(original) = copy_origins
            .get(&comment.id)
            .and_then(|origin| source.get(origin))
        {
            copied_sources.insert(comment.id.clone(), *original);
        }
    }
    loop {
        let unresolved: Vec<&CommentSnapshot> = live
            .iter()
            .copied()
            .filter(|comment| {
                comment.id.starts_with("comment:copy:") && !copied_sources.contains_key(&comment.id)
            })
            .collect();
        if unresolved.is_empty() {
            break;
        }
        let slides: std::collections::HashSet<&str> = unresolved
            .iter()
            .map(|comment| comment.slide_id.as_str())
            .collect();
        let mut candidates = HashMap::new();
        for slide_id in &slides {
            for (id, original) in &copied_sources {
                candidates.insert(copied_comment_id(slide_id, id), *original);
            }
        }
        let recovered: Vec<_> = unresolved
            .iter()
            .filter_map(|comment| {
                candidates
                    .get(&comment.id)
                    .map(|original| (comment.id.clone(), *original))
            })
            .collect();
        if recovered.is_empty() {
            break;
        }
        copied_sources.extend(recovered);
    }
    let sources = SourceComments {
        by_id: source,
        copies: copied_sources,
        ids: package
            .comments
            .iter()
            .map(|comment| comment.id.as_str())
            .collect(),
    };
    let listed = if live.is_empty() {
        Vec::new()
    } else {
        package
            .listed_authors(flavor)
            .map_err(|error| EditError::Write(error.to_string()))?
    };
    let mut authors: Vec<_> = listed
        .into_iter()
        .map(|author| CommentAuthorWrite {
            id: author.id,
            name: author.name,
            initials: author.initials,
            last_index: author.last_index.unwrap_or_default(),
            color_index: author.color_index.unwrap_or_default(),
            user_id: author.user_id,
            provider_id: author.provider_id,
        })
        .collect();
    let mut per_slide: Vec<(CommentSlide, Vec<CommentWrite>)> = current
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| {
            let target = match slide
                .source_part_path
                .clone()
                .filter(|_| baseline.slides.iter().any(|base| base.id == slide.id))
            {
                Some(part_path) => CommentSlide::Existing(part_path),
                None => CommentSlide::Added(index),
            };
            (target, Vec::new())
        })
        .collect();

    for comment in live.iter().filter(|comment| comment.parent_id.is_none()) {
        let Some(index) = current
            .slides
            .iter()
            .position(|slide| slide.id == comment.slide_id)
        else {
            continue;
        };
        let mut write = preserved_comment(&mut authors, flavor, comment, &sources);
        for reply in live
            .iter()
            .filter(|reply| reply.parent_id.as_deref() == Some(comment.id.as_str()))
        {
            write
                .replies
                .push(preserved_comment(&mut authors, flavor, reply, &sources));
        }
        if let Some((_, slide_comments)) = per_slide.get_mut(index) {
            slide_comments.push(write);
        }
    }

    Ok(Some(CommentsWrite {
        flavor,
        authors,
        per_slide: per_slide
            .into_iter()
            .enumerate()
            .filter_map(|(index, entry)| {
                let slide_id = &current.slides[index].id;
                let unchanged = flavor == baseline.comment_flavor
                    && (entry.1.is_empty()
                        || !matches!(&entry.0, CommentSlide::Existing(part) if repeated.contains(part.as_str())))
                    && current
                        .comments
                        .iter()
                        .filter(|comment| &comment.slide_id == slide_id)
                        .eq(baseline
                            .comments
                            .iter()
                            .filter(|comment| &comment.slide_id == slide_id));
                (!unchanged).then_some(entry)
            })
            .collect(),
    }))
}

fn preserved_comment(
    authors: &mut Vec<CommentAuthorWrite>,
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
    sources: &SourceComments<'_>,
) -> CommentWrite {
    let Some(source) = sources.by_id.get(&comment.id) else {
        for author in authors.iter_mut() {
            author.last_index = sources
                .by_id
                .values()
                .map(|source| source.comment)
                .filter(|item| item.author_id == author.id)
                .filter_map(|item| item.id.rsplit_once(':')?.1.parse::<u32>().ok())
                .fold(author.last_index, u32::max);
        }
        let mut write = charge_author(authors, flavor, comment, sources);
        if let Some(original) = sources.copies.get(&comment.id) {
            write.source = original.origin();
            if !comment.resolved && original.comment.status.as_deref() == Some("resolved") {
                write.status = Some("active".to_owned());
            }
        }
        return write;
    };
    let original = source.comment;
    let index = original
        .id
        .rsplit_once(':')
        .and_then(|(_, index)| index.parse().ok())
        .unwrap_or(0);
    let mut write = comment_write(comment, original.author_id.clone(), index, &sources.ids);
    write.source = source.origin();
    if !source.repeated {
        write.id = original.id.clone();
    }
    if comment.resolved == (original.status.as_deref() == Some("resolved")) {
        write.status = original.status.clone();
    } else if !comment.resolved {
        write.status = Some("active".to_owned());
    }
    write
}

fn charge_author(
    authors: &mut Vec<CommentAuthorWrite>,
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
    sources: &SourceComments<'_>,
) -> CommentWrite {
    // An ID that the list has twice means its first author.
    let open = |at: usize, known: &CommentAuthorWrite| {
        known.last_index < u32::MAX && authors[..at].iter().all(|other| other.id != known.id)
    };
    let find = |wanted: &dyn Fn(&CommentAuthorWrite) -> bool| {
        let mut all = authors.iter().enumerate();
        all.position(|(at, known)| wanted(known) && open(at, known))
    };
    let original = sources.copies.get(&comment.id);
    let copied =
        original.and_then(|original| find(&|known| known.id == original.comment.author_id));
    let known =
        || find(&|known| known.name == comment.author && known.initials == comment.initials);
    let slot = match copied.or_else(known) {
        Some(slot) => slot,
        None => {
            let slot = authors.len();
            authors.push(CommentAuthorWrite {
                id: free_author_id(authors, flavor, comment, sources),
                name: comment.author.clone(),
                initials: comment.initials.clone(),
                last_index: 0,
                color_index: slot as u32,
                user_id: None,
                provider_id: None,
            });
            slot
        }
    };
    authors[slot].last_index += 1;
    comment_write(
        comment,
        authors[slot].id.clone(),
        authors[slot].last_index,
        &sources.ids,
    )
}

/// An ID for the author of `comment` that no author of the list has and no comment of the opened
/// file names, as its own or as that of the comment it answers.
fn free_author_id(
    authors: &[CommentAuthorWrite],
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
    sources: &SourceComments<'_>,
) -> String {
    let named = sources.by_id.values().flat_map(|one| {
        let parent = one.comment.parent_id.as_deref();
        let parent = parent.and_then(|id| Some(id.rsplit_once(':')?.0));
        [Some(one.comment.author_id.as_str()), parent]
    });
    let taken: HashSet<&str> = (authors.iter().map(|author| author.id.as_str()))
        .chain(named.flatten())
        .collect();
    match flavor {
        CommentFlavor::Legacy => {
            let numbers: HashSet<u32> = taken.iter().filter_map(|id| id.parse().ok()).collect();
            let next = numbers
                .iter()
                .max()
                .map_or(Some(0), |last| last.checked_add(1));
            let gap = || (0..).find(|number| !numbers.contains(number));
            next.or_else(gap).unwrap_or_default().to_string()
        }
        CommentFlavor::Modern => {
            let mut seed = format!("author:{}:{}", comment.author, comment.initials);
            while taken.contains(derived_guid(&seed).as_str()) {
                seed.push('#');
            }
            derived_guid(&seed)
        }
    }
}

fn comment_write(
    comment: &CommentSnapshot,
    author_id: String,
    index: u32,
    opened: &HashSet<&str>,
) -> CommentWrite {
    CommentWrite {
        id: file_comment_id(&comment.id, opened),
        author_id,
        index,
        text: comment.text.clone(),
        created: comment.created.clone(),
        x_emu: comment.x_emu,
        y_emu: comment.y_emu,
        status: comment.resolved.then(|| "resolved".to_owned()),
        replies: Vec::new(),
        source: None,
    }
}

fn source_part_path(slide: &SlideSnapshot) -> EditResult<String> {
    slide
        .source_part_path
        .clone()
        .ok_or_else(|| EditError::Write(format!("slide {} has no source part", slide.id)))
}

/// Sessions stored before tables took their grid's width hold the file's frame
/// width, which is not a resize.
fn keep_older_table_widths(
    baseline: &mut [ShapeSnapshot],
    current: &[ShapeSnapshot],
    source: &[ShapeNode],
) {
    let current: HashMap<&str, &ShapeSnapshot> = current
        .iter()
        .map(|shape| (shape.id.as_str(), shape))
        .collect();
    for (base, node) in baseline.iter_mut().zip(source) {
        let frame_width = match node {
            ShapeNode::GraphicFrame(frame) if frame.base.transform.width != base.width => {
                Some(frame.base.transform.width)
            }
            ShapeNode::Group(_) => None,
            _ => continue,
        };
        let Some(shape) = current.get(base.id.as_str()) else {
            continue;
        };
        if frame_width == Some(shape.width) {
            base.width = shape.width;
        } else if let ShapeNode::Group(group) = node {
            keep_older_table_widths(&mut base.children, &shape.children, &group.children);
        }
    }
}

/// The slide's shapes as the file has them, at whatever level.
struct SourceShapes<'a> {
    slide_id: &'a str,
    by_id: HashMap<&'a str, &'a ShapeSnapshot>,
}

fn source_shapes<'a>(slide_id: &'a str, baseline: &'a [ShapeSnapshot]) -> SourceShapes<'a> {
    let mut by_id = HashMap::new();
    let mut pending: Vec<&ShapeSnapshot> = baseline.iter().collect();
    while let Some(shape) = pending.pop() {
        pending.extend(&shape.children);
        by_id.insert(shape.id.as_str(), shape);
    }
    SourceShapes { slide_id, by_id }
}

#[allow(clippy::too_many_arguments)]
fn shape_writes(
    current: &[ShapeSnapshot],
    baseline: &[ShapeSnapshot],
    source: &[ShapeNode],
    anywhere: &SourceShapes<'_>,
    autofit: &HashMap<String, TextAutofit>,
    context: &SlideContext<'_>,
    session: &DeckSession,
    run_data: &RunData,
) -> EditResult<Vec<ShapeWrite>> {
    let baseline_shapes: HashMap<&str, &ShapeSnapshot> = baseline
        .iter()
        .map(|shape| (shape.id.as_str(), shape))
        .collect();
    let mut writes = Vec::with_capacity(current.len());
    for shape in current {
        let write = match baseline_shapes.get(shape.id.as_str()) {
            Some(base) if *base == shape && !shape_has_run_changes(shape, run_data) => {
                ShapeWrite::Keep {
                    source_index: addressed_source_index(shape, source)?,
                }
            }
            Some(base) => {
                let index = addressed_source_index(shape, source)?;
                ShapeWrite::Patch {
                    source_index: index,
                    patch: Box::new(shape_patch(
                        shape,
                        base,
                        &source[index],
                        group_children(source, index),
                        anywhere,
                        autofit,
                        context,
                        session,
                        run_data,
                    )?),
                }
            }
            None => match anywhere.by_id.get(shape.id.as_str()) {
                Some(base) => {
                    let (source_path, node) = crate::group::source_path(anywhere.slide_id, shape)
                        .zip(crate::group::source_node(
                            context.source_shapes,
                            anywhere.slide_id,
                            shape,
                        ))
                        .ok_or_else(|| {
                            EditError::Write(format!(
                                "shape {} no longer addresses its source shape",
                                shape.id
                            ))
                        })?;
                    ShapeWrite::Move {
                        source_path,
                        patch: Box::new(shape_patch(
                            shape,
                            base,
                            node,
                            match node {
                                ShapeNode::Group(group) => &group.children,
                                _ => &[],
                            },
                            anywhere,
                            autofit,
                            context,
                            session,
                            run_data,
                        )?),
                    }
                }
                None if shape.kind == ShapeKind::Group => {
                    let frame = shape.child_frame.ok_or_else(|| {
                        EditError::Write(format!("group {} has no child rectangle", shape.id))
                    })?;
                    ShapeWrite::Group(Box::new(GroupAdd {
                        name: shape.name.clone(),
                        title: shape.title.clone(),
                        description: shape.description.clone(),
                        hidden: shape.hidden,
                        x: shape.x,
                        y: shape.y,
                        width: shape.width,
                        height: shape.height,
                        rotation_deg: shape.rotation_deg,
                        flip_h: shape.flip_h,
                        flip_v: shape.flip_v,
                        child_x: frame.x,
                        child_y: frame.y,
                        child_width: frame.width,
                        child_height: frame.height,
                        children: shape_writes(
                            &shape.children,
                            &[],
                            &[],
                            anywhere,
                            autofit,
                            context,
                            session,
                            run_data,
                        )?,
                    }))
                }
                None => ShapeWrite::Add(Box::new(shape_add(
                    shape,
                    autofit,
                    context,
                    &run_data.fonts,
                )?)),
            },
        };
        writes.push(write);
    }
    Ok(writes)
}

/// Checks the source identity before resolving an ordinal.
fn addressed_source_index(shape: &ShapeSnapshot, source: &[ShapeNode]) -> EditResult<usize> {
    let index = source_index(&shape.id)?;
    match source.get(index) {
        Some(node) if node.id() == shape.source_id => Ok(index),
        _ => Err(EditError::Write(format!(
            "shape {} no longer addresses source shape {}: this update was seeded by a \
             different parse of the file and has to be re-seeded from it",
            shape.id, shape.source_id
        ))),
    }
}

fn group_children(source: &[ShapeNode], index: usize) -> &[ShapeNode] {
    match source.get(index) {
        Some(ShapeNode::Group(group)) => &group.children,
        _ => &[],
    }
}

fn source_index(shape_id: &str) -> EditResult<usize> {
    shape_id
        .rfind(":shape:")
        .map(|position| &shape_id[position + ":shape:".len()..])
        .and_then(|path| path.rsplit('.').next())
        .and_then(|segment| segment.parse().ok())
        .ok_or_else(|| EditError::Write(format!("shape {shape_id} has no source index")))
}

#[allow(clippy::too_many_arguments)]
fn shape_patch(
    shape: &ShapeSnapshot,
    base: &ShapeSnapshot,
    source: &ShapeNode,
    source_children: &[ShapeNode],
    anywhere: &SourceShapes<'_>,
    autofit: &HashMap<String, TextAutofit>,
    context: &SlideContext<'_>,
    session: &DeckSession,
    run_data: &RunData,
) -> EditResult<ShapePatch> {
    let mut patch = ShapePatch::default();
    if shape.placeholder != base.placeholder {
        patch.placeholder = shape.placeholder.clone();
    }
    let source_inherited = base.width <= 0 || base.height <= 0;
    let materialized = source_inherited && shape.width > 0 && shape.height > 0;
    let moved = materialized || (shape.x, shape.y) != (base.x, base.y);
    let resized =
        (shape.width, shape.height) != (base.width, base.height) || shape.table_structure.is_some();
    let turned = shape.rotation_deg != base.rotation_deg;
    if moved || resized || turned {
        patch.offset = moved.then_some((shape.x, shape.y));
        patch.extent = resized.then_some((shape.width, shape.height));
        patch.rotation_deg = turned.then_some(shape.rotation_deg);
        patch.materializes = base.inherited.is_some();
        patch.inherited = source_inherited.then(|| {
            base.inherited
                .filter(|_| !materialized)
                .map(|transform| InheritedTransform {
                    x: transform.x,
                    y: transform.y,
                    width: transform.width,
                    height: transform.height,
                    rotation_deg: transform.rotation_deg,
                    flip_horizontal: transform.flip_h,
                    flip_vertical: transform.flip_v,
                })
                .unwrap_or(InheritedTransform {
                    x: shape.x,
                    y: shape.y,
                    width: shape.width,
                    height: shape.height,
                    rotation_deg: shape.rotation_deg,
                    flip_horizontal: shape.flip_h,
                    flip_vertical: shape.flip_v,
                })
        });
    }
    if (shape.flip_h, shape.flip_v) != (base.flip_h, base.flip_v) {
        patch.flips = Some((shape.flip_h, shape.flip_v));
    }
    if shape.fill != base.fill {
        patch.fill = Some(
            shape
                .fill
                .clone()
                .unwrap_or_else(|| ShapeFill::named("none")),
        );
    }
    if shape.outline != base.outline {
        patch.outline = Some(shape.outline.clone().unwrap_or_default());
    }
    if shape.adjust_values != base.adjust_values {
        patch.adjust_values = Some(shape.adjust_values.clone());
    }
    patch.table_structure = shape.table_structure.clone();
    let baseline_stories: HashMap<&str, &StorySnapshot> = base
        .text_stories
        .iter()
        .map(|story| (story.id.as_str(), story))
        .collect();
    for (index, story) in shape.text_stories.iter().enumerate() {
        let mapped_base = shape.table_structure.as_ref().and_then(|structure| {
            let columns = structure.grid.len();
            let &[row, cell] = structure
                .rows
                .get(index / columns)?
                .cells
                .get(index % columns)?;
            let old = baseline_stories
                .get(format!("story:{}:table:{row}:{cell}", base.id).as_str())
                .copied()?;
            let mut mapped = old.clone();
            mapped.id.clone_from(&story.id);
            for paragraph in &mut mapped.paragraphs {
                paragraph.id = paragraph.id.replacen(
                    &format!("para:{}:", old.id),
                    &format!("para:{}:", story.id),
                    1,
                );
            }
            Some(mapped)
        });
        let base_story = mapped_base
            .as_ref()
            .or_else(|| baseline_stories.get(story.id.as_str()).copied());
        if let Some(colors) = run_data.colors.get(&story.id) {
            patch
                .link_text_colors
                .push((text_target(&story.id, &shape.id)?, colors.clone()));
        }
        let story_ea_fonts = run_data.fonts.get(&story.id).map(Vec::as_slice);
        if base_story == Some(story) && story_ea_fonts.is_none() {
            continue;
        }
        let target = text_target(&story.id, &shape.id)?;
        let owned_autofit = node_autofit(source);
        let inherited_autofit = inherited_autofit(shape, context);
        let autofit = autofit
            .get(&story.id)
            .filter(|value| {
                matches!(target, TextTarget::TableCell { .. })
                    || matches!(owned_autofit, Some(TextAutofit::Normal { .. }))
                    || autofit_values(Some(*value)) != autofit_values(inherited_autofit)
            })
            .cloned();
        patch.texts.push(TextWrite {
            target,
            autofit,
            paragraphs: paragraph_writes(
                story,
                base_story,
                story_ea_fonts,
                run_data.moved.get(&story.id).map(Vec::as_slice),
            )?,
        });
    }
    if shape.children != base.children
        || shape
            .children
            .iter()
            .any(|child| shape_has_run_changes(child, run_data))
    {
        patch.children = shape_writes(
            &shape.children,
            &base.children,
            source_children,
            anywhere,
            autofit,
            context,
            session,
            run_data,
        )?;
    }
    Ok(patch)
}

fn node_autofit(node: &ShapeNode) -> Option<&TextAutofit> {
    match node {
        ShapeNode::Shape(shape) => shape.text.as_ref()?.autofit.as_ref(),
        _ => None,
    }
}

fn inherited_autofit<'a>(
    shape: &ShapeSnapshot,
    context: &SlideContext<'a>,
) -> Option<&'a TextAutofit> {
    let placeholder = shape.placeholder.as_ref()?;
    [
        context.layout.map(|layout| layout.shapes.as_slice()),
        context.master.map(|master| master.shapes.as_slice()),
    ]
    .into_iter()
    .flatten()
    .find_map(|nodes| find_placeholder(nodes, placeholder).and_then(node_autofit))
}

fn autofit_values(autofit: Option<&TextAutofit>) -> (f64, f64) {
    match autofit {
        Some(TextAutofit::Normal {
            font_scale,
            line_space_reduction,
        }) => (
            font_scale.unwrap_or(1.0),
            line_space_reduction.unwrap_or(0.0),
        ),
        _ => (1.0, 0.0),
    }
}

pub(crate) fn text_target(story_id: &str, shape_id: &str) -> EditResult<TextTarget> {
    let suffix = story_id
        .strip_prefix("story:")
        .and_then(|rest| rest.strip_prefix(shape_id))
        .and_then(|rest| rest.strip_prefix(':'))
        .ok_or_else(|| EditError::Write(format!("story {story_id} does not match its shape")))?;
    if let Some(cell) = suffix.strip_prefix("table:") {
        let (row, cell) = cell
            .split_once(':')
            .and_then(|(row, cell)| {
                Some((row.parse().ok()?, cell.split(':').next()?.parse().ok()?))
            })
            .ok_or_else(|| EditError::Write(format!("story {story_id} has no table address")))?;
        return Ok(TextTarget::TableCell { row, cell });
    }
    Ok(TextTarget::Body)
}

fn paragraph_writes(
    story: &StorySnapshot,
    baseline: Option<&StorySnapshot>,
    east_asian_fonts: Option<&[Vec<Option<String>>]>,
    moved: Option<&[Option<String>]>,
) -> EditResult<Vec<ParagraphWrite>> {
    let baseline_paragraphs: HashMap<&str, &ParagraphSnapshot> = baseline
        .into_iter()
        .flat_map(|story| &story.paragraphs)
        .map(|paragraph| (paragraph.id.as_str(), paragraph))
        .collect();
    let prefix = format!("para:{}:", story.id);
    let mut writes = Vec::with_capacity(story.paragraphs.len());
    for (paragraph_index, paragraph) in story.paragraphs.iter().enumerate() {
        let source_index = paragraph
            .id
            .strip_prefix(&prefix)
            .and_then(|index| index.parse::<usize>().ok())
            .filter(|_| paragraph.preserved_xml.is_none());
        let paragraph_ea_fonts = east_asian_fonts
            .and_then(|paragraphs| paragraphs.get(paragraph_index))
            .map(Vec::as_slice);
        let has_ea_fonts = paragraph_ea_fonts.is_some_and(|runs| runs.iter().any(Option::is_some));
        let base = baseline_paragraphs.get(paragraph.id.as_str()).copied();
        if base == Some(paragraph) && source_index.is_some() && !has_ea_fonts {
            writes.push(ParagraphWrite {
                source_index,
                source_paragraphs: Vec::new(),
                preserved_xml: None,
                rebuild: false,
                properties_changed: false,
                alignment: None,
                level: 0,
                bullet: None,
                margin_left: None,
                indent: None,
                runs: Vec::new(),
            });
            continue;
        }
        let properties_changed = match base {
            Some(base) => {
                base.alignment != paragraph.alignment
                    || base.level != paragraph.level
                    || base.bullet_json != paragraph.bullet_json
                    || base.margin_left != paragraph.margin_left
                    || base.indent != paragraph.indent
            }
            None => true,
        };
        let bullet = paragraph
            .bullet_json
            .as_deref()
            .map(serde_json::from_str::<Bullet>)
            .transpose()
            .map_err(|error| EditError::Json(error.to_string()))?;
        writes.push(ParagraphWrite {
            source_index,
            source_paragraphs: match moved.and_then(|lines| lines[paragraph_index].clone()) {
                Some(line) => vec![Some(line)],
                None => paragraph
                    .source_paragraphs
                    .iter()
                    .map(|source| source.xml.clone())
                    .collect(),
            },
            preserved_xml: paragraph.preserved_xml.clone(),
            rebuild: true,
            properties_changed,
            alignment: paragraph.alignment.clone(),
            level: paragraph.level,
            bullet,
            margin_left: paragraph.margin_left,
            indent: paragraph.indent,
            runs: paragraph
                .runs
                .iter()
                .enumerate()
                .map(|(run_index, run)| {
                    let ea = paragraph_ea_fonts
                        .and_then(|runs| runs.get(run_index))
                        .and_then(Clone::clone);
                    run_write(run, ea)
                })
                .collect(),
        });
    }
    Ok(writes)
}

fn run_write(run: &TextRunSnapshot, east_asian_font_family: Option<String>) -> RunWrite {
    RunWrite {
        text: run.text.clone(),
        properties: RunProperties {
            font_size_pt: run.style.font_size_pt,
            spacing_pt: run.style.spacing_pt,
            baseline_pct: run.style.baseline_pct,
            kern_pt: run.style.kern_pt,
            bold: run.style.bold,
            italic: run.style.italic,
            underline: run.style.underline.clone(),
            strike: run.style.strike.clone(),
            caps: run.style.caps,
            font_family: run.style.font_family.clone(),
            east_asian_font_family,
            color: run.style.color.as_deref().map(color_from_hex),
            ..RunProperties::default()
        },
    }
}

fn color_from_hex(color: &str) -> ColorValue {
    ColorValue {
        rgb: Some(
            color
                .strip_prefix('#')
                .unwrap_or(color)
                .to_ascii_uppercase(),
        ),
        ..ColorValue::default()
    }
}

fn inherits_shape_properties(shape: &ShapeSnapshot, context: &SlideContext<'_>) -> bool {
    let Some(placeholder) = shape.placeholder.as_ref().filter(|_| shape.source_id == 0) else {
        return false;
    };
    let same_transform = layout_transform(context, placeholder).is_some_and(|transform| {
        (shape.x, shape.y, shape.width, shape.height)
            == (transform.x, transform.y, transform.width, transform.height)
            && shape.rotation_deg == transform.rotation_deg
            && shape.flip_h == transform.flip_h
            && shape.flip_v == transform.flip_v
    });
    same_transform
        && match layout_geometry(context, placeholder) {
            Some(inherited) => {
                shape.geometry == inherited.geometry
                    && shape.adjust_values == inherited.adjust_values
            }
            None => shape.geometry == "rect" && shape.adjust_values.is_empty(),
        }
}

fn shape_add(
    shape: &ShapeSnapshot,
    autofit: &HashMap<String, TextAutofit>,
    context: &SlideContext<'_>,
    east_asian_fonts: &EastAsianFonts,
) -> EditResult<ShapeAdd> {
    if shape.kind == ShapeKind::Picture {
        return picture_shape_add(shape);
    }
    if let (0, Some(GraphicFrameData::Table(table))) = (shape.source_id, &shape.graphic) {
        return table_shape_add(shape, table, east_asian_fonts);
    }
    if shape.kind != ShapeKind::Shape {
        return Err(EditError::Write(format!(
            "shape {} cannot be written as a new shape",
            shape.id
        )));
    }
    let paragraphs = shape
        .text_stories
        .first()
        .map(|story| {
            paragraph_writes(
                story,
                None,
                east_asian_fonts.get(&story.id).map(Vec::as_slice),
                None,
            )
        })
        .transpose()?;
    let connector = is_connector_geometry(&shape.geometry)
        && paragraphs.is_none()
        && !shape.text_box
        && shape.placeholder.is_none()
        && shape
            .fill
            .as_ref()
            .is_none_or(|fill| fill.fill_type == "none");
    let story_autofit = shape
        .text_stories
        .first()
        .and_then(|story| autofit.get(&story.id))
        .copied();
    let resolved_autofit = match shape.autofit {
        Some(crate::TextAutofitMode::Normal) => {
            Some(story_autofit.unwrap_or(TextAutofit::Normal {
                font_scale: None,
                line_space_reduction: None,
            }))
        }
        Some(crate::TextAutofitMode::None) => Some(TextAutofit::None),
        None => None,
    };
    Ok(ShapeAdd {
        name: shape.name.clone(),
        geometry: if inherits_shape_properties(shape, context) {
            String::new()
        } else {
            shape.geometry.clone()
        },
        text_box: shape.text_box,
        connector,
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
        rotation_deg: shape.rotation_deg,
        flip_h: shape.flip_h,
        flip_v: shape.flip_v,
        adjust_values: shape.adjust_values.clone(),
        fill: shape.fill.clone(),
        outline: shape.outline.clone(),
        placeholder: shape.placeholder.clone(),
        text_anchor: shape.text_anchor.map(|anchor| anchor.as_str().to_owned()),
        autofit: resolved_autofit,
        inset_left: shape.text_insets.and_then(|insets| insets.left),
        inset_top: shape.text_insets.and_then(|insets| insets.top),
        inset_right: shape.text_insets.and_then(|insets| insets.right),
        inset_bottom: shape.text_insets.and_then(|insets| insets.bottom),
        paragraphs,
        picture: None,
        table: None,
    })
}

fn table_shape_add(
    shape: &ShapeSnapshot,
    table: &Table,
    east_asian_fonts: &EastAsianFonts,
) -> EditResult<ShapeAdd> {
    crate::table::validate_table(table)?;
    let columns = table.grid.len();
    if shape.text_stories.len() != table.rows.len() * columns {
        return Err(EditError::Write(format!(
            "table {} does not have one text story per cell",
            shape.id
        )));
    }
    let rows = table
        .rows
        .iter()
        .zip(shape.text_stories.chunks(columns))
        .map(|(row, stories)| {
            let cells = stories
                .iter()
                .map(|story| {
                    let fonts = east_asian_fonts.get(&story.id).map(Vec::as_slice);
                    paragraph_writes(story, None, fonts, None)
                })
                .collect::<EditResult<Vec<_>>>()?;
            Ok(TableRowAdd {
                height: row.height,
                cells,
            })
        })
        .collect::<EditResult<Vec<_>>>()?;
    Ok(ShapeAdd {
        table: Some(TableAdd {
            grid: table.grid.clone(),
            properties: table.properties.clone(),
            rows,
        }),
        ..frame_add(shape)
    })
}

/// A new object that carries no autoshape formatting of its own.
fn frame_add(shape: &ShapeSnapshot) -> ShapeAdd {
    ShapeAdd {
        name: shape.name.clone(),
        geometry: "rect".to_owned(),
        text_box: false,
        connector: false,
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
        rotation_deg: shape.rotation_deg,
        flip_h: shape.flip_h,
        flip_v: shape.flip_v,
        adjust_values: BTreeMap::new(),
        fill: None,
        outline: None,
        placeholder: None,
        text_anchor: None,
        autofit: None,
        inset_left: None,
        inset_top: None,
        inset_right: None,
        inset_bottom: None,
        paragraphs: None,
        picture: None,
        table: None,
    }
}

fn picture_shape_add(shape: &ShapeSnapshot) -> EditResult<ShapeAdd> {
    let pending = shape.pending_media.as_ref().ok_or_else(|| {
        EditError::Write(format!(
            "shape {} is a picture but carries no pending image data",
            shape.id
        ))
    })?;
    let media_bytes = base64::engine::general_purpose::STANDARD
        .decode(&pending.base64)
        .map_err(|error| EditError::Write(format!("invalid pending image data: {error}")))?;
    Ok(ShapeAdd {
        picture: Some(PictureAdd {
            media_bytes,
            content_type: pending.content_type.clone(),
        }),
        ..frame_add(shape)
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::deck::baseline_snapshot;
    use crate::{
        EditCtx, ProposalEdit, ProposalRequest, TextParagraphDraft, TextRunDraft, TextStyle,
        TextStylePatch,
    };
    use sha2::{Digest, Sha256};
    use yrs::{Map, ReadTxn, StateVector};

    #[allow(dead_code)]
    mod support {
        include!("../../pptx-parse/tests/support/header_footer.rs");
    }

    fn exchange(a: &DeckSession, b: &DeckSession) {
        let state = a.encode_state_as_update_v1();
        a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
        b.apply_update_v1(&state).unwrap();
    }

    fn unmarked_save(session: &DeckSession, baseline: &DeckSnapshot) -> Vec<u8> {
        let deck = deck_write(
            &session.snapshot().unwrap(),
            baseline,
            session,
            &HashMap::new(),
            &HashMap::new(),
            &RunData::default(),
        )
        .unwrap();
        pptx_parse::write_pptx_with_edits(session.package(), &deck).unwrap()
    }

    fn edit(session: &DeckSession, story: &StorySnapshot, op: &str, i: usize, j: usize) {
        let ctx = EditCtx::local("user");
        let id = &story.id;
        let (start, end) = (i as u32, j as u32);
        let style = TextStyle::default();
        match op {
            "type" => {
                session.delete_text(&ctx, id, start, end).unwrap();
                session
                    .insert_text(&ctx, id, start, "help", &style)
                    .unwrap();
            }
            "letters" => {
                session
                    .replace_text(&ctx, id, start, end, "h", &style)
                    .unwrap();
                for (offset, ch) in [(1, "e"), (2, "l"), (3, "p")] {
                    session
                        .insert_text(&ctx, id, start + offset, ch, &style)
                        .unwrap();
                }
            }
            "concurrent" => {
                let other =
                    DeckSession::open_from_update(&session.encode_state_as_update_v1(), 966)
                        .unwrap();
                session.delete_text(&ctx, id, start, end).unwrap();
                let patch = TextStylePatch {
                    bold: Some(true),
                    ..Default::default()
                };
                other
                    .format_text(&ctx, id, 0, story.length - 1, &patch)
                    .unwrap();
                exchange(session, &other);
                assert!(session.undo());
                exchange(session, &other);
            }
            "undo" => {
                session.delete_text(&ctx, id, start, end).unwrap();
                assert!(session.undo());
                let slide = &session.slide_ids().unwrap()[0];
                session.duplicate_slide(&ctx, slide, 1).unwrap();
            }
            "set" | "proposal" => {
                let mut text = story.plain_text();
                text.replace_range(j - 1..j, "Y");
                text.replace_range(i..i + 1, "X");
                let paragraphs = vec![TextParagraphDraft {
                    alignment: None,
                    bullet: None,
                    runs: vec![TextRunDraft { text, style }],
                }];
                if op == "set" {
                    session.set_story_paragraphs(&ctx, id, &paragraphs).unwrap();
                } else {
                    let proposal = session
                        .propose(ProposalRequest {
                            agent_id: "agent".into(),
                            note: None,
                            edits: vec![ProposalEdit::SetStoryParagraphs {
                                story_id: id.clone(),
                                paragraphs,
                            }],
                        })
                        .unwrap();
                    session.accept_proposal(&proposal.id, false).unwrap();
                }
            }
            _ => unreachable!(),
        }
    }

    #[test]
    fn generated_edits_save_the_same_bytes_without_marks() {
        let jump = r#"action="ppaction://hlinkshowjump?jump=nextslide" r:id="""#;
        let click = r#"<a:rPr><a:hlinkClick r:id="docs" tooltip="Help"><a:snd r:embed="chime"/></a:hlinkClick></a:rPr>"#;
        let run = |text| format!("<a:r>{click}<a:t>{text}</a:t></a:r>");
        for middle in [
            run("docs"),
            format!("{}<a:br>{click}</a:br>{}", run("do"), run("cs")),
            support::field("slidenum", "7").replace("<a:t>", &format!("{click}<a:t>"))
                + &run("docs"),
            run("do") + &run("cs").replace(r#"r:id="docs""#, jump),
        ] {
            let xml = format!("<a:p><a:r><a:t>A</a:t></a:r>{middle}<a:r><a:t>Z</a:t></a:r></a:p>");
            let shape = support::placeholder(2, "body", &xml, false);
            let bytes = support::deck(&[(&shape, false)], "", "", "", None);
            let package = pptx_parse::parse_pptx(&bytes).unwrap();
            let baseline = baseline_snapshot(&package).unwrap();
            let story = &baseline.slides[0].shapes[0].text_stories[0];
            let len = story.plain_text().len();
            for (i, j) in (0..len).flat_map(|i| (i + 1..=len).map(move |j| (i, j))) {
                for op in ["type", "letters", "set", "proposal", "undo", "concurrent"] {
                    let session = DeckSession::open(&bytes, 965).unwrap();
                    edit(&session, story, op, i, j);
                    assert_eq!(
                        session.save().unwrap(),
                        unmarked_save(&session, &baseline),
                        "{middle} {op} {i}..{j}"
                    );
                }
            }
        }
    }

    fn stored_2_4(bytes: &[u8]) -> Vec<u8> {
        let mut package = pptx_parse::parse_pptx(bytes).unwrap();
        let ShapeNode::Shape(shape) = &mut package.slides[0].shapes[0] else {
            panic!()
        };
        for run in &mut shape.text.as_mut().unwrap().paragraphs[0].runs {
            run.properties.hyperlink_text_color = None;
        }
        let doc = crate::doc_with_client_id(crate::BOOTSTRAP_CLIENT_ID);
        let fingerprint = format!("{:x}", Sha256::digest(bytes));
        crate::deck::seed_with_links(&doc, &package, &fingerprint, false).unwrap();
        {
            let mut txn = doc.transact_mut();
            let meta = txn.get_map(crate::META).unwrap();
            meta.insert(&mut txn, "schemaVersion", 2.4);
        }
        doc.transact()
            .encode_state_as_update_v1(&StateVector::default())
    }

    #[test]
    fn enter_finds_the_runs_of_texts_with_links_also_in_older_sessions() {
        let line = concat!(
            r#"<a:p><a:r><a:rPr lang="de-DE"><a:hlinkClick r:id="" "#,
            r#"action="ppaction://hlinkshowjump?jump=nextslide"/></a:rPr><a:t>abc</a:t></a:r>"#,
            r#"<a:r><a:rPr lang="fr-FR"/><a:t>def</a:t></a:r></a:p>"#,
        );
        // Only the first text with a link is numbered with the note that the deck has links.
        let shapes = [2, 3].map(|id| support::placeholder(id, "body", line, false));
        let bytes = support::deck(&[(&shapes.concat(), false)], "", "", "", None);
        let older = stored_2_4(&bytes);
        let context = EditCtx::local("user");
        let open = || {
            [
                DeckSession::open(&bytes, 965).unwrap(),
                DeckSession::open_from_update_with_source(&older, &bytes, 965).unwrap(),
            ]
        };
        let stories = |session: &DeckSession| -> Vec<String> {
            let snapshot = session.snapshot().unwrap();
            let shapes = snapshot.slides[0].shapes.iter();
            shapes
                .map(|shape| shape.text_stories[0].id.clone())
                .collect()
        };
        // Without a letter of the file the seed is written again: a restored session has lost those
        // that were deleted before.
        let restored = open().map(|session| {
            for story in stories(&session) {
                session.delete_text(&context, &story, 0, 1).unwrap();
            }
            let update = session.encode_state_as_update_v1();
            DeckSession::open_from_update_with_source(&update, &bytes, 966).unwrap()
        });
        for session in open().into_iter().chain(restored) {
            let stories = stories(&session);
            for story in &stories {
                let end = session.story(story).unwrap().length - 1;
                session
                    .insert_paragraph_break(&context, story, end)
                    .unwrap();
            }
            session.add_undo_barrier();
            session.delete_text(&context, &stories[0], 0, 4).unwrap();
            assert!(session.undo());
            let saved = session.save().unwrap();
            assert_eq!(session.stage().unwrap().save().unwrap(), saved);
            let parts = ooxml_opc::unzip_parts(&saved).unwrap();
            let slide = parts
                .iter()
                .find(|(path, _)| path == "ppt/slides/slide1.xml");
            let xml = std::str::from_utf8(&slide.unwrap().1).unwrap();
            for run in [r#"lang="de-DE""#, r#"lang="fr-FR""#] {
                assert_eq!(xml.matches(run).count(), 2, "{run} in {xml}");
            }
        }
    }

    #[test]
    fn undo_across_links_after_source_attachment_keeps_the_paired_targets() {
        let docs = r#"<a:r><a:rPr><a:hlinkClick r:id="docs"/></a:rPr><a:t>docs</a:t></a:r>"#;
        let ctx = EditCtx::local("user");
        for target in [
            r#"r:id="next""#,
            r#"r:id="docs" action="ppaction://hlinkshowjump?jump=nextslide""#,
            r#"r:id="" action="ppaction://hlinkshowjump?jump=nextslide""#,
        ] {
            for gap in ["", "<a:r><a:t> or </a:t></a:r>"] {
                let next =
                    format!("<a:r><a:rPr><a:hlinkClick {target}/></a:rPr><a:t>next</a:t></a:r>");
                let xml = format!("<a:p>{docs}{gap}{next}</a:p>");
                let shape = support::placeholder(2, "body", &xml, false);
                let bytes = support::deck(&[(&shape, false)], "", "", "", None);
                let stored = stored_2_4(&bytes);
                let baseline = baseline_snapshot(&pptx_parse::parse_pptx(&bytes).unwrap()).unwrap();
                let story = &baseline.slides[0].shapes[0].text_stories[0];
                let id = &story.id;
                let len = story.length - 1;
                for (a, b) in [(920, 921), (921, 920)] {
                    for (start, end) in [(1, len), (2, len - 2), (0, len - 1)] {
                        let worker = DeckSession::open_from_update(&stored, a).unwrap();
                        worker.delete_text(&ctx, id, start, end).unwrap();
                        let holder =
                            DeckSession::open_from_update_with_source(&stored, &bytes, b).unwrap();
                        exchange(&worker, &holder);
                        assert!(worker.undo());
                        exchange(&worker, &holder);
                        assert_eq!(holder.story(id).unwrap().plain_text(), story.plain_text());
                        assert_eq!(holder.save().unwrap(), unmarked_save(&holder, &baseline));
                        check_restored_colors(&holder, &baseline, id, start..end);
                    }
                }
            }
        }
    }

    fn check_restored_colors(
        session: &DeckSession,
        baseline: &DeckSnapshot,
        id: &str,
        range: std::ops::Range<u32>,
    ) {
        let snapshot = session.snapshot().unwrap();
        let marks = session.slide_links(&snapshot.slides[0]).unwrap();
        let marks = marks
            .paragraph(id, 0)
            .into_iter()
            .flat_map(ParagraphLinks::spans)
            .flat_map(|(len, link)| std::iter::repeat_n(link.as_ref(), *len))
            .chain(std::iter::repeat(None));
        let patch = TextStylePatch {
            color: Some("#008833".into()),
            ..Default::default()
        };
        session
            .format_text(&EditCtx::local("user"), id, range.start, range.end, &patch)
            .unwrap();
        let paired = pptx_parse::parse_pptx(&unmarked_save(session, baseline)).unwrap();
        let saved = pptx_parse::parse_pptx(&session.save().unwrap()).unwrap();
        fn characters(package: &PptxPackage) -> impl Iterator<Item = (char, &RunProperties)> {
            let ShapeNode::Shape(shape) = &package.slides[0].shapes[0] else {
                panic!()
            };
            shape.text.as_ref().unwrap().paragraphs[0]
                .runs
                .iter()
                .flat_map(|run| run.text.chars().map(move |ch| (ch, &run.properties)))
        }
        let mut actual = characters(&saved);
        for (i, ((ch, run), mark)) in characters(&paired).zip(marks).enumerate() {
            let mut expected = run.clone();
            let target = (
                run.hyperlink_relationship_id.as_deref(),
                run.hyperlink_action.as_deref(),
            );
            if range.contains(&(i as u32)) && mark.is_some_and(|m| m.target() == target) {
                expected.hyperlink_text_color = Some(true);
            }
            assert_eq!(actual.next(), Some((ch, &expected)), "{range:?} at {i}");
        }
        assert!(actual.next().is_none());
    }

    /// The file a save writes that reads every slide, as the first one of a session does.
    fn whole_save(session: &DeckSession) -> Vec<u8> {
        let txn = session.doc.transact();
        let decks = snapshots_to_save(&txn, &session.package, &HashSet::new()).unwrap();
        drop(txn);
        let written = session.write_out(decks, |_, _| Ok(HashMap::new()));
        written.unwrap().0
    }

    /// The slides the next save will not read.
    fn unread(session: &DeckSession) -> HashSet<String> {
        let kept = session.kept_slides.borrow();
        let (last, kept) = &*kept;
        let touched = session.unsaved_slides(*last);
        touched.map_or_else(HashSet::new, |touched| {
            unread_slides(&session.doc.transact(), kept, &touched).unwrap()
        })
    }

    fn stories(session: &DeckSession) -> Vec<(String, usize)> {
        fn visit(shapes: &[ShapeSnapshot], stories: &mut Vec<(String, usize)>) {
            for shape in shapes {
                stories.extend(shape.text_stories.iter().map(|story| {
                    let runs = story
                        .paragraphs
                        .iter()
                        .flat_map(|paragraph| &paragraph.runs);
                    (story.id.clone(), runs.map(|run| run.text.len()).sum())
                }));
                visit(&shape.children, stories);
            }
        }
        let mut stories = Vec::new();
        for slide in session.snapshot().unwrap().slides {
            visit(&slide.shapes, &mut stories);
        }
        stories
    }

    /// An edit of another person, who has what `session` has, and what comes of it here.
    fn by_peer(session: &DeckSession, peer: &DeckSession, edit: impl FnOnce(&DeckSession)) {
        peer.apply_update_v1(&session.encode_state_as_update_v1())
            .unwrap();
        edit(peer);
        session
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        assert!(session.snapshot().unwrap() == peer.snapshot().unwrap());
    }

    /// One of the changes to comments; those a deck refuses change nothing.
    fn comment_edit(session: &DeckSession, slide: &str, choice: u32) {
        const NOW: &str = "2026-12-31T12:00:00Z";
        let context = EditCtx::local("test");
        let comments = session.comments().unwrap();
        let at = choice as usize / 8 % comments.len().max(1);
        let place = i64::from(choice % 1000);
        match (choice % 8, comments.get(at).map(|comment| &comment.id)) {
            (0 | 1, Some(id)) => {
                drop(session.reply_to_comment(&context, id, "Ann", "A", "Reply", NOW))
            }
            (2 | 3, Some(id)) => {
                drop(session.set_comment_status(&context, id, !comments[at].resolved))
            }
            (4, Some(id)) => drop(session.set_comment_position(&context, id, place, 7)),
            (5, Some(id)) => drop(session.remove_comment(&context, id)),
            _ => drop(session.add_comment(&context, slide, "Ann", "A", "Look", NOW, place, 0)),
        }
    }

    fn shapes_on(session: &DeckSession, slide: &str) -> Vec<ShapeSnapshot> {
        let slides = session.snapshot().unwrap().slides;
        let slide = slides.into_iter().find(|one| one.id == slide);
        slide.unwrap().shapes
    }

    fn new_table() -> crate::TableDraft {
        crate::TableDraft {
            name: "Sales".to_owned(),
            rect: crate::ShapeRect {
                x: 100_000,
                y: 200_000,
                width: 4_000_000,
                height: 1_000_000,
            },
            rows: 1,
            columns: 2,
            cells: vec![vec!["Q1".to_owned()]],
        }
    }

    fn dash() -> Bullet {
        Bullet::Character {
            value: "-".to_owned(),
        }
    }

    fn third() -> Bullet {
        Bullet::AutoNumber {
            scheme: "arabicPeriod".to_owned(),
            start_at: 3,
            restart: false,
        }
    }

    fn fade() -> crate::SlideTransition {
        crate::SlideTransition {
            effect: crate::TransitionEffect::Fade {
                through_black: true,
            },
            speed: None,
            duration_ms: Some(700),
            advance_on_click: true,
            advance_after_ms: None,
        }
    }

    /// One edit out of many, a step of its own for undo; those a deck refuses change nothing.
    fn any_edit(session: &DeckSession, peer: &DeckSession, choice: u32) {
        let context = EditCtx::local("test");
        session.add_undo_barrier();
        let slides = session.slide_ids().unwrap();
        let slide = &slides[choice as usize / 16 % slides.len()];
        let at = choice / 256 % (slides.len() as u32 + 1);
        let stories = stories(session);
        let story = (!stories.is_empty()).then(|| &stories[choice as usize / 16 % stories.len()]);
        let typed = TextStyle::default();
        match choice % 29 {
            0..=3 => {
                drop(story.map(|(id, _)| session.insert_text(&context, id, 0, "Typed ", &typed)))
            }
            4 => drop(story.map(|(id, _)| session.insert_paragraph_break(&context, id, 0))),
            5 => drop(
                story
                    .filter(|(_, length)| *length > 2)
                    .map(|(id, _)| session.delete_text(&context, id, 0, 1)),
            ),
            6 | 7 => drop(session.undo()),
            8 | 15 => drop(session.redo()),
            9 => drop(session.duplicate_slide(&context, slide, at)),
            10 => drop(session.move_slide(&context, slide, at.min(slides.len() as u32 - 1))),
            11 if slides.len() > 1 => drop(session.delete_slide(&context, slide)),
            12 => drop(session.set_slide_notes(&context, slide, &format!("Notes {choice}"))),
            13 => drop(session.insert_slide(&context, at, None)),
            14 => by_peer(session, peer, |peer| {
                let theirs = self::stories(peer);
                let story = theirs.get(choice as usize / 16 % theirs.len().max(1));
                let before = peer.encode_state_vector_v1();
                if story.is_some_and(|(id, _)| {
                    let written = peer.insert_text(&context, id, 0, "They wrote ", &typed);
                    written.is_ok()
                }) {
                    assert_ne!(peer.encode_state_vector_v1(), before);
                }
            }),
            16 | 17 => comment_edit(session, slide, choice / 21),
            18 | 19 => by_peer(session, peer, |peer| comment_edit(peer, slide, choice / 21)),
            20 => drop(session.set_slide_hidden(&context, slide, (choice / 21).is_multiple_of(2))),
            21 | 22 => {
                let shapes = shapes_on(session, slide).into_iter();
                let ids: Vec<_> = shapes.map(|one| one.id).collect();
                let first = choice as usize / 25 % ids.len().max(2);
                let pair = [first, (first + 1) % ids.len().max(2)];
                if ids.len() > 1 {
                    let pair = pair.map(|at| ids[at].clone());
                    drop(session.group_shapes(&context, slide, &pair));
                }
            }
            23 | 24 => {
                let shapes = shapes_on(session, slide);
                let group = shapes.iter().find(|one| one.kind == ShapeKind::Group);
                drop(group.map(|group| session.ungroup_shapes(&context, slide, &group.id)));
            }
            25 => drop(session.add_table(&context, slide, &new_table())),
            26 => {
                let width = [9_144_000, 9_906_000, 12_192_000][choice as usize / 27 % 3];
                let height = 6_858_000;
                drop(session.set_slide_size(&context, crate::SlideSize { width, height }));
            }
            27 => {
                let transition = (!(choice / 28).is_multiple_of(3)).then(fade);
                drop(session.set_slide_transition(&context, &[slide], transition.as_ref()));
            }
            28 => {
                let bullet = [None, Some(Bullet::None), Some(dash()), Some(third())];
                let bullet = bullet[choice as usize / 29 % 4].as_ref();
                drop(story.map(|(id, _)| session.set_paragraph_bullet(&context, id, 0, 0, bullet)));
            }
            _ => {}
        }
    }

    #[test]
    fn a_save_that_reads_only_what_changed_writes_the_same_file() {
        let mut not_read = 0;
        let mut groups = BTreeSet::new();
        for (seed, bytes) in [
            &include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx")[..],
            include_bytes!("../tests/fixtures/modern-comments.pptx"),
            include_bytes!("../tests/fixtures/hidden-shapes.pptx"),
            include_bytes!("../../pptx-render/tests/fixtures/chart-legend.pptx"),
            include_bytes!("../../pptx-parse/tests/fixtures/slide-number-fields.pptx"),
        ]
        .into_iter()
        .enumerate()
        {
            for round in 0..2 {
                let session = DeckSession::open(bytes, 501).unwrap();
                let peer = DeckSession::open(bytes, 502).unwrap();
                session.save().unwrap();
                let mut random = 9973 * (7 + seed as u32 + 10 * round);
                for step in 0..12 {
                    random = random.wrapping_mul(48271) % 2_147_483_647;
                    any_edit(&session, &peer, random >> 3);
                    not_read += unread(&session).len();
                    for slide in session.snapshot().unwrap().slides {
                        let made = slide.shapes.iter();
                        let made = made.filter(|one| one.kind == ShapeKind::Group);
                        groups.extend(
                            made.filter(|one| one.source_id == 0)
                                .map(|one| one.id.clone()),
                        );
                    }
                    let whole = whole_save(&session);
                    let saved = session.save().unwrap();
                    assert!(saved == whole, "deck {seed}, round {round}, step {step}");
                }
            }
        }
        assert!(not_read > 100, "only {not_read} slides were not read");
        assert!(groups.len() > 2, "only {} groups were made", groups.len());
    }

    #[test]
    fn a_comment_on_a_slide_that_is_not_read_is_in_the_next_file() {
        const NOW: &str = "2026-12-31T12:00:00Z";
        let deck = include_bytes!("../tests/fixtures/modern-comments.pptx");
        let context = EditCtx::local("test");
        for by_another in [false, true] {
            let session = DeckSession::open(deck, 501).unwrap();
            let peer = DeckSession::open(deck, 502).unwrap();
            let writer = if by_another { &peer } else { &session };
            let slide = session.slide_ids().unwrap()[0].clone();
            let said = |session: &DeckSession| {
                let slides = session.slide_ids().unwrap();
                let comments = session.comments().unwrap().into_iter().map(|comment| {
                    let on = slides.iter().position(|slide| *slide == comment.slide_id);
                    let place =
                        (comment.parent_id.is_none()).then_some((comment.x_emu, comment.y_emu));
                    (on, comment.text, comment.resolved, place)
                });
                let mut said: Vec<_> = comments.collect();
                said.sort();
                said
            };
            let mut last = session.save().unwrap();
            let mut saved = |what: &str, is_read: bool| {
                if by_another {
                    session
                        .apply_update_v1(&peer.encode_state_as_update_v1())
                        .unwrap();
                }
                assert_eq!(session.comments().unwrap(), writer.comments().unwrap());
                assert_eq!(unread(&session).contains(&slide), !is_read, "{what}");
                let whole = whole_save(&session);
                let file = session.save().unwrap();
                assert!(file == whole, "{what}, by another: {by_another}");
                let opened = DeckSession::open(&file, 503).unwrap();
                assert_eq!(said(&opened), said(&session), "{what}");
                assert!(file != last, "{what} is not in the file");
                last = file;
            };
            let added = writer.add_comment(&context, &slide, "Ann", "A", "Look", NOW, 1, 2);
            let comment = added.unwrap().comment_id;
            saved("a new comment", false);
            let answered = writer.reply_to_comment(&context, &comment, "Bob", "B", "Done", NOW);
            let reply = answered.unwrap().comment_id;
            saved("an answer", false);
            writer.set_comment_status(&context, &comment, true).unwrap();
            saved("a comment that is done", false);
            writer
                .set_comment_status(&context, &comment, false)
                .unwrap();
            saved("a comment that is open again", false);
            writer
                .set_comment_position(&context, &comment, 3, 4)
                .unwrap();
            saved("a comment at another place", false);
            let copy = writer.duplicate_slide(&context, &slide, 1).unwrap();
            let comments = writer.comments().unwrap();
            let on = |slide: &str| comments.iter().filter(|one| one.slide_id == slide).count();
            assert!(on(&slide) > 1);
            assert_eq!(on(&copy.slide_id), on(&slide));
            saved("a copy of the slide with its comments", true);
            writer.remove_comment(&context, &reply).unwrap();
            saved("an answer that was deleted", true);
            writer.delete_slide(&context, &copy.slide_id).unwrap();
            saved("the slide without its copy", false);
            writer.remove_comment(&context, &comment).unwrap();
            saved("a comment that was deleted", false);
        }
    }

    #[test]
    fn a_slide_hidden_or_shown_between_two_saves_is_so_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        let hide = |at: usize, hidden| {
            session
                .set_slide_hidden(&context, &slides[at], hidden)
                .unwrap()
        };
        let saved = |is_read: [bool; 3], hidden: [bool; 3]| {
            let unread = unread(&session);
            let read = slides.iter().map(|slide| !unread.contains(slide));
            assert_eq!(read.collect::<Vec<_>>(), is_read);
            let file = session.save().unwrap();
            assert!(file == whole_save(&session));
            let opened = DeckSession::open(&file, 503).unwrap();
            let flags = opened.slide_hidden_flags().unwrap();
            let flags = flags.into_iter().map(|hidden| hidden == Some(true));
            assert_eq!(flags.collect::<Vec<_>>(), hidden);
        };
        hide(1, true);
        saved([false, true, false], [false, true, false]);
        hide(2, true);
        hide(1, false);
        saved([false, true, true], [false, false, true]);
        assert!(session.undo());
        saved([false, true, true], [false, true, true]);
        hide(1, false);
        hide(2, false);
        saved([false, true, true], [false; 3]);
        saved([false; 3], [false; 3]);
    }

    #[test]
    fn shapes_grouped_between_two_saves_are_so_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        for by_another in [false, true] {
            let session = DeckSession::open(deck, 501).unwrap();
            let peer = DeckSession::open(deck, 502).unwrap();
            let writer = if by_another { &peer } else { &session };
            let slides = session.slide_ids().unwrap();
            let slide = &slides[1];
            let from_file = shapes_on(&session, slide);
            session.save().unwrap();
            let saved = |what: &str| {
                if by_another {
                    session
                        .apply_update_v1(&peer.encode_state_as_update_v1())
                        .unwrap();
                }
                let unread = unread(&session);
                assert!(!unread.contains(slide), "{what}");
                let others = [&slides[0], &slides[2]].map(|one| unread.contains(one));
                assert_eq!(others, [true; 2], "{what}");
                let whole = whole_save(&session);
                let file = session.save().unwrap();
                assert!(file == whole, "{what}, by another: {by_another}");
                let opened = DeckSession::open(&file, 503).unwrap();
                let opened = opened.snapshot().unwrap().slides[1].shapes.clone();
                let names = |shapes: &[ShapeSnapshot]| -> Vec<(String, Vec<String>)> {
                    let children = |one: &ShapeSnapshot| {
                        one.children.iter().map(|one| one.name.clone()).collect()
                    };
                    let names = shapes.iter().map(|one| (one.name.clone(), children(one)));
                    names.collect()
                };
                assert_eq!(names(&opened), names(&shapes_on(&session, slide)), "{what}");
            };
            let pair: Vec<_> = from_file.iter().take(2).map(|one| one.id.clone()).collect();
            let made = writer.group_shapes(&context, slide, &pair).unwrap();
            saved("two shapes grouped");
            writer
                .move_shape(&context, slide, &made.shape_id, 7, 7)
                .unwrap();
            saved("their group moved");
            let grouped = shapes_on(writer, slide);
            let inside = grouped.iter().flat_map(|one| &one.children);
            let story = inside.flat_map(|one| &one.text_stories).next().unwrap();
            let style = TextStyle::default();
            writer
                .insert_text(&context, &story.id, 0, "Inside ", &style)
                .unwrap();
            saved("a letter in the group");
            writer
                .ungroup_shapes(&context, slide, &made.shape_id)
                .unwrap();
            saved("the group taken apart");
            assert!(writer.undo());
            saved("the group again by undo");
        }
    }

    #[test]
    fn a_table_added_between_two_saves_is_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slide = session.slide_ids().unwrap()[1].clone();
        session.save().unwrap();
        let saved = |cells: &[&str]| {
            let file = session.save().unwrap();
            assert!(file == whole_save(&session));
            let opened = DeckSession::open(&file, 503).unwrap().snapshot().unwrap();
            let mut shapes = opened.slides[1].shapes.iter();
            let table = shapes.find(|shape| shape.name == "Sales");
            let cell = |story: &crate::StorySnapshot| -> String {
                let runs = story.paragraphs.iter().flat_map(|line| &line.runs);
                runs.map(|run| run.text.as_str()).collect()
            };
            let stories = table.map_or(&[][..], |table| &table.text_stories);
            assert_eq!(stories.iter().map(cell).collect::<Vec<_>>(), cells);
        };
        let table = session.add_table(&context, &slide, &new_table()).unwrap();
        saved(&["Q1", ""]);
        session.add_undo_barrier();
        let empty = format!("story:{}:table:0:1", table.shape_id);
        session
            .insert_text(&context, &empty, 0, "Q2", &TextStyle::default())
            .unwrap();
        saved(&["Q1", "Q2"]);
        assert!(session.undo());
        saved(&["Q1", ""]);
        assert!(session.undo());
        saved(&[]);
        assert!(session.redo());
        saved(&["Q1", ""]);
    }

    #[test]
    fn a_slide_size_changed_between_two_saves_is_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let source = session.slide_size().unwrap();
        session.save().unwrap();
        let saved = |width: i64| {
            let file = session.save().unwrap();
            assert!(file == whole_save(&session));
            let opened = DeckSession::open(&file, 503).unwrap();
            assert_eq!(opened.slide_size().unwrap().width, width);
        };
        for width in [9_144_000, 9_906_000] {
            let height = source.height;
            let size = crate::SlideSize { width, height };
            session.set_slide_size(&context, size).unwrap();
            saved(width);
        }
        assert!(session.undo());
        saved(9_144_000);
        assert!(session.undo());
        saved(source.width);
        assert!(session.redo());
        saved(9_144_000);
    }

    #[test]
    fn a_list_marker_set_between_two_saves_is_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let (story, _) = stories(&session)[0].clone();
        let place = |deck: &DeckSession| {
            let line = deck.story(&story).unwrap().paragraphs[0].clone();
            line.bullet_json
                .map(|json| serde_json::from_str::<Bullet>(&json).unwrap())
        };
        let source = place(&session);
        session.save().unwrap();
        let saved = |marker: Option<Bullet>| {
            let file = session.save().unwrap();
            assert!(file == whole_save(&session));
            assert_eq!(place(&DeckSession::open(&file, 503).unwrap()), marker);
        };
        let third = Bullet::AutoNumber {
            scheme: "arabicPeriod".to_owned(),
            start_at: 3,
            restart: true,
        };
        for marker in [dash(), third.clone()] {
            session.add_undo_barrier();
            session
                .set_paragraph_bullet(&context, &story, 0, 0, Some(&marker))
                .unwrap();
            saved(Some(marker));
        }
        assert!(session.undo());
        saved(Some(dash()));
        assert!(session.undo());
        saved(source);
        assert!(session.redo() && session.redo());
        saved(Some(third));
    }

    #[test]
    fn a_transition_set_between_two_saves_is_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        let saved = |fades: [bool; 3]| {
            let file = session.save().unwrap();
            assert!(file == whole_save(&session));
            let opened = DeckSession::open(&file, 503).unwrap().snapshot().unwrap();
            let effects = opened.slides.iter().map(|slide| {
                let transition = slide.transition.as_ref();
                transition.is_some_and(|transition| transition.effect == fade().effect)
            });
            assert_eq!(effects.collect::<Vec<_>>(), fades);
        };
        let set = |at: usize, transition: Option<&crate::SlideTransition>| {
            session
                .set_slide_transition(&context, &[&slides[at]], transition)
                .unwrap()
        };
        set(1, Some(&fade()));
        saved([false, true, false]);
        set(2, Some(&fade()));
        set(1, None);
        saved([false, false, true]);
        assert!(session.undo());
        saved([false, true, true]);
        assert!(session.undo());
        saved([false, true, false]);
        assert!(session.undo());
        saved([false; 3]);
    }

    #[test]
    fn a_change_made_while_a_save_runs_is_in_the_next_file() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        for (nested, slide) in [(false, &slides[1]), (true, &slides[2])] {
            let notes = format!("Before {nested}");
            session
                .set_slide_notes(&context, &slides[0], &notes)
                .unwrap();
            let resolve = |_: &DeckSnapshot, _: &DeckSnapshot| {
                session.set_slide_notes(&context, slide, "Meanwhile")?;
                if nested {
                    session.save()?;
                }
                Ok(HashMap::new())
            };
            session.save_with_autofit_of_changes(resolve).unwrap();
            let notes = |id| {
                let slides = session.snapshot().unwrap().slides;
                slides
                    .into_iter()
                    .find(|slide| slide.id == id)
                    .unwrap()
                    .notes
            };
            assert_eq!(notes(slide.clone()), "Meanwhile");
            assert_eq!(session.save().unwrap(), whole_save(&session));
        }
    }

    #[test]
    fn a_change_made_as_soon_as_a_save_has_begun_counts_for_the_next_one() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        let change = |slide| session.set_slide_notes(&context, slide, "Notes").unwrap();
        change(&slides[0]);
        crate::undo::OPEN_AS_A_SAVE_BEGAN.take();
        let (save, decks) = session.begin_save(true).unwrap();
        assert_eq!(crate::undo::OPEN_AS_A_SAVE_BEGAN.take(), Some(false));
        let read = decks.0.slides.iter().map(|slide| !slide.shapes.is_empty());
        assert_eq!(read.collect::<Vec<_>>(), [true, false, false]);

        change(&slides[1]);
        let (_, kept) = session.write_out(decks, |_, _| Ok(HashMap::new())).unwrap();
        assert!(kept.contains_key(&slides[1]));
        session.keep_slides(save, kept);
        assert_eq!(unread(&session), [slides[2].clone()].into());
        let file = session.save().unwrap();
        assert!(file == whole_save(&session));
        let saved = DeckSession::open(&file, 502).unwrap().snapshot().unwrap();
        let notes = saved.slides.iter().map(|slide| slide.notes == "Notes");
        assert_eq!(notes.collect::<Vec<_>>(), [true, true, false]);
    }

    #[test]
    fn after_a_save_that_failed_every_slide_is_read() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        session
            .set_slide_notes(&EditCtx::local("test"), &slides[0], "Notes")
            .unwrap();
        let failed = session
            .save_with_autofit_of_changes(|_, _| Err(EditError::Write("refused".to_owned())));
        assert!(failed.is_err());
        assert!(unread(&session).is_empty());
        assert_eq!(session.save().unwrap(), whole_save(&session));
    }

    #[test]
    fn a_resolver_from_outside_gets_every_slide_whole() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        session.save().unwrap();
        session
            .set_slide_notes(&EditCtx::local("test"), &slides[0], "Notes")
            .unwrap();
        let mut asked = 0;
        let resolve = |now: &DeckSnapshot, before: &DeckSnapshot| {
            asked += 1;
            assert_eq!(*now, session.snapshot()?);
            assert_eq!(*before, baseline_snapshot(session.package())?);
            Ok(HashMap::new())
        };
        session.save_with_autofit_resolver(resolve).unwrap();
        assert_eq!(asked, 1);
    }

    #[test]
    fn a_save_reads_a_slide_again_once_anything_may_have_changed_it() {
        let deck = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
        let context = EditCtx::local("test");
        let session = DeckSession::open(deck, 501).unwrap();
        let slides = session.slide_ids().unwrap();
        let unread = || {
            let mut unread: Vec<_> = unread(&session).into_iter().collect();
            unread.sort_by_key(|id| slides.iter().position(|slide| slide == id));
            unread
        };
        assert!(unread().is_empty());
        session.save().unwrap();
        assert_eq!(unread(), slides);
        session
            .set_slide_notes(&context, &slides[1], "Notes")
            .unwrap();
        assert_eq!(unread(), [slides[0].clone(), slides[2].clone()]);
        session.save().unwrap();
        assert_eq!(unread(), [slides[0].clone(), slides[2].clone()]);
        session.duplicate_slide(&context, &slides[0], 1).unwrap();
        assert_eq!(unread(), [slides[2].clone()]);
        let mut transaction = session.transact_for(&context);
        let meta = transaction.get_map(crate::META).unwrap();
        meta.insert(&mut transaction, "widthEmu", 9_144_000.0);
        drop(transaction);
        assert!(unread().is_empty());
    }

    #[test]
    fn doubt_about_a_story_costs_its_runs_and_never_the_save() {
        let line = |id: &str, text: &str| ParagraphSnapshot {
            id: id.to_owned(),
            runs: vec![TextRunSnapshot {
                text: text.to_owned(),
                style: Default::default(),
            }],
            ..Default::default()
        };
        let story = StorySnapshot {
            id: "s".to_owned(),
            length: 4,
            paragraphs: vec![line("para:1", "A"), line("para:s:0", "B")],
        };
        let xml = r#"<a:p><a:r><a:rPr lang="de-DE"/><a:t>AB</a:t></a:r></a:p>"#.to_owned();
        let places = [vec![('A', Some((0, 0)))], vec![('B', Some((0, 1)))]];
        let lines = lines_with_runs(&story, &places, std::slice::from_ref(&xml)).unwrap();
        assert!(lines[0].as_ref().unwrap().contains("de-DE"));
        assert_eq!(lines[1], None);
        for broken in ["<a:p>", "<a:p><a:r>", "no markup", ""] {
            let lines = lines_with_runs(&story, &places, &[broken.to_owned()]);
            assert!(lines.is_none_or(|lines| lines == [None, None]), "{broken}");
        }
        let one_more = [vec![('A', Some((0, 0))), ('A', None)], places[1].clone()];
        assert_eq!(
            lines_with_runs(&story, &one_more, std::slice::from_ref(&xml)),
            None
        );
        assert_eq!(lines_with_runs(&story, &places[..1], &[xml]), None);
    }
}
