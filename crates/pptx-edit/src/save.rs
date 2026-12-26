//! Baseline-diff write-back: the live CRDT state is compared against the
//! package's seeded baseline snapshot and only differences are written.

use std::collections::{BTreeMap, HashMap};

use base64::Engine as _;
use ooxml_drawingml::{ColorValue, ShapeFill};
use pptx_parse::{
    BackgroundWrite, Bullet, CommentAuthorWrite, CommentFlavor, CommentSlide, CommentWrite,
    CommentsWrite, DeckWrite, InheritedTransform, LinkTextColor, NotesWrite, ParagraphWrite,
    PictureAdd, PptxPackage, RunProperties, RunWrite, ShapeAdd, ShapeNode, ShapePatch, ShapeWrite,
    SlideWrite, TextAutofit, TextTarget, TextWrite,
};
use yrs::Transact;

use crate::comments::{comment_copy_origins, copied_comment_id, derived_guid, seeded_comment_id};
use crate::deck::{baseline_snapshot, is_connector_geometry};
use crate::inherit::{SlideContext, layout_geometry, layout_transform};
use crate::links::{self, ParagraphLinks, SlideLinks};
use crate::paragraph::find_placeholder;
use crate::theme_links::{self, ColorSpans, ParagraphColors, TextColor, color_spans, has_fixed};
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
        self.save_with_autofit_resolver(|_, _| Ok(autofit.clone()))
    }

    #[doc(hidden)]
    pub fn save_with_autofit_resolver(
        &self,
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<Vec<u8>> {
        if !self.package.has_parts() {
            return Err(EditError::Write(
                "this session carries no source file bytes; open it from the \
                 file, or from the update plus the source file, to save"
                    .to_owned(),
            ));
        }
        let current = self.snapshot()?;
        if let Some(attribute) =
            crate::source_run_properties::unrecovered_attribute(&self.doc, &current)
        {
            return Err(EditError::Write(format!(
                "run {attribute} could not be recovered from the source file for some \
                 restored text, and saving now would drop it"
            )));
        }
        let baseline = baseline_snapshot(&self.package)?;
        let (fonts, marks, fixed_colors) = collect_run_data(self, &current)?;
        let colors = link_text_colors(self.package(), &current, &marks)?;
        if current == baseline && fonts.is_empty() && colors.is_empty() && fixed_colors.is_empty() {
            let bytes = pptx_parse::write_pptx(&self.package)
                .map_err(|error| EditError::Write(error.to_string()))?;
            self.added_parts.replace(Vec::new());
            return Ok(bytes);
        }
        let mut theme_colors = collect_theme_colors(self, &current, &baseline, &fonts)?;
        theme_colors.extend(fixed_colors);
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
                theme_colors,
            },
        )?;
        let mut added = self.added_parts.take();
        let saved = pptx_parse::write_pptx_with_edits_reusing(&self.package, &deck, &mut added);
        self.added_parts.replace(added);
        saved.map_err(|error| EditError::Write(error.to_string()))
    }
}

pub(crate) type EastAsianFonts = HashMap<String, Vec<Vec<Option<String>>>>;
type LinkColors = HashMap<String, Vec<Vec<LinkTextColor>>>;

#[derive(Default)]
struct RunData {
    fonts: EastAsianFonts,
    colors: LinkColors,
    theme_colors: ThemeColors,
}

impl RunData {
    fn fixes_color(&self, story_id: &str) -> bool {
        self.theme_colors
            .get(story_id)
            .is_some_and(|spans| spans.iter().any(has_fixed))
    }
}

pub(crate) type ThemeColors = HashMap<String, ColorSpans>;

/// The theme colours of the text on slides that will not be kept as they are.
fn collect_theme_colors(
    session: &DeckSession,
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    fonts: &EastAsianFonts,
) -> EditResult<ThemeColors> {
    let baseline: HashMap<_, _> = baseline
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide))
        .collect();
    let txn = session.doc.transact();
    let mut colors = HashMap::new();
    for slide in &current.slides {
        let changed = baseline.get(slide.id.as_str()) != Some(&slide);
        links::visit(&slide.shapes, &mut |_, story| {
            if changed || fonts.contains_key(&story.id) {
                let spans = color_spans(&crate::story::story_ref(&txn, &story.id)?, &txn);
                if spans.iter().flatten().any(|(_, color)| color.is_some()) {
                    colors.insert(story.id.clone(), spans);
                }
            }
            Ok(())
        })?;
    }
    Ok(colors)
}

/// What a deck's text holds beside its snapshot: East Asian fonts, links, and colours fixed
/// where the source follows the theme.
pub(crate) type SessionRunData = (EastAsianFonts, Vec<SlideLinks>, ThemeColors);

pub(crate) fn collect_run_data(
    session: &DeckSession,
    snapshot: &DeckSnapshot,
) -> EditResult<SessionRunData> {
    let txn = session.doc.transact();
    let mut fonts = HashMap::new();
    let mut marks = Vec::new();
    let mut fixed = HashMap::new();
    let themed = theme_links::filled(&txn);
    for slide in &snapshot.slides {
        marks.push(SlideLinks::collect(&txn, slide)?);
        let source =
            crate::deck::source_slide(session.package(), slide.source_part_path.as_deref());
        links::visit(&slide.shapes, &mut |shape, story| {
            let runs = crate::story::story_east_asian_fonts_by_id(&txn, &story.id)?;
            if runs.iter().flatten().any(Option::is_some) {
                fonts.insert(story.id.clone(), runs);
            }
            if themed
                && source
                    .and_then(|source| crate::target::slide_body(source, slide, shape, &story.id))
                    .is_none_or(theme_links::is_themed)
            {
                let spans = color_spans(&crate::story::story_ref(&txn, &story.id)?, &txn);
                if spans.iter().any(has_fixed) {
                    fixed.insert(story.id.clone(), spans);
                }
            }
            Ok(())
        })?;
    }
    Ok((fonts, marks, fixed))
}

fn link_text_colors(
    package: &PptxPackage,
    snapshot: &DeckSnapshot,
    marks: &[SlideLinks],
) -> EditResult<LinkColors> {
    let mut result = HashMap::new();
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
                let colors = color_ranges(links);
                if colors.is_empty() {
                    continue;
                }
                if paragraph.preserved_xml.is_none()
                    && paragraph.source_paragraphs.is_empty()
                    && let Some(source) = source.and_then(|body| {
                        crate::paragraph::source_paragraph(body, id, &paragraph.id)
                    })
                    && source
                        .runs
                        .iter()
                        .flat_map(|r| r.text.bytes())
                        .eq(paragraph.runs.iter().flat_map(|r| r.text.bytes()))
                    && !needs_link_color(source, &colors)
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

fn color_ranges(links: &ParagraphLinks) -> Vec<LinkTextColor> {
    let mut colors: Vec<LinkTextColor> = Vec::new();
    let mut offset = 0;
    for (length, link) in links.spans() {
        let start = offset;
        offset += length;
        let Some(link) = link.as_ref().filter(|link| link.keeps_color()) else {
            continue;
        };
        let (id, action) = link.target();
        if let Some(last) = colors.last_mut()
            && last.range.end == start
            && last.relationship_id.as_deref() == id
            && last.action.as_deref() == action
        {
            last.range.end = offset;
        } else {
            colors.push(LinkTextColor {
                range: start..offset,
                relationship_id: id.map(str::to_owned),
                action: action.map(str::to_owned),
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
    shape.text_stories.iter().any(|story| {
        data.fonts.contains_key(&story.id)
            || data.colors.contains_key(&story.id)
            || data.fixes_color(&story.id)
    }) || shape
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
                            autofit,
                            &context,
                            session,
                            run_data,
                        )?,
                        background: background_write(slide, &base),
                        layout_part_path: changed_layout(slide, &base),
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
                        autofit,
                        &context,
                        session,
                        run_data,
                    )?,
                    background: background_write(slide, &base),
                    layout_part_path: changed_layout(slide, &base),
                }
            }
            None => SlideWrite::Add {
                name: slide.name.clone(),
                layout_part_path: slide.layout_part_path.clone(),
                shapes: slide
                    .shapes
                    .iter()
                    .map(|shape| shape_add(shape, autofit, &context, run_data))
                    .collect::<EditResult<Vec<_>>>()?,
                background: slide.background.clone().map(Box::new),
            },
        };
        slides.push(write);
    }
    Ok(DeckWrite {
        slides,
        comments: comments_write(current, baseline, package, copy_origins),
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

fn comments_write(
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    package: &PptxPackage,
    copy_origins: &HashMap<String, String>,
) -> Option<CommentsWrite> {
    if current.comments == baseline.comments && current.comment_flavor == baseline.comment_flavor {
        return None;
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
    if !current.comments.is_empty()
        && current.comments.len() < baseline.comments.len()
        && current.comment_flavor == baseline.comment_flavor
        && current.comments.iter().eq(baseline_live)
    {
        return None;
    }
    let flavor = current.comment_flavor;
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

    let source: HashMap<_, _> = package
        .comments
        .iter()
        .enumerate()
        .filter(|(_, comment)| comment.flavor == flavor)
        .map(|(index, comment)| (seeded_comment_id(index, &comment.id), comment))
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
    let mut authors: Vec<CommentAuthorWrite> = if live.is_empty() || source.is_empty() {
        Vec::new()
    } else {
        package
            .comment_authors
            .iter()
            .map(|author| CommentAuthorWrite {
                id: author.id.clone(),
                name: author.name.clone(),
                initials: author.initials.clone(),
                last_index: author.last_index.unwrap_or_default(),
                color_index: author.color_index.unwrap_or_default(),
                user_id: author.user_id.clone(),
                provider_id: author.provider_id.clone(),
            })
            .collect()
    };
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
        let mut write = preserved_comment(&mut authors, flavor, comment, &source, &copied_sources);
        for reply in live
            .iter()
            .filter(|reply| reply.parent_id.as_deref() == Some(comment.id.as_str()))
        {
            write.replies.push(preserved_comment(
                &mut authors,
                flavor,
                reply,
                &source,
                &copied_sources,
            ));
        }
        if let Some((_, slide_comments)) = per_slide.get_mut(index) {
            slide_comments.push(write);
        }
    }

    Some(CommentsWrite {
        flavor,
        authors,
        per_slide: per_slide
            .into_iter()
            .enumerate()
            .filter_map(|(index, entry)| {
                let slide_id = &current.slides[index].id;
                let unchanged = flavor == baseline.comment_flavor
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
    })
}

fn preserved_comment(
    authors: &mut Vec<CommentAuthorWrite>,
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
    source: &HashMap<String, &pptx_parse::Comment>,
    copied_sources: &HashMap<String, &pptx_parse::Comment>,
) -> CommentWrite {
    let Some(original) = source.get(&comment.id) else {
        for author in authors.iter_mut() {
            author.last_index = source
                .values()
                .filter(|item| item.author_id == author.id)
                .filter_map(|item| item.id.rsplit_once(':')?.1.parse::<u32>().ok())
                .fold(author.last_index, u32::max);
        }
        let mut write = charge_author(authors, flavor, comment);
        if let Some(original) = copied_sources.get(&comment.id) {
            write.source = Some((original.slide_part_path.clone(), original.id.clone()));
            if !comment.resolved && original.status.as_deref() == Some("resolved") {
                write.status = Some("active".to_owned());
            }
        }
        return write;
    };
    let index = original
        .id
        .rsplit_once(':')
        .and_then(|(_, index)| index.parse().ok())
        .unwrap_or(0);
    let mut write = comment_write(comment, original.author_id.clone(), index);
    write.id = original.id.clone();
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
) -> CommentWrite {
    let slot = match authors
        .iter()
        .position(|known| known.name == comment.author && known.initials == comment.initials)
    {
        Some(slot) => slot,
        None => {
            let slot = authors.len();
            let id = match flavor {
                CommentFlavor::Legacy => authors
                    .iter()
                    .filter_map(|author| author.id.parse::<u32>().ok())
                    .max()
                    .map_or(0, |id| id + 1)
                    .to_string(),
                CommentFlavor::Modern => {
                    derived_guid(&format!("author:{}:{}", comment.author, comment.initials))
                }
            };
            authors.push(CommentAuthorWrite {
                id,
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
    comment_write(comment, authors[slot].id.clone(), authors[slot].last_index)
}

fn comment_write(comment: &CommentSnapshot, author_id: String, index: u32) -> CommentWrite {
    CommentWrite {
        id: derived_guid(&comment.id),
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

fn shape_writes(
    current: &[ShapeSnapshot],
    baseline: &[ShapeSnapshot],
    source: &[ShapeNode],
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
                        autofit,
                        context,
                        session,
                        run_data,
                    )?),
                }
            }
            None => ShapeWrite::Add(Box::new(shape_add(shape, autofit, context, run_data)?)),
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
        if base_story == Some(story) && story_ea_fonts.is_none() && !run_data.fixes_color(&story.id)
        {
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
                run_data.theme_colors.get(&story.id),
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
    theme_colors: Option<&ColorSpans>,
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
        let paragraph_colors = theme_colors.and_then(|colors| colors.get(paragraph_index));
        let fixes_color = paragraph_colors.is_some_and(has_fixed);
        let base = baseline_paragraphs.get(paragraph.id.as_str()).copied();
        if base == Some(paragraph) && source_index.is_some() && !has_ea_fonts && !fixes_color {
            writes.push(ParagraphWrite {
                source_index,
                source_paragraphs: Vec::new(),
                preserved_xml: None,
                rebuild: false,
                properties_changed: false,
                alignment: None,
                level: 0,
                bullet: None,
                runs: Vec::new(),
            });
            continue;
        }
        let properties_changed = match base {
            Some(base) => {
                base.alignment != paragraph.alignment
                    || base.level != paragraph.level
                    || base.bullet_json != paragraph.bullet_json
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
            source_paragraphs: paragraph
                .source_paragraphs
                .iter()
                .map(|source| source.xml.clone())
                .collect(),
            preserved_xml: paragraph.preserved_xml.clone(),
            rebuild: true,
            properties_changed,
            alignment: paragraph.alignment.clone(),
            level: paragraph.level,
            bullet,
            runs: run_writes(paragraph, paragraph_ea_fonts, paragraph_colors),
        });
    }
    Ok(writes)
}

/// A paragraph's runs, split where what stands behind the shown colour changes.
fn run_writes(
    paragraph: &ParagraphSnapshot,
    east_asian_fonts: Option<&[Option<String>]>,
    colors: Option<&ParagraphColors>,
) -> Vec<RunWrite> {
    let mut spans = colors.into_iter().flatten().cloned();
    let mut span = spans.next();
    let mut writes = Vec::with_capacity(paragraph.runs.len());
    for (index, run) in paragraph.runs.iter().enumerate() {
        let east_asian = east_asian_fonts
            .and_then(|fonts| fonts.get(index))
            .and_then(Clone::clone);
        let write = run_write(run, east_asian);
        let mut text = run.text.as_str();
        while let Some((left, color)) = &mut span
            && !text.is_empty()
        {
            let length = text.len().min(*left);
            let mut properties = write.properties.clone();
            match color {
                Some(TextColor::Theme(color)) => properties.color = Some(color.clone()),
                Some(TextColor::Fixed) => {
                    if let Some(color) = &mut properties.color {
                        color.auto = Some(false);
                    }
                }
                None => {}
            }
            writes.push(RunWrite {
                text: text[..length].to_owned(),
                properties,
            });
            text = &text[length..];
            *left -= length;
            if *left == 0 {
                span = spans.next();
            }
        }
        if !text.is_empty() || run.text.is_empty() {
            writes.push(RunWrite {
                text: text.to_owned(),
                ..write
            });
        }
    }
    writes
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
    run_data: &RunData,
) -> EditResult<ShapeAdd> {
    if shape.kind == ShapeKind::Picture {
        return picture_shape_add(shape);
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
                run_data.fonts.get(&story.id).map(Vec::as_slice),
                run_data.theme_colors.get(&story.id),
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
    })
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
        picture: Some(PictureAdd {
            media_bytes,
            content_type: pending.content_type.clone(),
        }),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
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
        crate::deck::seed_with_marks(&doc, &package, &fingerprint, Default::default()).unwrap();
        {
            let mut txn = doc.transact_mut();
            let meta = txn.get_map(crate::META).unwrap();
            meta.insert(&mut txn, "schemaVersion", 2.4);
        }
        doc.transact()
            .encode_state_as_update_v1(&StateVector::default())
    }

    #[test]
    fn a_document_stored_without_theme_colours_gets_them_from_its_source() {
        let color = r#"<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>"#;
        let xml = format!("<a:p><a:r><a:rPr>{color}</a:rPr><a:t>HelloWorld</a:t></a:r></a:p>");
        let shape = support::placeholder(2, "body", &xml, false);
        let bytes = support::deck(&[(&shape, false)], "", "", "", None);
        let stored = stored_2_4(&bytes);
        let session = DeckSession::open_from_update_with_source(&stored, &bytes, 71).unwrap();
        assert_eq!(session.save().unwrap(), bytes);
        let snapshot = session.snapshot().unwrap();
        let story = &snapshot.slides[0].shapes[0].text_stories[0];
        session
            .insert_paragraph_break(&EditCtx::local("user"), &story.id, 5)
            .unwrap();
        let parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
        let slide = parts
            .iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap();
        let xml = std::str::from_utf8(&slide.1).unwrap();
        assert_eq!(xml.matches(color).count(), 2, "{xml}");
        assert!(!xml.contains("srgbClr"), "{xml}");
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
}
