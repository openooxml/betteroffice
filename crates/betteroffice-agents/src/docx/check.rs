use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use betteroffice_docx::{Error, ParagraphTarget, RenderLayout};
use docx_edit::structured::{
    Anchor as ExportAnchor, Block, BlockKind, CachedResult, DocxLayoutMap, DocxStructuredContent,
    FragmentSlice, Inline, InlineKind, MAX_BLOCKS_LIMIT, MAX_BYTES_LIMIT, OccurrenceRegion,
    PageDiagnosticCode, PageExportOptions, ParagraphData, RevisionView, StoryKind, StorySelection,
    TableData,
};
use docx_layout::display_list::{DisplayList, DisplayPage, DocAttrs, Primitive};
use docx_layout::skipped_effects::{
    NATIVE, PrimitiveAt, Region, page_primitives, pictures, skipped_effects,
};
use docx_parse::image::DrawingPlacement;
use serde_json::Value;

use super::{Anchor, DocxAgentDocument};
use crate::check::{
    CheckRequest, CheckResult, Findings, Problem, ProblemKind, Severity, State, attribute, pt, tags,
};
use crate::render::union;
use crate::{DocumentToolError, Rect, Result};

/// A picture is decoded in full at any scale, so a tiny page shows whether it can be drawn.
const SKETCH_SCALE: f32 = 0.05;
/// Word hangs a table's outer cell margins, 0.08 inch, over both edges of the text area.
const CELL_MARGIN_PX: f64 = 7.68;
/// Content the export only names, and that holds no text or link of the document.
const PLAIN: [&str; 4] = ["c:chart", "m:oMath", "m:oMathPara", "v:rect"];
/// Empty paragraphs in a row that count as spacing.
const EMPTY_PARAGRAPHS: usize = 3;

struct Survey {
    content: DocxStructuredContent,
    map: DocxLayoutMap,
    display: Rc<DisplayList>,
}

impl DocxAgentDocument {
    /// Lists what looks wrong on the pages: tables and inline pictures wider than the text area,
    /// headings left alone at the foot of a page, runs of empty paragraphs, links and references to
    /// bookmarks that are gone, pictures and effects that are not drawn, substituted fonts, and,
    /// against an earlier check, a changed page count. A table is named by its first paragraph.
    pub fn check(&self, request: &CheckRequest<Anchor>) -> Result<CheckResult<Anchor>> {
        let mut found = Findings::new(request)?;
        let version = self.document.version().as_str().to_owned();
        self.document
            .with_render_layout(survey, |survey, paint| -> Result<_> {
                let Survey {
                    content,
                    map,
                    display,
                } = &survey;
                if content.truncated || map.truncated {
                    found.incomplete("The document is too large to check to its end.");
                }
                let tree = Tree::new(content);
                let check = Check {
                    selected: tree.selected(request.anchors.as_deref())?,
                    regions: map
                        .occurrences
                        .iter()
                        .map(|occurrence| (occurrence.id.as_str(), &occurrence.region))
                        .collect(),
                    tolerance: request.options.tolerance_px(),
                    tree,
                    map,
                    display,
                };
                check.unread(content, &mut found);
                check.widths(&mut found);
                check.headings(content, &mut found);
                check.empty_paragraphs(content, &mut found);
                self.links(content, &check, &mut found)?;
                check.drawing(&mut found, &|page| Ok(paint(display, page, SKETCH_SCALE)?))?;
                Ok(found.finish(version, Some(map.pages.len() as u32)))
            })
    }

    fn links(
        &self,
        content: &DocxStructuredContent,
        check: &Check<'_>,
        found: &mut Findings<'_, Anchor>,
    ) -> Result<()> {
        let mut targets = Vec::new();
        for story in &content.stories {
            walk(&story.blocks, &mut |node| {
                let Node::Inline(block, inline) = node else {
                    return;
                };
                // The model keeps no relationships of the other parts, so any picture can have one.
                let place = check.tree.blocks.get(block.id.as_str());
                if story.kind != StoryKind::Body
                    && matches!(inline.content, InlineKind::Image { .. })
                    && place.is_none_or(|(_, place)| check.covers(*place))
                {
                    let place = "a header, footer, or note".to_owned();
                    found.skip("links on pictures to bookmarks", place);
                }
                if let Some(link) = &inline.link
                    && let Some(name) = link.href.strip_prefix('#')
                {
                    targets.push((block, ProblemKind::BrokenLink, name));
                }
                if let InlineKind::Field {
                    field_type,
                    instruction,
                    ..
                } = &inline.content
                {
                    // The parser takes a field's name with a backslash too.
                    let code = instruction.trim_start().trim_start_matches('\\');
                    let mut words = field_words(code).into_iter().skip(1).peekable();
                    let (kind, name) = match field_type.as_str() {
                        "REF" | "PAGEREF" | "NOTEREF" => {
                            (ProblemKind::BrokenReference, words.next())
                        }
                        // A name before the switches is another file.
                        "HYPERLINK" if words.peek().is_some_and(|it| it.0 || it.1.is_empty()) => {
                            let mut words = words.skip_while(|it| *it != (true, "l"));
                            (ProblemKind::BrokenLink, words.nth(1))
                        }
                        _ => return,
                    };
                    if let Some((false, name)) = name {
                        targets.push((block, kind, name));
                    }
                }
            });
        }
        // Links in text carry the bookmark themselves; a relationship to one is a picture's.
        for (_, relationship) in &self.document.model().relationships {
            let target = &relationship.target;
            if relationship.relationship_type.ends_with("/hyperlink") && target.starts_with('#') {
                found.skip("links on pictures to bookmarks", target.clone());
            }
        }
        targets.retain(|(_, _, name)| !name.is_empty() && !name.eq_ignore_ascii_case("_top"));
        if targets.is_empty() {
            return Ok(());
        }
        let bookmarks = self.bookmarks()?;
        for (block, kind, name) in targets {
            if !bookmarks.contains(&name.to_lowercase()) {
                let detail = match kind {
                    ProblemKind::BrokenLink => {
                        format!("the link leads to the missing bookmark {name}")
                    }
                    _ => format!("the field refers to the missing bookmark {name}"),
                };
                check.report(found, block, Problem::new(kind, Severity::Warning, detail));
            }
        }
        Ok(())
    }

    /// The names of all bookmarks, in lower case: Word does not tell them apart by case.
    fn bookmarks(&self) -> Result<HashSet<String>> {
        let model = self.document.model();
        let mut names = HashSet::new();
        for part in [
            serde_json::to_value(&model.body),
            serde_json::to_value(&model.headers),
            serde_json::to_value(&model.footers),
            serde_json::to_value(&model.footnotes),
            serde_json::to_value(&model.endnotes),
        ] {
            let mut pending = vec![part.map_err(DocumentToolError::engine)?];
            while let Some(value) = pending.pop() {
                match value {
                    Value::Array(values) => pending.extend(values),
                    Value::Object(fields) => {
                        if fields.get("type").and_then(Value::as_str) == Some("bookmarkStart")
                            && let Some(name) = fields.get("name").and_then(Value::as_str)
                        {
                            names.insert(name.to_lowercase());
                        }
                        for (field, value) in fields {
                            match value {
                                // Markup that the model keeps as it is.
                                Value::String(xml) if field == "xml" || field.ends_with("Xml") => {
                                    let marks = tags(&xml, "bookmarkStart");
                                    let marks = marks.filter_map(|tag| attribute(tag, "name"));
                                    names.extend(marks.map(str::to_lowercase));
                                }
                                value => pending.push(value),
                            }
                        }
                    }
                    _ => {}
                }
            }
        }
        Ok(names)
    }
}

/// The words of a field's code; a switch is told from text and has no backslash.
fn field_words(code: &str) -> Vec<(bool, &str)> {
    let mut words = Vec::new();
    let mut rest = code.trim_start();
    while !rest.is_empty() {
        let (switch, word, after) = if let Some(rest) = rest.strip_prefix('\\') {
            let end = rest.chars().next().map_or(0, char::len_utf8);
            (true, &rest[..end], &rest[end..])
        } else if let Some(rest) = rest.strip_prefix('"') {
            let (word, after) = rest.split_once('"').unwrap_or((rest, ""));
            (false, word, after)
        } else {
            let end = rest.find(|c: char| c.is_whitespace() || matches!(c, '\\' | '"'));
            let (word, after) = rest.split_at(end.unwrap_or(rest.len()));
            (false, word, after)
        };
        words.push((switch, word));
        rest = after.trim_start();
    }
    words
}

fn survey(layout: &RenderLayout<'_>) -> Result<Option<Survey>> {
    let options = PageExportOptions {
        stories: Some(vec![
            StorySelection::Body,
            StorySelection::Headers,
            StorySelection::Footers,
            StorySelection::Footnotes,
            StorySelection::Endnotes,
        ]),
        include_geometry: Some(true),
        max_blocks: Some(MAX_BLOCKS_LIMIT),
        max_bytes: Some(MAX_BYTES_LIMIT),
        max_layout_bytes: Some(MAX_BYTES_LIMIT),
        ..PageExportOptions::new(RevisionView::Markup)
    };
    let export = layout
        .engine
        .export_structured_with_pages(&options)
        .map_err(|refusal| Error::Export(refusal.failure))?
        .content;
    Ok(layout.display(&|_| true).map(|display| Survey {
        content: export.structured,
        map: export.layout,
        display,
    }))
}

enum Node<'a> {
    Paragraph(&'a Block, &'a ParagraphData),
    Table(&'a Block, &'a TableData),
    /// A block the export only names, such as a paragraph with a tracked mark.
    Unread(&'a Block),
    Inline(&'a Block, &'a Inline),
}

fn walk<'a>(blocks: &'a [Block], visit: &mut dyn FnMut(Node<'a>)) {
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { paragraph }
            | BlockKind::Heading { paragraph, .. }
            | BlockKind::ListItem { paragraph, .. } => {
                visit(Node::Paragraph(block, paragraph));
                walk_inlines(block, &paragraph.inlines, visit);
            }
            BlockKind::Table { table } => {
                visit(Node::Table(block, table));
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    walk(&cell.blocks, visit);
                }
            }
            BlockKind::ContentControl { blocks, .. } => walk(blocks, visit),
            BlockKind::Unsupported { .. } => visit(Node::Unread(block)),
            _ => {}
        }
    }
}

fn walk_inlines<'a>(block: &'a Block, inlines: &'a [Inline], visit: &mut dyn FnMut(Node<'a>)) {
    for inline in inlines {
        visit(Node::Inline(block, inline));
        match &inline.content {
            InlineKind::ContentControl { inlines, .. } => walk_inlines(block, inlines, visit),
            InlineKind::Field { cached_result, .. } => match cached_result {
                CachedResult::Inline { inlines } => walk_inlines(block, inlines, visit),
                CachedResult::Blocks { blocks } => walk(blocks, visit),
                CachedResult::Missing => {}
            },
            _ => {}
        }
    }
}

/// The export by its ids. A place is a block at the top of its story.
struct Tree<'a> {
    states: Vec<State>,
    places: HashMap<(&'a str, &'a str), usize>,
    /// The paragraph that names each block, and the block's place.
    blocks: HashMap<&'a str, (&'a Block, usize)>,
    unread: Vec<(&'a Block, usize)>,
    /// Inline content the export only names, by its block.
    unnamed: Vec<(&'a Block, usize)>,
    inlines: HashMap<&'a str, &'a Inline>,
    /// Tables inside other tables.
    nested: HashSet<&'a str>,
}

impl<'a> Tree<'a> {
    fn new(content: &'a DocxStructuredContent) -> Self {
        let mut tree = Self {
            states: Vec::new(),
            places: HashMap::new(),
            blocks: HashMap::new(),
            unread: Vec::new(),
            unnamed: Vec::new(),
            inlines: HashMap::new(),
            nested: HashSet::new(),
        };
        for block in content.stories.iter().flat_map(|story| &story.blocks) {
            let place = tree.states.len();
            let mut state = State::new();
            let mut tables = Vec::new();
            walk(std::slice::from_ref(block), &mut |node| match node {
                Node::Paragraph(block, _) | Node::Unread(block) => {
                    if let ExportAnchor::Paragraph { story, para_id } = &block.anchor {
                        tree.places.entry((story, para_id)).or_insert(place);
                        for table in tables.drain(..) {
                            tree.blocks.insert(table, (block, place));
                        }
                    }
                    tree.blocks.insert(&block.id, (block, place));
                    state.add(&block.anchor);
                    match node {
                        Node::Paragraph(_, paragraph) => state.add(&paragraph.style_id),
                        _ => tree.unread.push((block, place)),
                    }
                }
                Node::Table(block, table) => {
                    tables.push(block.id.as_str());
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        walk(&cell.blocks, &mut |node| {
                            if let Node::Table(block, _) = node {
                                tree.nested.insert(&block.id);
                            }
                        });
                    }
                }
                Node::Inline(block, inline) => {
                    if let InlineKind::Unsupported { element, .. } = &inline.content
                        && !PLAIN.contains(&element.as_str())
                    {
                        tree.unnamed.push((block, place));
                    }
                    tree.inlines.insert(&inline.id, inline);
                    state.add(&(&inline.marks, &inline.link));
                    match &inline.content {
                        InlineKind::ContentControl { .. } => {}
                        InlineKind::Field { instruction, .. } => state.add(instruction),
                        content => state.add(content),
                    }
                }
            });
            for table in tables {
                tree.blocks.insert(table, (block, place));
            }
            tree.states.push(state);
        }
        tree
    }

    fn selected(&self, anchors: Option<&[Anchor]>) -> Result<Option<HashSet<usize>>> {
        let Some(anchors) = anchors else {
            return Ok(None);
        };
        let place = |story: &str, para_id: &str| {
            self.places.get(&(story, para_id)).copied().ok_or_else(|| {
                DocumentToolError::new(
                    "UNKNOWN_REF",
                    format!("paragraph {para_id} does not exist in story {story}"),
                )
            })
        };
        let mut selected = HashSet::new();
        for anchor in anchors {
            match anchor {
                Anchor::Paragraph(target) => {
                    selected.insert(place(&target.story, &target.para_id)?);
                }
                Anchor::Range(range) => {
                    let start = place(&range.story, &range.start.para_id)?;
                    selected.extend(start..=place(&range.story, &range.end.para_id)?);
                }
            }
        }
        Ok(Some(selected))
    }
}

struct Check<'a> {
    tree: Tree<'a>,
    map: &'a DocxLayoutMap,
    display: &'a DisplayList,
    regions: HashMap<&'a str, &'a OccurrenceRegion>,
    selected: Option<HashSet<usize>>,
    tolerance: f64,
}

impl<'a> Check<'a> {
    fn covers(&self, place: usize) -> bool {
        self.selected
            .as_ref()
            .is_none_or(|selected| selected.contains(&place))
    }

    fn report(&self, found: &mut Findings<'_, Anchor>, block: &Block, problem: Problem<Anchor>) {
        let Some(&(paragraph, place)) = self.tree.blocks.get(block.id.as_str()) else {
            return;
        };
        if !self.covers(place) {
            return;
        }
        let problem = match &paragraph.anchor {
            ExportAnchor::Paragraph { story, para_id } => {
                let anchor = Anchor::Paragraph(ParagraphTarget {
                    story: story.clone(),
                    para_id: para_id.clone(),
                });
                problem.at(para_id.as_str(), anchor)
            }
            _ => problem,
        };
        found.push(problem, self.tree.states[place]);
    }

    /// Says what the export, the pages, and the painter keep to themselves.
    fn unread(&self, content: &DocxStructuredContent, found: &mut Findings<'_, Anchor>) {
        let name = |anchor: Option<&ExportAnchor>| match anchor {
            Some(ExportAnchor::Paragraph { story, para_id }) => {
                format!("paragraph {para_id} in {story}")
            }
            Some(ExportAnchor::Range(range)) => {
                format!("paragraph {} in {}", range.start.para_id, range.story)
            }
            _ => "a block without an id".to_owned(),
        };
        let covered = |(_, place): &&(&Block, usize)| self.covers(*place);
        let mut unread = self.tree.unread.iter().filter(covered);
        if let Some((first, _)) = unread.next() {
            found.incomplete(format!(
                "Not checked: blocks with tracked changes or unknown content ({}, the first is {}).",
                unread.count() + 1,
                name(Some(&first.anchor))
            ));
        }
        for (block, _) in self.tree.unnamed.iter().filter(covered) {
            let place = name(Some(&block.anchor));
            found.skip("text boxes, shapes, and embedded objects", place);
        }
        for diagnostic in &content.diagnostics {
            if diagnostic.message.contains("only its image preview") {
                let place = name(diagnostic.anchor.as_ref());
                found.skip("what embedded objects hold besides their picture", place);
            }
        }
        for diagnostic in &self.map.diagnostics {
            let lost = matches!(
                diagnostic.code,
                PageDiagnosticCode::UnmappedContent
                    | PageDiagnosticCode::UnsupportedNoteLayout
                    | PageDiagnosticCode::NotLaidOut
            );
            // Without a page, content that no page shows, such as hidden text.
            if let Some(page) = diagnostic.page_index {
                let page = format!("page {}", page + 1);
                if lost {
                    found.skip("content without a known place", page);
                } else if diagnostic.code == PageDiagnosticCode::ClippedContent {
                    found.skip("lines that their table cell cuts through", page);
                }
            }
        }
    }

    fn widths(&self, found: &mut Findings<'_, Anchor>) {
        for fragment in &self.map.fragments {
            let Some((block, place)) = self.tree.blocks.get(fragment.block_id.as_str()) else {
                continue;
            };
            if !self.covers(*place) {
                continue;
            }
            let page_name = || format!("page {}", fragment.page_index + 1);
            let (kind, severity, name, hang) = match &fragment.slice {
                FragmentSlice::Table { .. } => (
                    ProblemKind::TableWiderThanPage,
                    Severity::Error,
                    "table",
                    CELL_MARGIN_PX,
                ),
                FragmentSlice::Atom { .. } => match self.picture(fragment.node_id.as_str()) {
                    Some(true) => (
                        ProblemKind::ImageWiderThanPage,
                        Severity::Warning,
                        "picture",
                        0.0,
                    ),
                    Some(false) => {
                        found.skip(
                            "the width of floating pictures and of those in fields and controls",
                            page_name(),
                        );
                        continue;
                    }
                    None => continue,
                },
                _ => continue,
            };
            let page = self.display.pages.get(fragment.page_index as usize);
            let rects = fragment.geometry.as_ref().map(|geometry| &geometry.rects);
            let (Some(area), Some(rects)) = (
                page.and_then(text_area),
                rects.filter(|rects| !rects.is_empty()),
            ) else {
                found.skip(
                    "the width of tables and pictures without a known place",
                    page_name(),
                );
                continue;
            };
            let rects: Vec<_> = rects
                .iter()
                .map(|rect| Rect {
                    x: rect.x,
                    y: rect.y,
                    width: rect.width,
                    height: rect.height,
                })
                .collect();
            let bounds = union(&rects);
            let past = bounds.x + bounds.width - (area.x + area.width);
            if bounds.width <= area.width + 2.0 * hang + self.tolerance
                && past <= hang + self.tolerance
            {
                // Only a table at the top of the body has a frame; of others the text is known.
                let region = self.regions.get(fragment.occurrence_id.as_str());
                if name == "table"
                    && (!matches!(region, Some(OccurrenceRegion::Body))
                        || self.tree.nested.contains(fragment.block_id.as_str()))
                {
                    found.skip(
                        "the width of tables in headers, footers, notes, and other tables",
                        page_name(),
                    );
                }
                continue;
            }
            let detail = if bounds.width > area.width {
                format!(
                    "{name} is {} wide, the text area is {}",
                    pt(bounds.width),
                    pt(area.width)
                )
            } else {
                format!("{name} reaches {} past the text area", pt(past))
            };
            let problem = Problem::new(kind, severity, detail)
                .page(fragment.page_index + 1)
                .bounds(bounds);
            self.report(found, block, problem);
        }
    }

    /// Whether the picture an inline holds stands in the line itself; `None` without a picture.
    fn picture(&self, inline: &str) -> Option<bool> {
        match &self.tree.inlines.get(inline)?.content {
            InlineKind::Image { drawing, .. } => Some(
                drawing
                    .as_ref()
                    .is_none_or(|it| it.placement == DrawingPlacement::Inline),
            ),
            InlineKind::ContentControl { inlines, .. }
            | InlineKind::Field {
                cached_result: CachedResult::Inline { inlines },
                ..
            } => inlines
                .iter()
                .any(|inline| self.picture(&inline.id).is_some())
                .then_some(false),
            _ => None,
        }
    }

    fn headings(&self, content: &DocxStructuredContent, found: &mut Findings<'_, Anchor>) {
        let mut pages = HashMap::<&str, (u32, u32)>::new();
        for fragment in &self.map.fragments {
            if matches!(
                self.regions.get(fragment.occurrence_id.as_str()),
                Some(OccurrenceRegion::Body)
            ) {
                let page = fragment.page_index;
                pages
                    .entry(fragment.block_id.as_str())
                    .and_modify(|(first, last)| {
                        *first = page.min(*first);
                        *last = page.max(*last);
                    })
                    .or_insert((page, page));
            }
        }
        let mut body = body(content);
        body.retain(|block| !is_empty(block));
        let mut text = HashSet::new();
        for block in &body {
            if !is_heading(block)
                && let Some((first, last)) = pages.get(block.id.as_str())
            {
                text.extend(*first..=*last);
            }
        }
        for pair in body.windows(2) {
            let (heading, next) = (pair[0], pair[1]);
            // A page that holds headings only is a title page.
            if is_heading(heading)
                && let Some((_, page)) = pages.get(heading.id.as_str())
                && let Some((after, _)) = pages.get(next.id.as_str())
                && after > page
                && text.contains(page)
            {
                let problem = Problem::new(
                    ProblemKind::HeadingAtPageBottom,
                    Severity::Info,
                    "the text under this heading starts on a later page",
                );
                self.report(found, heading, problem.page(page + 1));
            }
        }
    }

    fn empty_paragraphs(&self, content: &DocxStructuredContent, found: &mut Findings<'_, Anchor>) {
        let body = body(content);
        for run in body.chunk_by(|left, right| is_empty(left) && is_empty(right)) {
            if run.len() >= EMPTY_PARAGRAPHS && is_empty(run[0]) {
                let problem = Problem::new(
                    ProblemKind::EmptyParagraphRun,
                    Severity::Info,
                    format!("{} empty paragraphs in a row", run.len()),
                );
                self.report(found, run[0], problem);
            }
        }
    }

    /// Pictures, effects, and fonts, as the painter reports them.
    fn drawing(
        &self,
        found: &mut Findings<'_, Anchor>,
        paint: &dyn Fn(usize) -> Result<betteroffice_docx::RenderedPage>,
    ) -> Result<()> {
        let wanted: Option<HashSet<_>> = self.selected.as_ref().map(|_| {
            let shown = self.map.fragments.iter().filter(|fragment| {
                let block = self.tree.blocks.get(fragment.block_id.as_str());
                block.is_some_and(|(_, place)| self.covers(*place))
            });
            shown.map(|fragment| fragment.page_index as usize).collect()
        });
        let mut fonts = None;
        let mut unpainted = false;
        for (index, page) in self.display.pages.iter().enumerate() {
            if wanted.as_ref().is_some_and(|pages| !pages.contains(&index)) {
                continue;
            }
            let place = || format!("page {}", index + 1);
            let mut missing = Vec::new();
            let sketch = (fonts.is_none() || !pictures(page).is_empty()).then(|| paint(index));
            if let Some(Err(error)) = &sketch {
                if !unpainted {
                    found.incomplete(format!("Page {} cannot be painted: {error}", index + 1));
                }
                unpainted = true;
                found.skip(
                    "the pictures and fonts of pages that cannot be painted",
                    place(),
                );
            }
            if let Some(Ok(sketch)) = sketch {
                fonts.get_or_insert(sketch.substitutions);
                for picture in sketch.skipped_pictures {
                    missing.push(picture.at);
                    let detail = format!(
                        "picture {} was not drawn: {}",
                        picture.id,
                        picture.reason.as_str()
                    );
                    let problem =
                        Problem::new(ProblemKind::PictureNotDrawn, Severity::Error, detail)
                            .page(index as u32 + 1);
                    match self.paragraph_at(index, page, picture.at) {
                        Some(block) => self.report(found, block, problem),
                        None if self.selected.is_none() => found.push(problem, State::new()),
                        None => found.skip(
                            "whether pictures without a known paragraph are drawn",
                            place(),
                        ),
                    }
                }
            }
            let effects = skipped_effects(page, &missing, &NATIVE);
            if self.selected.is_some() {
                if !effects.is_empty() {
                    found.skip("which blocks have the effects that are not drawn", place());
                }
            } else {
                for effect in effects {
                    let name = effect.name();
                    let kind = ProblemKind::EffectNotDrawn { name: name.into() };
                    let detail = format!("the effect {name} is not drawn");
                    found.push(
                        Problem::new(kind, Severity::Info, detail).page(index as u32 + 1),
                        State::new(),
                    );
                }
            }
        }
        for font in fonts.into_iter().flatten() {
            found.font(&font.requested, &font.used, None);
        }
        Ok(())
    }

    fn paragraph_at(&self, index: usize, page: &DisplayPage, at: PrimitiveAt) -> Option<&'a Block> {
        let (_, primitive) = page_primitives(page).find(|(position, _)| *position == at)?;
        let para_id = attrs(primitive).para_id.as_deref()?;
        self.map
            .fragments
            .iter()
            .filter(|fragment| fragment.page_index as usize == index)
            .find_map(|fragment| {
                let region = self.regions.get(fragment.occurrence_id.as_str())?;
                let same = matches!(
                    (at.region, region),
                    (Region::Body, OccurrenceRegion::Body)
                        | (Region::Header, OccurrenceRegion::Header { .. })
                        | (Region::Footer, OccurrenceRegion::Footer { .. })
                        | (
                            Region::Note(_),
                            OccurrenceRegion::Footnote { .. } | OccurrenceRegion::Endnote { .. }
                        )
                );
                let (block, _) = self.tree.blocks.get(fragment.block_id.as_str())?;
                match &block.anchor {
                    ExportAnchor::Paragraph { para_id: id, .. } if same && id == para_id => {
                        Some(*block)
                    }
                    _ => None,
                }
            })
    }
}

fn is_empty(block: &Block) -> bool {
    matches!(&block.content, BlockKind::Paragraph { paragraph } if paragraph.inlines.is_empty())
}

fn is_heading(block: &Block) -> bool {
    matches!(
        &block.content,
        BlockKind::Heading { .. }
            | BlockKind::ListItem {
                heading: Some(_),
                ..
            }
    )
}

/// The body's blocks in order, those in content controls included.
fn body(content: &DocxStructuredContent) -> Vec<&Block> {
    fn add<'a>(blocks: &'a [Block], out: &mut Vec<&'a Block>) {
        for block in blocks {
            match &block.content {
                BlockKind::ContentControl { blocks, .. } => add(blocks, out),
                _ => out.push(block),
            }
        }
    }
    let mut out = Vec::new();
    for story in &content.stories {
        if story.kind == StoryKind::Body {
            add(&story.blocks, &mut out);
        }
    }
    out
}

fn text_area(page: &DisplayPage) -> Option<Rect> {
    let bounds = page.content_bounds.as_ref()?;
    Some(Rect {
        x: bounds.x.as_f64()?,
        y: bounds.y.as_f64()?,
        width: bounds.width.as_f64()?,
        height: bounds.height.as_f64()?,
    })
}

fn attrs(primitive: &Primitive) -> &DocAttrs {
    match primitive {
        Primitive::Text(text) => &text.attrs,
        Primitive::GlyphRun(run) => &run.attrs,
        Primitive::Rect(rect) => &rect.attrs,
        Primitive::Line(line) => &line.attrs,
        Primitive::Image(image) => &image.attrs,
        Primitive::Shape(shape) => &shape.attrs,
        Primitive::Decoration(decoration) => &decoration.attrs,
    }
}
