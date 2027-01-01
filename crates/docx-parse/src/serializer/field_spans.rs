use std::collections::{BTreeSet, HashMap, HashSet};

use crate::block::{BlockContent, is_bookmark_block, story_block_elements, table_part_elements};
use crate::inline::{ComplexField, InlineNode, Run, RunContent, parse_run};
use crate::notes::{Note, parse_note_type};
use crate::paragraph::{Paragraph, ParagraphContent, TrackedInline, parse_tracked_change_info};
use crate::paragraph_identity::parse_paragraph_id;
use crate::paragraph_patch::{DonorV1, ParagraphPatchV1};
use crate::table::Table;
use crate::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};

use super::paragraph::{Within, written_link_children};
use super::paragraph_ids::S13SplicedPart;

#[derive(Clone, Debug, Default)]
pub(super) struct FieldSpans {
    pub(super) paragraphs: HashMap<usize, FieldParagraph>,
    pub(super) replay: HashMap<usize, String>,
    /// Whether the part is written whole, with the field codes that span paragraphs replayed.
    pub(super) whole: bool,
    pub(super) carried: BTreeSet<u32>,
    pub(super) paired: BTreeSet<u32>,
    pub(super) moved: BTreeSet<u32>,
}

#[derive(Clone, Debug, Default)]
pub(super) struct FieldParagraph {
    pub(super) opening: Option<usize>,
    pub(super) closing: Option<Vec<ParagraphContent>>,
}

/// A paragraph joined with the one behind it that closes a section is written there: here it
/// stands for that one, which is the one that went.
#[derive(Default)]
struct SourceEdits<'a> {
    removed: HashSet<u32>,
    patches: HashMap<u32, &'a ParagraphPatchV1>,
    joined: HashMap<u32, u32>,
}

impl<'a> SourceEdits<'a> {
    fn new(part: Option<&'a S13SplicedPart>) -> Self {
        part.map_or_else(Self::default, |part| {
            let patches = part.paragraph_patches.iter();
            let joined: HashMap<u32, u32> = super::splice::fronts(part)
                .into_iter()
                .map(|(joined, front)| (front, joined))
                .collect();
            let gone = part.removed.iter().copied();
            Self {
                removed: gone
                    .filter(|ordinal| !joined.contains_key(ordinal))
                    .chain(joined.values().copied())
                    .collect(),
                patches: patches
                    .map(|patch| (patch.front.unwrap_or(patch.ordinal), patch))
                    .collect(),
                joined,
            }
        })
    }
}

pub(super) fn paragraph_key(paragraph: &Paragraph) -> usize {
    std::ptr::from_ref(paragraph) as usize
}

pub(super) fn spans_paragraphs(field: &ComplexField) -> bool {
    [
        field.structured_code.as_ref(),
        field.structured_result.as_ref(),
    ]
    .into_iter()
    .flatten()
    .any(|part| part.spans_paragraphs())
}

fn story_has_span(model: &[BlockContent]) -> bool {
    model.iter().any(|block| match block {
        BlockContent::Paragraph(paragraph) => paragraph.content.iter().any(|child| {
            matches!(child, ParagraphContent::Inline(InlineNode::ComplexField(field))
                if spans_paragraphs(field))
        }),
        BlockContent::BlockSdt(sdt) => story_has_span(&sdt.content),
        BlockContent::Table(table) => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .any(|cell| story_has_span(&cell.content)),
        BlockContent::RawXml(_) => false,
    })
}

struct Opening {
    block: usize,
    instruction: String,
    direct: bool,
    separated: bool,
}

type ProjectedOpening<'a> = (&'a XmlElement, &'a Paragraph, usize);

#[derive(Clone, Copy)]
enum StoryBoundary {
    Body,
    Independent,
}

struct Closing<'a> {
    run: &'a XmlElement,
    revision: Option<&'a XmlElement>,
    revision_offset: usize,
    offset: usize,
}

impl Closing<'_> {
    fn separate_run(&self) -> bool {
        self.run
            .child_elements()
            .all(|child| matches!(child.name.as_str(), "w:rPr" | "w:fldChar"))
    }

    fn separate_revision(&self) -> bool {
        self.revision
            .is_none_or(|revision| revision.child_elements().count() == 1)
    }

    fn standalone(&self) -> bool {
        self.separate_run() && self.separate_revision()
    }

    fn alone_in(&self, paragraph: &XmlElement) -> bool {
        let mut children = paragraph
            .child_elements()
            .filter(|child| child.name != "w:pPr");
        self.standalone()
            && children
                .next()
                .is_some_and(|child| std::ptr::eq(child, self.revision.unwrap_or(self.run)))
            && children.next().is_none()
    }

    fn marker(&self) -> ParagraphContent {
        let mut run = parse_run(self.run, None, None, None).run;
        run.content.retain(is_end);
        let run = InlineNode::Run(run);
        match self.revision {
            None => ParagraphContent::Inline(run),
            Some(revision) => ParagraphContent::Tracked(TrackedInline {
                node_type: match revision.name.as_str() {
                    "w:ins" => "insertion",
                    "w:del" => "deletion",
                    "w:moveFrom" => "moveFrom",
                    _ => "moveTo",
                }
                .to_owned(),
                info: parse_tracked_change_info(revision),
                content: vec![run],
            }),
        }
    }
}

fn is_end(content: &RunContent) -> bool {
    matches!(content, RunContent::FieldChar { char_type, .. } if char_type == "end")
}

fn has_end(paragraph: &Paragraph) -> bool {
    fn run_has_end(node: &InlineNode) -> bool {
        matches!(node, InlineNode::Run(run) if run.content.iter().any(is_end))
    }
    paragraph.content.iter().any(|child| match child {
        ParagraphContent::Inline(node) => run_has_end(node),
        ParagraphContent::Tracked(change) => change.content.iter().any(run_has_end),
        _ => false,
    })
}

#[derive(Default)]
struct SourceParagraph<'a> {
    text: String,
    openings: Vec<Opening>,
    closings: Vec<Option<Closing<'a>>>,
}

impl<'a> SourceParagraph<'a> {
    fn read(block: usize, paragraph: &'a XmlElement) -> Self {
        let mut source = Self::default();
        for child in paragraph.child_elements() {
            match child.name.as_str() {
                "w:r" => source.run(block, child, None, 0),
                "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo" => {
                    let offset = source.text.len();
                    for item in child.child_elements() {
                        if item.name == "w:r" {
                            source.run(block, item, Some(child), offset);
                        } else {
                            source.nested(item);
                        }
                    }
                }
                _ => source.nested(child),
            }
        }
        source
    }

    fn run(
        &mut self,
        block: usize,
        run: &'a XmlElement,
        revision: Option<&'a XmlElement>,
        revision_offset: usize,
    ) {
        let own_run = run
            .child_elements()
            .filter(|child| child.name != "w:rPr")
            .nth(1)
            .is_none();
        if !own_run
            && run
                .child_elements()
                .filter(|item| item.name == "w:fldChar")
                .count()
                > 1
        {
            self.openings.clear();
            self.closings.push(None);
            return;
        }
        for item in run.child_elements() {
            match item.name.as_str() {
                "w:fldChar" => match item.attribute(Some("w"), "fldCharType") {
                    Some("begin") => self.openings.push(Opening {
                        block,
                        instruction: String::new(),
                        direct: revision.is_none() && own_run,
                        separated: false,
                    }),
                    Some("separate") => {
                        if let Some(opening) = self.openings.last_mut() {
                            opening.separated = revision.is_none() && own_run;
                        } else {
                            self.closings.push(None);
                        }
                    }
                    Some("end") if self.openings.pop().is_none() => {
                        self.closings.push(Some(Closing {
                            run,
                            revision,
                            revision_offset,
                            offset: self.text.len(),
                        }));
                    }
                    _ => {}
                },
                "w:instrText" => {
                    if let Some(opening) = self.openings.last_mut() {
                        opening.instruction.push_str(&item.text_content());
                    }
                }
                _ => self.nested(item),
            }
        }
    }

    fn nested(&mut self, node: &XmlElement) {
        match node.name.as_str() {
            "w:p" | "w:pPr" | "w:rPr" => {}
            "w:t" | "w:delText" => self.text.push_str(&node.text_content()),
            "w:tab" => self.text.push('\t'),
            _ => {
                for child in node.child_elements() {
                    self.nested(child);
                }
            }
        }
    }
}

fn append_run_text(run: &Run, text: &mut String) {
    for item in &run.content {
        match item {
            RunContent::Text { text: value, .. } => text.push_str(value),
            RunContent::Tab => text.push('\t'),
            _ => {}
        }
    }
}

fn append_text(node: &InlineNode, text: &mut String) {
    match node {
        InlineNode::Run(run) => append_run_text(run, text),
        InlineNode::Hyperlink(link) => {
            for child in written_link_children(link, Within::default()) {
                if let InlineNode::SimpleField(field) = child {
                    for run in &field.content {
                        append_run_text(run, text);
                    }
                } else {
                    append_text(child, text);
                }
            }
        }
        InlineNode::ComplexField(field) => {
            if let Some(nodes) = field
                .structured_result
                .as_ref()
                .and_then(|part| part.inline.as_ref())
            {
                for child in nodes {
                    append_text(child, text);
                }
            }
        }
        _ => {}
    }
}

fn append_content_text(content: &ParagraphContent, text: &mut String) {
    match content {
        ParagraphContent::Inline(node) => append_text(node, text),
        ParagraphContent::Tracked(change) => {
            for node in &change.content {
                append_text(node, text);
            }
        }
        _ => {}
    }
}

fn visible_text(paragraph: &Paragraph) -> String {
    let mut text = String::new();
    for child in &paragraph.content {
        append_content_text(child, &mut text);
    }
    text
}

fn unique<K: std::hash::Hash + Eq>(
    keys: impl Iterator<Item = Option<K>>,
) -> HashMap<K, Option<usize>> {
    let mut indices = HashMap::new();
    for (index, key) in keys
        .enumerate()
        .filter_map(|(index, key)| Some((index, key?)))
    {
        indices
            .entry(key)
            .and_modify(|entry| *entry = None)
            .or_insert(Some(index));
    }
    indices
}

fn single_anchor<'a>(mut anchors: impl Iterator<Item = &'a str>) -> Option<&'a str> {
    let anchor = anchors.next()?;
    (anchors.next().is_none() && !anchor.is_empty()).then_some(anchor)
}

fn live_anchor(paragraph: &Paragraph) -> Option<&str> {
    fn anchor(node: &InlineNode) -> Option<&str> {
        match node {
            InlineNode::Hyperlink(link) => link.anchor.as_deref(),
            _ => None,
        }
    }
    single_anchor(paragraph.content.iter().filter_map(|child| match child {
        ParagraphContent::Inline(InlineNode::ComplexField(field)) if spans_paragraphs(field) => {
            let nodes = field.structured_result.as_ref()?.inline.as_deref()?;
            single_anchor(nodes.iter().filter_map(anchor))
        }
        ParagraphContent::Inline(node) => anchor(node),
        _ => None,
    }))
}

fn project_paragraph_identities<'a>(
    source: impl Iterator<Item = &'a XmlElement> + Clone,
    model: impl Iterator<Item = Option<&'a Paragraph>> + Clone,
    edits: &SourceEdits<'_>,
) -> Vec<Option<usize>> {
    let ordinals = unique(model.clone().map(|paragraph| paragraph?.source_ordinal));
    let ids = unique(model.map(|paragraph| parse_paragraph_id(paragraph?.para_id.as_deref()?)));
    let source_ids = unique(source.clone().map(source_id));
    source
        .enumerate()
        .map(|(index, element)| {
            let ordinal = element.paragraph_ordinal?;
            if edits.removed.contains(&ordinal) {
                return None;
            }
            let ordinal = edits.joined.get(&ordinal).copied().unwrap_or(ordinal);
            ordinals.get(&ordinal).copied().flatten().or_else(|| {
                let id = source_id(element)?;
                if source_ids.get(&id) == Some(&Some(index)) {
                    ids.get(&id).copied().flatten()
                } else {
                    None
                }
            })
        })
        .collect()
}

fn project_paragraphs(
    source: &[(Vec<u32>, &XmlElement)],
    model: &[BlockContent],
    paragraphs: &[Option<SourceParagraph<'_>>],
    edits: &SourceEdits<'_>,
) -> Vec<Option<usize>> {
    let mut matches = project_paragraph_identities(
        source.iter().map(|(_, element)| *element),
        model.iter().map(paragraph),
        edits,
    );
    let controls = unique(model.iter().map(|block| match block {
        BlockContent::BlockSdt(sdt) => sdt.properties.id.map(f64::to_bits),
        _ => None,
    }));
    let source_controls = unique(source.iter().map(|(_, element)| control_id(element)));
    for (id, index) in source_controls {
        if let Some(index) = index {
            matches[index] = controls.get(&id).copied().flatten();
        }
    }
    let is_removed = |index: usize| {
        source[index]
            .1
            .paragraph_ordinal
            .is_some_and(|ordinal| edits.removed.contains(&ordinal))
    };
    let mut used: HashSet<_> = matches.iter().flatten().copied().collect();
    if source.len() != model.len() {
        let source_anchors = unique(source.iter().map(|(_, element)| {
            element.paragraph_ordinal?;
            single_anchor(
                element
                    .children_named("w", "hyperlink")
                    .filter_map(|link| link.attribute(Some("w"), "anchor")),
            )
        }));
        let live_anchors = unique(model.iter().map(|block| live_anchor(paragraph(block)?)));
        let source_text = unique(
            paragraphs
                .iter()
                .map(|p| p.as_ref().map(|p| &p.text).filter(|text| !text.is_empty())),
        );
        let texts: Vec<_> = model
            .iter()
            .map(|block| paragraph(block).map(visible_text))
            .collect();
        let live_text = unique(texts.iter().map(Option::as_ref));
        let anchors = source_anchors.into_iter().filter_map(|(anchor, index)| {
            let live = live_anchors.get(anchor).copied().flatten()?;
            Some((index?, live))
        });
        let texts = source_text
            .into_iter()
            .filter_map(|(text, index)| Some((index?, live_text.get(text).copied().flatten()?)));
        for (index, live) in anchors.chain(texts) {
            if matches[index].is_none() && !is_removed(index) && used.insert(live) {
                matches[index] = Some(live);
            }
        }
    }
    let mut prior = (0, 0);
    for (next_source, next_model) in matches
        .clone()
        .into_iter()
        .enumerate()
        .filter_map(|(index, projected)| Some((index, projected?)))
        .chain(std::iter::once((source.len(), model.len())))
    {
        if next_source < prior.0 || next_model < prior.1 {
            return matches;
        }
        if next_source - prior.0 == next_model - prior.1 {
            for (index, live) in (prior.0..next_source).zip(prior.1..next_model) {
                if !is_removed(index)
                    && match &model[live] {
                        BlockContent::Paragraph(_) => paragraphs[index].is_some(),
                        BlockContent::BlockSdt(sdt) => {
                            source[index].1.matches_name("w", "sdt")
                                && control_id(source[index].1)
                                    == sdt.properties.id.map(f64::to_bits)
                        }
                        BlockContent::Table(_) => source[index].1.matches_name("w", "tbl"),
                        _ => false,
                    }
                    && used.insert(live)
                {
                    matches[index] = Some(live);
                }
            }
        } else if next_source - prior.0 == 1
            && !is_removed(prior.0)
            && paragraphs[prior.0].as_ref().is_some_and(|entry| {
                matches!(entry.closings.as_slice(), [Some(closing)]
                    if closing.alone_in(source[prior.0].1))
            })
        {
            let mut empty = (prior.1..next_model).filter(|&live| {
                paragraph(&model[live]).is_some_and(|paragraph| paragraph.content.is_empty())
            });
            if let Some(live) = empty.next()
                && empty.next().is_none()
                && used.insert(live)
            {
                matches[prior.0] = Some(live);
            }
        }
        prior = (next_source + 1, next_model + 1);
    }
    matches
}

fn source_id(element: &XmlElement) -> Option<u32> {
    parse_paragraph_id(
        element
            .attributes
            .get(element.para_id_attribute.as_ref()?)?,
    )
}

fn control_id(element: &XmlElement) -> Option<u64> {
    if !element.matches_name("w", "sdt") {
        return None;
    }
    let value = element
        .child("w", "sdtPr")?
        .child("w", "id")?
        .attribute(Some("w"), "val")?;
    crate::xml::parse_javascript_integer_prefix(value).map(f64::to_bits)
}

fn note_id(id: f64) -> u64 {
    (id + 0.0).to_bits()
}

fn paragraph(block: &BlockContent) -> Option<&Paragraph> {
    match block {
        BlockContent::Paragraph(paragraph) => Some(paragraph),
        _ => None,
    }
}

fn opening_field<'a>(
    paragraph: &'a Paragraph,
    instruction: &str,
) -> Option<(usize, &'a ComplexField)> {
    paragraph
        .content
        .iter()
        .enumerate()
        .rev()
        .find_map(|(index, child)| match child {
            ParagraphContent::Inline(InlineNode::ComplexField(field))
                if field.instruction.trim() == instruction.trim() && spans_paragraphs(field) =>
            {
                Some((index, field.as_ref()))
            }
            _ => None,
        })
}

fn table_closing_run(table: &XmlElement) -> Option<(&XmlElement, &XmlElement)> {
    let mut stack = vec![(table, None, None)];
    let mut depth = 0;
    let mut closing = None;
    while let Some((element, paragraph, parent)) = stack.pop() {
        let paragraph = if element.name == "w:p" {
            Some(element)
        } else {
            paragraph
        };
        if element.local_name() == "fldChar" {
            match element.attribute(Some("w"), "fldCharType") {
                Some("begin") => depth += 1,
                Some("end") if depth > 0 => depth -= 1,
                Some("end") if closing.is_none() => closing = Some((paragraph?, parent?)),
                Some("end" | "separate") if depth == 0 => return None,
                _ => {}
            }
        }
        let children: Vec<_> = element.child_elements().collect();
        stack.extend(
            children
                .into_iter()
                .rev()
                .map(|child| (child, paragraph, Some(element))),
        );
    }
    closing.filter(|_| depth == 0)
}

fn source_table_paragraphs<'a>(
    table: &'a XmlElement,
    target: &XmlElement,
    paragraphs: &mut Vec<&'a XmlElement>,
) -> Option<usize> {
    let mut closer = None;
    for (_, row) in table_part_elements(table, "tr") {
        for (_, cell) in table_part_elements(row, "tc") {
            let blocks = story_block_elements(cell);
            for (index, &(_, element)) in blocks.iter().enumerate() {
                match element.name.as_str() {
                    "w:p" => {
                        if std::ptr::eq(element, target)
                            && !crosses_inline_bookmark(&blocks[..=index])
                        {
                            closer = Some(paragraphs.len());
                        }
                        paragraphs.push(element);
                    }
                    "w:tbl" => {
                        closer = source_table_paragraphs(element, target, paragraphs).or(closer);
                    }
                    _ => {}
                }
            }
        }
    }
    closer
}

fn model_table_paragraphs<'a>(table: &'a Table, paragraphs: &mut Vec<&'a Paragraph>) {
    for block in table
        .rows
        .iter()
        .flat_map(|row| &row.cells)
        .flat_map(|cell| &cell.content)
    {
        match block {
            BlockContent::Paragraph(paragraph) => paragraphs.push(paragraph),
            BlockContent::Table(table) => model_table_paragraphs(table, paragraphs),
            _ => {}
        }
    }
}

fn bookmark(element: &XmlElement) -> Option<(&str, f64)> {
    match element.name.as_str() {
        name @ ("w:bookmarkStart" | "w:bookmarkEnd") => {
            Some((name, element.parse_numeric_attribute(Some("w"), "id", 1.0)?))
        }
        _ => None,
    }
}

fn has_inline_bookmark(element: &XmlElement, key: (&str, f64)) -> bool {
    element.child_elements().any(|child| {
        bookmark(child) == Some(key)
            || (child.name != "w:txbxContent" && has_inline_bookmark(child, key))
    })
}

fn crosses_inline_bookmark(source: &[(Vec<u32>, &XmlElement)]) -> bool {
    source.iter().any(|(_, element)| {
        let Some((name, id)) = bookmark(element) else {
            return false;
        };
        let opposite = if name == "w:bookmarkStart" {
            "w:bookmarkEnd"
        } else {
            "w:bookmarkStart"
        };
        source.iter().any(|(_, paragraph)| {
            paragraph.name == "w:p" && has_inline_bookmark(paragraph, (opposite, id))
        })
    })
}

fn anchored_offset(before: &str, after: &str, current: &str) -> Option<usize> {
    if before.is_empty() {
        return Some(0);
    }
    if after.is_empty() {
        return Some(current.len());
    }
    if before.len() + after.len() == current.len()
        && current.starts_with(before)
        && current.ends_with(after)
    {
        return Some(before.len());
    }
    let unique_offset = |needle: &str| {
        let mut matches = current.match_indices(needle);
        let (offset, _) = matches.next()?;
        matches.next().is_none().then_some(offset)
    };
    let left = before
        .char_indices()
        .rev()
        .take(64)
        .filter_map(|(index, _)| {
            unique_offset(&before[index..]).map(|at| at + before.len() - index)
        })
        .last();
    let right = after
        .char_indices()
        .skip(1)
        .take(63)
        .map(|(index, _)| index)
        .chain(std::iter::once(after.len()))
        .filter_map(|end| unique_offset(&after[..end]))
        .last();
    match (left, right) {
        (Some(left), Some(right)) if left <= right => Some(right),
        (Some(left), None) if current.match_indices(after).nth(1).is_none() => Some(left),
        (None, Some(right)) if current.match_indices(before).nth(1).is_none() => Some(right),
        _ => None,
    }
}

fn run_boundary(
    source: &XmlElement,
    closing: &Closing<'_>,
    paragraph: &Paragraph,
) -> Option<usize> {
    if !closing.standalone() || closing.revision.is_some() {
        return None;
    }
    let mut cut = None;
    let mut original = Vec::new();
    for child in source
        .child_elements()
        .filter(|child| child.name != "w:pPr")
    {
        if std::ptr::eq(child, closing.run) {
            cut = Some(original.len());
            continue;
        }
        if child.name != "w:r" {
            return None;
        }
        let mut text = String::new();
        for item in child.child_elements().filter(|item| item.name != "w:rPr") {
            if item.name != "w:t" {
                return None;
            }
            text.push_str(&item.text_content());
        }
        original.push(text);
    }
    let cut = cut?;
    if cut == 0 || cut == original.len() || original.len() != paragraph.content.len() {
        return None;
    }
    let live = paragraph
        .content
        .iter()
        .map(|child| {
            let ParagraphContent::Inline(InlineNode::Run(run)) = child else {
                return None;
            };
            run.content
                .iter()
                .map(|item| match item {
                    RunContent::Text { text, .. } => Some(text.as_str()),
                    _ => None,
                })
                .collect::<Option<String>>()
        })
        .collect::<Option<Vec<_>>>()?;
    (original[..cut] == live[..cut] || original[cut..] == live[cut..]).then_some(cut)
}

fn bookmark_boundary(
    source: &XmlElement,
    closing: &Closing<'_>,
    paragraph: &Paragraph,
) -> Option<usize> {
    if !closing.standalone() {
        return None;
    }
    let marker = closing.revision.unwrap_or(closing.run);
    let mut children = source.child_elements();
    let mut previous = None;
    for child in children.by_ref() {
        if std::ptr::eq(child, marker) {
            break;
        }
        previous = Some(child);
    }
    let live_index = |element: &XmlElement| {
        let key = bookmark(element)?;
        let mut matches =
            paragraph
                .content
                .iter()
                .enumerate()
                .filter(|(_, content)| match content {
                    ParagraphContent::Inline(InlineNode::BookmarkStart(start)) => {
                        key == ("w:bookmarkStart", start.id)
                    }
                    ParagraphContent::Inline(InlineNode::BookmarkEnd(end)) => {
                        key == ("w:bookmarkEnd", end.id)
                    }
                    _ => false,
                });
        let (index, _) = matches.next()?;
        matches.next().is_none().then_some(index)
    };
    previous
        .and_then(live_index)
        .map(|index| index + 1)
        .or_else(|| children.next().and_then(live_index))
}

fn place(
    mut content: Vec<ParagraphContent>,
    mut offset: usize,
    marker: ParagraphContent,
    shared_run_end: Option<(RunContent, bool)>,
) -> Option<Vec<ParagraphContent>> {
    for index in 0..content.len() {
        if offset == 0 && shared_run_end.is_none() {
            content.insert(index, marker);
            return Some(content);
        }
        let child = &mut content[index];
        let ParagraphContent::Inline(InlineNode::Run(run)) = child else {
            let mut text = String::new();
            append_content_text(child, &mut text);
            offset = offset.checked_sub(text.len())?;
            continue;
        };
        for at in 0..run.content.len() {
            let width = match &run.content[at] {
                RunContent::Text { text, .. } => text.len(),
                RunContent::Tab => 1,
                _ => 0,
            };
            if let Some((end, prefer_previous)) = &shared_run_end
                && width > 0
                && (offset < width || (offset == width && *prefer_previous))
            {
                if offset == 0 || offset == width {
                    run.content
                        .insert(at + usize::from(offset != 0), end.clone());
                } else {
                    let RunContent::Text {
                        text,
                        preserve_space,
                    } = &mut run.content[at]
                    else {
                        return None;
                    };
                    if !text.is_char_boundary(offset) {
                        return None;
                    }
                    let tail = RunContent::Text {
                        text: text.split_off(offset),
                        preserve_space: *preserve_space,
                    };
                    run.content.splice(at + 1..at + 1, [end.clone(), tail]);
                }
                return Some(content);
            }
            if offset < width {
                let RunContent::Text {
                    text,
                    preserve_space,
                } = &mut run.content[at]
                else {
                    return None;
                };
                if !text.is_char_boundary(offset) {
                    return None;
                }
                let suffix = text.split_off(offset);
                let preserve_space = *preserve_space;
                let mut tail = run.clone();
                tail.content.drain(..at);
                tail.content[0] = RunContent::Text {
                    text: suffix,
                    preserve_space,
                };
                let prefix_len = at + usize::from(offset != 0);
                run.content.truncate(prefix_len);
                let tail = ParagraphContent::Inline(InlineNode::Run(tail));
                content.splice(
                    index + usize::from(prefix_len != 0)..index + 1,
                    [marker, tail],
                );
                return Some(content);
            }
            offset -= width;
        }
    }
    if shared_run_end.is_some() || offset != 0 {
        return None;
    }
    content.push(marker);
    Some(content)
}

fn place_closing(
    source: &XmlElement,
    paragraph: &Paragraph,
    closing: &Closing<'_>,
    text: &str,
    removed: bool,
    patch: Option<&ParagraphPatchV1>,
) -> Option<Vec<ParagraphContent>> {
    let mut marker = closing.marker();
    if removed {
        let mut content = paragraph.content.clone();
        content.push(marker);
        return Some(content);
    }
    if let Some(boundary) = bookmark_boundary(source, closing, paragraph) {
        let mut content = paragraph.content.clone();
        content.insert(boundary, marker);
        return Some(content);
    }
    let (before, after) = text.split_at(closing.offset);
    if let Some(boundary) = run_boundary(source, closing, paragraph) {
        if let Some(offset) = inserted_before_closing(before, after, paragraph, patch) {
            return place(paragraph.content.clone(), offset, marker, None);
        }
        let mut content = paragraph.content.clone();
        content.insert(boundary, marker);
        return Some(content);
    }
    let shared_run_end = if closing.separate_run() {
        None
    } else {
        let node = match &mut marker {
            ParagraphContent::Inline(node) => node,
            ParagraphContent::Tracked(revision) => revision.content.first_mut()?,
            _ => return None,
        };
        let InlineNode::Run(run) = node else {
            return None;
        };
        let prefer_previous = closing
            .run
            .child_elements()
            .take_while(|child| child.name != "w:fldChar")
            .any(|child| matches!(child.name.as_str(), "w:t" | "w:delText" | "w:tab"));
        Some((run.content.pop()?, prefer_previous))
    };
    if closing.revision.is_some() && !closing.standalone() {
        let ParagraphContent::Tracked(marker) = marker else {
            return None;
        };
        let mut content = paragraph.content.clone();
        let revision = content.iter_mut().find_map(|child| match child {
            ParagraphContent::Tracked(change)
                if change.node_type == marker.node_type && change.info == marker.info =>
            {
                Some(change)
            }
            _ => None,
        })?;
        let mut live = String::new();
        for node in &revision.content {
            append_text(node, &mut live);
        }
        let revision_source = SourceParagraph::read(0, closing.revision?);
        let (before, after) = revision_source
            .text
            .split_at_checked(closing.offset - closing.revision_offset)?;
        let offset = anchored_offset(before, after, &live)?;
        let marker = ParagraphContent::Inline(marker.content.into_iter().next()?);
        let nodes = std::mem::take(&mut revision.content);
        revision.content = place(
            nodes.into_iter().map(ParagraphContent::Inline).collect(),
            offset,
            marker,
            shared_run_end,
        )?
        .into_iter()
        .filter_map(|child| match child {
            ParagraphContent::Inline(node) => Some(node),
            _ => None,
        })
        .collect();
        return Some(content);
    }
    let live = visible_text(paragraph);
    let offset = anchored_offset(before, after, &live)?;
    place(paragraph.content.clone(), offset, marker, shared_run_end)
}

fn inserted_before_closing(
    before: &str,
    after: &str,
    paragraph: &Paragraph,
    patch: Option<&ParagraphPatchV1>,
) -> Option<usize> {
    let [edit] = patch?.text_edits.as_slice() else {
        return None;
    };
    if edit.from != edit.to
        || !matches!(&edit.donor, DonorV1::At { at } if *at < edit.from)
        || before.encode_utf16().count() != edit.from as usize
    {
        return None;
    }
    let live = visible_text(paragraph);
    let inserted = live.strip_prefix(before)?.strip_suffix(after)?;
    let mut remaining = inserted;
    for run in &edit.insert {
        remaining = remaining.strip_prefix(run.text.as_str())?;
    }
    (!inserted.is_empty() && remaining.is_empty()).then_some(before.len() + inserted.len())
}

impl FieldSpans {
    pub(super) fn from_document(
        source: &str,
        model: &[BlockContent],
        part: Option<&S13SplicedPart>,
        selected: impl Fn(&XmlElement, &Paragraph) -> bool,
    ) -> Self {
        Self::from_part(source, "word/document.xml", model, part, selected)
    }

    pub(super) fn from_part(
        source: &str,
        path: &str,
        model: &[BlockContent],
        part: Option<&S13SplicedPart>,
        selected: impl Fn(&XmlElement, &Paragraph) -> bool,
    ) -> Self {
        if !source.contains("fldChar") || !story_has_span(model) {
            return Self::default();
        }
        let limits = ParseLimits::default();
        let Ok(xml) = parse_xml(source.as_bytes(), path, &mut ParseBudget::new(&limits)) else {
            return Self::default();
        };
        let mut plan = Self::default();
        let story = xml.root().and_then(|root| match root.local_name() {
            "document" => root.child("w", "body"),
            "hdr" | "ftr" => Some(root),
            _ => None,
        });
        if let Some(story) = story {
            plan.plan_story(
                &story_block_elements(story),
                model,
                &SourceEdits::new(part),
                &selected,
                if story.local_name() == "body" {
                    StoryBoundary::Body
                } else {
                    StoryBoundary::Independent
                },
            );
        }
        plan
    }

    pub(super) fn from_notes(
        source: &str,
        path: &str,
        notes: &[Note],
        part: Option<&S13SplicedPart>,
    ) -> Self {
        let mut plan = Self::default();
        if !source.contains("fldChar") {
            return plan;
        }
        let model_ids = unique(
            notes
                .iter()
                .map(|note| (!note.is_separator()).then_some(note_id(note.id))),
        );
        let mut notes = notes
            .iter()
            .enumerate()
            .filter_map(|(index, note)| {
                let id = note_id(note.id);
                (model_ids.get(&id) == Some(&Some(index))
                    && note.verbatim_xml.is_none()
                    && story_has_span(&note.content))
                .then_some((id, note))
            })
            .peekable();
        if notes.peek().is_none() {
            return plan;
        }
        let limits = ParseLimits::default();
        let Ok(xml) = parse_xml(source.as_bytes(), path, &mut ParseBudget::new(&limits)) else {
            return plan;
        };
        let Some(root) = xml.root() else { return plan };
        let note_name = match root.local_name() {
            "footnotes" => "footnote",
            "endnotes" => "endnote",
            _ => return plan,
        };
        let source_notes: Vec<_> = root
            .children_named("w", note_name)
            .filter(|note| parse_note_type(note.attribute(Some("w"), "type")) == "normal")
            .collect();
        let source_ids = unique(source_notes.iter().map(|note| {
            note.parse_numeric_attribute(Some("w"), "id", 1.0)
                .map(note_id)
        }));
        let edits = SourceEdits::new(part);
        for (id, note) in notes {
            if let Some(index) = source_ids.get(&id).copied().flatten() {
                plan.plan_story(
                    &story_block_elements(source_notes[index]),
                    &note.content,
                    &edits,
                    &|_, _| true,
                    StoryBoundary::Independent,
                );
            }
        }
        plan
    }

    pub(super) fn from_blocks(
        source: &[(Vec<u32>, &XmlElement)],
        model: &[BlockContent],
        selected: impl Fn(&XmlElement, &Paragraph) -> bool,
    ) -> Self {
        let mut plan = Self::default();
        if story_has_span(model) {
            plan.plan_story(
                source,
                model,
                &SourceEdits::default(),
                &selected,
                StoryBoundary::Body,
            );
        }
        plan
    }

    fn plan_table(
        &mut self,
        source: &XmlElement,
        table: &Table,
        edits: &SourceEdits<'_>,
        selected: &dyn Fn(&XmlElement, &Paragraph) -> bool,
    ) {
        let rows = table_part_elements(source, "tr");
        if rows.len() != table.rows.len() {
            return;
        }
        for ((_, source_row), row) in rows.into_iter().zip(&table.rows) {
            let cells = table_part_elements(source_row, "tc");
            if cells.len() != row.cells.len() {
                continue;
            }
            for ((_, source_cell), cell) in cells.into_iter().zip(&row.cells) {
                if story_has_span(&cell.content) {
                    self.plan_story(
                        &story_block_elements(source_cell),
                        &cell.content,
                        edits,
                        selected,
                        StoryBoundary::Independent,
                    );
                }
            }
        }
    }

    fn plan_table_closing(
        &mut self,
        source: &XmlElement,
        table: &Table,
        opener: ProjectedOpening<'_>,
        edits: &SourceEdits<'_>,
        selected: &dyn Fn(&XmlElement, &Paragraph) -> bool,
    ) {
        let Some((target, run)) = table_closing_run(source) else {
            return;
        };
        let mut source_paragraphs = Vec::new();
        let Some(index) = source_table_paragraphs(source, target, &mut source_paragraphs) else {
            return;
        };
        let entry = SourceParagraph::read(index, target);
        let [Some(closing)] = entry.closings.as_slice() else {
            return;
        };
        if !std::ptr::eq(closing.run, run) {
            return;
        }
        let mut model_paragraphs = Vec::new();
        model_table_paragraphs(table, &mut model_paragraphs);
        let matches = project_paragraph_identities(
            source_paragraphs.iter().copied(),
            model_paragraphs.iter().copied().map(Some),
            edits,
        );
        if let Some(closer) = matches[index].map(|index| model_paragraphs[index])
            && closer
                .source_ordinal
                .is_none_or(|ordinal| Some(ordinal) == target.paragraph_ordinal)
        {
            let patch = target
                .paragraph_ordinal
                .and_then(|id| edits.patches.get(&id).copied());
            self.plan_pair(
                opener,
                (target, closer),
                closing,
                &entry.text,
                None,
                patch,
                selected,
            );
        }
    }

    fn plan_story(
        &mut self,
        source: &[(Vec<u32>, &XmlElement)],
        model: &[BlockContent],
        edits: &SourceEdits<'_>,
        selected: &dyn Fn(&XmlElement, &Paragraph) -> bool,
        boundary: StoryBoundary,
    ) {
        let mut paragraphs: Vec<_> = source
            .iter()
            .enumerate()
            .map(|(index, (_, element))| {
                (element.name == "w:p").then(|| SourceParagraph::read(index, element))
            })
            .collect();
        let matches = project_paragraphs(source, model, &paragraphs, edits);
        let mut following = vec![None; matches.len()];
        let mut next = None;
        for (index, &matched) in matches.iter().enumerate().rev() {
            following[index] = next;
            next = matched.or(next);
        }
        let model_groups: Vec<_> = model
            .iter()
            .scan(0usize, |group, block| {
                *group += usize::from(paragraph(block).is_none() && !is_bookmark_block(block));
                Some(*group)
            })
            .collect();
        let mut pending: Option<Opening> = None;
        for (end, entry) in paragraphs.iter_mut().enumerate() {
            let Some(entry) = entry else {
                let element = source[end].1;
                if matches!(element.name.as_str(), "w:bookmarkStart" | "w:bookmarkEnd") {
                    continue;
                }
                let opening = pending.take();
                if let Some(index) = matches[end] {
                    match &model[index] {
                        BlockContent::BlockSdt(sdt) if story_has_span(&sdt.content) => {
                            if let Some(content) = element.child("w", "sdtContent") {
                                self.plan_story(
                                    &story_block_elements(content),
                                    &sdt.content,
                                    edits,
                                    selected,
                                    StoryBoundary::Independent,
                                );
                            }
                        }
                        BlockContent::Table(table) => {
                            let opener = opening
                                .filter(|_| matches!(boundary, StoryBoundary::Body))
                                .and_then(|opening| {
                                    let owner = matches[opening.block]?;
                                    let opener = paragraph(&model[owner])?;
                                    let (field_index, field) =
                                        opening_field(opener, &opening.instruction)?;
                                    let result = field.structured_result.as_ref()?;
                                    let count = result
                                        .block_count
                                        .or_else(|| result.blocks.as_ref().map(Vec::len))?;
                                    (owner < index
                                        && count == index - owner
                                        && model_groups[owner] + 1 == model_groups[index]
                                        && !crosses_inline_bookmark(&source[opening.block..end]))
                                    .then_some((source[opening.block].1, opener, field_index))
                                });
                            self.plan_table(element, table, edits, selected);
                            if let Some(opener) = opener {
                                self.plan_table_closing(element, table, opener, edits, selected);
                            }
                        }
                        _ => {}
                    }
                }
                continue;
            };
            if !entry.closings.is_empty() {
                let opening = pending.take();
                if let (Some(opening), [Some(closing)]) = (opening, entry.closings.as_slice()) {
                    let ordinal = source[end].1.paragraph_ordinal;
                    let deleted = ordinal.is_some_and(|id| edits.removed.contains(&id));
                    let patch = ordinal.and_then(|id| edits.patches.get(&id).copied());
                    let next = following[end].or_else(|| {
                        source[end + 1..]
                            .iter()
                            .all(|(_, element)| {
                                let ordinal = element.paragraph_ordinal;
                                deleted
                                    && (element.name != "w:p"
                                        || ordinal.is_some_and(|id| edits.removed.contains(&id)))
                            })
                            .then_some(model.len())
                    });
                    self.pair(
                        opening,
                        closing,
                        end,
                        &entry.text,
                        model,
                        &matches,
                        source,
                        deleted,
                        next,
                        &model_groups,
                        patch,
                        selected,
                    );
                }
            }
            if !entry.openings.is_empty() {
                pending = match entry.openings.as_mut_slice() {
                    [opening] if pending.is_none() && opening.direct && opening.separated => {
                        Some(Opening {
                            instruction: std::mem::take(&mut opening.instruction),
                            ..*opening
                        })
                    }
                    _ => None,
                };
            }
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn pair(
        &mut self,
        opening: Opening,
        closing: &Closing<'_>,
        end: usize,
        text: &str,
        model: &[BlockContent],
        matches: &[Option<usize>],
        source: &[(Vec<u32>, &XmlElement)],
        deleted: bool,
        next: Option<usize>,
        model_groups: &[usize],
        patch: Option<&ParagraphPatchV1>,
        selected: &dyn Fn(&XmlElement, &Paragraph) -> bool,
    ) {
        let Some(owner) = matches[opening.block] else {
            return;
        };
        let Some(opener) = paragraph(&model[owner]) else {
            return;
        };
        let Some((field, _)) = opening_field(opener, &opening.instruction) else {
            return;
        };
        let (target_source, target, removed) = match matches[end] {
            Some(target) if target > owner => (end, target, false),
            Some(_) => return,
            None if closing.standalone() => {
                let Some(next) = next else { return };
                let Some((index, target)) = matches[opening.block..end]
                    .iter()
                    .enumerate()
                    .rev()
                    .find_map(|(index, matched)| Some((opening.block + index, (*matched)?)))
                    .filter(|&(_, block)| block >= owner && block < next)
                else {
                    return;
                };
                if (!deleted && target + 1 != next)
                    || matches[opening.block..end]
                        .iter()
                        .flatten()
                        .any(|&block| block > target)
                {
                    return;
                }
                (index, target, true)
            }
            None => return,
        };
        if model_groups[owner] != model_groups[target]
            || crosses_inline_bookmark(&source[opening.block..=end])
        {
            return;
        }
        let Some(closer) = paragraph(&model[target]) else {
            return;
        };
        self.plan_pair(
            (source[opening.block].1, opener, field),
            (source[end].1, closer),
            closing,
            text,
            removed.then_some(source[target_source].1),
            patch,
            selected,
        );
    }

    #[allow(clippy::too_many_arguments)]
    fn plan_pair(
        &mut self,
        (source_opener, opener, field): ProjectedOpening<'_>,
        (source_closer, closer): (&XmlElement, &Paragraph),
        closing: &Closing<'_>,
        text: &str,
        removed_to: Option<&XmlElement>,
        patch: Option<&ParagraphPatchV1>,
        selected: &dyn Fn(&XmlElement, &Paragraph) -> bool,
    ) {
        let removed = removed_to.is_some();
        let writes_opener = selected(source_opener, opener);
        let writes_closer = selected(source_closer, closer);
        if !removed && !writes_opener && !writes_closer {
            return;
        }
        if removed || (writes_closer && !has_end(closer)) {
            let Some(content) = place_closing(source_closer, closer, closing, text, removed, patch)
            else {
                return;
            };
            let entry = self.paragraphs.entry(paragraph_key(closer)).or_default();
            if entry.closing.is_some() {
                return;
            }
            entry.closing = Some(content);
            if let Some(target_source) = removed_to
                && let Some(ordinal) = closer.source_ordinal.or(target_source.paragraph_ordinal)
            {
                self.carried.insert(ordinal);
            }
        }
        self.paired.extend(
            [
                source_opener.paragraph_ordinal,
                source_closer.paragraph_ordinal,
            ]
            .into_iter()
            .flatten(),
        );
        if removed && let Some(ordinal) = source_closer.paragraph_ordinal {
            self.moved.insert(ordinal);
        }
        if writes_opener {
            let field = opener.content[..field]
                .iter()
                .filter(|child| {
                    matches!(child, ParagraphContent::Inline(InlineNode::ComplexField(_)))
                })
                .count();
            self.paragraphs
                .entry(paragraph_key(opener))
                .or_default()
                .opening = Some(field);
        }
    }
}
