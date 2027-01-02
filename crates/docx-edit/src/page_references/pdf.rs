use std::collections::{BTreeMap, HashMap, HashSet};
use std::hash::{DefaultHasher, Hasher};

use crate::reading_order::StoryText as _;
use docx_layout::display_list::{DisplayList, DisplayPage, Primitive};
use docx_layout::page_text::{PageFields, page_fields, run_text};
use docx_layout::pdf::Navigation;
use docx_layout::placement::{
    PlacedItem, PlacedParagraph, PlacedRegion, PlacementInput, line_window_slices, place_layout,
};
use docx_layout::types::{BlockId, Layout, MeasuredBlock, ParagraphBlock, Run};
use docx_parse::xml::{ParseBudget, XmlElement, XmlNode, parse_xml};
use serde_json::Value;
use yrs::types::text::YChange;
use yrs::{Out, ReadTxn, Transact};

use super::{Scan, fields};
use crate::bridge::{LoweringMap, SourceSpan, pilcrow_values};
use crate::heading::{current_inputs, resolve_heading};
use crate::identity::ParagraphRef;
use crate::{EditingDoc, KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len, story_text};

/// Stands for a field or an object in a paragraph's text.
const OBJECT: char = '\u{fffc}';

#[derive(Default)]
struct Paragraph {
    level: Option<u8>,
    title: Title,
    /// Bookmarks by the story units before them.
    starts: Vec<(String, u32)>,
    fields: Vec<(String, Option<String>)>,
    /// The story index of its first unit, and how many it has.
    first: u32,
    width: u32,
    text: String,
    /// Inline content controls by the place [`Self::story_offset`] counts from.
    controls: Vec<u32>,
    spans: Vec<SourceSpan>,
    start: Option<u64>,
    lines: Vec<Line>,
    /// The page shows other lines than the paragraph has now.
    stale: bool,
    from_source: bool,
}

impl Paragraph {
    /// Story units before a bookmark whose entry counts a content control as two. `None` inside one.
    fn story_offset(&self, offset: u32) -> Option<u32> {
        let before = self.controls.partition_point(|&at| at < offset);
        if before > 0 && self.controls[before - 1] + 1 == offset {
            return None;
        }
        Some(offset - before as u32)
    }

    /// The display position of the text after `offset` story units, `None` inside a unit.
    fn position(&self, offset: u32) -> Option<u64> {
        let index = self.first.checked_add(offset)?;
        let next = self.spans.partition_point(|span| span.raw_end <= index);
        let Some(span) = self.spans.get(next) else {
            let last = self.spans.last().map(|span| span.pm_end);
            return last.or(self.start.map(|start| start + 1));
        };
        if span.raw_start >= index {
            return Some(span.pm_start);
        }
        let units = u64::from(span.raw_end - span.raw_start);
        (!span.atom && span.pm_end.checked_sub(span.pm_start) == Some(units))
            .then(|| span.pm_start + u64::from(index - span.raw_start))
    }

    fn line(&self, offset: u32) -> Option<&Line> {
        let position = self.position(offset)?;
        let index = self.lines.partition_point(|line| line.end <= position);
        self.lines.get(index).or(self.lines.last())
    }
}

#[derive(Default)]
struct Title {
    text: String,
    letters: usize,
    space: bool,
    has_text: bool,
}

impl Title {
    fn push(&mut self, text: &str, marker: bool) {
        for ch in text.chars() {
            if matches!(ch, '\u{ad}' | '\u{fffc}') {
                continue;
            }
            if ch.is_whitespace() {
                self.space = self.letters > 0;
                continue;
            }
            self.has_text |= !marker;
            if self.letters + usize::from(self.space) >= 1000 {
                break;
            }
            if self.space {
                self.text.push(' ');
                self.letters += 1;
                self.space = false;
            }
            self.text.push(ch);
            self.letters += 1;
        }
    }
}

#[derive(Clone, Copy)]
struct Location {
    page: u32,
    x: f64,
    y: f64,
}

struct Line {
    end: u64,
    location: Option<Location>,
}

fn field_target(instruction: &str) -> Option<String> {
    let field = docx_parse::parse_field_instruction(instruction);
    let name = match field.field_type.as_str() {
        "REF" | "PAGEREF" | "NOTEREF" => {
            if !instruction
                .split('"')
                .step_by(2)
                .flat_map(str::split_whitespace)
                .any(|token| token.eq_ignore_ascii_case(r"\h"))
            {
                return None;
            }
            field.argument?
        }
        "HYPERLINK" if field.argument.as_deref().is_none_or(str::is_empty) => {
            field
                .switches
                .into_iter()
                .find(|s| s.switch_name.eq_ignore_ascii_case("l"))?
                .value?
        }
        _ => return None,
    };
    (!name.trim().is_empty()).then_some(name)
}

/// A field's instruction and the bookmark it leads to. One contents instruction can hold many.
fn field(map: &yrs::MapRef, txn: &impl ReadTxn) -> Option<(String, Option<String>)> {
    let instruction = map_string(map, txn, "instruction")?;
    if docx_parse::parse_field_type(&instruction) != "TOC" {
        let target = field_target(&instruction)?;
        return Some((instruction, Some(target)));
    }
    let nested = || {
        let display = map_string(map, txn, "displayText")?;
        let mut data = serde_json::from_str(&map_string(map, txn, "fieldData")?).ok()?;
        let (nested, _) = fields::pageref(&mut data, &display)?;
        field_target(nested["instruction"].as_str()?)
    };
    let target = nested();
    Some((instruction, target))
}

/// The bookmarks inside hyperlinks and between paragraphs, which only the opened file holds.
fn extra_starts(doc: &EditingDoc) -> Option<Scan> {
    fn filter(node: &mut XmlElement, deleted: bool) {
        let deleted = deleted || matches!(node.local_name(), "del" | "moveFrom");
        node.children.retain_mut(|child| {
            if let XmlNode::Element(element) = child {
                if deleted && element.local_name() == "bookmarkStart" {
                    return false;
                }
                filter(element, deleted);
            }
            true
        });
    }

    let source = doc.source_index()?;
    let path = source.body_part_path()?;
    let (_, xml) = ooxml_opc::unzip_parts_where(
        &source.bytes(),
        ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
        |name| name == path,
    )
    .ok()?
    .pop()?;
    memchr::memmem::find(&xml, b"bookmarkStart")?;
    let mut budget = ParseBudget::new(&source.parse_limits);
    budget.record_source_ordinals();
    let mut document = parse_xml(&xml, path, &mut budget).ok()?;
    let root = document.roots.first_mut()?;
    filter(root, false);
    let mut scan = Scan {
        texts: Some(HashMap::new()),
        ..Scan::default()
    };
    scan.walk(root.child("w", "body")?, false, false);
    Some(scan)
}

/// The paragraphs with their bookmarks, and the names of bookmarks whose place is not known.
fn paragraphs(doc: &EditingDoc, map: &LoweringMap) -> (Vec<Paragraph>, HashSet<String>) {
    let mut paragraphs: Vec<_> = map
        .paragraphs
        .iter()
        .map(|_| Paragraph::default())
        .collect();
    let mut stories = HashMap::<&str, HashMap<&str, usize>>::new();
    for (index, (slot, key)) in map.paragraphs.iter().enumerate() {
        if let Some(story) = map.stories.get(*slot as usize) {
            stories.entry(story).or_default().insert(key, index);
        }
    }
    let mut unknown = HashSet::new();
    let mut linked = HashMap::new();
    if let Some(mut scan) = extra_starts(doc) {
        let mut texts = scan.texts.take().unwrap_or_default();
        for identity in doc.paragraph_identities().paragraphs {
            if let ParagraphRef::Session { story, para_id } = identity.paragraph
                && let Some(source) = identity.source
                && let Some(ids) = stories.get(story.as_str())
                && let Some(&index) = ids.get(para_id.as_str())
            {
                paragraphs[index].from_source = true;
                let ordinal = &source.paragraph_ordinal;
                if let Some(links) = scan.links.remove(ordinal) {
                    linked.insert(index, (texts.remove(ordinal).unwrap_or_default(), links));
                }
            }
        }
        unknown.extend(scan.links.into_values().flatten().map(|(name, _)| name));
        unknown.extend(scan.pending);
    }
    let metadata = doc.source_metadata();
    let txn = doc.doc.transact();
    for (story, ids) in stories {
        let Some(text) = story_text(&txn, story) else {
            continue;
        };
        let mut at = 0;
        let mut first = 0;
        let mut order = Vec::new();
        let mut pending = Paragraph::default();
        for diff in text.diff(&txn, YChange::identity) {
            let start = at;
            at += out_len(&diff.insert);
            let Out::YMap(mark) = &diff.insert else {
                match &diff.insert {
                    Out::Any(yrs::Any::String(text)) => pending.text.push_str(text),
                    _ => pending.text.extend((start..at).map(|_| OBJECT)),
                }
                continue;
            };
            if is_pilcrow(mark, &txn) {
                let read = std::mem::take(&mut pending);
                if let Some(id) = map_string(mark, &txn, PARA_ID)
                    && let Some(&index) = ids.get(id.as_str())
                {
                    let paragraph = &mut paragraphs[index];
                    order.push(index);
                    paragraph.first = first;
                    paragraph.width = start - first;
                    paragraph.text = read.text;
                    paragraph.fields = read.fields;
                    paragraph.controls = read.controls;
                    let values = pilcrow_values(mark, &txn);
                    paragraph.level =
                        resolve_heading(&current_inputs(&values), metadata.as_deref())
                            .map(|heading| heading.outline_level);
                    let mut starts = Vec::new();
                    fields::bookmarks(mark, &txn, |name, offset| {
                        if let Some(at) = paragraph.story_offset(offset) {
                            starts.push((name.to_owned(), at));
                        } else {
                            unknown.insert(name.to_owned());
                        }
                    });
                    paragraph.starts = starts;
                }
                first = at;
            } else if let Some(kind) = map_string(mark, &txn, KIND_KEY) {
                if first == start && crate::segments::is_block_embed(&kind) {
                    first = at;
                    continue;
                }
                pending.text.push(OBJECT);
                if kind == "field" {
                    pending.fields.extend(field(mark, &txn));
                } else if kind == "sdt" {
                    let before = pending.controls.len() as u32;
                    pending.controls.push(start - first + before);
                }
            }
        }
        distribute_starts(&mut paragraphs, &order, &mut linked, &mut unknown);
    }
    let left = linked.into_values().flat_map(|(_, links)| links);
    unknown.extend(left.map(|(name, _)| name));
    for span in &map.spans {
        if let Some(paragraph) = paragraphs.get_mut(span.paragraph as usize)
            && !paragraph.starts.is_empty()
        {
            paragraph.spans.push(*span);
        }
    }
    for paragraph in &mut paragraphs {
        let spans = &mut paragraph.spans;
        spans.sort_by_key(|span| (span.raw_start, span.pm_start));
    }
    (paragraphs, unknown)
}

/// Gives the bookmarks of a source paragraph to the paragraphs its text is in now. One keeps its
/// place while the text before it is the file's.
fn distribute_starts(
    paragraphs: &mut [Paragraph],
    order: &[usize],
    linked: &mut HashMap<usize, (String, Vec<(String, u32)>)>,
    unknown: &mut HashSet<String>,
) {
    for (i, &source) in order.iter().enumerate() {
        let Some((text, mut links)) = linked.remove(&source) else {
            continue;
        };
        links.sort_by_key(|&(_, offset)| offset);
        let mut parts = vec![source];
        let follows = order[i + 1..].iter();
        parts.extend(follows.take_while(|&&index| !paragraphs[index].from_source));
        let live = parts
            .iter()
            .flat_map(|&index| paragraphs[index].text.chars());
        let same = text
            .chars()
            .zip(live)
            .take_while(|&(old, new)| {
                old == new
                    || old == OBJECT && !new.is_alphanumeric()
                    || new == OBJECT && matches!(old, '\t' | '\u{ad}' | '\u{2011}')
            })
            .fold(0, |units, (old, _)| units + old.len_utf16() as u32);
        let mut parts = parts.into_iter().skip(1);
        let (mut target, mut base) = (source, 0);
        for (name, offset) in links {
            if offset > same {
                unknown.insert(name);
                continue;
            }
            // It goes with the text behind it, or else stays at the end of the text before it.
            let reach = offset + u32::from(offset < same);
            while reach - base > paragraphs[target].width
                && let Some(index) = parts.next()
            {
                base += paragraphs[target].width;
                target = index;
            }
            let at = (offset - base).min(paragraphs[target].width);
            paragraphs[target].starts.push((name, at));
        }
    }
}

fn heading_text(title: &mut Title, block: &ParagraphBlock, fields: PageFields<'_>) {
    if title.text.is_empty()
        && let Some(attrs) = &block.attrs
        && attrs.list_marker_hidden != Some(true)
        && attrs.list_marker_revision.as_deref() != Some("del")
        && attrs.list_is_bullet != Some(true)
        && let Some(marker) = &attrs.list_marker
    {
        title.push(marker, true);
        title.push(" ", true);
    }
    for run in &block.runs {
        let format = match run {
            Run::Text(text) => &text.fmt,
            Run::Field(field) => &field.fmt,
            Run::Tab(tab) => &tab.fmt,
            Run::LineBreak(br) if !br.is_deletion => {
                title.push(" ", false);
                continue;
            }
            _ => continue,
        };
        if format.hidden != Some(true)
            && format.is_deletion != Some(true)
            && let Some(text) = run_text(run, fields)
        {
            title.push(&text, false);
        }
    }
}

/// A line as a page shows it: where it begins, and the text it holds, if any.
struct ShownLine {
    x: f64,
    baseline: f64,
    clip_top: f64,
    start: i64,
    end: i64,
}

fn shown_lines(page: &DisplayPage) -> BTreeMap<(&str, u64), ShownLine> {
    let mut lines = BTreeMap::<_, ShownLine>::new();
    for primitive in &page.primitives {
        let (text, attrs, x, baseline) = match primitive {
            Primitive::GlyphRun(run) => {
                let Some(glyph) = run.glyphs.first() else {
                    continue;
                };
                (&run.text, &run.attrs, glyph.x, glyph.y)
            }
            Primitive::Text(run) => (
                &run.text,
                &run.attrs,
                run.x.as_f64().unwrap_or_default(),
                run.baseline_y.as_f64().unwrap_or_default(),
            ),
            _ => continue,
        };
        if let (Some(key), Some(line)) = (attrs.block_key.as_deref(), attrs.line_index) {
            // A tab at the end of a line is painted, but no text of the line.
            let place = attrs.doc_start.zip(attrs.doc_end);
            let place = place.filter(|_| !text.trim().is_empty());
            let (start, end) = place.unwrap_or((i64::MAX, 0));
            let clip_top = || {
                let clip = attrs.clip_group.as_ref()?.clip.as_ref()?;
                clip.y.as_ref()?.as_f64()
            };
            lines
                .entry((key, line))
                .and_modify(|line| {
                    line.start = line.start.min(start);
                    line.end = line.end.max(end);
                })
                .or_insert_with(|| ShownLine {
                    x,
                    baseline,
                    clip_top: clip_top().unwrap_or_default(),
                    start,
                    end,
                });
        }
    }
    lines
}

fn place(
    paragraph: &mut Paragraph,
    placed: &PlacedParagraph<'_>,
    key: &str,
    page: u32,
    shown: Option<&BTreeMap<(&str, u64), ShownLine>>,
) {
    let mut top = placed.frame.map_or(0.0, |frame| frame[1]);
    for index in placed.lines.clone() {
        let Some(line) = placed.measure.lines.get(index) else {
            continue;
        };
        top += line.float_skip_before.unwrap_or_default();
        let seen = shown.and_then(|lines| lines.get(&(key, index as u64)));
        let location = match (placed.frame, shown) {
            (Some([x, ..]), _) => Some(Location { page, x, y: top }),
            (None, None) => Some(Location {
                page,
                x: 0.0,
                y: 0.0,
            }),
            (None, Some(_)) => seen.map(|cell| Location {
                page,
                x: cell.x,
                y: (cell.baseline - line.ascent).max(cell.clip_top),
            }),
        };
        top += line.line_height;
        let slices = line_window_slices(placed.block, placed.measure, index..index + 1);
        let start = slices.first().map_or(0, |slice| slice.pm_start as i64);
        let end = slices.last().map_or(0, |slice| slice.pm_end as u64);
        paragraph.stale |= !slices.is_empty()
            && seen.is_some_and(|line| {
                line.start <= line.end
                    && (line.end > end as i64
                        || index > 0 && (line.start < start || line.start >= end as i64))
            });
        let end = end.max(paragraph.lines.last().map_or(0, |line| line.end));
        paragraph.lines.push(Line { end, location });
    }
    let behind = (key, placed.measure.lines.len() as u64)..=(key, u64::MAX);
    paragraph.stale |= shown.is_some_and(|lines| {
        let mut behind = lines.range(behind);
        behind.any(|(_, line)| line.start <= line.end)
    });
}

pub(crate) fn build(
    doc: &EditingDoc,
    map: &LoweringMap,
    layout: &Layout,
    measured: &[MeasuredBlock],
    list: &DisplayList,
) -> Navigation {
    let mut navigation = Navigation::default();
    let (mut paragraphs, unknown) = paragraphs(doc, map);
    let mut blocks = HashMap::new();
    for &(start, index) in &map.paragraph_blocks {
        let index = index as usize;
        if let Some(paragraph) = paragraphs.get_mut(index) {
            blocks.insert(start, index);
            paragraph.start.get_or_insert(start);
        }
    }
    for (paragraph, (_, key)) in paragraphs.iter().zip(&map.paragraphs) {
        navigation.paragraph(key);
        for (instruction, target) in &paragraph.fields {
            navigation.field(key, instruction, target.as_deref());
        }
    }
    if paragraphs
        .iter()
        .all(|paragraph| paragraph.level.is_none() && paragraph.starts.is_empty())
    {
        return navigation;
    }
    let placed = place_layout(&PlacementInput {
        layout,
        measured,
        headers_footers: None,
        bands_composed: false,
        notes: &[],
    });
    let mut seen = HashSet::new();
    for page in placed.pages {
        let display = &list.pages[page.page_index];
        let mut shown = None;
        let fields = page_fields(page.page, layout);
        for region in page.regions {
            if !matches!(region.region, PlacedRegion::Body { .. }) {
                continue;
            }
            for item in region.items {
                let PlacedItem::Paragraph(p) = item else {
                    continue;
                };
                let (Some(start), BlockId::Str(key)) = (p.block.pm_start, &p.block.id) else {
                    continue;
                };
                let Some(&index) = blocks.get(&(start as u64)) else {
                    continue;
                };
                let paragraph = &mut paragraphs[index];
                if p.repeated_header || (paragraph.level.is_none() && paragraph.starts.is_empty()) {
                    continue;
                }
                if paragraph.level.is_some() && seen.insert(start as u64) {
                    heading_text(&mut paragraph.title, p.block, fields);
                }
                let shown =
                    (!display.unbuilt).then(|| &*shown.get_or_insert_with(|| shown_lines(display)));
                place(paragraph, &p, key, page.page_index as u32, shown);
            }
        }
    }
    let mut winners = HashMap::new();
    for (index, paragraph) in paragraphs.iter().enumerate() {
        for (name, offset) in &paragraph.starts {
            let winner = winners.entry(name).or_insert((index, *offset));
            *winner = (*winner).max((index, *offset));
        }
    }
    for (index, paragraph) in paragraphs.iter().enumerate() {
        if let Some(level) = paragraph.level
            && let Some(at) = paragraph.lines.first().and_then(|line| line.location)
            && paragraph.title.has_text
            && !paragraph.stale
        {
            let key = &map.paragraphs[index].1;
            navigation.heading(
                key,
                level,
                paragraph.title.text.clone(),
                at.page,
                at.x,
                at.y,
            );
        }
        for (name, offset) in &paragraph.starts {
            if winners[name] == (index, *offset)
                && !unknown.contains(name)
                && !paragraph.stale
                && let Some(at) = paragraph.line(*offset).and_then(|line| line.location)
            {
                navigation.bookmark(name, at.page, at.x, at.y);
            }
        }
    }
    navigation
}

/// A fingerprint of a layout and of the text in its blocks. Numbers count by value: a host may
/// write them its own way.
pub(crate) fn layout_print(
    layout: &Value,
    blocks: impl Iterator<Item = impl std::borrow::Borrow<Value>>,
) -> u64 {
    fn texts(value: &Value, hasher: &mut DefaultHasher) {
        match value {
            Value::Array(items) => items.iter().for_each(|item| texts(item, hasher)),
            Value::Object(entries) => entries.iter().for_each(|(key, value)| match value {
                Value::String(text) if key == "text" => {
                    hasher.write(text.as_bytes());
                    hasher.write_u8(0xff);
                }
                _ => texts(value, hasher),
            }),
            _ => {}
        }
    }

    fn add(value: &Value, hasher: &mut DefaultHasher) {
        match value {
            Value::Null => hasher.write_u8(0),
            Value::Bool(flag) => hasher.write_u8(1 + u8::from(*flag)),
            Value::Number(number) => {
                hasher.write_u8(3);
                hasher.write_u64((number.as_f64().unwrap_or_default() + 0.0).to_bits());
            }
            Value::String(text) => {
                hasher.write_u8(4);
                hasher.write_usize(text.len());
                hasher.write(text.as_bytes());
            }
            Value::Array(items) => {
                hasher.write_u8(5);
                hasher.write_usize(items.len());
                items.iter().for_each(|item| add(item, hasher));
            }
            Value::Object(entries) => {
                hasher.write_u8(6);
                let sum = entries.iter().fold(0_u64, |sum, (key, value)| {
                    let mut entry = DefaultHasher::new();
                    entry.write(key.as_bytes());
                    add(value, &mut entry);
                    sum.wrapping_add(entry.finish())
                });
                hasher.write_u64(sum);
            }
        }
    }

    let mut hasher = DefaultHasher::new();
    add(layout, &mut hasher);
    blocks.for_each(|block| texts(block.borrow(), &mut hasher));
    hasher.finish()
}

/// Whether both lists show the same text in the same places on `pages`.
pub(crate) fn same_runs(list: &DisplayList, built: &DisplayList, pages: &[u32]) -> bool {
    type Run<'a> = (&'a str, Option<&'a str>, Option<u64>, Option<i64>, f64, f64);
    fn runs(page: &DisplayPage) -> impl Iterator<Item = Run<'_>> {
        page.primitives.iter().filter_map(|primitive| {
            let (text, attrs, x, y) = match primitive {
                Primitive::GlyphRun(run) => {
                    let at = run
                        .glyphs
                        .first()
                        .map_or((0.0, 0.0), |glyph| (glyph.x, glyph.y));
                    (&run.text, &run.attrs, at.0, at.1)
                }
                Primitive::Text(run) => (
                    &run.text,
                    &run.attrs,
                    run.x.as_f64().unwrap_or_default(),
                    run.baseline_y.as_f64().unwrap_or_default(),
                ),
                _ => return None,
            };
            let block = attrs.block_key.as_deref();
            Some((
                text.as_str(),
                block,
                attrs.line_index,
                attrs.doc_start,
                x,
                y,
            ))
        })
    }

    let same_page = |shown: &DisplayPage, built: &DisplayPage| {
        let (mut left, mut right) = (runs(shown), runs(built));
        loop {
            match (left.next(), right.next()) {
                (None, None) => return true,
                (Some((a, b, c, d, x, y)), Some((e, f, g, h, to_x, to_y)))
                    if (a, b, c, d) == (e, f, g, h)
                        && (x - to_x).abs() < 0.01
                        && (y - to_y).abs() < 0.01 => {}
                _ => return false,
            }
        }
    };
    list.pages.len() == built.pages.len()
        && pages.iter().all(|&index| {
            let index = index as usize;
            let (Some(shown), Some(built)) = (list.pages.get(index), built.pages.get(index)) else {
                return false;
            };
            !shown.unbuilt
                && !built.unbuilt
                && shown.width.as_f64() == built.width.as_f64()
                && shown.height.as_f64() == built.height.as_f64()
                && same_page(shown, built)
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn span(raw: (u32, u32), pm: (u64, u64), atom: bool) -> SourceSpan {
        SourceSpan {
            pm_start: pm.0,
            pm_end: pm.1,
            paragraph: 0,
            raw_start: raw.0,
            raw_end: raw.1,
            atom,
        }
    }

    #[test]
    fn a_layout_counts_by_value_not_by_how_a_host_writes_it() {
        let text = |text: &str| serde_json::json!({"rows": [{"runs": [{"text": text}]}]});
        let print =
            |json: &str| layout_print(&serde_json::from_str(json).unwrap(), [text("a")].iter());
        let layout = print(r#"{"pages":[{"y":100.0,"x":-0.0,"number":1}],"partial":false}"#);
        assert_eq!(
            layout,
            print(r#"{"partial":false,"pages":[{"number":1,"x":0,"y":1e2}]}"#)
        );
        assert_ne!(
            layout,
            print(r#"{"pages":[{"y":100.5,"x":0,"number":1}],"partial":false}"#)
        );
        let texts = |texts: &[Value]| layout_print(&Value::Null, texts.iter());
        assert_eq!(texts(&[text("ab")]), texts(&[text("ab")]));
        assert_ne!(texts(&[text("ab")]), texts(&[text("ac")]));
        assert_ne!(
            texts(&[text("ab"), text("c")]),
            texts(&[text("a"), text("bc")])
        );
    }

    #[test]
    fn a_bookmark_after_a_content_control_stands_behind_all_of_its_text() {
        let paragraph = Paragraph {
            first: 10,
            controls: vec![3, 9],
            spans: vec![
                span((10, 13), (51, 54), false),
                span((13, 14), (55, 255), true),
                span((14, 18), (256, 260), false),
            ],
            ..Default::default()
        };
        assert_eq!(paragraph.story_offset(3), Some(3));
        assert_eq!(paragraph.story_offset(4), None);
        assert_eq!(paragraph.story_offset(5), Some(4));
        assert_eq!(paragraph.story_offset(11), Some(9));
        assert_eq!(paragraph.position(1), Some(52));
        assert_eq!(paragraph.position(3), Some(55));
        assert_eq!(paragraph.position(4), Some(256));
        assert_eq!(paragraph.position(8), Some(260));
        assert_eq!(
            Paragraph {
                start: Some(7),
                ..Default::default()
            }
            .position(0),
            Some(8)
        );
    }

    fn part(text: &str, from_source: bool) -> Paragraph {
        Paragraph {
            text: text.into(),
            width: text.encode_utf16().count() as u32,
            from_source,
            ..Default::default()
        }
    }

    #[test]
    fn a_bookmark_of_the_file_holds_while_the_text_before_it_does() {
        let mut paragraphs = [
            part("One\u{fffc} t", true),
            part("wo end", false),
            part("Next", true),
        ];
        let names = |list: &[(&str, u32)]| -> Vec<(String, u32)> {
            list.iter()
                .map(|&(name, at)| (name.to_owned(), at))
                .collect()
        };
        let links = names(&[("End", 8), ("Start", 0), ("Two", 5), ("Far", 9)]);
        let mut linked = HashMap::from([
            (0, ("One\u{fffc} two END".to_owned(), links)),
            (2, ("Old".to_owned(), names(&[("Before", 0), ("In", 2)]))),
        ]);
        let mut unknown = HashSet::new();
        distribute_starts(&mut paragraphs, &[0, 1, 2], &mut linked, &mut unknown);
        assert_eq!(paragraphs[0].starts, names(&[("Start", 0), ("Two", 5)]));
        assert_eq!(paragraphs[1].starts, names(&[("End", 2), ("Far", 3)]));
        assert_eq!(paragraphs[2].starts, names(&[("Before", 0)]));
        assert_eq!(unknown, HashSet::from(["In".to_owned()]));

        let mut paragraphs = [part("One\u{fffc} t", true)];
        let links = names(&[("Before", 3), ("Behind", 4)]);
        let mut linked = HashMap::from([(0, ("One2 t".to_owned(), links))]);
        let mut unknown = HashSet::new();
        distribute_starts(&mut paragraphs, &[0], &mut linked, &mut unknown);
        assert_eq!(paragraphs[0].starts, names(&[("Before", 3)]));
        assert_eq!(unknown, HashSet::from(["Behind".to_owned()]));

        let mut typed_behind = [part("", true), part("New", false)];
        let mut linked = HashMap::from([(0, (String::new(), names(&[("Empty", 0)])))]);
        distribute_starts(&mut typed_behind, &[0, 1], &mut linked, &mut unknown);
        assert_eq!(typed_behind[0].starts, names(&[("Empty", 0)]));
    }

    #[test]
    fn a_place_inside_a_unit_is_no_place() {
        let wide = Paragraph {
            spans: vec![span((0, 3), (1, 2), true)],
            ..Default::default()
        };
        assert_eq!(wide.position(0), Some(1));
        assert_eq!(wide.position(1), None);
        assert_eq!(wide.position(3), Some(2));
    }
}
