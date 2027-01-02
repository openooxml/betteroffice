use std::cell::Cell;
use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Weak};

use docx_layout::types::{BlockId, Layout, MeasuredBlock};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use yrs::{Hook, MapRef};

use crate::EditingDoc;
use crate::identity::{ParagraphRef, SourceIndex, SourceStoryKind};
use crate::ops::utf16_len;

mod alone;
mod fields;
#[cfg(feature = "pdf")]
pub(crate) mod pdf;
mod shown;

pub(crate) use alone::renumbered;
pub(crate) use fields::{field_update, rewritten};
pub(crate) use shown::{Shown, holds_unit, units_width};

impl EditingDoc {
    pub(crate) fn number_copy(&self) -> Option<Self> {
        let doc = self.fork(&self.encode_state_as_update_v1()).ok()?;
        *doc.metadata.lock().unwrap() = self.source_metadata();
        *doc.media.lock().unwrap() = self.media_table();
        doc.set_media_sources(self.media_sources());
        doc.package_depth.set(self.package_depth.get());
        Some(doc)
    }
}

pub(crate) struct Contents {
    source: Weak<SourceIndex>,
    scan: Option<Scan>,
    paragraphs: HashMap<String, HashMap<String, u32>>,
    epoch: Option<u64>,
}

impl Contents {
    pub(crate) fn new(source: &Arc<SourceIndex>) -> Self {
        Self {
            source: Arc::downgrade(source),
            scan: Scan::package(&source.bytes()),
            paragraphs: HashMap::new(),
            epoch: None,
        }
    }

    pub(crate) fn matches(&self, source: &Arc<SourceIndex>) -> bool {
        self.source.as_ptr() == Arc::as_ptr(source)
    }

    pub(crate) fn sync(&mut self, doc: &EditingDoc, epoch: u64) {
        let Some(scan) = &self.scan else { return };
        if self.epoch == Some(epoch) || scan.contents.is_empty() {
            return;
        }
        self.paragraphs.clear();
        for identity in doc.paragraph_identities().paragraphs {
            if let ParagraphRef::Session { story, para_id } = identity.paragraph
                && identity
                    .source_story
                    .is_some_and(|s| s.kind == SourceStoryKind::Body)
            {
                let ids = self.paragraphs.entry(story).or_default();
                if let Some(source) = identity.source
                    && source.part_uri.trim_start_matches('/') == "word/document.xml"
                {
                    ids.insert(para_id, source.paragraph_ordinal);
                }
            }
        }
        self.epoch = Some(epoch);
    }

    pub(crate) fn contains(&self, story: &str, paragraph: &str) -> bool {
        let Some(scan) = &self.scan else { return false };
        self.paragraphs
            .get(story)
            .and_then(|ids| ids.get(paragraph))
            .is_some_and(|ordinal| scan.contents.contains(ordinal))
    }

    pub(crate) fn references(&self, doc: &EditingDoc) -> Option<References> {
        Some(fields::read(doc, self.scan.as_ref()?, &self.paragraphs))
    }
}

#[derive(Default)]
struct Position {
    paragraph: u32,
    offset: u32,
}

fn reference(instruction: &str) -> Option<String> {
    let field = docx_parse::parse_field_instruction(instruction);
    if field.field_type != "PAGEREF"
        || field.switches.iter().any(|switch| {
            !matches!(switch.switch_name.as_str(), "h" | "H") || switch.value.is_some()
        })
    {
        return None;
    }
    field.argument.filter(|name| !name.trim().is_empty())
}

/// The bookmark a page reference names, whether or not it can be updated.
fn bookmark(instruction: &str) -> String {
    let field = docx_parse::parse_field_instruction(instruction);
    field.argument.unwrap_or_default()
}

#[derive(Default)]
struct Field {
    code: String,
    locked: bool,
    first: u32,
    offset: u32,
    text: usize,
    toc: bool,
    result: bool,
    shown: bool,
}

#[derive(Default)]
struct Scan {
    links: HashMap<u32, Vec<(String, u32)>>,
    pending: Vec<String>,
    seen: HashMap<String, u32>,
    repeated: HashSet<String>,
    refused: HashSet<String>,
    /// The bookmarks of the page references that are not locked and shown, by paragraph.
    references: HashMap<u32, Vec<String>>,
    contents: HashSet<u32>,
    /// Paragraphs in a locked contents field.
    locked: HashSet<u32>,
    stack: Vec<Field>,
    pos: Position,
    /// The text of the paragraphs `links` names, one unit for a field or an object, when asked for.
    texts: Option<HashMap<u32, String>>,
    text: String,
    /// A field of the paragraph crosses the edge of a content control: no place in it is sure.
    torn: bool,
}

/// Stands in a paragraph's text where the story may hold something else.
const UNSURE: char = '\0';

impl Scan {
    fn package(bytes: &[u8]) -> Option<Self> {
        let (_, xml) =
            ooxml_opc::unzip_parts_where(bytes, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |name| {
                name == "word/document.xml"
            })
            .ok()?
            .pop()?;
        if memchr::memmem::find(&xml, b"fldChar").is_none()
            && memchr::memmem::find(&xml, b"fldSimple").is_none()
        {
            return Some(Self::default());
        }
        Self::read(&xml)
    }

    fn read(xml: &[u8]) -> Option<Self> {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        budget.record_source_ordinals();
        let document = parse_xml(xml, "word/document.xml", &mut budget).ok()?;
        let mut scan = Self::default();
        scan.walk(document.root()?.child("w", "body")?, false, false);
        scan.refused.extend(scan.pending.drain(..));
        scan.seen = HashMap::new();
        Some(scan)
    }

    fn references(&self, ordinal: u32) -> &[String] {
        self.references.get(&ordinal).map_or(&[], Vec::as_slice)
    }

    /// Whether the numbers of a paragraph are updated with its contents.
    fn updates(&self, ordinal: u32) -> bool {
        self.contents.contains(&ordinal) && !self.locked.contains(&ordinal)
    }

    fn begin(&mut self, node: &XmlElement) {
        self.stack.push(Field {
            first: self.pos.paragraph,
            offset: self.pos.offset,
            text: self.text.len(),
            locked: node.has_flag(Some("w"), "fldLock"),
            ..Field::default()
        });
    }

    fn separate(&mut self) {
        let Some(field) = self.stack.last_mut() else {
            return;
        };
        field.result = true;
        field.toc = docx_parse::parse_field_type(&field.code) == "TOC";
        if field.toc {
            let paragraphs = field.first..=self.pos.paragraph;
            if field.locked {
                self.locked.extend(paragraphs.clone());
            }
            self.contents.extend(paragraphs);
        }
    }

    fn end(&mut self, linked: bool) {
        let Some(field) = self.stack.pop() else {
            self.torn = true;
            return;
        };
        if field.shown
            && let Some(outer) = self.stack.last_mut()
        {
            outer.shown |= outer.result;
        }
        let reference = docx_parse::parse_field_type(&field.code) == "PAGEREF";
        if reference && field.shown && !field.locked {
            let references = self.references.entry(self.pos.paragraph).or_default();
            references.push(bookmark(&field.code));
        }
        // The text such a field shows is one unit of the story.
        if (reference || !linked) && !field.toc && field.first == self.pos.paragraph {
            self.pos.offset = field.offset + 1;
            if self.texts.is_some() {
                self.text.truncate(field.text);
                self.text.push('\u{fffc}');
            }
        }
    }

    fn bookmark(&mut self, key: String, linked: bool) {
        let ordinal = self.pos.paragraph;
        if self
            .seen
            .insert(key.clone(), ordinal)
            .is_some_and(|p| p != ordinal)
        {
            self.repeated.insert(key.clone());
        }
        if linked {
            self.links
                .entry(ordinal)
                .or_default()
                .push((key, self.pos.offset));
        }
    }

    fn advance(&mut self, text: &str) {
        if !text.is_empty() {
            if let Some(field) = self.stack.last_mut() {
                field.shown |= field.result;
            }
            self.pos.offset += utf16_len(text);
            if self.texts.is_some() {
                self.text.push_str(text);
            }
        }
    }

    fn walk(&mut self, node: &XmlElement, in_paragraph: bool, linked: bool) {
        let name = node.local_name();
        if name == "bookmarkStart"
            && let Some(key) = node.attribute(Some("w"), "name").filter(|s| !s.is_empty())
        {
            if in_paragraph {
                self.bookmark(key.to_owned(), linked);
            } else {
                self.pending.push(key.to_owned());
            }
        }
        if name == "txbxContent" {
            self.count_other_marks(node);
            return;
        }
        if let Some(ordinal) = node.paragraph_ordinal {
            self.pos = Position {
                paragraph: ordinal,
                ..Position::default()
            };
            for name in std::mem::take(&mut self.pending) {
                self.bookmark(name, true);
            }
            if self.stack.iter().any(|f| f.toc) {
                self.contents.insert(ordinal);
            }
            if self.stack.iter().any(|f| f.toc && f.locked) {
                self.locked.insert(ordinal);
            }
            self.text.clear();
            self.torn = false;
            self.children(node, true, false);
            if let Some(texts) = &mut self.texts
                && self.links.contains_key(&ordinal)
            {
                let text = std::mem::take(&mut self.text);
                let text = if self.torn { UNSURE.into() } else { text };
                texts.insert(ordinal, text);
            }
            return;
        }
        if !in_paragraph {
            self.children(node, false, false);
            return;
        }
        if name == "fldChar" && node.attribute(Some("w"), "fldCharType") == Some("end") {
            self.end(linked);
            return;
        }
        match name {
            "pPr" | "rPr" => {}
            "fldChar" => match node.attribute(Some("w"), "fldCharType") {
                Some("begin") => self.begin(node),
                Some("separate") => self.separate(),
                _ => {}
            },
            "instrText" => {
                if let Some(field) = self.stack.last_mut().filter(|field| !field.result) {
                    field.code.push_str(&node.text_content());
                }
            }
            "fldSimple" => {
                self.begin(node);
                self.stack.last_mut().unwrap().code = node
                    .attribute(Some("w"), "instr")
                    .unwrap_or_default()
                    .to_owned();
                self.separate();
                self.children(node, true, linked);
                self.end(linked);
            }
            "t" | "delText" => {
                self.advance(&node.text_content());
            }
            "tab" => self.advance("\t"),
            "softHyphen" => self.advance("\u{ad}"),
            "noBreakHyphen" => self.advance("\u{2011}"),
            "cr" | "sym" | "footnoteReference" | "endnoteReference" | "commentReference" => {
                self.advance("\u{fffc}");
            }
            "br" if !matches!(node.attribute(Some("w"), "type"), Some("page" | "column")) => {
                self.advance("\u{fffc}");
            }
            "drawing" | "pict" | "object" => {
                self.advance("\u{fffc}");
                self.count_other_marks(node);
            }
            // The story holds a control as one unit, in a hyperlink not always: its bookmarks stand
            // in front of it.
            "sdt" if self.texts.is_some() => {
                let outer = std::mem::take(&mut self.stack);
                let (offset, text) = (self.pos.offset, self.text.len());
                self.children(node, true, linked);
                self.torn |= !std::mem::replace(&mut self.stack, outer).is_empty();
                self.pos.offset = offset + 1;
                self.text.truncate(text);
                self.text.push(if linked { UNSURE } else { '\u{fffc}' });
                for (_, at) in self
                    .links
                    .get_mut(&self.pos.paragraph)
                    .into_iter()
                    .flatten()
                {
                    *at = (*at).min(offset);
                }
            }
            _ => self.children(node, true, linked || name == "hyperlink"),
        }
    }

    fn count_other_marks(&mut self, node: &XmlElement) {
        for child in node.child_elements() {
            if child.matches_name("w", "bookmarkStart")
                && let Some(name) = child.attribute(Some("w"), "name")
            {
                self.refused.insert(name.to_owned());
            }
            self.count_other_marks(child);
        }
    }

    fn children(&mut self, node: &XmlElement, in_paragraph: bool, linked: bool) {
        for child in node.child_elements() {
            self.walk(child, in_paragraph, linked);
        }
    }
}

#[derive(Clone)]
struct Target {
    paragraph: String,
    offset: u32,
}

/// A page reference and the text its field shows around the number.
struct Number {
    field: Hook<MapRef>,
    prefix: String,
    suffix: String,
    shown: String,
}

/// A contents line.
struct Line {
    id: String,
    text: String,
    /// Whether a number of it stays as it is.
    stays: Cell<bool>,
}

pub(crate) struct References {
    /// Each number with its target and its line.
    numbers: Vec<(Number, Target, usize)>,
    lines: Vec<Line>,
}

type Labels = Vec<String>;
/// Fields and the text each is to show.
type Changes = Vec<(Hook<MapRef>, String)>;

impl References {
    #[cfg(test)]
    pub(crate) fn headings(&self) -> impl Iterator<Item = &str> {
        let targets = self.numbers.iter().map(|(_, target, _)| target);
        targets.map(|target| target.paragraph.as_str())
    }

    /// Contents lines with a number that stays as it is.
    pub(crate) fn skipped(&self) -> Vec<String> {
        let lines = self.lines.iter().filter(|line| line.stays.get());
        lines.map(|line| line.text.clone()).collect()
    }

    /// Leaves the lines among `paragraphs` that `changes` would write as they are, and says whether
    /// there were any.
    pub(crate) fn skip(&mut self, changes: &Changes, paragraphs: &HashSet<String>) -> bool {
        let named = self.numbers.iter().filter(|(number, _, line)| {
            paragraphs.contains(&self.lines[*line].id)
                && changes.iter().any(|(field, _)| *field == number.field)
        });
        let held: HashSet<usize> = named.map(|(_, _, line)| *line).collect();
        for line in &held {
            self.lines[*line].stays.set(true);
        }
        self.numbers.retain(|(_, _, line)| !held.contains(line));
        !held.is_empty()
    }

    pub(crate) fn resolve(
        &self,
        layout: &Layout,
        measured: &[MeasuredBlock],
        current: &[String],
    ) -> Labels {
        use docx_layout::placement::{
            PlacedItem, PlacedRegion, PlacementInput, line_window_slices, place_layout,
        };

        let mut labels = current.to_vec();
        let mut requests = HashMap::<&str, Vec<(usize, u32)>>::new();
        for (index, (_, target, _)) in self.numbers.iter().enumerate() {
            requests
                .entry(&target.paragraph)
                .or_default()
                .push((index, target.offset));
        }
        let placed = place_layout(&PlacementInput {
            layout,
            measured,
            headers_footers: None,
            bands_composed: false,
            notes: &[],
        });
        for page in placed.pages {
            let items = page
                .regions
                .iter()
                .filter(|region| matches!(region.region, PlacedRegion::Body { .. }))
                .flat_map(|region| &region.items);
            for item in items {
                let PlacedItem::Paragraph(p) = item else {
                    continue;
                };
                let BlockId::Str(key) = &p.block.id else {
                    continue;
                };
                let Some(pending) = requests.get_mut(key.as_str()) else {
                    continue;
                };
                let start = p.block.pm_start.unwrap_or_default() + 1.0;
                let end = p.continued_on_next.then(|| {
                    line_window_slices(p.block, p.measure, p.lines.clone())
                        .last()
                        .map_or(start, |slice| slice.pm_end)
                });
                pending.retain(|&(index, offset)| {
                    if offset > 0 && end.is_some_and(|end| start + f64::from(offset) >= end) {
                        return true;
                    }
                    labels[index] = page.page.page_label.clone().unwrap_or_else(|| {
                        page.page
                            .section_page_number
                            .unwrap_or(u64::from(page.page.number))
                            .to_string()
                    });
                    false
                });
            }
        }
        // The target is on no page.
        for (index, _) in requests.into_values().flatten() {
            self.lines[self.numbers[index].2].stays.set(true);
        }
        labels
    }

    fn changes(&self, from: &[String], to: &[String]) -> Changes {
        self.numbers
            .iter()
            .zip(from)
            .zip(to)
            .filter(|((_, old), new)| old != new)
            .map(|(((number, ..), _), new)| {
                let value = format!("{}{new}{}", number.prefix, number.suffix);
                (number.field.clone(), value)
            })
            .collect()
    }

    pub(crate) fn settle(
        &self,
        copy: &EditingDoc,
        mut layout: impl FnMut(&Self, &[String]) -> Option<Labels>,
    ) -> Option<Changes> {
        let initial: Labels = self
            .numbers
            .iter()
            .map(|(number, ..)| number.shown.clone())
            .collect();
        if initial.is_empty() {
            return Some(Vec::new());
        }
        let mut history = vec![initial];
        loop {
            let current = history.last()?;
            let next = layout(self, current)?;
            if next == *current {
                return Some(self.changes(&history[0], current));
            }
            if history.len() == 4 || history.contains(&next) {
                return None;
            }
            let changes = self.changes(current, &next);
            if copy.write_page_numbers(&changes) != changes.len() {
                return None;
            }
            history.push(next);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hyperlink_and_between_paragraph_marks_come_from_the_file() {
        let scan = Scan::read(br#"<w:document><w:body>
            <w:p><w:r><w:t>Four</w:t></w:r><w:hyperlink><w:r><w:t>A&#x1F600;</w:t></w:r>
            <w:bookmarkStart w:name="Silver"/></w:hyperlink></w:p>
            <w:bookmarkStart w:name="Outside"/><w:txbxContent><w:p><w:bookmarkStart w:name="Box"/></w:p></w:txbxContent>
            <w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:name="Gold"/></w:p></w:tc></w:tr></w:tbl>
            <w:bookmarkStart w:name="Trailing"/></w:body></w:document>"#).unwrap();
        assert_eq!(scan.links[&0], [("Silver".to_owned(), 7)]);
        assert_eq!(scan.links[&2], [("Outside".to_owned(), 0)]);
        assert_eq!(scan.links.len(), 2);
        assert!(scan.refused.contains("Trailing") && scan.refused.contains("Box"));
        let scan = Scan::read(br#"<w:document><w:body><w:p><w:hyperlink><w:r><w:t>Two</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGEREF Gold</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>123</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkStart w:name="Silver"/>
            </w:hyperlink></w:p></w:body></w:document>"#).unwrap();
        assert_eq!(scan.links[&0], [("Silver".to_owned(), 4)]);
        assert_eq!(scan.references(0).len(), 1);
        assert!(reference(r" PAGEREF Silver \p ").is_none());
        assert!(reference(r" PAGEREF Silver \* ROMAN ").is_none());
        assert!(reference(r" PAGEREF Silver \h ").is_some());
    }

    #[test]
    fn four_changing_layouts_leave_the_live_result_alone() {
        let bytes = crate::seed::fixture::Package::new(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText>TOC</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:fldSimple w:instr="PAGEREF Silver"><w:r><w:t>99</w:t></w:r></w:fldSimple>
            <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            <w:p><w:bookmarkStart w:id="0" w:name="Silver"/>
            <w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>"#,
        )
        .bytes();
        let live = EditingDoc::new(1);
        crate::seed_from_docx(&live, &bytes).unwrap();
        let mut contents = Contents::new(&live.source_index().unwrap());
        contents.sync(&live, 0);
        let refs = contents.references(&live).unwrap();
        let mut passes = 0;
        let result = refs.settle(&live.number_copy().unwrap(), |_, _| {
            passes += 1;
            Some(vec![passes.to_string()])
        });
        assert!(result.is_none());
        assert_eq!(passes, 4);
        assert_eq!(live.save_docx().unwrap().bytes, bytes);
    }
}
