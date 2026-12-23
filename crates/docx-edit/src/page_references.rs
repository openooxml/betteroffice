use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Weak};

use docx_layout::types::{BlockId, Layout, MeasuredBlock};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};

use crate::identity::{ParagraphRef, SourceIndex, SourceStoryKind};
use crate::ops::utf16_len;
use crate::{EditingDoc, StoryRange};

mod fields;

pub(crate) use fields::field_update;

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
    tabs: usize,
    after_tab: bool,
    references: u32,
}

struct Entry {
    paragraph: u32,
    text_tabs: Option<usize>,
    bookmark: String,
    cached: String,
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

#[derive(Default)]
struct Field {
    code: String,
    locked: bool,
    first: u32,
    toc: bool,
    result: bool,
    entry: Option<Entry>,
}

#[derive(Default)]
struct Scan {
    links: HashMap<u32, Vec<(String, u32)>>,
    pending: Vec<String>,
    seen: HashMap<String, u32>,
    repeated: HashSet<String>,
    refused: HashSet<String>,
    /// Marks name the paragraph, so lines with several page references are skipped.
    entries: HashMap<u32, Entry>,
    contents: HashSet<u32>,
    stack: Vec<Field>,
    pos: Position,
}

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

    fn begin(&mut self, node: &XmlElement) {
        self.stack.push(Field {
            first: self.pos.paragraph,
            locked: node.has_flag(Some("w"), "fldLock"),
            ..Field::default()
        });
    }

    fn separate(&mut self) {
        let Some((field, outer)) = self.stack.split_last_mut() else {
            return;
        };
        field.result = true;
        let kind = docx_parse::parse_field_type(&field.code);
        field.toc = kind == "TOC";
        if field.toc {
            self.contents.extend(field.first..=self.pos.paragraph);
        } else if kind == "PAGEREF" {
            self.pos.references += 1;
            if field.locked
                || !outer.iter().any(|parent| parent.toc)
                || outer.iter().any(|parent| parent.toc && parent.locked)
            {
                return;
            }
            let Some(bookmark) = reference(&field.code) else {
                return;
            };
            field.entry = Some(Entry {
                paragraph: self.pos.paragraph,
                text_tabs: self.pos.after_tab.then_some(self.pos.tabs),
                bookmark,
                cached: String::new(),
            });
        }
    }

    fn end(&mut self) {
        let Some(field) = self.stack.pop() else {
            return;
        };
        if !field.result && docx_parse::parse_field_type(&field.code) == "PAGEREF" {
            self.pos.references += 1;
        }
        if let Some(mut entry) = field.entry
            && !entry.cached.is_empty()
            && entry.paragraph == self.pos.paragraph
        {
            if entry.cached.contains('\t') {
                entry.text_tabs = None;
            }
            self.entries.insert(self.pos.paragraph, entry);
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
            if let Some(entry) = self.entries.get_mut(&self.pos.paragraph) {
                entry.text_tabs = None;
            }
            self.pos.tabs += text.matches('\t').count();
            self.pos.after_tab = text.ends_with('\t');
            self.pos.offset += utf16_len(text);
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
            self.children(node, true, false);
            if self.pos.references > 1 {
                self.entries.remove(&ordinal);
            }
            return;
        }
        if !in_paragraph {
            self.children(node, false, false);
            return;
        }
        if name == "fldChar" && node.attribute(Some("w"), "fldCharType") == Some("end") {
            self.end();
            return;
        }
        if !matches!(name, "r" | "rPr" | "t")
            && let Some(field) = self.stack.last_mut()
        {
            field.entry = None;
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
                self.end();
            }
            "t" | "delText" => {
                let text = node.text_content();
                self.advance(&text);
                if let Some(entry) = self.stack.last_mut().and_then(|f| f.entry.as_mut()) {
                    entry.cached.push_str(&text);
                }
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

struct Number {
    range: StoryRange,
    field: bool,
    prefix: String,
    suffix: String,
    shown: String,
}

pub(crate) struct References {
    numbers: Vec<(Number, Target)>,
    /// Lines with an entry whose number stays as it is.
    pub(crate) skipped: Vec<String>,
}

type Labels = Vec<String>;

impl References {
    #[cfg(test)]
    pub(crate) fn headings(&self) -> impl Iterator<Item = &str> {
        let targets = self.numbers.iter().map(|(_, target)| target);
        targets.map(|target| target.paragraph.as_str())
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
        for (index, (_, target)) in self.numbers.iter().enumerate() {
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
        labels
    }

    fn changes(&self, from: &[String], to: &[String]) -> Vec<(StoryRange, String)> {
        let mut changes = Vec::new();
        let mut story = "";
        let mut shift = 0_i64;
        for (((entry, _), old), new) in self.numbers.iter().zip(from).zip(to) {
            if story != entry.range.story {
                story = &entry.range.story;
                shift = 0;
            }
            if old != new {
                let at = (i64::from(entry.range.start) + shift) as u32;
                let len = if entry.field { 1 } else { utf16_len(old) };
                changes.push((
                    StoryRange::new(story, at, at + len),
                    format!("{}{}{}", entry.prefix, new, entry.suffix),
                ));
            }
            if !entry.field {
                shift += i64::from(utf16_len(old)) - i64::from(utf16_len(&entry.shown));
            }
        }
        changes
    }

    pub(crate) fn settle(
        &self,
        copy: &EditingDoc,
        mut layout: impl FnMut(&Self, &[String]) -> Option<Labels>,
    ) -> Option<Vec<(StoryRange, String)>> {
        let initial: Labels = self
            .numbers
            .iter()
            .map(|(number, _)| number.shown.clone())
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
            if copy.write_page_numbers(&changes).ok()? != changes.len() {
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
