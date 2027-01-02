//! The structure tree of a tagged PDF and the objects around it.

use std::collections::HashMap;
use std::fmt::Write as _;
use std::io::Write as _;
use std::ops::Range;

use pdf_writer::types::{StructRole, TableHeaderScope};
use pdf_writer::writers::StructElement;
use pdf_writer::{Chunk, Filter, Finish, Name, Pdf, Ref, Settings, Str, TextStr, XRefFilter};

use crate::page::{Document, Element, ElementId, GlyphRun, Kid, Language, Op, Role, Structure};

use super::content::Numbered;
use super::document::{Compressed, compress, reserve_ids};
use super::navigation::{LinkPlace, NavigationWriter};
use super::validate::valid_language_tag;
use super::{MemoryBudget, PdfError};

const MAX_PACKED_OBJECTS: usize = 200;
const MAX_PACKED_BYTES: usize = 64 * 1024;
const MAX_LINK_TEXT_CHARS: usize = 1000;

/// A marked-content sequence of a page and the element that holds it.
pub(super) struct Mark {
    pub(super) ops: Range<usize>,
    pub(super) tag: &'static str,
    element: ElementId,
}

/// The structure of a document with its marks by page.
pub(super) struct Tags<'doc> {
    structure: &'doc Structure,
    pages: Vec<Vec<Mark>>,
    /// The link operations of each page and the element that holds each.
    links: Vec<Vec<(usize, ElementId)>>,
    languages: Vec<Vec<&'doc Language>>,
    /// What was written of the marks of each page, as it is read: by mark and operation.
    numbers: Vec<Vec<Numbered>>,
    charged: u64,
}

/// Words of an element in another language, an element of their own: the page and the places of
/// their sequences in its `numbers`.
struct ForeignSpan<'doc> {
    page: usize,
    numbers: Range<usize>,
    parent: ElementId,
    lang: &'doc str,
}

/// The structure of one page.
#[derive(Clone, Copy)]
pub(super) struct PageMarks<'a> {
    pub(super) content: &'a [Mark],
    pub(super) links: &'a [(usize, ElementId)],
    /// By operation and place in its text.
    pub(super) languages: &'a [&'a Language],
}

/// An object written into an object stream: its number, the stream's and its place there.
struct Packed {
    id: i32,
    stream: i32,
    index: u16,
}

/// What the catalog and the end of the file need to know of the structure.
pub(super) struct WrittenTags {
    pub(super) root: Ref,
    packed: Vec<Packed>,
    /// For each annotation of a link, in their order: its key in the parent tree and its text.
    links: Vec<Option<(i32, usize)>>,
    texts: Vec<String>,
}

impl<'doc> Tags<'doc> {
    pub(super) fn new(
        doc: &'doc Document,
        budget: &MemoryBudget,
    ) -> Result<Option<Self>, PdfError> {
        let Some(structure) = &doc.structure else {
            return Ok(None);
        };
        let mut pages: Vec<Vec<Mark>> = doc.pages.iter().map(|_| Vec::new()).collect();
        let mut links: Vec<Vec<(usize, ElementId)>> =
            doc.pages.iter().map(|_| Vec::new()).collect();
        let mut charged = 0;
        for (index, element) in structure.elements.iter().enumerate() {
            let tag = tag(element.role);
            for kid in &element.kids {
                if let Kid::Link { page, op } = kid {
                    let size = size_of::<(usize, ElementId)>() as u64;
                    budget.charge(size)?;
                    charged += size;
                    links[*page as usize].push((*op, ElementId(index as u32)));
                }
                if let Kid::Content { page, ops } = kid
                    && !ops.is_empty()
                {
                    budget.charge(size_of::<Mark>() as u64)?;
                    charged += size_of::<Mark>() as u64;
                    pages[*page as usize].push(Mark {
                        ops: ops.clone(),
                        tag,
                        element: ElementId(index as u32),
                    });
                }
            }
        }
        for marks in &mut pages {
            marks.sort_unstable_by_key(|mark| mark.ops.start);
        }
        links.iter_mut().for_each(|links| links.sort_unstable());
        let mut languages: Vec<Vec<&Language>> = doc.pages.iter().map(|_| Vec::new()).collect();
        for part in &structure.languages {
            if valid_language_tag(&part.lang) {
                budget.charge(size_of::<&Language>() as u64)?;
                charged += size_of::<&Language>() as u64;
                languages[part.page as usize].push(part);
            }
        }
        for parts in &mut languages {
            parts.sort_by_key(|part| (part.op, part.text.start));
        }
        Ok(Some(Self {
            structure,
            pages,
            links,
            languages,
            numbers: Vec::new(),
            charged,
        }))
    }

    pub(super) fn page(&self, index: usize) -> PageMarks<'_> {
        PageMarks {
            content: &self.pages[index],
            links: &self.links[index],
            languages: &self.languages[index],
        }
    }

    /// Takes the numbered sequences of the next page.
    pub(super) fn add_numbers(&mut self, mut numbers: Vec<Numbered>) {
        numbers.sort_unstable_by_key(|number| (number.mark, number.op, number.number));
        self.charged += (numbers.len() * size_of::<Numbered>()) as u64;
        self.numbers.push(numbers);
    }

    /// The places in `numbers` of what was written for the content that begins at an operation.
    fn numbers_of(&self, page: u32, start: usize) -> Range<usize> {
        let marks = &self.pages[page as usize];
        let Ok(mark) = marks.binary_search_by_key(&start, |mark| mark.ops.start) else {
            return 0..0;
        };
        let numbers = &self.numbers[page as usize];
        let first = numbers.partition_point(|number| number.mark < mark);
        first..numbers.partition_point(|number| number.mark <= mark)
    }

    fn foreign_spans(&self) -> Vec<ForeignSpan<'doc>> {
        let mut spans: Vec<ForeignSpan<'doc>> = Vec::new();
        for (page, numbers) in self.numbers.iter().enumerate() {
            for (index, number) in numbers.iter().enumerate() {
                let Some(language) = number.language else {
                    continue;
                };
                let lang = self.languages[page][language].lang.as_str();
                let parent = self.pages[page][number.mark].element;
                match spans.last_mut() {
                    Some(last)
                        if last.page == page
                            && last.numbers.end == index
                            && numbers[index - 1].mark == number.mark
                            && last.lang == lang =>
                    {
                        last.numbers.end = index + 1;
                    }
                    _ => spans.push(ForeignSpan {
                        page,
                        numbers: index..index + 1,
                        parent,
                        lang,
                    }),
                }
            }
        }
        spans
    }

    /// Writes the structure tree. `pages` are the page objects.
    pub(super) fn write(
        self,
        writer: &mut NavigationWriter<'_, '_>,
        doc: &Document,
        pages: &[Ref],
        places: impl ExactSizeIterator<Item = LinkPlace>,
    ) -> Result<WrittenTags, PdfError> {
        let elements = &self.structure.elements;
        let count = elements.len();
        let is_foreign = |number: &&Numbered| number.language.is_some();
        let most_spans = self.numbers.iter().flatten().filter(is_foreign).count();
        let _spans = writer
            .budget
            .reserve((most_spans * size_of::<ForeignSpan<'_>>()) as u64)?;
        let spans = self.foreign_spans();
        let first = reserve_ids(writer.next, 2 + count + pages.len() + spans.len())?;
        let root = Ref::new(first);
        let document = Ref::new(first + 1);
        let element_ref = |ElementId(id): ElementId| Ref::new(first + 2 + id as i32);
        let page_marks = |page: usize| Ref::new(first + 2 + (count + page) as i32);
        let span_ref = |span: usize| Ref::new(first + 2 + (count + pages.len() + span) as i32);
        // the span that holds a number of a page
        let span_of = |page: usize, number: usize| {
            let at = spans.partition_point(|span| (span.page, span.numbers.end) <= (page, number));
            let holds =
                |span: &&ForeignSpan<'_>| span.page == page && span.numbers.contains(&number);
            spans.get(at).filter(holds).map(|_| at)
        };

        let _parents = writer.budget.reserve((count * size_of::<Ref>()) as u64)?;
        let mut parents = vec![document; count];
        for (index, element) in elements.iter().enumerate() {
            for kid in &element.kids {
                if let Kid::Element(id) = kid {
                    parents[id.0 as usize] = element_ref(ElementId(index as u32));
                }
            }
        }

        let place_size = size_of::<(LinkPlace, Option<(i32, usize)>)>();
        let _places = writer.budget.reserve((places.len() * place_size) as u64)?;
        let mut held: Vec<LinkPlace> = Vec::new();
        let mut links = Vec::with_capacity(places.len());
        let mut texts: Vec<String> = Vec::new();
        let mut text_of = HashMap::new();
        for place in places {
            let Some(id) = place.element else {
                links.push(None);
                continue;
            };
            let text = match text_of.get(&id) {
                Some(&text) => text,
                None => {
                    let shown = shown_text(doc, self.structure, id);
                    writer.budget.charge(shown.len() as u64)?;
                    texts.push(shown);
                    text_of.insert(id, texts.len() - 1);
                    texts.len() - 1
                }
            };
            links.push(Some(((pages.len() + held.len()) as i32, text)));
            held.push(place);
        }
        let next_key = (pages.len() + held.len()) as i32;

        let mut packer = Packer::default();
        packer.object(writer, root, pages.len() + held.len(), |chunk| {
            let mut dict = chunk.indirect(root).dict();
            dict.pair(Name(b"Type"), Name(b"StructTreeRoot"));
            dict.pair(Name(b"K"), document);
            let mut tree = dict.insert(Name(b"ParentTree")).dict();
            let mut numbers = tree.insert(Name(b"Nums")).array();
            for page in 0..pages.len() {
                numbers.item(page as i32).item(page_marks(page));
            }
            for (key, place) in (pages.len() as i32..).zip(&held) {
                if let Some(id) = place.element {
                    numbers.item(key).item(element_ref(id));
                }
            }
            numbers.finish();
            tree.finish();
            dict.pair(Name(b"ParentTreeNextKey"), next_key);
        })?;
        packer.object(writer, document, self.structure.kids.len(), |chunk| {
            let mut element = chunk.struct_element(document);
            element.kind(StructRole::Document).parent(root);
            let mut children = element.children();
            for &id in &self.structure.kids {
                children.struct_element(element_ref(id));
            }
        })?;
        held.sort_by_key(|place| place.element);
        for (index, element) in elements.iter().enumerate() {
            let own = Some(ElementId(index as u32));
            let start = held.partition_point(|place| place.element < own);
            let end = held.partition_point(|place| place.element <= own);
            let own_links = &held[start..end];
            let id = element_ref(ElementId(index as u32));
            let texts = [&element.lang, &element.alt, &element.words]
                .into_iter()
                .flatten();
            let size = element.kids.len() + texts.map(String::len).sum::<usize>();
            packer.object(writer, id, size + own_links.len() * 2, |chunk| {
                let mut written = chunk.struct_element(id);
                written.kind(role(element.role)).parent(parents[index]);
                let refs = Refs {
                    pages,
                    element: &element_ref,
                    span: &|page, number| span_of(page, number).map(|at| (at, span_ref(at))),
                };
                self.element(&mut written, element, own_links, &refs);
            })?;
        }
        for (page, numbers) in self.numbers.iter().enumerate() {
            let id = page_marks(page);
            let _holders = writer
                .budget
                .reserve((numbers.len() * size_of::<Ref>()) as u64)?;
            packer.object(writer, id, numbers.len(), |chunk| {
                let mut holders = vec![root; numbers.len()];
                for (index, number) in numbers.iter().enumerate() {
                    holders[number.number as usize] = span_of(page, index).map_or_else(
                        || element_ref(self.pages[page][number.mark].element),
                        span_ref,
                    );
                }
                chunk.indirect(id).array().items(holders);
            })?;
        }
        for (index, span) in spans.iter().enumerate() {
            let id = span_ref(index);
            packer.object(writer, id, span.numbers.len() + 8, |chunk| {
                let mut written = chunk.struct_element(id);
                written
                    .kind(StructRole::Span)
                    .parent(element_ref(span.parent))
                    .lang(TextStr(span.lang))
                    .page(pages[span.page]);
                let mut children = written.children();
                for number in &self.numbers[span.page][span.numbers.clone()] {
                    children.marked_content_id(number.number);
                }
            })?;
        }
        packer.flush(writer)?;

        writer.budget.release(self.charged);
        Ok(WrittenTags {
            root,
            packed: packer.packed,
            links,
            texts,
        })
    }

    fn element(
        &self,
        written: &mut StructElement<'_>,
        element: &Element,
        links: &[LinkPlace],
        refs: &Refs<'_>,
    ) {
        let pages = refs.pages;
        if let Some(lang) = element
            .lang
            .as_deref()
            .filter(|lang| valid_language_tag(lang))
        {
            written.lang(TextStr(lang));
        }
        if let Some(alt) = &element.alt {
            written.alt(TextStr(alt));
        }
        if let Some(words) = &element.words {
            written.actual_text(TextStr(words));
        }
        cell_attributes(written, element);
        if element.kids.is_empty() {
            return;
        }
        let own_page = element.kids.iter().find_map(|kid| match kid {
            Kid::Content { page, ops } if !ops.is_empty() => Some(*page),
            _ => None,
        });
        if let Some(page) = own_page {
            written.page(pages[page as usize]);
        }
        let mut children = written.children();
        for kid in &element.kids {
            match kid {
                Kid::Element(id) => {
                    children.struct_element((refs.element)(*id));
                }
                Kid::Content { ops, .. } if ops.is_empty() => {}
                Kid::Content { page, ops } => {
                    let mut last_span = None;
                    for place in self.numbers_of(*page, ops.start) {
                        let number = self.numbers[*page as usize][place].number;
                        if let Some((at, span)) = (refs.span)(*page as usize, place) {
                            if last_span.replace(at) != Some(at) {
                                children.struct_element(span);
                            }
                        } else if own_page == Some(*page) {
                            children.marked_content_id(number);
                        } else {
                            children
                                .marked_content_ref()
                                .page(pages[*page as usize])
                                .marked_content_id(number);
                        }
                    }
                }
                Kid::Link { .. } => {}
            }
        }
        for link in links {
            children
                .object_ref()
                .page(pages[link.page as usize])
                .object(link.id);
        }
    }
}

/// The objects an element may name: the pages, the other elements and, by page and number, the spans
/// of foreign words.
struct Refs<'a> {
    pages: &'a [Ref],
    element: &'a dyn Fn(ElementId) -> Ref,
    span: &'a dyn Fn(usize, usize) -> Option<(usize, Ref)>,
}

/// What a page shows of an element, shortened, with a blank where a line ends without one. The words
/// an element carries say themselves what stands before them.
fn shown_text(doc: &Document, structure: &Structure, ElementId(id): ElementId) -> String {
    let mut shown = String::new();
    let mut line = None;
    let mut open: Vec<&Kid> = structure.elements[id as usize].kids.iter().rev().collect();
    while let Some(kid) = open.pop() {
        if shown.len() > MAX_LINK_TEXT_CHARS * 4 {
            break;
        }
        match kid {
            Kid::Element(ElementId(id)) => {
                let element = &structure.elements[*id as usize];
                if let Some(alt) = &element.alt {
                    shown.push_str(alt);
                } else if let Some(words) = &element.words {
                    follow_lines(doc, &element.kids, &mut line);
                    let words = words.replace(char::is_whitespace, " ");
                    if shown.ends_with(char::is_whitespace) {
                        shown.push_str(words.trim_start());
                    } else {
                        shown.push_str(&words);
                    }
                } else {
                    open.extend(element.kids.iter().rev());
                }
            }
            Kid::Content { page, ops } => {
                let mut ops: Vec<&Op> = doc.pages[*page as usize].ops[ops.clone()]
                    .iter()
                    .rev()
                    .collect();
                while shown.len() <= MAX_LINK_TEXT_CHARS * 4
                    && let Some(op) = ops.pop()
                {
                    match op {
                        Op::Group { ops: inner, .. } => ops.extend(inner.iter().rev()),
                        Op::GlyphRun(run) => {
                            let (own_line, goes_on) = TextLine::go_on(line, run);
                            line = Some(own_line);
                            if !goes_on && shown.ends_with(|ch: char| !ch.is_whitespace()) {
                                shown.push(' ');
                            }
                            shown.push_str(&run.text);
                        }
                        _ => {}
                    }
                }
            }
            Kid::Link { .. } => {}
        }
    }
    shown.trim().chars().take(MAX_LINK_TEXT_CHARS).collect()
}

/// Follows the lines of the text an element holds.
fn follow_lines(doc: &Document, kids: &[Kid], line: &mut Option<TextLine>) {
    fn follow(ops: &[Op], line: &mut Option<TextLine>) {
        for op in ops {
            match op {
                Op::Group { ops, .. } => follow(ops, line),
                Op::GlyphRun(run) => *line = Some(TextLine::go_on(*line, run).0),
                _ => {}
            }
        }
    }
    for kid in kids {
        if let Kid::Content { page, ops } = kid {
            follow(&doc.pages[*page as usize].ops[ops.clone()], line);
        }
    }
}

/// A line of text, by the baseline and the size of its largest letters so far.
#[derive(Clone, Copy)]
struct TextLine {
    baseline: f32,
    size: f32,
}

impl TextLine {
    /// Takes a run into the line, or begins another one with it. Only letters smaller than those
    /// beside them can stand raised or lowered in a line.
    fn go_on(line: Option<Self>, run: &GlyphRun) -> (Self, bool) {
        let own = Self {
            baseline: run.origin.y,
            size: run.size,
        };
        let Some(line) = line else {
            return (own, false);
        };
        let (small, large) = if own.size > line.size {
            (line, own)
        } else {
            (own, line)
        };
        let raised = (large.baseline - small.baseline) / large.size;
        let is_script = small.size < large.size && (-0.25..=0.45).contains(&raised);
        if own.baseline == line.baseline || is_script {
            (large, true)
        } else {
            (own, false)
        }
    }
}

/// Writes what a table cell heads and how far it reaches.
fn cell_attributes(written: &mut StructElement<'_>, element: &Element) {
    let scope = match element.role {
        Role::ColumnHeader => Some(TableHeaderScope::Column),
        Role::RowHeader => Some(TableHeaderScope::Row),
        _ => None,
    };
    let spans = [element.row_span, element.col_span];
    if scope.is_none() && spans == [1, 1] {
        return;
    }
    let mut attributes = written.attributes();
    let mut table = attributes.push().table();
    if let Some(scope) = scope {
        table.scope(scope);
    }
    let [rows, columns] = spans.map(|span| i32::try_from(span).unwrap_or(i32::MAX));
    if rows > 1 {
        table.row_span(rows);
    }
    if columns > 1 {
        table.col_span(columns);
    }
}

/// Collects small objects into compressed object streams.
#[derive(Default)]
struct Packer {
    packed: Vec<Packed>,
    offsets: Vec<(i32, usize)>,
    body: Vec<u8>,
}

/// The compressed bytes of an object stream.
struct ObjectStream<'a> {
    id: i32,
    count: i32,
    first: i32,
    data: Compressed<'a>,
}

impl Packer {
    /// Adds the object `write` makes. `parts` is how many references and bytes of text it has.
    fn object(
        &mut self,
        writer: &mut NavigationWriter<'_, '_>,
        id: Ref,
        parts: usize,
        write: impl FnOnce(&mut Chunk),
    ) -> Result<(), PdfError> {
        writer.budget.check(parts as u64 * 32 + 256)?;
        let mut chunk = Chunk::with_settings(Settings { pretty: false });
        write(&mut chunk);
        let id = id.get();
        self.add(id, object_body(id, chunk.as_bytes())?, writer.budget)?;
        if self.is_full() {
            self.flush(writer)?;
        }
        Ok(())
    }

    fn flush(&mut self, writer: &mut NavigationWriter<'_, '_>) -> Result<(), PdfError> {
        if let Some(stream) = self.take(writer.next, writer.budget)? {
            let start = writer.pdf.as_bytes().len();
            stream.write(writer.pdf);
            writer.finish(start)?;
        }
        Ok(())
    }

    fn add(&mut self, id: i32, body: &[u8], budget: &MemoryBudget) -> Result<(), PdfError> {
        budget.check((self.body.len() + body.len()) as u64 * 2)?;
        self.offsets.push((id, self.body.len()));
        self.body.extend_from_slice(body);
        self.body.push(b'\n');
        Ok(())
    }

    fn is_full(&self) -> bool {
        self.offsets.len() == MAX_PACKED_OBJECTS || self.body.len() >= MAX_PACKED_BYTES
    }

    /// Compresses what was added since the last call.
    fn take<'a>(
        &mut self,
        next: &mut i32,
        budget: &'a MemoryBudget,
    ) -> Result<Option<ObjectStream<'a>>, PdfError> {
        if self.offsets.is_empty() {
            return Ok(None);
        }
        let id = reserve_ids(next, 1)?;
        let mut head = String::new();
        budget.charge((self.offsets.len() * size_of::<Packed>()) as u64)?;
        for (index, (object, offset)) in self.offsets.iter().enumerate() {
            let _ = write!(head, "{object} {offset} ");
            self.packed.push(Packed {
                id: *object,
                stream: id,
                index: index as u16,
            });
        }
        let data = compress(budget, |encoder| {
            encoder.write_all(head.as_bytes())?;
            encoder.write_all(&self.body)
        })?;
        let count = self.offsets.len() as i32;
        self.offsets.clear();
        self.body.clear();
        Ok(Some(ObjectStream {
            id,
            count,
            first: head.len() as i32,
            data,
        }))
    }
}

impl ObjectStream<'_> {
    fn write(&self, chunk: &mut Chunk) {
        let mut object = chunk.stream(Ref::new(self.id), &self.data.bytes);
        object.filter(Filter::FlateDecode);
        object.pair(Name(b"Type"), Name(b"ObjStm"));
        object.pair(Name(b"N"), self.count);
        object.pair(Name(b"First"), self.first);
    }
}

/// The value of a written indirect object.
fn object_body(id: i32, object: &[u8]) -> Result<&[u8], PdfError> {
    object
        .trim_ascii_end()
        .strip_prefix(format!("{id} 0 obj\n").as_bytes())
        .and_then(|object| object.strip_suffix(b"\nendobj"))
        .ok_or_else(|| PdfError::InvalidDocument("unreadable PDF object".into()))
}

/// What the end of a file names.
pub(super) struct Trailer<'a> {
    pub(super) catalog: Ref,
    pub(super) info: Option<Ref>,
    pub(super) id: &'a [u8],
}

impl WrittenTags {
    /// The key in the parent tree and the text of an annotation of a link.
    pub(super) fn link(&self, index: usize) -> Option<(i32, &str)> {
        let (key, text) = (*self.links.get(index)?)?;
        Some((key, &self.texts[text]))
    }

    /// Ends the file with a cross-reference stream. Every object that is no stream moves into an
    /// object stream, which makes up for what the structure adds.
    pub(super) fn end(
        self,
        pdf: Pdf,
        trailer: &Trailer<'_>,
        next: &mut i32,
        budget: &MemoryBudget,
    ) -> Result<Vec<u8>, PdfError> {
        let _places = budget.reserve(*next as u64 * 2 * size_of::<(usize, i32)>() as u64)?;
        let (mut bytes, places) = objects(pdf, *next);
        let mut packer = Packer {
            packed: self.packed,
            ..Packer::default()
        };
        let mut offsets = Vec::new();
        let mut streams = Vec::new();
        let mut kept = places.first().map_or(bytes.len(), |&(start, _)| start);
        for (index, &(start, id)) in places.iter().enumerate() {
            let end = places.get(index + 1).map_or(bytes.len(), |&(end, _)| end);
            let body = object_body(id, &bytes[start..end])?;
            if body.ends_with(b"\nendstream") {
                bytes.copy_within(start..end, kept);
                offsets.push((id, kept));
                kept += end - start;
                continue;
            }
            packer.add(id, body, budget)?;
            if packer.is_full() {
                streams.extend(packer.take(next, budget)?);
            }
        }
        streams.extend(packer.take(next, budget)?);
        let before = bytes.len();
        bytes.truncate(kept);
        for stream in streams {
            let mut chunk = Chunk::new();
            stream.write(&mut chunk);
            let grown = (bytes.len() + chunk.len()).saturating_sub(before);
            budget.check((chunk.len() + grown) as u64)?;
            offsets.push((stream.id, bytes.len()));
            bytes.extend_from_slice(chunk.as_bytes());
        }

        let id = reserve_ids(next, 1)?;
        let start = bytes.len();
        offsets.push((id, start));
        let size = id as usize + 1;
        let width = (u64::BITS - (start.max(size) as u64).leading_zeros()).div_ceil(8) as usize;
        let _table = budget.reserve((size * (width + 3)) as u64)?;
        let mut table = XrefTable {
            entries: vec![0; size * (width + 3)],
            width,
        };
        for (id, offset) in offsets {
            table.set(id as usize, 1, offset, 0);
        }
        for object in &packer.packed {
            let stream = object.stream as usize;
            table.set(object.id as usize, 2, stream, object.index);
        }
        table.link_free(size);

        let compressed = compress(budget, |encoder| encoder.write_all(&table.entries))?;
        let mut chunk = Chunk::new();
        let mut stream = chunk.stream(Ref::new(id), &compressed.bytes);
        stream.filter(Filter::FlateDecode);
        stream.pair(Name(b"Type"), Name(b"XRef"));
        stream.pair(Name(b"Size"), size as i32);
        stream.pair(Name(b"Root"), trailer.catalog);
        if let Some(info) = trailer.info {
            stream.pair(Name(b"Info"), info);
        }
        stream
            .insert(Name(b"ID"))
            .array()
            .items([Str(trailer.id), Str(trailer.id)]);
        stream
            .insert(Name(b"W"))
            .array()
            .items([1, width as i32, 2]);
        stream.finish();
        budget.check(chunk.len() as u64)?;
        bytes.extend_from_slice(chunk.as_bytes());
        bytes.extend_from_slice(format!("startxref\n{start}\n%%EOF").as_bytes());
        Ok(bytes)
    }
}

/// The written objects and where each begins, in their order in the file. `end` is a number no
/// object has.
fn objects(pdf: Pdf, end: i32) -> (Vec<u8>, Vec<(usize, i32)>) {
    let mut places = Vec::new();
    let mut bytes = pdf.finish_with_xref_stream_and_filter(Ref::new(end), |entries| {
        let width = entries.len() / (end as usize + 1);
        for (id, entry) in entries.chunks_exact(width).enumerate() {
            if entry[0] == 1 {
                let offset = entry[1..width - 2]
                    .iter()
                    .fold(0, |offset, &byte| offset << 8 | usize::from(byte));
                places.push((offset, id as i32));
            }
        }
        (Vec::new(), XRefFilter::Single(Filter::FlateDecode))
    });
    places.sort_unstable();
    if let Some((end, _)) = places.pop() {
        bytes.truncate(end);
    }
    (bytes, places)
}

/// The entries of a cross-reference stream: a type, a field of `width` bytes, a number of two.
struct XrefTable {
    entries: Vec<u8>,
    width: usize,
}

impl XrefTable {
    fn set(&mut self, id: usize, kind: u8, field: usize, number: u16) {
        let length = self.width + 3;
        let entry = &mut self.entries[id * length..][..length];
        entry[0] = kind;
        entry[1..=self.width].copy_from_slice(&(field as u64).to_be_bytes()[8 - self.width..]);
        entry[self.width + 1..].copy_from_slice(&number.to_be_bytes());
    }

    /// Links the entries no object has into the list of free ones.
    fn link_free(&mut self, size: usize) {
        let mut next = 0;
        for id in (0..size).rev() {
            if self.entries[id * (self.width + 3)] == 0 {
                self.set(id, 0, next, if id == 0 { u16::MAX } else { 0 });
                next = id;
            }
        }
    }
}

fn tag(role: Role) -> &'static str {
    match role {
        Role::Heading(0 | 1) => "H1",
        Role::Heading(2) => "H2",
        Role::Heading(3) => "H3",
        Role::Heading(4) => "H4",
        Role::Heading(5) => "H5",
        Role::Heading(_) => "H6",
        Role::Paragraph => "P",
        Role::Span => "Span",
        Role::Figure => "Figure",
        Role::Note => "Note",
        Role::Link => "Link",
        Role::Table => "Table",
        Role::Row => "TR",
        Role::ColumnHeader | Role::RowHeader => "TH",
        Role::Cell => "TD",
    }
}

fn role(role: Role) -> StructRole {
    match role {
        Role::Heading(0 | 1) => StructRole::H1,
        Role::Heading(2) => StructRole::H2,
        Role::Heading(3) => StructRole::H3,
        Role::Heading(4) => StructRole::H4,
        Role::Heading(5) => StructRole::H5,
        Role::Heading(_) => StructRole::H6,
        Role::Paragraph => StructRole::P,
        Role::Span => StructRole::Span,
        Role::Figure => StructRole::Figure,
        Role::Note => StructRole::Note,
        Role::Link => StructRole::Link,
        Role::Table => StructRole::Table,
        Role::Row => StructRole::TR,
        Role::ColumnHeader | Role::RowHeader => StructRole::TH,
        Role::Cell => StructRole::TD,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_numbers_no_object_has_are_linked_in_a_ring() {
        let mut table = XrefTable {
            entries: vec![0; 6 * 5],
            width: 2,
        };
        table.set(1, 1, 300, 0);
        table.set(3, 2, 1, 7);
        table.link_free(6);
        let entries: Vec<_> = table.entries.as_chunks::<5>().0.to_vec();
        assert_eq!(
            entries,
            [
                [0, 0, 2, 255, 255],
                [1, 1, 44, 0, 0],
                [0, 0, 4, 0, 0],
                [2, 0, 1, 0, 7],
                [0, 0, 5, 0, 0],
                [0, 0, 0, 0, 0]
            ]
        );
    }
}
