use std::collections::BTreeSet;
use std::ops::Range;

use docx_parse::namespaces::MC;
use docx_parse::{XmlElement, XmlNode, element_span};

use super::text::Hunk;
use super::*;

struct Run<'a> {
    element: &'a XmlElement,
    units: Range<u32>,
    bytes: Range<usize>,
}

struct Paragraph<'a> {
    name: &'a str,
    ns: Namespaces,
    runs: Vec<Run<'a>>,
}

impl<'a> Paragraph<'a> {
    fn read(p: &'a XmlElement, mut ns: Namespaces, source: Option<&str>) -> Option<Self> {
        ns.enter(p);
        let mut runs = Vec::new();
        let mut offset = 0;
        let count = p.child_elements().count();
        let spans = match source {
            Some(xml) => xml::child_spans(xml, count)?,
            None => vec![0..0; count],
        };
        for (element, bytes) in p.child_elements().zip(spans) {
            if element.matches_name("w", "r") {
                let start = offset;
                for child in element.child_elements() {
                    offset += length(child);
                }
                runs.push(Run {
                    element,
                    units: start..offset,
                    bytes,
                });
            }
        }
        Some(Self {
            name: &p.name,
            ns,
            runs,
        })
    }

    fn at(&self, offset: u32) -> Option<&Run<'a>> {
        self.runs
            .get(self.runs.partition_point(|r| r.units.end <= offset))
    }

    fn pieces(&self, span: Range<u32>, deleted: bool) -> impl Iterator<Item = &Run<'a>> {
        let first = self.runs.partition_point(|r| r.units.end <= span.start);
        self.runs[first..]
            .iter()
            .take_while(move |r| !span.is_empty() && r.units.start < span.end)
            .filter(move |r| deleted || !r.units.is_empty())
    }

    fn properties(&self, offset: u32) -> Option<BTreeMap<String, String>> {
        let run = self.at(offset)?.element;
        let mut ns = self.ns.clone();
        ns.enter(run);
        let mut result = BTreeMap::new();
        if let Some(rpr) = run.child("w", "rPr") {
            ns.enter(rpr);
            for child in rpr.child_elements() {
                let key = child.local_name().to_owned();
                xml::canonical(child, &mut ns, result.entry(key).or_default());
            }
        }
        Some(result)
    }
}

fn length(child: &XmlElement) -> u32 {
    match child.local_name() {
        "t" => xml::run_text(child).encode_utf16().count() as u32,
        "tab" | "softHyphen" | "noBreakHyphen" | "br" => 1,
        _ => 0,
    }
}

impl Run<'_> {
    fn piece(&self, span: &Range<u32>, deleted: bool) -> XmlElement {
        let mut run = self.element.clone();
        let mut offset = self.units.start;
        run.children.retain_mut(|node| {
            let XmlNode::Element(child) = node else {
                return true;
            };
            let start = offset;
            offset += length(child);
            let text = child.local_name() == "t";
            if text && deleted {
                child.name = format!("{}delText", child.name.trim_end_matches('t'));
            }
            if offset == start {
                return child.local_name() == "rPr"
                    || span.contains(&start)
                    || (start == self.units.end && span.end == start);
            }
            if offset <= span.start || start >= span.end {
                return false;
            }
            if text {
                if span.start <= start && offset <= span.end {
                    return true;
                }
                let raw = child.text_content();
                let range = span.start.saturating_sub(start)..span.end.min(offset) - start;
                let byte = |offset| {
                    let mut units = 0;
                    for (i, ch) in raw.char_indices() {
                        if ch == '\n' && raw[..i].ends_with('\r') {
                            continue;
                        }
                        if units == offset {
                            return i;
                        }
                        units += ch.len_utf16() as u32;
                    }
                    raw.len()
                };
                let value = &raw[byte(range.start)..byte(range.end)];
                if (start < span.start && value.starts_with(char::is_whitespace))
                    || (span.end < offset && value.ends_with(char::is_whitespace))
                {
                    child
                        .attributes
                        .insert("xml:space".into(), "preserve".into());
                }
                child.children = vec![XmlNode::Text(value.to_owned())];
            }
            true
        });
        run
    }
}

fn strip_ignorable(rpr: &mut XmlElement, ns: &mut Namespaces) {
    let mark = ns.enter(rpr);
    rpr.attributes
        .retain(|key, _| ns.resolve(key, true) != (Some(MC), "Ignorable"));
    ns.leave(mark);
}

pub(super) fn bind(element: &mut XmlElement, source: &Namespaces, target: &Namespaces) {
    fn collect(element: &XmlElement, prefixes: &mut BTreeSet<String>) {
        prefixes.insert(element.namespace_prefix().unwrap_or("").to_owned());
        for key in element.attributes.keys() {
            if let Some((prefix, _)) = key.split_once(':')
                && !matches!(prefix, "xmlns" | "xml")
            {
                prefixes.insert(prefix.to_owned());
            }
        }
        for child in element.child_elements() {
            collect(child, prefixes);
        }
    }
    let mut prefixes = BTreeSet::new();
    collect(element, &mut prefixes);
    for prefix in prefixes {
        if let Some(uri) = source.uri(&prefix)
            && target.uri(&prefix) != Some(uri)
        {
            let key = if prefix.is_empty() {
                "xmlns".to_owned()
            } else {
                format!("xmlns:{prefix}")
            };
            element
                .attributes
                .entry(key)
                .or_insert_with(|| uri.to_owned());
        }
    }
}

fn add_child(raw: &str, parent: &XmlElement, child: &str, first: bool) -> Option<String> {
    if let Some(open) = raw.strip_suffix("/>") {
        return Some(format!("{open}>{child}</{}>", parent.name));
    }
    let at = if first && parent.child_elements().next().is_some() {
        element_span(raw, &[0])?.start
    } else {
        raw.rfind("</")?
    };
    Some(format!("{}{child}{}", &raw[..at], &raw[at..]))
}

fn marked_properties(raw: &str, ppr: &XmlElement, mark: &str, binding: &str) -> Option<String> {
    for (index, child) in ppr.child_elements().enumerate() {
        if child.matches_name("w", "rPr") {
            let span = element_span(raw, &[index as u32])?;
            let marked = add_child(&raw[span.clone()], child, mark, true)?;
            return Some(format!(
                "{}{marked}{}",
                &raw[..span.start],
                &raw[span.end..]
            ));
        }
    }
    let rpr = format!("<w:rPr{binding}>{mark}</w:rPr>");
    add_child(raw, ppr, &rpr, false)
}

fn deleted_run(raw: &str, run: &XmlElement, output: &mut String) -> Option<()> {
    let spans = xml::child_spans(raw, run.child_elements().count())?;
    let mut cursor = 0;
    for (child, span) in run.child_elements().zip(spans) {
        if !child.matches_name("w", "t") {
            continue;
        }
        let text = &raw[span.clone()];
        let prefix = child.name.strip_suffix('t')?;
        let start = 1 + prefix.len();
        output.push_str(&raw[cursor..span.start]);
        output.push_str(text.get(..start)?);
        output.push_str("delText");
        let mut from = start + 1;
        if !text.ends_with("/>") {
            let end = text.rfind("</")? + 2 + prefix.len();
            output.push_str(text.get(from..end)?);
            output.push_str("delText");
            from = end + 1;
        }
        output.push_str(text.get(from..)?);
        cursor = span.end;
    }
    output.push_str(&raw[cursor..]);
    Some(())
}

struct Writer<'a> {
    options: &'a ResolvedOptions,
    blank: XmlElement,
    id: u32,
    ids: Vec<RevisionNumbers>,
    output: String,
}

impl Writer<'_> {
    fn mark(
        &mut self,
        paragraph: &mut verify::ChangedParagraph,
        ns: &Namespaces,
        word: &str,
        properties: Option<(&XmlElement, &str)>,
    ) -> Option<String> {
        let mut nested = ns.clone();
        if let Some((ppr, _)) = properties {
            if ppr.has_child("w", "sectPr") {
                return None;
            }
            nested.enter(ppr);
            if let Some(rpr) = ppr.child("w", "rPr") {
                nested.enter(rpr);
            }
        }
        let binding = if ns.uri("w") == Some(word) && nested.uri("w") == Some(word) {
            String::new()
        } else {
            format!(r#" xmlns:w="{word}""#)
        };
        self.blank.attributes.clear();
        if !binding.is_empty() {
            self.blank.attributes.insert("xmlns:w".into(), word.into());
        }
        let Some(kind) = paragraph.mark else {
            return Some(properties.map_or("", |(_, raw)| raw).to_owned());
        };
        let name = if kind == Whole::Deletion {
            "del"
        } else {
            "ins"
        };
        let mark = self.revision(name).to_xml();
        paragraph.mark_id = Some(self.id);
        match properties {
            Some((ppr, raw)) => marked_properties(raw, ppr, &mark, &binding),
            None => Some(format!("<w:pPr{binding}><w:rPr>{mark}</w:rPr></w:pPr>")),
        }
    }

    fn marked_pair(
        &mut self,
        paragraph: &mut verify::ChangedParagraph,
        raw: &str,
        (left, ns): (&XmlElement, &Namespaces),
        (mut copied, revised_ns): (Option<XmlElement>, &Namespaces),
    ) -> Option<String> {
        let kind = paragraph.mark?;
        let mut local = ns.clone();
        local.enter(left);
        let word = local.resolve(&left.name, false).0?;
        let old = if let Some(ppr) = left.child("w", "pPr") {
            if left.child_elements().next()? != ppr {
                return None;
            }
            Some((ppr, element_span(raw, &[0])?))
        } else {
            None
        };
        let serialized;
        let properties = if kind == Whole::Insertion {
            if let Some(ppr) = &mut copied {
                bind(ppr, revised_ns, &local);
                serialized = ppr.to_xml();
                Some((&*ppr, serialized.as_str()))
            } else {
                None
            }
        } else {
            old.as_ref().map(|(ppr, span)| (*ppr, &raw[span.clone()]))
        };
        let ppr = self.mark(paragraph, &local, word, properties)?;
        if let Some((_, span)) = old {
            Some(format!("{}{ppr}{}", &raw[..span.start], &raw[span.end..]))
        } else {
            add_child(raw, left, &ppr, true)
        }
    }

    fn whole(
        &mut self,
        whole: Whole,
        raw: &str,
        element: &XmlElement,
        mut ns: Namespaces,
        paragraph: &mut verify::ChangedParagraph,
    ) -> Option<()> {
        ns.enter(element);
        let word = ns.resolve(&element.name, false).0?;
        let deletion = whole == Whole::Deletion;
        let name = if deletion { "del" } else { "ins" };
        if paragraph.mark.is_none() && !element.has_child("w", "r") {
            self.output.push_str(raw);
            self.ids.push(RevisionNumbers::default());
            return Some(());
        }
        let spans = xml::child_spans(raw, element.child_elements().count())?;
        let first = spans.first().map_or_else(
            || raw.rfind("</").or_else(|| raw.rfind("/>")),
            |span| Some(span.start),
        )?;
        let empty = raw.ends_with("/>");
        let end = if empty { first } else { raw.rfind("</")? };
        self.output.push_str(&raw[..first]);
        if empty {
            self.output.push('>');
        }
        let mut cursor = first;
        let properties = if let Some(ppr) = element.child("w", "pPr") {
            let span = spans.first()?;
            if element.child_elements().next()? != ppr {
                return None;
            }
            cursor = span.end;
            Some((ppr, &raw[span.clone()]))
        } else {
            None
        };
        let marked = self.mark(paragraph, &ns, word, properties)?;
        self.output.push_str(&marked);
        let mut ids = RevisionNumbers::default();
        if element.has_child("w", "r") {
            let wrapper = self.revision(name).to_xml();
            self.output.push_str(wrapper.strip_suffix("/>")?);
            self.output.push('>');
            if deletion {
                ids.deletion = Some(self.id);
                for (child, span) in element.child_elements().zip(spans) {
                    if child.matches_name("w", "r") {
                        self.output.push_str(raw.get(cursor..span.start)?);
                        deleted_run(&raw[span.clone()], child, &mut self.output)?;
                        cursor = span.end;
                    }
                }
            } else {
                ids.insertion = Some(self.id);
            }
            self.output.push_str(raw.get(cursor..end)?);
            self.output.push_str(&format!("</w:{name}>"));
        } else {
            self.output.push_str(raw.get(cursor..end)?);
        }
        self.ids.push(ids);
        if empty {
            self.output.push_str(&format!("</{}>", element.name));
        } else {
            self.output.push_str(&raw[end..]);
        }
        Some(())
    }

    fn revision(&mut self, name: &str) -> XmlElement {
        self.id = self.id.saturating_add(1);
        let mut element = self.blank.clone();
        element.name = format!("w:{name}");
        for (key, value) in [
            ("w:id", self.id.to_string()),
            ("w:author", self.options.author.clone()),
            ("w:date", self.options.date.clone()),
        ] {
            element.attributes.insert(key.to_owned(), value);
        }
        element
    }

    fn properties(&self, run: &XmlElement) -> XmlElement {
        if let Some(rpr) = run.child("w", "rPr") {
            let mut element = rpr.clone();
            // Reserve a childless rPr for absent properties when resolving the change.
            if element.children.is_empty() {
                element.children.push(XmlNode::Text(" ".into()));
            }
            return element;
        }
        self.blank.clone()
    }

    fn paragraph(
        &mut self,
        source: &str,
        pair: &PairDiff,
        left: &Paragraph<'_>,
        right: &Paragraph<'_>,
        format_ids: &mut Vec<u32>,
    ) -> Option<()> {
        let word = left.ns.resolve(left.name, false).0?;
        self.blank.attributes.clear();
        if left.ns.uri("w") != Some(word) {
            self.blank.attributes.insert("xmlns:w".into(), word.into());
        }
        let mut cursor = left.runs.first().map_or_else(
            || source.rfind("</").or_else(|| source.rfind("/>")),
            |r| Some(r.bytes.start),
        )?;
        self.output.push_str(&source[..cursor]);
        let empty = source[cursor..].starts_with("/>");
        if empty {
            self.output.push('>');
        }
        let mut edits: Vec<_> = pair.hunks.iter().map(|h| (h, false)).collect();
        for span in &pair.formatting {
            let inside = pair
                .hunks
                .iter()
                .any(|h| h.original.contains(&span.original.start));
            if !inside {
                edits.push((span, true));
            }
        }
        edits.sort_by_key(|(h, _)| (h.original.start, h.original.end));
        let len = left.runs.last().map_or(0, |r| r.units.end);
        let end = Hunk {
            original: len..len,
            revised: 0..0,
        };
        let mut offset = 0;
        for (edit, formatting) in edits.into_iter().chain([(&end, false)]) {
            let kept = offset..edit.original.start;
            for run in left.pieces(kept.clone(), false) {
                if cursor < run.bytes.start {
                    self.output.push_str(&source[cursor..run.bytes.start]);
                }
                if kept.start <= run.units.start && kept.end >= run.units.end {
                    self.output.push_str(&source[run.bytes.clone()]);
                } else {
                    self.output.push_str(&run.piece(&kept, false).to_xml());
                }
                cursor = run.bytes.end;
            }
            offset = edit.original.end;
            if edit.original.is_empty() && edit.revised.is_empty() {
                break;
            }
            let mut numbers = RevisionNumbers::default();
            for run in left.pieces(edit.original.clone(), !formatting) {
                if cursor < run.bytes.start {
                    self.output.push_str(&source[cursor..run.bytes.start]);
                }
                cursor = run.bytes.end;
                let mut piece = run.piece(&edit.original, !formatting);
                if !formatting {
                    if numbers.deletion.is_none() {
                        let wrapper = self.revision("del").to_xml();
                        numbers.deletion = Some(self.id);
                        self.output.push_str(wrapper.strip_suffix("/>")?);
                        self.output.push('>');
                    }
                    self.output.push_str(&piece.to_xml());
                    continue;
                }
                let mut change = self.revision("rPrChange");
                format_ids.push(self.id);
                let target = right.at(edit.revised.start)?.element;
                let mut old = self.properties(&piece);
                let mut new = self.properties(target);
                let mut original = left.ns.clone();
                original.enter(run.element);
                let mut revised = right.ns.clone();
                revised.enter(target);
                strip_ignorable(&mut new, &mut revised);
                bind(&mut new, &revised, &original);
                let mut nested = original.clone();
                nested.enter(&new);
                if nested.uri("w") != Some(word) {
                    change.attributes.insert("xmlns:w".into(), word.into());
                }
                nested.enter(&change);
                bind(&mut old, &original, &nested);
                change.children.push(XmlNode::Element(old));
                new.children.push(XmlNode::Element(change));
                piece
                    .children
                    .retain(|n| !matches!(n, XmlNode::Element(e) if e.local_name() == "rPr"));
                piece.children.insert(0, XmlNode::Element(new));
                self.output.push_str(&piece.to_xml());
                if self.output.len() > self.options.limits.max_expanded_bytes {
                    return None;
                }
            }
            if formatting {
                continue;
            }
            if numbers.deletion.is_some() {
                self.output.push_str("</w:del>");
            }
            if !edit.revised.is_empty() {
                let mut wrapper = self.revision("ins");
                numbers.insertion = Some(self.id);
                for run in right.pieces(edit.revised.clone(), false) {
                    let mut piece = run.piece(&edit.revised, false);
                    piece
                        .attributes
                        .retain(|key, _| key == "xmlns" || key.starts_with("xmlns:"));
                    let mut ns = right.ns.clone();
                    ns.enter(&piece);
                    for node in &mut piece.children {
                        if let XmlNode::Element(rpr) = node
                            && rpr.matches_name("w", "rPr")
                        {
                            strip_ignorable(rpr, &mut ns);
                        }
                    }
                    bind(&mut piece, &right.ns, &left.ns);
                    wrapper.children.push(XmlNode::Element(piece));
                }
                self.output.push_str(&wrapper.to_xml());
            }
            self.ids.push(numbers);
        }
        if empty {
            self.output.push_str(&format!("</{}>", left.name));
        } else {
            self.output.push_str(&source[cursor..]);
        }
        Some(())
    }
}

fn write(
    inspection: &mut ComparisonInspection,
    expected: &mut ComparePostconditions,
    options: &ResolvedOptions,
    diagnostics: &mut Diagnostics,
) -> Option<Vec<u8>> {
    let part = &expected.document_part;
    let original = inspection.original.part(part)?;
    let revised = inspection.revised.part(part)?;
    let source = std::str::from_utf8(original).ok()?;
    let a = package::parse(original, part)?;
    let b = package::parse(revised, part)?;
    let root = a.root()?;
    let before = xml::BodyIndex::new(root, source)?;
    let after = xml::BodyIndex::new(b.root()?, std::str::from_utf8(revised).ok()?)?;
    let namespaces = std::cell::OnceCell::new();
    let mut writer = Writer {
        options,
        blank: package::parse(b"<w:rPr/>", part)?.roots.pop()?,
        id: xml::highest_id(root, &mut Namespaces::default()),
        ids: Vec::new(),
        output: String::with_capacity(source.len()),
    };
    let mut cursor = 0;
    for (pair, paragraph) in inspection.pairs.iter().zip(&mut expected.paragraphs) {
        let path = &inspection.original_body.paragraphs[pair.original].path;
        let target = &inspection.revised_body.paragraphs[pair.revised].path;
        let copy = |element: &XmlElement, ns: &Namespaces, diagnostics: &mut Diagnostics| {
            let mut copied = element.clone();
            let allowed = namespaces.get_or_init(|| xml::CopyNamespaces::original(root));
            if let Err(name) = allowed.strip_bookkeeping(&mut copied, ns) {
                let _ = diagnostics.block(
                    CompareDiagnosticCode::UnsupportedContent,
                    format!("the namespace of {name} cannot be copied into the original"),
                    vec![inspection.revised.at(target)],
                );
                return None;
            }
            Some(copied)
        };
        let span = before.span(source, path)?;
        let start = if pair.appended { span.end } else { span.start };
        writer.output.push_str(source.get(cursor..start)?);
        cursor = start;
        let written = if let Some(whole) = pair.whole {
            let (left, ns) = before.element(path)?;
            match whole {
                Whole::Deletion => {
                    writer.whole(whole, &source[span.clone()], left, ns, paragraph)?;
                    cursor = span.end;
                }
                Whole::Insertion => {
                    let (right, revised_ns) = after.element(target)?;
                    let mut inserted = copy(right, &revised_ns, diagnostics)?;
                    bind(&mut inserted, &revised_ns, &ns);
                    writer.whole(whole, &inserted.to_xml(), &inserted, ns, paragraph)?;
                }
            }
            let (code, message) = match whole {
                Whole::Deletion => (
                    CompareDiagnosticCode::ParagraphDeletion,
                    "a whole paragraph was deleted",
                ),
                Whole::Insertion => (
                    CompareDiagnosticCode::ParagraphInsertion,
                    "a whole paragraph was inserted",
                ),
            };
            let hunk = pair.hunks.first()?;
            diagnostics
                .push(
                    code,
                    Severity::Info,
                    message.into(),
                    vec![
                        inspection.original.span(path, hunk.original.clone()),
                        inspection.revised.span(target, hunk.revised.clone()),
                    ],
                )
                .ok()?;
            Some(())
        } else {
            let raw = &source[span.clone()];
            let (left, ns) = before.element(path)?;
            let (right, revised_ns) = after.element(target)?;
            let right_runs = Paragraph::read(right, revised_ns, None)?;
            let marked;
            let parsed;
            let (raw, left) = if pair.mark.is_some() {
                let copied = match (pair.mark, right.child("w", "pPr")) {
                    (Some(Whole::Insertion), Some(ppr)) => {
                        Some(copy(ppr, &right_runs.ns, diagnostics)?)
                    }
                    _ => None,
                };
                if inspection.original_body.paragraphs[pair.original]
                    .source
                    .ppr
                    != inspection.revised_body.paragraphs[pair.revised].source.ppr
                {
                    diagnostics
                        .push(
                            CompareDiagnosticCode::FormattingChange,
                            Severity::Info,
                            "paragraph properties changed".into(),
                            vec![inspection.original.at(path), inspection.revised.at(target)],
                        )
                        .ok()?;
                }
                marked =
                    writer.marked_pair(paragraph, raw, (left, &ns), (copied, &right_runs.ns))?;
                parsed = package::parse(marked.as_bytes(), part)?;
                (marked.as_str(), parsed.root()?)
            } else {
                (raw, left)
            };
            let left = Paragraph::read(left, ns, Some(raw))?;
            let right = right_runs;
            for change in &pair.formatting {
                let before = left.properties(change.original.start)?;
                let after = right.properties(change.revised.start)?;
                let names = before
                    .keys()
                    .chain(after.keys())
                    .filter(|key| before.get(*key) != after.get(*key))
                    .map(|name| format!("w:{name}"))
                    .collect::<BTreeSet<_>>();
                let names = if names.is_empty() {
                    "w:rPr".to_owned()
                } else {
                    names.into_iter().collect::<Vec<_>>().join(", ")
                };
                diagnostics
                    .push(
                        CompareDiagnosticCode::FormattingChange,
                        Severity::Info,
                        format!("run formatting changed: {names}"),
                        vec![
                            inspection.original.span(path, change.original.clone()),
                            inspection.revised.span(target, change.revised.clone()),
                        ],
                    )
                    .ok()?;
            }
            let written = writer.paragraph(raw, pair, &left, &right, &mut paragraph.format_ids);
            cursor = span.end;
            written
        };
        if writer.id > i32::MAX as u32 {
            diagnostics
                .exhausted("the original's annotation ids leave no room for the revisions".into());
            return None;
        }
        if writer.output.len() > options.limits.max_expanded_bytes {
            diagnostics.exhausted("the compared document exceeds maxExpandedBytes".into());
            return None;
        }
        written?;
    }
    writer.output.push_str(&source[cursor..]);
    expected.change_ids = writer.ids;
    drop((before, after));
    drop((a, b));
    if expected.revised.is_none()
        && !resolve::matches(writer.output.as_bytes(), original, revised, part)
    {
        return None;
    }
    let parts = &mut inspection.original.parts;
    parts.iter_mut().find(|(name, _)| name == part)?.1 = writer.output.into_bytes();
    if let Some(plan) = inspection.fonts.take() {
        let (_, table) = parts.iter_mut().find(|(name, _)| name == &plan.path)?;
        let Some(fonts) = plan.write(table, options.limits.max_expanded_bytes) else {
            diagnostics.exhausted("the compared document exceeds maxExpandedBytes".into());
            return None;
        };
        expected.fonts = Some(fonts);
    }
    ooxml_opc::rezip_parts_preserving(parts, &expected.original).ok()
}

pub(super) fn compare(
    mut inspection: ComparisonInspection,
    original: &[u8],
    revised: Option<&[u8]>,
    options: &ResolvedOptions,
    plan: ComparePlan,
    mut diagnostics: Diagnostics,
) -> EditResult<CompareOutcome> {
    let mut expected = ComparePostconditions {
        original: original.to_vec(),
        revised: revised.map(|bytes| bytes.to_vec()),
        fonts: None,
        document_part: inspection.original.document_part.clone(),
        author: options.author.clone(),
        date: options.date.clone(),
        paragraphs: plan.paragraphs,
        change_ids: Vec::new(),
    };
    let Some(bytes) = write(&mut inspection, &mut expected, options, &mut diagnostics) else {
        if !diagnostics.blocked {
            let _ = diagnostics.block(
                CompareDiagnosticCode::RoundtripMismatch,
                "resolving the tracked changes did not restore both inputs",
                vec![location(
                    CompareInput::Output,
                    Some(&expected.document_part),
                    None,
                )],
            );
        }
        return Ok(CompareOutcome::Refused(diagnostics));
    };
    drop(inspection);
    if let Err(found) = verify::verify_saved_comparison(&bytes, &expected, &options.limits) {
        for d in found {
            let _ = diagnostics.push(d.code, d.severity, d.message, d.locations);
        }
        return Ok(CompareOutcome::Refused(diagnostics));
    }
    let result = Settled::new(
        true,
        false,
        plan.changes,
        diagnostics.items,
        options.limits.max_result_bytes,
    )
    .map_err(internal)?;
    let saved = result.ok.then_some(bytes);
    Ok(CompareOutcome::Composed(result, saved))
}
