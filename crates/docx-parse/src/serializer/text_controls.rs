//! Writes each content control that holds text alone, a date, a choice or a check box among them,
//! as one paragraph, as it is when it is created.

use std::borrow::Cow;
use std::cell::OnceCell;
use std::collections::HashMap;
use std::ops::Range;

use super::part_links::targets;
use super::xml_writer::escape_xml;
use crate::paragraph_identity::{Tag, tags, unescaped};

const WORD: [&str; 2] = [
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
];
const WORD_2010: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const RELATIONSHIPS: [&str; 2] = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
];
const COMPATIBILITY: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// Whether a prefix for `space` stands for nothing else in a part that is written here.
fn one_meaning(space: &str) -> bool {
    let word = WORD.contains(&space) || space == WORD_2010;
    word || space == COMPATIBILITY || RELATIONSHIPS.contains(&space)
}

/// The settings that make a content control hold text alone.
const TEXT_ALONE: [&str; 5] = [
    "w:text",
    "w:date",
    "w:dropDownList",
    "w:comboBox",
    "w14:checkbox",
];

/// What may stand between and in the paragraphs of such a control and holds no text of its own.
const MARKS: [&str; 7] = [
    "w:bookmarkStart",
    "w:bookmarkEnd",
    "w:commentRangeStart",
    "w:commentRangeEnd",
    "w:permStart",
    "w:permEnd",
    "w:proofErr",
];

/// The tracked changes a part of a line stands in.
const CHANGES: [&str; 4] = ["w:ins", "w:del", "w:moveFrom", "w:moveTo"];

/// `xml` with every content control that holds text alone written as such a control is: its
/// paragraphs joined by a line break each, a comment, a bookmark, a picture or a note around the
/// control, and the words of a link, a field or a control in it. With it the names of what is left
/// out. `None` when each control is so already. `relationships` is the XML of the part's.
pub(super) fn with_text_controls_alone(
    xml: &str,
    relationships: &str,
) -> Option<(String, Vec<&'static str>)> {
    let (mut written, mut lost) = written_once(xml, relationships)?;
    // One in a text box in another is written after that one.
    while let Some((xml, more)) = written_once(&written, relationships) {
        written = xml;
        for name in more {
            if !lost.contains(&name) {
                lost.push(name);
            }
        }
    }
    Some((written, lost))
}

fn written_once(xml: &str, relationships: &str) -> Option<(String, Vec<&'static str>)> {
    let opens = |name: &&str| {
        let name = name.split_once(':').map_or(*name, |(_, name)| name);
        let named = |tag: &str| tag.starts_with([' ', '/', '>']);
        xml.match_indices(name)
            .any(|(at, _)| xml[..at].ends_with([':', '<']) && named(&xml[at + name.len()..]))
    };
    if !xml.contains("sdtContent") || !TEXT_ALONE.iter().any(opens) {
        return None;
    }
    let tree = Tree::read(xml, relationships)?;
    let mut written = String::with_capacity(xml.len());
    let mut from = 0;
    let mut lost = Vec::new();
    for at in 0..tree.tags.len() {
        if tree.tags[at].range.start < from {
            continue;
        }
        if let Some(control) = tree.controlled(at).and_then(|held| tree.write(at, &held)) {
            let range = tree.range(at);
            written.push_str(&xml[from..range.start]);
            written.push_str(&control.xml);
            from = range.end;
            for name in control.lost {
                if !lost.contains(&name) {
                    lost.push(name);
                }
            }
        }
    }
    (from > 0).then(|| {
        written.push_str(&xml[from..]);
        (written, lost)
    })
}

/// The tags of a part, with the names Word gives them, and for each start tag the index of the tag
/// that closes the element.
struct Tree<'a> {
    xml: &'a str,
    relationships: &'a str,
    targets: OnceCell<HashMap<String, String>>,
    tags: Vec<Tag<'a>>,
    names: Vec<Cow<'a, str>>,
    ends: Vec<usize>,
}

fn ends(tags: &[Tag<'_>]) -> Option<Vec<usize>> {
    let mut ends: Vec<usize> = (0..tags.len()).collect();
    let mut open = Vec::new();
    for (at, tag) in tags.iter().enumerate() {
        if tag.end {
            ends[open.pop()?] = at;
        } else if !tag.empty {
            open.push(at);
        }
    }
    open.is_empty().then_some(ends)
}

/// The name `name` as Word writes it: `w:` and `w14:` for the namespaces those stand for, and no
/// name of this module's for another one that a part writes so.
fn named<'a>(name: &'a str, spaces: &HashMap<&str, &str>) -> Cow<'a, str> {
    let (prefix, local) = name.split_once(':').unwrap_or(("", name));
    let space = spaces.get(prefix).copied().unwrap_or_default();
    let known = match space {
        space if WORD.contains(&space) => "w",
        WORD_2010 => "w14",
        _ if matches!(prefix, "w" | "w14") => return Cow::Owned(format!("?{name}")),
        _ => return Cow::Borrowed(name),
    };
    match prefix == known {
        true => Cow::Borrowed(name),
        false => Cow::Owned(format!("{known}:{local}")),
    }
}

impl<'a> Tree<'a> {
    /// `None` where a prefix stands for a namespace of Word's and for another one.
    fn read(xml: &'a str, relationships: &'a str) -> Option<Self> {
        let tags = tags(xml)?;
        let mut spaces: HashMap<&str, &str> = HashMap::new();
        for (key, range) in tags.iter().flat_map(|tag| &tag.attributes) {
            let prefix = key.strip_prefix("xmlns:");
            if let Some(prefix) = prefix.or((*key == "xmlns").then_some("")) {
                let space = xml[range.clone()].trim();
                let first = *spaces.entry(prefix).or_insert(space);
                if first != space && (one_meaning(first) || one_meaning(space)) {
                    return None;
                }
            }
        }
        let names = tags.iter().map(|tag| named(tag.name, &spaces)).collect();
        Some(Self {
            xml,
            relationships,
            targets: OnceCell::new(),
            ends: ends(&tags)?,
            tags,
            names,
        })
    }
}

/// What a content control that holds text alone holds.
struct Held {
    control: usize,
    content: usize,
    /// Its paragraphs, or what it holds in a line.
    parts: Vec<usize>,
    in_a_line: bool,
    /// Whether links, fields and signs may stand in it: in a check box.
    signs: bool,
}

struct Control {
    xml: String,
    lost: Vec<&'static str>,
}

/// The text of a control, and what goes around the control then.
#[derive(Default)]
struct Written {
    ahead: String,
    text: String,
    behind: String,
    lost: Vec<&'static str>,
    /// Whether the text is another one than the control held.
    changed: bool,
    /// Whether what goes behind the control belongs into a paragraph.
    in_a_line: bool,
    /// The starts in the text of comments that go on behind the control.
    goes_on: Vec<String>,
    /// What the one paragraph declares for the lines behind the first.
    declared: String,
    /// The links that one field around the control stands for.
    links: Vec<usize>,
    /// The links and the tracked changes that what is written stands in, the outer ones first.
    around: Vec<usize>,
    /// The fields that what is written stands in: whether their code has ended.
    fields: Vec<bool>,
}

impl Written {
    fn leave_out(&mut self, name: &'static str) {
        self.changed = true;
        self.lost.push(name);
    }
}

impl Tree<'_> {
    fn name(&self, at: usize) -> &str {
        &self.names[at]
    }

    fn children(&self, at: usize) -> Vec<usize> {
        let mut children = Vec::new();
        let mut next = at + 1;
        while next < self.ends[at] {
            children.push(next);
            next = self.ends[next] + 1;
        }
        children
    }

    fn child(&self, at: usize, name: &str) -> Option<usize> {
        let mut children = self.children(at).into_iter();
        children.find(|child| self.name(*child) == name)
    }

    fn range(&self, at: usize) -> Range<usize> {
        self.tags[at].range.start..self.tags[self.ends[at]].range.end
    }

    fn whole(&self, at: usize) -> &str {
        &self.xml[self.range(at)]
    }

    /// What the element `at` writes ahead of its name, `w:` as a rule.
    fn prefix(&self, at: usize) -> &str {
        let name = self.tags[at].name;
        name.find(':').map_or("", |colon| &name[..=colon])
    }

    fn opening(&self, at: usize) -> &str {
        opening(self.xml, &self.tags[at])
    }

    /// What the control that opens with the tag `at` holds, where it holds text alone and no hint:
    /// paragraphs and marks between them, on their own or in one cell, or a part of a line.
    fn controlled(&self, at: usize) -> Option<Held> {
        let tag = &self.tags[at];
        if tag.end || tag.empty || self.name(at) != "w:sdt" {
            return None;
        }
        let settings = self.child(at, "w:sdtPr")?;
        let mut kinds = self.children(settings).into_iter().map(|at| self.name(at));
        let kind = kinds.find(|name| TEXT_ALONE.contains(name))?;
        if self.shows_hint(at) {
            return None;
        }
        let content = self.child(at, "w:sdtContent")?;
        let mut holder = content;
        let held = loop {
            let held = self.children(holder);
            let cells = held.iter().copied();
            let cells: Vec<_> = cells
                .filter(|at| matches!(self.name(*at), "w:tr" | "w:tc"))
                .collect();
            match cells[..] {
                [] => break held,
                [cell] => holder = cell,
                _ => return None,
            }
        };
        let (lines, others): (Vec<_>, Vec<_>) =
            held.into_iter().partition(|at| self.name(*at) == "w:p");
        let in_a_line = lines.is_empty();
        let bare = others.iter().all(|at| {
            let name = self.name(*at);
            MARKS.contains(&name) || name == "w:tcPr"
        });
        if !in_a_line && !bare || in_a_line && holder != content {
            return None;
        }
        Some(Held {
            control: at,
            content,
            parts: if in_a_line { others } else { lines },
            in_a_line,
            signs: kind == "w14:checkbox",
        })
    }

    fn inner(&self, at: usize) -> &str {
        let tag = &self.tags[at];
        match tag.empty {
            true => "",
            false => &self.xml[tag.range.end..self.tags[self.ends[at]].range.start],
        }
    }

    /// The prefixes that the lines behind the first declare for themselves and that their content
    /// needs, for the first to declare. `None` where a line declares one of a namespace that is not
    /// known here, and where its content needs what its tag says of a prefix.
    fn declared(&self, control: usize, lines: &[usize]) -> Option<String> {
        let declares = |at: usize| {
            let attributes = self.tags[at].attributes.iter();
            let names = attributes.filter(|(name, _)| name.starts_with("xmlns"));
            names.map(|(name, range)| {
                let prefix = name.strip_prefix("xmlns:").unwrap_or_default();
                (prefix, self.xml[range.clone()].trim())
            })
        };
        let uses = |line: usize, prefix: &str| self.inner(line).contains(prefix);
        let (first, later) = lines.split_first()?;
        let mut own = declares(*first).filter(|(_, space)| !one_meaning(space));
        if own.any(|(prefix, _)| later.iter().any(|line| uses(*line, prefix))) {
            return None;
        }
        let mut declared = String::new();
        for &line in later {
            let of_ids = |prefix: &str| declares(line).any(|known| known == (prefix, WORD_2010));
            let attributes = self.tags[line].attributes.iter();
            let mut ignorable = attributes
                .filter(|(name, _)| name.ends_with(":Ignorable"))
                .flat_map(|(_, range)| self.xml[range.clone()].split_whitespace());
            if ignorable.any(|prefix| uses(line, prefix) && !of_ids(prefix)) {
                return None;
            }
            for (prefix, space) in declares(line) {
                if prefix.is_empty() || !one_meaning(space) {
                    return None;
                }
                let known = self.prefix(control).strip_suffix(':') == Some(prefix)
                    || declares(*first).any(|(known, _)| known == prefix);
                if WORD.contains(&space) && !known {
                    return None;
                }
                let declaration = format!(" xmlns:{prefix}=\"{space}\"");
                if uses(line, prefix) && !known && !declared.contains(&declaration) {
                    declared.push_str(&declaration);
                }
            }
        }
        Some(declared)
    }

    fn shows_hint(&self, control: usize) -> bool {
        let settings = self.child(control, "w:sdtPr");
        let hint = settings.and_then(|at| self.child(at, "w:showingPlcHdr"));
        let off = |at| ["0", "false", "off"].map(|off| self.opening(at).contains(off));
        hint.is_some_and(|hint| !off(hint).contains(&true))
    }

    fn write(&self, at: usize, held: &Held) -> Option<Control> {
        if !self.fields_end(held) {
            return None;
        }
        let links = self.links_around(held);
        let link = links.first().and_then(|at| self.link_field(*at));
        let mut written = Written {
            links: if link.is_some() { links } else { Vec::new() },
            ..Written::default()
        };
        if held.in_a_line {
            self.write_all(&held.parts, held, &mut written);
        } else {
            self.write_lines(held, &mut written)?;
        }
        if !written.changed {
            return None;
        }
        let control = self.range(at);
        let inner = self.tags[held.content].range.end;
        let Written {
            mut ahead,
            mut text,
            goes_on,
            behind,
            declared,
            lost,
            in_a_line,
            ..
        } = written;
        if held.in_a_line || in_a_line || link.is_some() {
            // In a line such a comment begins ahead of the control.
            for start in goes_on {
                text = text.replacen(&start, "", 1);
                ahead.push_str(&start);
            }
        }
        let close = |at: usize| format!("</{}>", self.tags[at].name);
        let end = close(held.content) + &close(at);
        let linked = |control: String| match &link {
            Some((begin, end)) => format!("{begin}{control}{end}"),
            None => control,
        };
        if held.in_a_line {
            let start = &self.xml[control.start..inner];
            let xml = ahead + &linked(format!("{start}{text}{end}")) + &behind;
            return Some(Control { xml, lost });
        }
        let first = *held.parts.first()?;
        let last = self.range(*held.parts.last()?).end;
        let own = self.child(first, "w:pPr");
        let settings = match held.parts[..] {
            [_] => own.map(|at| self.whole(at).to_owned()).unwrap_or_default(),
            [.., last] => self.settings_with_mark_of(at, own, self.child(last, "w:pPr")),
            [] => return None,
        };
        let paragraph = format!("{}{declared}>{settings}", self.opening(first));
        let paragraph_end = close(first);
        let held_to = self.tags[self.ends[held.content]].range.start;
        let (before, after) = (
            &self.xml[inner..self.range(first).start],
            &self.xml[last..held_to],
        );
        let start = &self.xml[control.start..inner];
        let xml = if in_a_line || link.is_some() {
            let control = linked(format!("{start}{text}{end}"));
            format!("{before}{paragraph}{ahead}{control}{behind}{paragraph_end}{after}")
        } else {
            let rest = &self.xml[held_to..control.end];
            format!("{ahead}{start}{before}{paragraph}{text}{paragraph_end}{after}{rest}{behind}")
        };
        Some(Control { xml, lost })
    }

    /// Whether every field that begins in the control ends in it.
    fn fields_end(&self, held: &Held) -> bool {
        let within = held.content..self.ends[held.content];
        let marks = within.filter(|at| self.name(*at) == "w:fldChar" && !self.tags[*at].end);
        let (mut begun, mut ended) = (0, 0);
        for mark in marks {
            begun += usize::from(self.opening(mark).contains("begin"));
            ended += usize::from(self.opening(mark).contains("end"));
        }
        begun == ended
    }

    /// The links that all of the control's text stands in, where they are one and the same.
    fn links_around(&self, held: &Held) -> Vec<usize> {
        let parts = match held.in_a_line {
            _ if held.signs => return Vec::new(),
            true => held.parts.clone(),
            false => {
                let lines = held.parts.iter();
                lines.flat_map(|line| self.children(*line)).collect()
            }
        };
        let textless = |at: usize| {
            let held = self.children(at).into_iter();
            let mut held = held.filter(|at| self.name(*at) != "w:rPr").peekable();
            let goes_out =
                |at| matches!(self.name(at), "w:commentReference" | "w:br") || self.is_outside(at);
            held.peek().is_some() && held.all(goes_out)
        };
        let mut links = Vec::new();
        let mut parts: Vec<_> = parts.into_iter().rev().collect();
        while let Some(at) = parts.pop() {
            match self.name(at) {
                "w:pPr" => {}
                "w:r" if textless(at) => {}
                name if MARKS.contains(&name) => {}
                name if CHANGES.contains(&name) => {
                    parts.extend(self.children(at).into_iter().rev())
                }
                _ => links.push(at),
            }
        }
        if links.iter().any(|at| self.name(*at) != "w:hyperlink") {
            return Vec::new();
        }
        if links.len() > 1 {
            // A save may have given each part of one link a relationship of its own.
            let targets = self.targets();
            let link = |at: usize| -> Vec<_> {
                let attributes = self.tags[at].attributes.iter();
                attributes
                    .map(|(name, range)| {
                        let value = &self.xml[range.clone()];
                        let target = targets.get(value).filter(|_| name.ends_with(":id"));
                        (*name, target.map_or(value, String::as_str))
                    })
                    .collect()
            };
            let first = link(links[0]);
            if links[1..].iter().any(|at| link(*at) != first) {
                return Vec::new();
            }
        }
        links
    }

    /// What begins and what ends the field that stands for the link `at` around a control, as Word
    /// writes it. A control in a `w:hyperlink` is not read.
    fn link_field(&self, at: usize) -> Option<(String, String)> {
        let value = |name: &str| {
            let mut attributes = self.tags[at].attributes.iter();
            let local = |key: &str| key.split_once(':').map_or(key, |(_, key)| key) == name;
            let (_, range) = attributes.find(|(key, _)| local(key))?;
            unescaped(self.xml, range.clone())
        };
        let target = match value("id") {
            Some(id) => Some(self.targets().get(&id)?.clone()),
            None => None,
        };
        let anchor = value("anchor");
        if target.is_none() && anchor.is_none() {
            return None;
        }
        let mut code = String::from(" HYPERLINK ");
        for (switch, value) in [
            ("", target),
            (r"\l ", anchor),
            (r"\t ", value("tgtFrame")),
            (r"\o ", value("tooltip")),
            (r"\s ", value("docLocation")),
        ] {
            if let Some(value) = value {
                let value = value.replace('\\', r"\\").replace('"', r#"\""#);
                code.push_str(&format!(r#"{switch}"{value}" "#));
            }
        }
        let history = value("history").unwrap_or_default();
        if !["1", "true", "on"].contains(&history.as_str()) {
            code.push_str(r"\h ");
        }
        let w = self.prefix(at);
        let mark = |kind| format!(r#"<{w}r><{w}fldChar {w}fldCharType="{kind}"/></{w}r>"#);
        let code = format!(
            r#"<{w}r><{w}instrText xml:space="preserve">{}</{w}instrText></{w}r>"#,
            escape_xml(&code)
        );
        Some((mark("begin") + &code + &mark("separate"), mark("end")))
    }

    /// The lines as one, with the settings of the first.
    fn write_lines(&self, held: &Held, written: &mut Written) -> Option<()> {
        let settings = |line: usize| self.child(line, "w:pPr");
        let lines = &held.parts;
        let mut all = lines.iter().filter_map(|line| settings(*line));
        if lines.len() > 1 && all.any(|at| self.child(at, "w:sectPr").is_some()) {
            return None;
        }
        written.declared = self.declared(held.control, lines)?;
        let look = |line: usize| settings(line).and_then(|at| self.look(at));
        written.changed |= lines.len() > 1;
        for (index, line) in lines.iter().copied().enumerate() {
            let own = settings(line);
            if look(line) != look(lines[0]) {
                written.leave_out("w:pPr");
            }
            let mut content = self.children(line);
            content.retain(|at| Some(*at) != own);
            self.write_all(&content, held, written);
            if let Some(next) = lines.get(index + 1) {
                written.text.push_str(&self.line_break(held.control, own));
                let mut between = Vec::new();
                let mut at = self.ends[line] + 1;
                while at < *next {
                    between.push(at);
                    at = self.ends[at] + 1;
                }
                self.write_all(&between, held, written);
            }
        }
        Some(())
    }

    fn write_all(&self, parts: &[usize], held: &Held, written: &mut Written) {
        for &at in parts {
            match self.name(at) {
                // A comment that goes on behind the control begins in it.
                "w:commentRangeStart" if !self.comment_ends_in(at, held) => {
                    written.text.push_str(self.whole(at));
                    written.goes_on.push(self.whole(at).to_owned());
                }
                name @ ("w:commentRangeStart" | "w:bookmarkStart") => {
                    written.changed = true;
                    written.in_a_line |= name == "w:commentRangeStart";
                    written.ahead.push_str(self.whole(at));
                }
                name @ ("w:commentRangeEnd" | "w:bookmarkEnd") => {
                    written.changed = true;
                    written.in_a_line |= name == "w:commentRangeEnd";
                    written.behind.push_str(self.whole(at));
                }
                "w:r" => self.write_run(at, held, written),
                "w:hyperlink" if !held.signs => {
                    written.changed = true;
                    if !written.links.contains(&at) {
                        written.leave_out("w:hyperlink");
                    }
                    written.around.push(at);
                    self.write_all(&self.children(at), held, written);
                    written.around.pop();
                }
                "w:fldSimple" if !held.signs => {
                    written.leave_out("w:fldSimple");
                    self.write_all(&self.children(at), held, written);
                }
                "w:sdt" => {
                    written.leave_out("w:sdt");
                    let content = self.child(at, "w:sdtContent");
                    let content = content.filter(|_| !self.shows_hint(at));
                    let content = content.map(|content| self.children(content));
                    self.write_all(&content.unwrap_or_default(), held, written);
                }
                "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo" | "w:smartTag" | "w:customXml"
                | "w:dir" | "w:bdo" | "w:hyperlink" | "w:fldSimple"
                    if !self.tags[at].empty =>
                {
                    let from = written.text.len();
                    written.text.push_str(self.opening(at));
                    written.text.push('>');
                    let held_from = written.text.len();
                    let behind_from = written.behind.len();
                    let outer = written.around.len();
                    if CHANGES.contains(&self.name(at)) || self.name(at) == "w:hyperlink" {
                        written.around.push(at);
                    }
                    self.write_all(&self.children(at), held, written);
                    written.around.truncate(outer);
                    if written.text.len() == held_from {
                        written.text.truncate(from);
                        if self.name(at) == "w:fldSimple" && written.behind.len() > behind_from {
                            written.leave_out("w:fldSimple");
                        }
                    } else {
                        written.text.push_str(&format!("</{}>", self.tags[at].name));
                    }
                }
                _ => written.text.push_str(self.whole(at)),
            }
        }
    }

    /// Whether the part `at` of a run is a picture or another object. An emoji is none: it has a
    /// letter to fall back to.
    fn is_object(&self, at: usize) -> bool {
        let object = |at: usize| matches!(self.name(at), "w:drawing" | "w:pict" | "w:object");
        object(at) || self.name(at) == "mc:AlternateContent" && (at..self.ends[at]).any(object)
    }

    /// Whether the part `at` of a run stands behind such a control: a note, a picture.
    fn is_outside(&self, at: usize) -> bool {
        let note = matches!(self.name(at), "w:footnoteReference" | "w:endnoteReference");
        note || self.is_object(at)
    }

    /// What each relationship of the part points at.
    fn targets(&self) -> &HashMap<String, String> {
        self.targets.get_or_init(|| targets(self.relationships))
    }

    /// Whether the comment that the mark `at` starts ends in the control too.
    fn comment_ends_in(&self, at: usize, held: &Held) -> bool {
        let id = |at: usize| {
            let mut names = self.tags[at].attributes.iter();
            let (_, range) = names.find(|(name, _)| name.ends_with(":id") || *name == "id")?;
            Some(&self.xml[range.clone()])
        };
        let mut within = held.content..self.ends[held.content];
        within.any(|end| self.name(end) == "w:commentRangeEnd" && id(end) == id(at))
    }

    /// Writes a run: its text into the control, and a comment's reference, a picture or a note as a
    /// run of its own behind the control, the last two in the link and the tracked changes they
    /// stood in. What the code of a field holds is no text.
    fn write_run(&self, at: usize, held: &Held, written: &mut Written) {
        let look = self.child(at, "w:rPr").map(|look| self.whole(look));
        let look = look.unwrap_or_default();
        let run = |look: &str, content: &str| match content {
            "" => String::new(),
            content => format!(
                "{}>{look}{content}</{}>",
                self.opening(at),
                self.tags[at].name
            ),
        };
        let (mut text, mut words) = (String::new(), String::new());
        let mut whole = true;
        for part in self.children(at) {
            whole &= match self.name(part) {
                "w:rPr" => true,
                "w:commentReference" => {
                    written.in_a_line = true;
                    written.behind.push_str(&run(look, self.whole(part)));
                    false
                }
                "w:fldChar" | "w:instrText" | "w:delInstrText" if !held.signs => {
                    let mark = self.opening(part);
                    if mark.contains("begin") {
                        written.fields.push(false);
                    } else if mark.contains("separate") {
                        written.fields.pop();
                        written.fields.push(true);
                    } else if mark.contains("end") {
                        written.fields.pop();
                    }
                    written.leave_out("w:fldChar");
                    false
                }
                _ if written.fields.contains(&false) => false,
                _ if self.is_outside(part) => {
                    let around = written.around.iter().rev();
                    let held = around.fold(run(look, self.whole(part)), |held, at| {
                        let (opening, name) = (self.opening(*at), self.tags[*at].name);
                        format!("{opening}>{held}</{name}>")
                    });
                    written.in_a_line = true;
                    written.behind.push_str(&held);
                    false
                }
                "w:sym" | "mc:AlternateContent" if !held.signs => {
                    let fallback = self.child(part, "mc:Fallback");
                    let fallback = fallback.map(|at| self.children(at)).unwrap_or_default();
                    let mut signs = (part..=self.ends[part]).filter(|at| {
                        let name = self.tags[*at].name;
                        matches!(name.rsplit(':').next(), Some("sym" | "symEx"))
                    });
                    if !fallback.is_empty() {
                        for at in fallback {
                            words.push_str(self.whole(at));
                        }
                    } else if let Some((look_of, letter)) =
                        signs.next().and_then(|sign| self.sign(at, sign, look))
                    {
                        text.push_str(&run(look, &words));
                        words.clear();
                        text.push_str(&run(&look_of, &letter));
                    } else {
                        written.leave_out("w:sym");
                    }
                    false
                }
                _ => {
                    words.push_str(self.whole(part));
                    true
                }
            };
        }
        if whole {
            written.text.push_str(self.whole(at));
            return;
        }
        written.changed = true;
        written.text.push_str(&text);
        written.text.push_str(&run(look, &words));
    }

    /// The sign `at` of the run `held_by` as a letter, and the look `look` with the sign's font.
    fn sign(&self, held_by: usize, at: usize, look: &str) -> Option<(String, String)> {
        let tag = &self.tags[at];
        let value = |name: &str| {
            let mut attributes = tag.attributes.iter();
            let local = |key: &str| key.split_once(':').map_or(key, |(_, key)| key) == name;
            let (_, range) = attributes.find(|(key, _)| local(key))?;
            Some(&self.xml[range.clone()])
        };
        let (font, code) = (value("font")?, value("char")?);
        let w = self.prefix(held_by);
        let fonts = format!(r#"<{w}rFonts {w}ascii="{font}" {w}hAnsi="{font}"/>"#);
        let held = look.strip_prefix(&format!("<{w}rPr>"));
        let held = held.and_then(|held| held.strip_suffix(&format!("</{w}rPr>")));
        let held = held.unwrap_or_default();
        let held = match held.find(&format!("<{w}rFonts")) {
            Some(from) => {
                let to = from + held[from..].find('>')? + 1;
                format!("{}{}", &held[..from], &held[to..])
            }
            None => held.to_owned(),
        };
        let style = match held.starts_with(&format!("<{w}rStyle")) {
            true => held.find('>')? + 1,
            false => 0,
        };
        let look = format!(
            "<{w}rPr>{}{fonts}{}</{w}rPr>",
            &held[..style],
            &held[style..]
        );
        Some((look, format!("<{w}t>&#x{code};</{w}t>")))
    }

    /// The tracked changes of the paragraph mark that the settings `at` hold.
    fn changed_mark(&self, at: usize) -> Vec<usize> {
        let mark = self.child(at, "w:rPr").map(|look| self.children(look));
        let changes = mark.into_iter().flatten();
        changes
            .filter(|at| {
                let name = self.name(*at);
                matches!(name, "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo")
            })
            .collect()
    }

    /// The paragraph settings `first`, their mark in the tracked changes the mark of `last` is in.
    fn settings_with_mark_of(
        &self,
        control: usize,
        first: Option<usize>,
        last: Option<usize>,
    ) -> String {
        let all = |parts: Vec<usize>| -> String {
            let parts = parts.into_iter();
            parts.map(|at| self.whole(at)).collect()
        };
        let w = self.prefix(control);
        let changed = |at: Option<usize>| at.map(|at| self.changed_mark(at)).unwrap_or_default();
        let (own, changes) = (changed(first), all(changed(last)));
        let mark = |look: Option<usize>, kept: &str| match (&*changes, kept, look) {
            ("", "", _) => String::new(),
            (changes, kept, None) => format!("<{w}rPr>{changes}{kept}</{w}rPr>"),
            (changes, kept, Some(at)) => {
                let (opening, name) = (self.opening(at), self.tags[at].name);
                format!("{opening}>{changes}{kept}</{name}>")
            }
        };
        let Some(at) = first else {
            return match &*mark(None, "") {
                "" => String::new(),
                mark => format!("<{w}pPr>{mark}</{w}pPr>"),
            };
        };
        if own.is_empty() && changes.is_empty() {
            return self.whole(at).to_owned();
        }
        let (mut ahead, mut behind) = (self.children(at), Vec::new());
        let last = |name: &str| name == "w:rPr" || name == "w:pPrChange";
        if let Some(at) = ahead.iter().position(|at| last(self.name(*at))) {
            behind = ahead.split_off(at);
        }
        let look = self.child(at, "w:rPr");
        behind.retain(|at| Some(*at) != look);
        let mut kept = look.map(|look| self.children(look)).unwrap_or_default();
        kept.retain(|at| !own.contains(at));
        let (ahead, mark, behind) = (all(ahead), mark(look, &all(kept)), all(behind));
        let (opening, name) = (self.opening(at), self.tags[at].name);
        format!("{opening}>{ahead}{mark}{behind}</{name}>")
    }

    /// The paragraph settings but those of its mark.
    fn look(&self, at: usize) -> Option<String> {
        let others = self.children(at).into_iter();
        let others = others.filter(|child| self.name(*child) != "w:rPr");
        let look: String = others.map(|child| self.whole(child)).collect();
        (!look.is_empty()).then_some(look)
    }

    /// The line break that stands for the mark of a paragraph with these settings, in the tracked
    /// changes the mark was in.
    fn line_break(&self, control: usize, settings: Option<usize>) -> String {
        let changes = settings.map(|at| self.changed_mark(at)).unwrap_or_default();
        let w = self.prefix(control);
        let content = format!("<{w}r><{w}br/></{w}r>");
        changes.into_iter().rev().fold(content, |content, at| {
            format!("{}>{content}</{}>", self.opening(at), self.tags[at].name)
        })
    }
}

/// A start tag without what closes it.
fn opening<'a>(xml: &'a str, tag: &Tag<'_>) -> &'a str {
    let tag = xml[tag.range.clone()].trim_end_matches('>');
    tag.trim_end_matches('/')
}

#[cfg(test)]
mod tests {
    use super::*;

    const INSERTED: &str = r#"<w:ins w:id="5" w:author="Ada"/>"#;

    fn run(text: &str) -> String {
        format!("<w:r><w:t>{text}</w:t></w:r>")
    }

    fn line(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    fn control(kind: &str, content: &str) -> String {
        format!("<w:sdt><w:sdtPr>{kind}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>")
    }

    /// What [`with_text_controls_alone`] makes of `xml` in a story of WordprocessingML.
    fn saved(xml: &str) -> Option<(String, Vec<&'static str>)> {
        let links = [("rId1", "a"), ("rId2", "a"), ("rId3", "b")].map(|(id, target)| {
            format!(r#"<Relationship Id="{id}" Target="{target}" TargetMode="External"/>"#)
        });
        let links = format!("<Relationships>{}</Relationships>", links.concat());
        let root = format!(r#"<w:body xmlns:w="{}" xmlns:w14="{WORD_2010}">"#, WORD[0]);
        let (saved, lost) = with_text_controls_alone(&format!("{root}{xml}</w:body>"), &links)?;
        let held = saved.strip_prefix(&root)?.strip_suffix("</w:body>")?;
        Some((held.to_owned(), lost))
    }

    /// A field that links `held` to the target of `rId1`.
    fn linked(held: &str) -> String {
        let mark = |kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = escape_xml(r#" HYPERLINK "a" \h "#);
        let code = format!(r#"<w:r><w:instrText xml:space="preserve">{code}</w:instrText></w:r>"#);
        mark("begin") + &code + &mark("separate") + held + &mark("end")
    }

    fn joined(xml: &str) -> Option<String> {
        saved(xml).map(|(xml, _)| xml)
    }

    #[test]
    fn joins_the_lines_of_a_control_that_holds_text_alone() {
        let (one, two) = (run("one"), run("two"));
        let lines = line(&one) + &line(&two);
        let single = line(&format!("{one}<w:r><w:br/></w:r>{two}"));
        let cell = |content: &str| format!("<w:tc><w:tcPr/>{content}</w:tc>");
        for kind in [
            "<w:text/>",
            r#"<w:text w:multiLine="1"/>"#,
            "<w:date></w:date>",
            "<w:dropDownList/>",
            "<w:comboBox/>",
            "<w14:checkbox/>",
        ] {
            let saved = joined(&(line("") + &control(kind, &lines)));
            assert_eq!(saved, Some(line("") + &control(kind, &single)));
            let saved = joined(&control("", &control(kind, &lines)));
            assert_eq!(saved, Some(control("", &control(kind, &single))));
            let saved = joined(&control(kind, &cell(&lines)));
            assert_eq!(saved, Some(control(kind, &cell(&single))));
        }
        let many = ["<w:p/>", &line(&one), "<w:p/>"].concat();
        let many = joined(&control("<w:text/>", &many));
        let ends = line(&format!("<w:r><w:br/></w:r>{one}<w:r><w:br/></w:r>"));
        assert_eq!(many, Some(control("<w:text/>", &ends)));
    }

    #[test]
    fn leaves_every_other_control_as_it_is() {
        let lines = line(&run("one")) + &line(&run("two"));
        let table = format!("<w:tbl><w:tr><w:tc>{lines}</w:tc></w:tr></w:tbl>");
        let cells = format!("<w:tr><w:tc>{lines}</w:tc><w:tc>{lines}</w:tc></w:tr>");
        for untouched in [
            lines.clone(),
            control("", &lines),
            control("<w:textAlignment/>", &lines),
            control("<w:text/>", &line(&run("one"))),
            control("<w:text/>", &table),
            control("<w:text/>", &cells),
            control("<w:text/>", ""),
            control("<w:showingPlcHdr/><w:text/>", &lines),
        ] {
            assert_eq!(joined(&untouched), None, "{untouched}");
        }
    }

    #[test]
    fn keeps_what_a_line_and_its_mark_hold() {
        let centred = "<w:jc/>";
        let first = format!(
            "<w:p w:id=\"1\"><w:pPr>{centred}<w:rPr>{INSERTED}<w:b/></w:rPr></w:pPr>{}</w:p>",
            run("one")
        );
        let marks = r#"<w:bookmarkStart w:id="7"/><w:permStart w:id="8"/>"#;
        let second = line(&format!(
            "<w:pPr>{centred}</w:pPr>{}<w:bookmarkEnd w:id=\"7\"/>",
            run("two")
        ));
        let xml = control("<w:text/>", &format!("{first}{marks}{second}"));
        let (written, lost) = saved(&xml).unwrap();
        let content = format!(
            "<w:p w:id=\"1\"><w:pPr>{centred}<w:rPr><w:b/></w:rPr></w:pPr>{}{}{}{}</w:p>",
            run("one"),
            r#"<w:ins w:id="5" w:author="Ada"><w:r><w:br/></w:r></w:ins>"#,
            r#"<w:permStart w:id="8"/>"#,
            run("two"),
        );
        let control = control("<w:text/>", &content);
        let (start, end) = (
            r#"<w:bookmarkStart w:id="7"/>"#,
            r#"<w:bookmarkEnd w:id="7"/>"#,
        );
        assert_eq!(written, format!("{start}{control}{end}"));
        assert!(lost.is_empty());
        let other = xml.replacen(centred, "<w:keepNext/>", 1);
        assert_eq!(saved(&other).unwrap().1, ["w:pPr"]);
    }

    #[test]
    fn joins_a_control_in_a_text_box_of_another_too() {
        let lines = |one: &str| line(one) + &line(&run("two"));
        let text = "<w:text/>";
        let single = |one: &str| line(&format!("{one}<w:r><w:br/></w:r>{}", run("two")));
        let boxed = |held: &str| format!("<w:r><w:txbxContent>{held}</w:txbxContent></w:r>");
        let inner = control(text, &lines(&run("one")));
        let saved = joined(&(control(text, &lines(&boxed(&inner))) + &inner));
        let inner = control(text, &single(&run("one")));
        assert_eq!(saved, Some(control(text, &single(&boxed(&inner))) + &inner));
    }

    #[test]
    fn carries_the_tracked_change_of_the_last_mark() {
        let marked = |mark: &str| format!("<w:pPr><w:jc/><w:rPr>{mark}<w:b/></w:rPr></w:pPr>");
        let (deleted, moved) = (r#"<w:del w:id="6"/>"#, r#"<w:moveTo w:id="7"/>"#);
        let text = "<w:text/>";
        let lines = line(&(marked(moved) + &run("one"))) + &line(&(marked(deleted) + &run("two")));
        let (written, lost) = saved(&control(text, &lines)).unwrap();
        let end = r#"<w:moveTo w:id="7"><w:r><w:br/></w:r></w:moveTo>"#;
        let single = format!("{}{}{end}{}", marked(deleted), run("one"), run("two"));
        assert_eq!(written, control(text, &line(&single)));
        assert!(lost.is_empty());
        let bare = line(&run("one")) + &line(&format!("<w:pPr><w:rPr>{deleted}</w:rPr></w:pPr>"));
        let single = format!("<w:pPr><w:rPr>{deleted}</w:rPr></w:pPr>{}", run("one"));
        let single = line(&(single + "<w:r><w:br/></w:r>"));
        assert_eq!(joined(&control(text, &bare)), Some(control(text, &single)));
        let section = line("<w:pPr><w:sectPr/></w:pPr>");
        for lines in [section.clone() + &line(""), line("") + &section] {
            assert_eq!(joined(&control(text, &lines)), None);
        }
    }

    #[test]
    fn goes_by_the_namespace_and_not_by_the_prefix() {
        let lines = line(&run("one")) + &line(&run("two"));
        let held = control("<w:text/>", &lines);
        let single = line(&format!("{}<w:r><w:br/></w:r>{}", run("one"), run("two")));
        let single = control("<w:text/>", &single);
        let root = |prefix: &str, space: &str, held: &str| {
            format!("<root xmlns:{prefix}=\"{space}\">{held}</root>")
        };
        let renamed = |held: &str| held.replace("<w:", "<x:").replace("</w:", "</x:");
        for space in WORD {
            let saved = with_text_controls_alone(&root("w", space, &held), "");
            assert_eq!(saved, Some((root("w", space, &single), Vec::new())));
            let saved = with_text_controls_alone(&root("x", space, &renamed(&held)), "");
            assert_eq!(
                saved,
                Some((root("x", space, &renamed(&single)), Vec::new()))
            );
            let bare = |held: &str| held.replace("<w:", "<").replace("</w:", "</");
            let plain = |held: &str| format!("<root xmlns=\"{space}\">{}</root>", bare(held));
            let saved = with_text_controls_alone(&plain(&held), "");
            assert_eq!(saved, Some((plain(&single), Vec::new())));
        }
        assert_eq!(
            with_text_controls_alone(&root("w", "urn:data", &held), ""),
            None
        );
        assert_eq!(with_text_controls_alone(&held, ""), None);
        // A line with a prefix of its own is closed by its own name.
        let own = |held: &str| {
            let line = format!("<x:p xmlns:x=\"{}\">", WORD[0]);
            let held = held.replacen("<w:p>", &line, 1);
            held.replacen("</w:p>", "</x:p>", 1)
        };
        let saved = with_text_controls_alone(&root("w", WORD[0], &own(&held)), "");
        assert_eq!(saved, Some((root("w", WORD[0], &own(&single)), Vec::new())));
        // What a later line declares goes along where its content needs it.
        let declared = |first: &str, attributes: &str, content: &str| {
            let second = format!("<w:p{attributes}>{content}</w:p>");
            control(
                "<w:text/>",
                &(format!("<w:p{first}>{}</w:p>", run("one")) + &second),
            )
        };
        let named = |prefix: &str, space: &str| format!(" xmlns:{prefix}=\"{space}\"");
        let (r, w14) = (named("r", RELATIONSHIPS[0]), named("w14", WORD_2010));
        let link = format!(r#"<w:hyperlink r:id="rId1">{}</w:hyperlink>"#, run("two"));
        let x = format!("<x:o/>{}", run("two"));
        // The line that Enter makes where the root declares none of them.
        let id = named("mc", COMPATIBILITY) + r#" mc:Ignorable="w14" w14:paraId="1A000001""#;
        let id = w14 + &id;
        let ignored = named("mc", COMPATIBILITY) + r#" mc:Ignorable="v""#;
        let v = format!("<v:o/>{}", run("two"));
        for (first, second, content, expected) in [
            ("", &id, &run("two"), Some("")),
            ("", &r, &link, Some(&r[..])),
            (&r, &r, &link, Some(&r)),
            ("", &format!("{id}{r}"), &link, Some(&r)),
            ("", &named("w", WORD[0]), &run("two"), Some("")),
            ("", &named("y", WORD[0]), &run("two"), None),
            ("", &ignored, &run("two"), Some("")),
            ("", &ignored, &v, None),
            ("", &named("x", "urn:x"), &x, None),
            (&named("x", "urn:x"), &id, &x, None),
            (
                &named("x", "urn:x"),
                &id,
                &run("two"),
                Some(&named("x", "urn:x")),
            ),
            ("", &r#" xmlns="urn:x""#.to_owned(), &run("two"), None),
        ] {
            let two = root("w", WORD[0], &declared(first, second, content));
            let saved = with_text_controls_alone(&two, "");
            // A link over a part of the text is its words.
            let (content, lost) = match *content == link {
                true => (run("two"), vec!["w:hyperlink"]),
                false => (content.clone(), Vec::new()),
            };
            let one = format!("{}<w:r><w:br/></w:r>{content}", run("one"));
            let single = |names: &str| control("<w:text/>", &format!("<w:p{names}>{one}</w:p>"));
            let expected = expected.map(|names| (root("w", WORD[0], &single(names)), lost));
            assert_eq!(saved, expected, "{first} {second}");
        }
        let two = declared("", &r, &link) + &format!("<w:p><r:o{}/></w:p>", named("r", "urn:r"));
        assert_eq!(
            with_text_controls_alone(&root("w", WORD[0], &two), ""),
            None
        );
        let twice = |prefix: &str, spaces: [&str; 2]| -> String {
            let other = |space| format!("<{prefix}:o xmlns:{prefix}=\"{space}\"/>");
            spaces.map(other).concat()
        };
        for (other, joins) in [
            (twice("o", ["urn:one", "urn:two"]), true),
            (twice("w", ["urn:one", WORD[0]]), false),
            (twice("w14", ["urn:one", WORD_2010]), false),
        ] {
            let saved = with_text_controls_alone(&root("w", WORD[0], &(other.clone() + &held)), "");
            let single = root("w", WORD[0], &(other.clone() + &single));
            assert_eq!(saved, joins.then(|| (single, Vec::new())), "{other}");
        }
    }

    const COMMENT: [&str; 3] = [
        r#"<w:commentRangeStart w:id="1"/>"#,
        r#"<w:commentRangeEnd w:id="1"/>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:commentReference w:id="1"/></w:r>"#,
    ];

    #[test]
    fn puts_a_comment_around_the_control_and_the_control_into_the_line() {
        let [start, end, reference] = COMMENT;
        let (one, two) = (run("one"), run("two"));
        let settings = "<w:pPr><w:jc/></w:pPr>";
        for kind in ["<w:text/>", "<w:date/>", "<w14:checkbox/>"] {
            let held = format!("{one}{start}{two}{end}{reference}");
            let around = format!(
                "{start}{}{end}{reference}",
                control(kind, &(one.clone() + &two))
            );
            let in_a_line = line(&(run("a") + &control(kind, &held) + &run("b")));
            let saved = line(&(run("a") + &around + &run("b")));
            assert_eq!(joined(&in_a_line), Some(saved));
            let alone = control(kind, &line(&format!("{settings}{held}")));
            let saved = line(&format!("{settings}{around}"));
            assert_eq!(joined(&alone), Some(saved.clone()));
            assert_eq!(joined(&saved), None);
            let cell = |content: &str| format!("<w:tc><w:tcPr/>{content}</w:tc>");
            let alone = control(kind, &cell(&line(&format!("{settings}{held}"))));
            assert_eq!(joined(&alone), Some(cell(&saved)));
        }
        let text = control("<w:text/>", &one);
        let ends = line(&format!("{start}{one}{end}"));
        let around = line(&format!("{start}{text}{end}"));
        assert_eq!(joined(&control("<w:text/>", &ends)), Some(around));
        // One that goes on in the next line begins in the control, one from a line before ends behind.
        let begins = line(&format!("{start}{one}"));
        assert_eq!(joined(&control("<w:text/>", &begins)), None);
        let both = format!("{begins}{}", line(&one));
        let single = line(&format!("{start}{one}<w:r><w:br/></w:r>{one}"));
        let single = control("<w:text/>", &single);
        assert_eq!(joined(&control("<w:text/>", &both)), Some(single));
        // Moved into its line for another comment, the control has the start of this one ahead.
        let other = [&start, &end].map(|mark| mark.replace(r#"w:id="1""#, r#"w:id="2""#));
        let reference = r#"<w:r><w:commentReference w:id="2"/></w:r>"#;
        let held = format!("{start}{}{one}{}{reference}", other[0], other[1]);
        let moved = line(&format!("{}{start}{text}{}{reference}", other[0], other[1]));
        assert_eq!(joined(&control("<w:text/>", &line(&held))), Some(moved));
        let from = control("<w:text/>", &line(&format!("{one}{end}")));
        assert_eq!(joined(&from), Some(line(&format!("{text}{end}"))));
        let ends = format!("{start}{}{end}", line(&one));
        assert_eq!(joined(&control("<w:text/>", &ends)), None);
    }

    #[test]
    fn writes_the_words_of_what_such_a_control_does_not_hold() {
        let (one, two) = (run("one"), run("two"));
        let text = "<w:text/>";
        let link = |content: &str| format!(r#"<w:hyperlink r:id="rId1">{content}</w:hyperlink>"#);
        let field = [
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            &two,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        ]
        .concat();
        let inner = control("", &two);
        for (held, name) in [
            (link(&two), "w:hyperlink"),
            (format!("<w:fldSimple>{two}</w:fldSimple>"), "w:fldSimple"),
            (field.clone(), "w:fldChar"),
            (inner, "w:sdt"),
        ] {
            let written = saved(&control(text, &line(&(one.clone() + &held))));
            let words = control(text, &line(&(one.clone() + &two)));
            assert_eq!(written, Some((words, vec![name])));
            let boxed = joined(&control("<w14:checkbox/>", &line(&held)));
            assert_eq!(boxed.is_some(), name == "w:sdt");
        }
        let written = saved(&control(text, &line(&link(&one))));
        let around = line(&linked(&control(text, &one)));
        assert_eq!(written, Some((around, Vec::new())));
        let other = |held: &str, id: &str| link(held).replace("rId1", id);
        let (start, end) = (
            r#"<w:commentRangeStart w:id="1"/>"#,
            r#"<w:commentRangeEnd w:id="1"/>"#,
        );
        let commented = |second: String| line(&format!("{}{start}{second}{end}", link(&one)));
        let written = saved(&control(text, &commented(other(&two, "rId2"))));
        let around = linked(&control(text, &(one.clone() + &two)));
        let around = line(&format!("{start}{around}{end}"));
        assert_eq!(written, Some((around, Vec::new())));
        let (_, lost) = saved(&control(text, &commented(other(&two, "rId3")))).unwrap();
        assert_eq!(lost, ["w:hyperlink"]);
        let lines = line(&link(&one)) + &line(&link(&two));
        let place = concat!(
            r#"<w:hyperlink r:id="rId1" w:anchor="m" w:docLocation="p" w:tgtFrame="_blank" "#,
            r#"w:tooltip="a &quot;tip&quot;" w:history="1">"#,
        );
        let placed = format!("{place}{one}</w:hyperlink>");
        let (written, _) = saved(&control(text, &line(&placed))).unwrap();
        let code = r#" HYPERLINK "a" \l "m" \t "_blank" \o "a \"tip\"" \s "p" "#;
        assert!(written.contains(&escape_xml(code)), "{written}");
        let single = control(text, &format!("{one}<w:r><w:br/></w:r>{two}"));
        assert_eq!(
            saved(&control(text, &lines)),
            Some((line(&linked(&single)), Vec::new()))
        );
        let (words, lost) = saved(&control(text, &line(&other(&one, "rId9")))).unwrap();
        assert_eq!(
            (words, lost),
            (control(text, &line(&one)), vec!["w:hyperlink"])
        );
        let code = field.replace(
            " PAGE </w:instrText></w:r>",
            &format!(" IF </w:instrText></w:r>{field}"),
        );
        let written = saved(&control(text, &line(&(one.clone() + &code)))).unwrap();
        assert_eq!(written.0, control(text, &line(&(one.clone() + &two))));
        let open = field.replace("end", "separate");
        assert_eq!(joined(&control(text, &line(&open))), None);
    }

    #[test]
    fn puts_a_picture_behind_the_control_and_writes_a_sign_as_a_letter() {
        let look = "<w:rPr><w:b/></w:rPr>";
        let held = format!("<w:r>{look}<w:t>a</w:t><w:drawing/></w:r>");
        for kind in ["<w:text/>", "<w14:checkbox/>"] {
            let saved = joined(&control(kind, &line(&held))).unwrap();
            let text = control(kind, &format!("<w:r>{look}<w:t>a</w:t></w:r>"));
            assert_eq!(saved, line(&format!("{text}<w:r>{look}<w:drawing/></w:r>")));
        }
        let kept = run("a");
        for (change, held) in [
            (r#"w:del w:id="5""#, "<w:drawing/>"),
            (r#"w:ins w:id="5""#, r#"<w:footnoteReference w:id="2"/>"#),
        ] {
            let name = &change[..5];
            let changed = |held: &str| format!("<{change}><w:r>{held}</w:r></{name}>");
            let saved = joined(&control(
                "<w:text/>",
                &line(&(kept.clone() + &changed(held))),
            ));
            let text = control("<w:text/>", &kept);
            assert_eq!(saved, Some(line(&(text + &changed(held)))));
        }
        let link = |held: &str| format!(r#"<w:hyperlink r:id="rId1">{held}</w:hyperlink>"#);
        let picture = "<w:r><w:drawing/></w:r>";
        let note = r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#;
        let suggested = |held: &str| format!(r#"<w:ins w:id="5">{held}</w:ins>"#);
        let title = [&link(&kept), note, &suggested(&link(&kept))].concat();
        let written = saved(&control("<w:text/>", &line(&title)));
        let text = linked(&control("<w:text/>", &(kept.clone() + &suggested(&kept))));
        assert_eq!(written, Some((line(&(text + note)), Vec::new())));
        let written = joined(&control(
            "<w:text/>",
            &line(&link(&(kept.clone() + picture))),
        ));
        let text = linked(&control("<w:text/>", &kept));
        assert_eq!(written, Some(line(&(text + &link(picture)))));
        let field = format!(r#"<w:fldSimple w:instr="IF">{picture}</w:fldSimple>"#);
        for (held, lost) in [(link(picture), None), (field, Some("w:fldSimple"))] {
            let written = saved(&control("<w14:checkbox/>", &line(&(kept.clone() + &held))));
            let text = control("<w14:checkbox/>", &kept);
            let behind = if lost.is_none() { &held } else { picture };
            let lost = lost.into_iter().collect();
            assert_eq!(written, Some((line(&(text + behind)), lost)));
        }
        let emoji = concat!(
            r#"<w:r><mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx/></mc:Choice>"#,
            "<mc:Fallback><w:t>x</w:t></mc:Fallback></mc:AlternateContent></w:r>",
        );
        let letter = control("<w:text/>", &line(&(kept.clone() + &run("x"))));
        let saved = joined(&control("<w:text/>", &line(&(kept.clone() + emoji))));
        assert_eq!(saved, Some(letter));
        assert_eq!(joined(&control("<w14:checkbox/>", &line(emoji))), None);
        let alone = |sign: &str| {
            let sign = format!("<mc:Choice>{sign}</mc:Choice>");
            format!("<w:r><mc:AlternateContent>{sign}</mc:AlternateContent></w:r>")
        };
        let sign = alone(r#"<w16se:symEx w16se:font="Emoji" w16se:char="1F600"/>"#);
        let written = joined(&control("<w:text/>", &line(&(kept.clone() + &sign))));
        let letter = r#"<w:r><w:rPr><w:rFonts w:ascii="Emoji" w:hAnsi="Emoji"/></w:rPr><w:t>&#x1F600;</w:t></w:r>"#;
        let words = control("<w:text/>", &line(&(kept.clone() + letter)));
        assert_eq!(written, Some(words));
        let other = line(&(kept.clone() + &alone("<o:other/>")));
        let (_, lost) = self::saved(&control("<w:text/>", &other)).unwrap();
        assert_eq!(lost, ["w:sym"]);
        let hint = control("<w:showingPlcHdr/>", &run("click here"));
        let saved = joined(&control("<w:text/>", &line(&(kept.clone() + &hint))));
        assert_eq!(saved, Some(control("<w:text/>", &line(&kept))));
        let sign = r#"<w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r>"#;
        let letter = r#"<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>&#xF0B7;</w:t></w:r>"#;
        let saved = joined(&control("<w:comboBox/>", &line(sign)));
        assert_eq!(saved, Some(control("<w:comboBox/>", &line(letter))));
        assert_eq!(joined(&control("<w14:checkbox/>", &line(sign))), None);
    }
}
