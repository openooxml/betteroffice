//! Writes each content control that holds text alone, a date, a choice or a check box among them,
//! as one paragraph, as it is when it is created.

use std::borrow::Cow;
use std::collections::HashMap;
use std::ops::Range;

use crate::paragraph_identity::{Tag, tags};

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

/// `xml` with the paragraphs of every content control that holds text alone joined by a line break
/// each, and whether a paragraph lost settings of its own. `None` when each has one already.
pub(super) fn with_text_controls_joined(xml: &str) -> Option<(String, bool)> {
    let (mut joined, mut lost) = joined_once(xml)?;
    // One in a text box in another is joined after that one.
    while let Some((xml, more)) = joined_once(&joined) {
        joined = xml;
        lost |= more;
    }
    Some((joined, lost))
}

fn joined_once(xml: &str) -> Option<(String, bool)> {
    let opens = |name: &&str| {
        let name = name.split_once(':').map_or(*name, |(_, name)| name);
        let named = |tag: &str| tag.starts_with([' ', '/', '>']);
        xml.match_indices(name)
            .any(|(at, _)| xml[..at].ends_with([':', '<']) && named(&xml[at + name.len()..]))
    };
    if !xml.contains("sdtContent") || !TEXT_ALONE.iter().any(opens) {
        return None;
    }
    let tree = Tree::read(xml)?;
    let mut written = String::with_capacity(xml.len());
    let mut from = 0;
    let mut lost = false;
    for at in 0..tree.tags.len() {
        let control = tree.range(at);
        if control.start < from {
            continue;
        }
        if let Some((lines, joined)) = tree.controlled(at).and_then(|lines| tree.join(at, &lines)) {
            lost |= joined.lost;
            for part in [
                &xml[from..control.start],
                &joined.ahead,
                &xml[control.start..lines.start],
                &joined.paragraph,
                &xml[lines.end..control.end],
                &joined.behind,
            ] {
                written.push_str(part);
            }
            from = control.end;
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
    tags: Vec<Tag<'a>>,
    names: Vec<Cow<'a, str>>,
    ends: Vec<usize>,
}

/// The one paragraph the lines of a control become, and the bookmarks that stand around it then.
struct Joined {
    ahead: String,
    paragraph: String,
    behind: String,
    lost: bool,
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
    fn read(xml: &'a str) -> Option<Self> {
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
            ends: ends(&tags)?,
            tags,
            names,
        })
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

    fn inner(&self, at: usize) -> Range<usize> {
        let tag = &self.tags[at];
        if tag.empty {
            return tag.range.end..tag.range.end;
        }
        tag.range.end..self.tags[self.ends[at]].range.start
    }

    /// The paragraphs of the control that opens with the tag `at`, where it holds text alone and no
    /// hint, more than one paragraph and nothing beside them but marks: on its own or around one
    /// cell.
    fn controlled(&self, at: usize) -> Option<Vec<usize>> {
        let tag = &self.tags[at];
        if tag.end || tag.empty || self.name(at) != "w:sdt" {
            return None;
        }
        let settings = self.child(at, "w:sdtPr")?;
        let mut holds = self.children(settings).into_iter();
        holds.find(|child| TEXT_ALONE.contains(&self.name(*child)))?;
        let hint = self.child(settings, "w:showingPlcHdr");
        let off = |at| ["0", "false", "off"].map(|off| self.opening(at).contains(off));
        if hint.is_some_and(|hint| !off(hint).contains(&true)) {
            return None;
        }
        let mut holder = self.child(at, "w:sdtContent")?;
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
        let bare = others.iter().all(|at| {
            let name = self.name(*at);
            MARKS.contains(&name) || name == "w:tcPr"
        });
        (bare && lines.len() > 1).then_some(lines)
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
        let uses = |line: usize, prefix: &str| self.xml[self.inner(line)].contains(prefix);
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

    /// The lines as one paragraph with the settings of the first, and where they stood.
    fn join(&self, control: usize, lines: &[usize]) -> Option<(Range<usize>, Joined)> {
        let (first, last) = (*lines.first()?, *lines.last()?);
        let settings = |line: usize| self.child(line, "w:pPr");
        let mut all = lines.iter().filter_map(|line| settings(*line));
        if all.any(|at| self.child(at, "w:sectPr").is_some()) {
            return None;
        }
        let declared = self.declared(control, lines)?;
        let look = |line: usize| settings(line).and_then(|at| self.look(at));
        let mut joined = Joined {
            ahead: String::new(),
            paragraph: format!("{}{declared}>", self.opening(first)),
            behind: String::new(),
            lost: false,
        };
        let kept = self.settings_with_mark_of(control, settings(first), settings(last));
        joined.paragraph.push_str(&kept);
        for (index, line) in lines.iter().copied().enumerate() {
            let own = settings(line);
            joined.lost |= look(line) != look(first);
            let content = self.inner(line);
            let start = own.map_or(content.start, |at| self.range(at).end);
            self.write(start..content.end, &mut joined);
            if let Some(next) = lines.get(index + 1) {
                joined.paragraph.push_str(&self.line_break(control, own));
                self.write(self.range(line).end..self.range(*next).start, &mut joined);
            }
        }
        let end = format!("</{}>", self.tags[first].name);
        joined.paragraph.push_str(&end);
        Some((self.range(first).start..self.range(last).end, joined))
    }

    /// Writes what stands in `range`, its bookmarks ahead of the control and behind it.
    fn write(&self, range: Range<usize>, joined: &mut Joined) {
        let first = self
            .tags
            .partition_point(|tag| tag.range.start < range.start);
        let mut from = range.start;
        for (at, tag) in self.tags.iter().enumerate().skip(first) {
            if tag.range.end > range.end {
                break;
            }
            let around = match self.name(at) {
                "w:bookmarkStart" => &mut joined.ahead,
                "w:bookmarkEnd" => &mut joined.behind,
                _ => continue,
            };
            if !tag.end {
                around.push_str(self.opening(at));
                around.push_str("/>");
            }
            joined.paragraph.push_str(&self.xml[from..tag.range.start]);
            from = tag.range.end;
        }
        joined.paragraph.push_str(&self.xml[from..range.end]);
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
            parts.map(|at| &self.xml[self.range(at)]).collect()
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
            return self.xml[self.range(at)].to_owned();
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
        let look: String = others.map(|child| &self.xml[self.range(child)]).collect();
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

    /// What the element `at` writes ahead of its name, `w:` as a rule.
    fn prefix(&self, at: usize) -> &str {
        let name = self.tags[at].name;
        name.find(':').map_or("", |colon| &name[..=colon])
    }

    fn opening(&self, at: usize) -> &str {
        opening(self.xml, &self.tags[at])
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

    /// What [`with_text_controls_joined`] makes of `xml` in a story of WordprocessingML.
    fn saved(xml: &str) -> Option<(String, bool)> {
        let root = format!(r#"<w:body xmlns:w="{}" xmlns:w14="{WORD_2010}">"#, WORD[0]);
        let (saved, lost) = with_text_controls_joined(&format!("{root}{xml}</w:body>"))?;
        let held = saved.strip_prefix(&root)?.strip_suffix("</w:body>")?;
        Some((held.to_owned(), lost))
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
        assert!(!lost);
        let other = xml.replacen(centred, "<w:keepNext/>", 1);
        assert!(saved(&other).unwrap().1);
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
        assert!(!lost);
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
            let saved = with_text_controls_joined(&root("w", space, &held));
            assert_eq!(saved, Some((root("w", space, &single), false)));
            let saved = with_text_controls_joined(&root("x", space, &renamed(&held)));
            assert_eq!(saved, Some((root("x", space, &renamed(&single)), false)));
            let bare = |held: &str| held.replace("<w:", "<").replace("</w:", "</");
            let plain = |held: &str| format!("<root xmlns=\"{space}\">{}</root>", bare(held));
            let saved = with_text_controls_joined(&plain(&held));
            assert_eq!(saved, Some((plain(&single), false)));
        }
        assert_eq!(
            with_text_controls_joined(&root("w", "urn:data", &held)),
            None
        );
        assert_eq!(with_text_controls_joined(&held), None);
        // A line with a prefix of its own is closed by its own name.
        let own = |held: &str| {
            let line = format!("<x:p xmlns:x=\"{}\">", WORD[0]);
            let held = held.replacen("<w:p>", &line, 1);
            held.replacen("</w:p>", "</x:p>", 1)
        };
        let saved = with_text_controls_joined(&root("w", WORD[0], &own(&held)));
        assert_eq!(saved, Some((root("w", WORD[0], &own(&single)), false)));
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
            let saved =
                with_text_controls_joined(&root("w", WORD[0], &declared(first, second, content)));
            let one = format!("{}<w:r><w:br/></w:r>{content}", run("one"));
            let single = |names: &str| control("<w:text/>", &format!("<w:p{names}>{one}</w:p>"));
            let expected = expected.map(|names| (root("w", WORD[0], &single(names)), false));
            assert_eq!(saved, expected, "{first} {second}");
        }
        let two = declared("", &r, &link) + &format!("<w:p><r:o{}/></w:p>", named("r", "urn:r"));
        assert_eq!(with_text_controls_joined(&root("w", WORD[0], &two)), None);
        let twice = |prefix: &str, spaces: [&str; 2]| -> String {
            let other = |space| format!("<{prefix}:o xmlns:{prefix}=\"{space}\"/>");
            spaces.map(other).concat()
        };
        for (other, joins) in [
            (twice("o", ["urn:one", "urn:two"]), true),
            (twice("w", ["urn:one", WORD[0]]), false),
            (twice("w14", ["urn:one", WORD_2010]), false),
        ] {
            let saved = with_text_controls_joined(&root("w", WORD[0], &(other.clone() + &held)));
            let single = root("w", WORD[0], &(other.clone() + &single));
            assert_eq!(saved, joins.then(|| (single, false)), "{other}");
        }
    }
}
