//! A last look at the marks of comments and notes in a part a save writes. Word opens no file that
//! holds the mark of a comment, a footnote or an endnote twice.

use std::cmp::Reverse;
use std::collections::{HashMap, HashSet};
use std::ops::Range;

use crate::paragraph_identity::{Tag, attribute, tags, unescaped};

use super::splice::canonical_id;

const COMMENT: &str = "w:commentReference";
const MARKS: [&str; 3] = [COMMENT, "w:footnoteReference", "w:endnoteReference"];
const RANGE: [&str; 2] = ["w:commentRangeStart", "w:commentRangeEnd"];

/// The IDs of the elements `name` in `xml`, found without reading the other tags: `None` where one
/// is not written as this crate writes it.
fn glance<'x>(xml: &'x str, name: &str) -> impl Iterator<Item = Option<String>> + 'x {
    let open = format!("<{name}");
    let found: Vec<usize> = xml
        .match_indices(&open)
        .map(|(at, _)| at + open.len())
        .collect();
    found.into_iter().map(move |at| {
        let value = xml[at..].strip_prefix(" w:id=\"")?;
        Some(canonical_id(value.split('"').next()?.to_owned()))
    })
}

struct Nodes<'a> {
    tags: Vec<Tag<'a>>,
    parents: Vec<Option<usize>>,
    ends: Vec<usize>,
}

impl<'a> Nodes<'a> {
    fn read(xml: &'a str) -> Option<Self> {
        let tags = tags(xml)?;
        let mut parents = vec![None; tags.len()];
        let mut ends: Vec<usize> = (0..tags.len()).collect();
        let mut open: Vec<usize> = Vec::new();
        for (index, tag) in tags.iter().enumerate() {
            if tag.end {
                let start = open.pop().filter(|start| tags[*start].name == tag.name)?;
                ends[start] = index;
            } else {
                parents[index] = open.last().copied();
                if !tag.empty {
                    open.push(index);
                }
            }
        }
        open.is_empty().then_some(Self {
            tags,
            parents,
            ends,
        })
    }

    fn span(&self, index: usize) -> Range<usize> {
        self.tags[index].range.start..self.tags[self.ends[index]].range.end
    }

    fn above(&self, index: usize) -> impl Iterator<Item = usize> {
        std::iter::successors(self.parents[index], move |parent| self.parents[*parent])
    }

    /// The run of the mark at `index` where it holds nothing else, or the mark alone.
    fn removal(&self, index: usize) -> Range<usize> {
        let Some(run) = self.parents[index].filter(|run| self.tags[*run].name == "w:r") else {
            return self.span(index);
        };
        let is_alone = (run + 1..self.ends[run]).all(|child| {
            self.parents[child] != Some(run) || child == index || self.tags[child].name == "w:rPr"
        });
        self.span(if is_alone { run } else { index })
    }

    /// The elements `name` that Word counts: none in an element that is not Word's own, as a text
    /// box, a form for other programs and an extension are.
    fn marks(&self, xml: &str, name: &str) -> Vec<Mark> {
        let is_plain = |parent: usize| self.tags[parent].name.starts_with("w:");
        let found = self.tags.iter().enumerate().filter_map(|(tag, node)| {
            if node.end || node.name != name || !self.above(tag).all(is_plain) {
                return None;
            }
            let id = canonical_id(unescaped(xml, attribute(node, "w:id")?)?);
            let line = (self.above(tag)).find(|parent| self.tags[*parent].name == "w:p");
            Some(Mark { tag, id, line })
        });
        found.collect()
    }

    /// The paragraphs of `xml`, the part these are the tags of.
    fn lines<'x>(&self, xml: &'x str) -> HashSet<&'x str> {
        let found = self.tags.iter().enumerate();
        found
            .filter(|(_, tag)| !tag.end && tag.name == "w:p")
            .map(|(index, _)| &xml[self.span(index)])
            .collect()
    }
}

/// A mark, or the start or end of a comment's range, and the paragraph it stands in.
struct Mark {
    tag: usize,
    id: String,
    line: Option<usize>,
}

fn by_id(marks: &[Mark]) -> HashMap<&str, Vec<&Mark>> {
    let mut found: HashMap<&str, Vec<&Mark>> = HashMap::new();
    for mark in marks {
        found.entry(&mark.id).or_default().push(mark);
    }
    found
}

/// `written`, a part of the saved file, without every second mark of a comment or note, and the
/// kinds of those a person misses: the copy of a note's words that stands without its note now.
/// `None` where nothing goes. A line that is as in `source`, the part as it was opened, keeps its
/// marks. Of the others the one beside the range of its comment stays, else the first. Words are
/// never taken out, and ranges stay, but for a start or an end without its other one that `source`
/// does not hold, which goes along with its mark.
pub(super) fn marks_once(written: &str, source: &str) -> Option<(String, Vec<&'static str>)> {
    if written == source {
        return None;
    }
    let twice = MARKS.map(|name| {
        let mut seen = HashSet::new();
        glance(written, name).any(|id| id.is_none_or(|id| !seen.insert(id)))
    });
    if !twice.contains(&true) {
        return None;
    }
    let nodes = Nodes::read(written)?;
    let marks = MARKS.map(|name| nodes.marks(written, name));
    let mut same = marks.each_ref().map(|marks| by_id(marks));
    for same in &mut same {
        same.retain(|_, same| same.len() > 1);
    }
    if same.iter().all(HashMap::is_empty) {
        return None;
    }
    let opened = Nodes::read(source)?;
    let opened_lines = opened.lines(source);
    let ranges = RANGE.map(|name| (nodes.marks(written, name), opened.marks(source, name)));
    let ranges = ranges
        .each_ref()
        .map(|(ours, opened)| (by_id(ours), by_id(opened)));
    let mut gone: Vec<Range<usize>> = Vec::new();
    let mut lost = Vec::new();
    for (name, same) in MARKS.into_iter().zip(same) {
        for (id, same) in same {
            let none = Vec::new();
            let range = |side: usize| {
                let range = ranges[side].0.get(id).filter(|_| name == COMMENT);
                range.unwrap_or(&none)
            };
            let held = |side: usize| ranges[side].1.get(id).map_or(0, Vec::len);
            let (starts, ends) = (range(0), range(1));
            let is_as_opened = |mark: &Mark| {
                let line = mark.line.map(|line| &written[nodes.span(line)]);
                line.is_some_and(|line| opened_lines.contains(line))
            };
            let in_range = |mark: &Mark| {
                let is_in = |range: &[&Mark]| range.iter().any(|end| end.line == mark.line);
                usize::from(is_in(starts)) + usize::from(is_in(ends))
            };
            let (opened, ours): (Vec<&Mark>, Vec<&Mark>) =
                same.into_iter().partition(|mark| is_as_opened(mark));
            let stays = (ours.iter().enumerate())
                .filter(|_| opened.is_empty())
                .max_by_key(|(index, mark)| (in_range(mark), Reverse(*index)))
                .map(|(_, mark)| mark.tag);
            let second: Vec<&Mark> = ours
                .into_iter()
                .filter(|mark| Some(mark.tag) != stays)
                .collect();
            gone.extend(second.iter().map(|mark| nodes.removal(mark.tag)));
            if name != COMMENT && !second.is_empty() && !lost.contains(&name) {
                lost.push(name);
            }
            for (range, other, held) in [(starts, ends, held(0)), (ends, starts, held(1))] {
                let without_other = range.len().saturating_sub(other.len());
                let ours = without_other.min(range.len().saturating_sub(held));
                let mut taken = HashSet::new();
                let beside = second.iter().filter_map(|mark| {
                    (range.iter())
                        .filter(|end| end.line == mark.line && !taken.contains(&end.tag))
                        .min_by_key(|end| end.tag.abs_diff(mark.tag))
                        .inspect(|end| _ = taken.insert(end.tag))
                });
                gone.extend(beside.take(ours).map(|end| nodes.span(end.tag)));
            }
        }
    }
    if gone.is_empty() {
        return None;
    }
    crate::sort::sort_by_key(&mut gone, &|range| (range.start, Reverse(range.end)));
    let mut xml = String::with_capacity(written.len());
    let mut cursor = 0;
    for range in gone {
        if range.start >= cursor {
            xml.push_str(&written[cursor..range.start]);
            cursor = range.end;
        }
    }
    xml.push_str(&written[cursor..]);
    Some((xml, lost))
}

#[cfg(test)]
mod tests {
    use super::*;

    const START: &str = r#"<w:commentRangeStart w:id="5"/>"#;
    const END: &str = r#"<w:commentRangeEnd w:id="5"/>"#;
    const MARK: &str = r#"<w:r><w:rPr><w:b/></w:rPr><w:commentReference w:id="5"/></w:r>"#;
    const NOTE: &str = r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#;

    fn line(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    fn run(text: &str) -> String {
        format!("<w:r><w:t>{text}</w:t></w:r>")
    }

    /// `written` after the last look, and what it took out that a person misses.
    fn body(written: &[String], source: &[String]) -> (String, Vec<&'static str>) {
        let written = written.concat();
        marks_once(&written, &source.concat()).unwrap_or((written, Vec::new()))
    }

    #[test]
    fn the_mark_in_a_line_nobody_edited_stays() {
        let hidden = line(&format!("{}{END}{MARK}", run("hidden")));
        let first = |text: &str, end: &str| line(&format!("{START}{}{end}", run(text)));
        let source = [first("One", ""), hidden.clone()];
        let written = [first("xOne", &format!("{END}{MARK}")), hidden.clone()];
        let expected = [first("xOne", ""), hidden].concat();
        assert_eq!(body(&written, &source), (expected, Vec::new()));
    }

    #[test]
    fn of_two_written_marks_the_one_with_its_range_stays_else_the_first() {
        let whole = line(&format!("{START}{}{END}{MARK}", run("One")));
        let alone = line(&format!("{}{MARK}", run("Two")));
        for written in [[&whole, &alone], [&alone, &whole]].map(|lines| lines.map(String::clone)) {
            let expected = written.concat().replace(&alone, &line(&run("Two")));
            assert_eq!(body(&written, &[line("")]), (expected, Vec::new()));
        }
    }

    #[test]
    fn a_comment_keeps_its_whole_ranges_of_which_word_shows_the_first() {
        let part = |text: &str, mark: &str| format!("{START}{}{END}{mark}", run(text));
        for between in ["</w:p><w:p>", ""] {
            let twice = line(&[part("a", MARK), part("b", MARK)].join(between));
            let expected = line(&[part("a", MARK), part("b", "")].join(between));
            assert_eq!(body(&[twice], &[line("")]), (expected, Vec::new()));
        }
    }

    #[test]
    fn a_start_or_end_too_many_goes_as_word_reads_from_the_last_start_to_the_first_end() {
        let kept = line(&format!("{START}{}{END}{MARK}", run("kept")));
        for range in [[START, ""], ["", END]] {
            let edited = format!("{}{}{}{MARK}", range[0], run("new"), range[1]);
            let written = [line(&edited), kept.clone()];
            let expected = [line(&run("new")), kept.clone()].concat();
            let source = std::slice::from_ref(&kept);
            assert_eq!(body(&written, source), (expected, Vec::new()));
        }
    }

    #[test]
    fn an_end_the_opened_file_held_too_many_of_stays() {
        let first = |text: &str, mark: &str| line(&format!("{START}{}{END}{mark}", run(text)));
        let second = line(&format!("{}{END}{MARK}", run("kept")));
        let source = [first("One", ""), second.clone()];
        let written = [first("xOne", MARK), second.clone()];
        let expected = [first("xOne", ""), second].concat();
        assert_eq!(body(&written, &source), (expected.clone(), Vec::new()));
        // Also where another program wrote the number of that end in another way.
        let other = |xml: &str| xml.replace("End w:id=\"5\"/></w:p>", "End w:id=\"&#53;\"/></w:p>");
        let source = [other(&source[0]), source[1].clone()];
        assert_eq!(body(&written, &source), (expected, Vec::new()));
    }

    #[test]
    fn a_note_that_loses_its_second_mark_is_told() {
        let quoted = NOTE.replace("w:id=\"2\"", "w:customMarkFollows='1' w:id = '2'");
        for second in [NOTE, &quoted] {
            let written = [NOTE, second].map(|note| line(&format!("{}{note}", run("a"))));
            let expected = [written[0].clone(), line(&run("a"))].concat();
            let told = (expected, vec!["w:footnoteReference"]);
            assert_eq!(body(&written, &[line("")]), told);
        }
    }

    #[test]
    fn nothing_else_changes() {
        let twice = [line(&format!("{MARK}{}", run("One"))), line(MARK)];
        assert_eq!(body(&twice, &twice), (twice.concat(), Vec::new()));
        let form = |name: &str| format!("<m:{name}>{NOTE}</m:{name}>");
        let sound = [
            line(&format!("{START}{}{END}{MARK}{NOTE}", run("One"))),
            line(&format!(
                "<v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox>",
                line(&[MARK, NOTE].concat())
            )),
            line(&format!("<x:backup>{MARK}{NOTE}</x:backup>")),
            line(&format!(
                "<m:AlternateContent>{}{}</m:AlternateContent>",
                form("Choice"),
                form("Fallback")
            )),
            line(r#"<w:r><w:commentReference w:id="6"/></w:r>"#),
        ];
        assert_eq!(body(&sound, &[line("")]), (sound.concat(), Vec::new()));
    }

    #[test]
    fn lines_as_opened_keep_their_marks_and_words_beside_a_mark_stay() {
        let text = |mark: &str| line(&format!("<w:r><w:t>kept</w:t>{mark}</w:r>"));
        let opened = [line(MARK), line(&format!("{}{MARK}", run("Two")))];
        let mut written = vec![text("<w:commentReference w:id='5'/>")];
        written.extend(opened.clone());
        let expected = [text(""), opened.concat()].concat();
        assert_eq!(body(&written, &opened), (expected, Vec::new()));
    }
}
