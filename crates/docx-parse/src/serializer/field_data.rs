//! Field data (`w:fldData`), which the model does not hold: put back after a save into the
//! paragraphs that read as before.

use std::collections::{BTreeMap, HashMap};
use std::ops::Range;

use crate::paragraph_identity::{
    ParagraphOccurrence, Tag, attribute, paragraph_occurrences, parse_paragraph_id, tags, unescaped,
};
use crate::xml::local_name;

use super::context::DroppedParagraph;

pub(super) const FIELD_DATA: &str = "w:fldData";

/// What a save did to the field data of one part.
pub(super) struct Restored {
    /// The written part with data in its fields again, if any was put back.
    pub(super) xml: Option<String>,
    /// The source paragraphs whose data the written part does not hold.
    pub(super) lost: Vec<Lost>,
}

pub(super) struct Lost {
    pub(super) paragraph: DroppedParagraph,
    /// Whether a field with the code of one that held data stands there without any.
    pub(super) bare: bool,
}

/// A paragraph as it reads: its text, its field codes and its field characters in order.
#[derive(Default)]
struct Paragraph<'a> {
    reads: String,
    marks: Vec<Mark<'a>>,
    /// The ones in front of it and behind it in the same story, cell, note or text box.
    beside: [Option<usize>; 2],
    in_box: bool,
}

/// A field character, or the start tag of a simple field.
struct Mark<'a> {
    tag: Range<usize>,
    empty: bool,
    data: Option<Data<'a>>,
    /// The code of the field it begins, and whether one of the field's marks holds data.
    begins: Option<(String, bool)>,
}

#[derive(Clone, Copy, PartialEq)]
struct Data<'a> {
    space: Option<&'a str>,
    text: &'a str,
}

const STORIES: [&str; 8] = [
    "body",
    "hdr",
    "ftr",
    "footnote",
    "endnote",
    "comment",
    "tc",
    "txbxContent",
];

const BEGIN: char = '\u{1}';
const SEPARATE: char = '\u{2}';
const END: char = '\u{3}';
const SIMPLE: char = '\u{4}';
const CLOSE: char = '\u{5}';

/// The data of the field character or simple field that starts at `at`.
fn data_in<'a>(xml: &'a str, tags: &[Tag<'a>], at: usize) -> Option<Data<'a>> {
    let holder = &tags[at];
    if holder.empty {
        return None;
    }
    let simple = local_name(holder.name) == "fldSimple";
    let mut index = at + 1;
    loop {
        let tag = tags.get(index)?;
        if tag.end && tag.name == holder.name {
            return None;
        }
        if !tag.end && local_name(tag.name) == "fldData" {
            break;
        }
        if simple || local_name(tag.name) == "fldChar" {
            return None;
        }
        index += 1;
    }
    let (start, end) = (&tags[index], tags.get(index + 1)?);
    let text = &xml[start.range.end..end.range.start];
    (!start.empty && end.end && !text.contains('<') && !text.trim().is_empty()).then(|| Data {
        space: attribute(start, "xml:space").map(|range| &xml[range]),
        text,
    })
}

impl Paragraph<'_> {
    fn data(&self) -> impl Iterator<Item = Data<'_>> {
        self.marks.iter().filter_map(|mark| mark.data)
    }

    /// The codes of its fields and whether they hold data, those that do first.
    fn fields(&self) -> impl Iterator<Item = (&str, bool)> {
        let begins = || self.marks.iter().filter_map(|mark| mark.begins.as_ref());
        let fields = |held: bool| {
            begins()
                .filter_map(move |(code, holds)| (*holds == held).then_some((code.as_str(), held)))
        };
        fields(true).chain(fields(false))
    }
}

/// The paragraphs of `xml` in document order. The text of a text box is that of its own ones.
fn paragraphs(xml: &str) -> Option<Vec<Paragraph<'_>>> {
    let tags = tags(xml)?;
    let mut all: Vec<Paragraph<'_>> = Vec::new();
    let mut inside: Vec<usize> = Vec::new();
    // The paragraph and the first mark of each open field.
    let mut open: Vec<(usize, usize)> = Vec::new();
    // The last paragraph read of each open story, cell, note and text box, and if it is a box.
    let mut stories: Vec<(Option<usize>, bool)> = vec![(None, false)];
    for (at, tag) in tags.iter().enumerate() {
        if tag.name == "w:p" {
            if tag.end {
                inside.pop();
            } else {
                let paragraph = all.len();
                if !tag.empty {
                    inside.push(paragraph);
                }
                let in_box = stories.iter().any(|(_, is_box)| *is_box);
                let (last, _) = stories.last_mut()?;
                let front = last.replace(paragraph);
                if let Some(front) = front {
                    all[front].beside[1] = Some(paragraph);
                }
                all.push(Paragraph {
                    beside: [front, None],
                    in_box,
                    ..Paragraph::default()
                });
            }
            continue;
        }
        let name = local_name(tag.name);
        if STORIES.contains(&name) && !tag.empty {
            if tag.end {
                stories.pop();
            } else {
                stories.push((None, name == "txbxContent"));
            }
        }
        let Some(&paragraph) = inside.last() else {
            continue;
        };
        let value = |name| attribute(tag, name).and_then(|range| unescaped(xml, range));
        let mark = match name {
            "fldSimple" if tag.end => CLOSE,
            "fldSimple" => SIMPLE,
            "fldChar" if !tag.end => match value("w:fldCharType").as_deref() {
                Some("begin") => BEGIN,
                Some("separate") => SEPARATE,
                Some("end") => END,
                _ => continue,
            },
            "t" | "delText" | "instrText" | "delInstrText" if !tag.end && !tag.empty => {
                let next = tags.get(at + 1)?.range.start;
                let text = unescaped(xml, tag.range.end..next).unwrap_or_default();
                if name.ends_with("nstrText") {
                    let code = text.split_whitespace().collect::<String>();
                    all[paragraph].reads.push_str(&code);
                    if let Some(&(paragraph, mark)) = open.last()
                        && let Some((all, _)) = &mut all[paragraph].marks[mark].begins
                    {
                        all.push_str(&code);
                    }
                } else {
                    all[paragraph].reads.push_str(&text);
                }
                continue;
            }
            _ => continue,
        };
        let begins = matches!(mark, BEGIN | SIMPLE);
        let code = value("w:instr").filter(|_| mark == SIMPLE);
        let code = code
            .unwrap_or_default()
            .split_whitespace()
            .collect::<String>();
        if begins {
            open.push((paragraph, all[paragraph].marks.len()));
        }
        // A save writes a separator in front of an end that had none.
        if mark == END
            && all[paragraph].reads.ends_with(SEPARATE)
            && all[paragraph]
                .marks
                .last()
                .is_some_and(|mark| mark.data.is_none())
        {
            all[paragraph].reads.pop();
            all[paragraph].marks.pop();
        }
        all[paragraph].reads.push(mark);
        all[paragraph].reads.push_str(&code);
        if mark != CLOSE {
            let data = data_in(xml, &tags, at);
            all[paragraph].marks.push(Mark {
                tag: tag.range.clone(),
                empty: tag.empty,
                data,
                begins: begins.then_some((code, false)),
            });
            if data.is_some()
                && let Some(&(paragraph, mark)) = open.last()
                && let Some((_, holds)) = &mut all[paragraph].marks[mark].begins
            {
                *holds = true;
            }
        }
        if matches!(mark, END | CLOSE) || (mark == SIMPLE && tag.empty) {
            open.pop();
        }
    }
    Some(all)
}

/// Positions in the source and in the written part, grouped by a key.
#[derive(Default)]
struct Groups(HashMap<String, [Vec<usize>; 2]>);

impl Groups {
    fn at(&mut self, key: &str) -> &mut [Vec<usize>; 2] {
        self.0.entry(key.to_owned()).or_default()
    }
}

/// Whether `written` plainly holds all field data of `source`: the same paragraphs by their IDs
/// and in each the same fields in a row, with the same data or with none. It does not say so of a
/// paragraph without an ID, which could be another one, nor of a part with a comment or CDATA,
/// where a tag may be text.
pub(super) fn all_there(source: &str, written: &str) -> bool {
    const UNSURE: (&str, Option<&str>) = ("p", None);
    fn row(xml: &str) -> impl Iterator<Item = (&str, Option<&str>)> {
        xml.split('<').filter_map(|tag| {
            let name = tag.split([' ', '>', '\n', '\r', '\t']).next()?;
            match local_name(name.trim_end_matches('/')) {
                _ if tag.starts_with('!') => Some(UNSURE),
                "p" if name.starts_with("w:") => {
                    let id = tag.split_once("paraId=").and_then(|(_, id)| id.get(1..9));
                    Some(("p", id))
                }
                "p" if name.starts_with("/w:") => Some(("end", None)),
                "fldData" if !name.starts_with('/') => {
                    Some(("data", tag.split_once('>').map(|(_, data)| data)))
                }
                "fldChar" | "fldSimple" if !name.starts_with('/') => Some(("field", None)),
                _ => None,
            }
        })
    }
    let mut now = row(written);
    row(source).all(|was| was != UNSURE && now.next() == Some(was)) && now.next().is_none()
}

/// `written` with the field data of `source` in each paragraph nobody touched: the one that has
/// its ID, which the save may have `assigned`, or without IDs its place among the `ordinals` of
/// the written body, that `edited` does not name and that reads as before. The ones beside it
/// must be the same too, whatever was typed there, as a paragraph that is joined or deleted may
/// leave its ID to the next.
/// `None` when a part cannot be read.
pub(super) fn restore<'a>(
    source: &str,
    written: &str,
    assigned: &BTreeMap<u32, String>,
    ordinals: impl FnOnce() -> Option<&'a [Option<u32>]>,
    edited: impl Fn(u32) -> bool,
) -> Option<Restored> {
    let before = paragraph_occurrences(source)?;
    let after = paragraph_occurrences(written)?;
    let (was, now) = (paragraphs(source)?, paragraphs(written)?);
    if (was.len(), now.len()) != (before.len(), after.len()) {
        return None;
    }

    // Where each source paragraph stands, if its identity stands once in both parts.
    let mut named = Groups::default();
    let id = |paragraph: &ParagraphOccurrence, assigned: Option<&String>| {
        parse_paragraph_id(assigned.or(paragraph.para_id.as_ref())?).map(|id| id.to_string())
    };
    let mut nameless = vec![false; was.len()];
    for (at, paragraph) in before.iter().enumerate() {
        match id(paragraph, assigned.get(&paragraph.ordinal)) {
            Some(id) => named.at(&id)[0].push(at),
            None => nameless[at] = true,
        }
    }
    for (at, paragraph) in after.iter().enumerate() {
        if let Some(id) = id(paragraph, None) {
            named.at(&id)[1].push(at);
        }
    }
    if nameless.contains(&true)
        && let Some(ordinals) = ordinals()
    {
        // They count the paragraphs of the body outside text boxes.
        let body: Vec<usize> = (0..now.len()).filter(|at| !now[*at].in_box).collect();
        let ordinals = ordinals.iter().filter(|_| ordinals.len() == body.len());
        for (at, ordinal) in body.iter().zip(ordinals) {
            if let Some(ordinal) = ordinal
                && nameless.get(*ordinal as usize) == Some(&true)
            {
                let group = named.at(&format!("#{ordinal}"));
                group[0] = vec![*ordinal as usize];
                group[1].push(*at);
            }
        }
    }
    let mut stands = vec![None; was.len()];
    let mut placed = vec![None; now.len()];
    for [was, now] in named.0.values() {
        if let (&[was], &[now]) = (was.as_slice(), now.as_slice()) {
            stands[was] = Some(now);
            placed[now] = Some(was);
        }
    }

    let mut inserted: Vec<(&Mark<'_>, Data<'_>)> = Vec::new();
    let mut open = Vec::new();
    for (at, paragraph) in was.iter().enumerate() {
        if paragraph.data().next().is_none() {
            continue;
        }
        let as_before = |at: usize| {
            stands[at].is_some_and(|to: usize| {
                !edited(before[at].ordinal) && now[to].reads == was[at].reads
            })
        };
        let same = stands[at].map(|at| &now[at]).filter(|now| {
            let mut beside = paragraph.beside.iter().zip(now.beside);
            as_before(at)
                && now.marks.len() == paragraph.marks.len()
                && beside.all(|(was, now)| match *was {
                    Some(was) => {
                        now.is_some()
                            && stands[was] == now
                            && (edited(before[was].ordinal) || as_before(was))
                    }
                    None => now.is_none(),
                })
        });
        let Some(same) = same else {
            open.push(at);
            continue;
        };
        for (was, now) in paragraph.marks.iter().zip(&same.marks) {
            if let Some(data) = was.data.filter(|_| now.data.is_none()) {
                inserted.push((now, data));
            }
        }
    }
    inserted.sort_unstable_by_key(|(mark, _)| mark.tag.start);

    // The data that is still there belongs to a paragraph nobody edited before any other.
    open.sort_by_key(|at| edited(before[*at].ordinal));
    let mut lost = lost(&was, &now, &stands, &placed, &open);
    lost.sort_unstable();
    let lost = lost.into_iter().map(|(at, bare)| {
        let paragraph = &before[at];
        let text = super::splice::paragraph_span(source, paragraph)
            .and_then(|span| super::splice::paragraph_text(&source[span], 80));
        let para_id = assigned
            .get(&paragraph.ordinal)
            .or(paragraph.para_id.as_ref());
        Lost {
            paragraph: DroppedParagraph {
                ordinal: paragraph.ordinal,
                para_id: para_id.cloned().unwrap_or_default(),
                text: text.unwrap_or_default(),
                dropped: vec![FIELD_DATA.to_owned()],
            },
            bare,
        }
    });
    let lost = lost.collect();
    let xml = (!inserted.is_empty()).then(|| with_data(written, &inserted));
    Some(Restored { xml, lost })
}

/// Which of the `open` source paragraphs lost data, and whether a field of theirs may stand bare.
/// `stands` and `placed` name the written paragraph of a source one and the other way round.
fn lost(
    was: &[Paragraph<'_>],
    now: &[Paragraph<'_>],
    stands: &[Option<usize>],
    placed: &[Option<usize>],
    open: &[usize],
) -> Vec<(usize, bool)> {
    let key = |at: usize, code: &str| format!("{at} {code}");
    // The fields of each code in a paragraph, before and after: 1 for one that holds data.
    let mut fields = Groups::default();
    for (at, paragraph) in was.iter().enumerate() {
        for (code, holds) in paragraph.fields() {
            fields.at(&key(at, code))[0].push(usize::from(holds));
        }
    }
    // Those that stand bare where there were not as many before, by their code and paragraph and by
    // their code, and the data in paragraphs that are no certain one. In an edited paragraph that
    // held none, a bare one may have taken the place of another: second by code and paragraph.
    let mut strays = Groups::default();
    let mut loose = Groups::default();
    for (at, paragraph) in now.iter().enumerate() {
        let edited = placed[at].is_some_and(|from| was[from].reads != paragraph.reads);
        for (code, holds) in paragraph.fields() {
            let (mut more, mut unsure) = (true, false);
            if let Some(from) = placed[at] {
                let [was, now] = fields.at(&key(from, code));
                now.push(usize::from(holds));
                more = now.len() > was.len();
                unsure = edited && was.first() == Some(&0);
            }
            if more && !holds {
                strays.at(&key(at, code))[0].push(at);
                strays.at(code)[1].push(at);
            } else if unsure && !holds {
                strays.at(&key(at, code))[1].push(at);
            }
        }
        if placed[at].is_none() {
            for data in paragraph.data() {
                loose.at(data.text)[0].push(at);
            }
        }
    }

    let mut lost: Vec<(usize, bool)> = Vec::new();
    // The fields that left their paragraph, by its place in `lost`.
    let mut left: Vec<(usize, &str, usize)> = Vec::new();
    for at in open {
        // Each of them stands for one paragraph.
        let gone = stands[*at].is_none()
            && was[*at]
                .data()
                .any(|data| loose.at(data.text)[0].pop().is_none());
        let (mut missing, mut bare, known) = (gone, false, left.len());
        for (code, _) in was[*at].fields().filter(|(_, holds)| *holds) {
            // All of one code at once.
            let [was, now] = std::mem::take(fields.at(&key(*at, code)));
            let held = |fields: &[usize]| fields.iter().sum::<usize>();
            let fewer = stands[*at].is_some() && held(&now) < held(&was);
            missing |= fewer;
            // Even if as many stood bare before: it cannot be told which of them is gone.
            bare |= fewer && now.len() > held(&now);
            if now.len() < was.len() {
                left.push((lost.len(), code, was.len() - now.len()));
            }
        }
        if missing {
            lost.push((*at, bare));
        } else {
            left.truncate(known);
        }
    }
    left.sort_by_key(|(place, ..)| lost[*place].0);
    // They stand in the paragraphs beside it, as after Enter or in one it was joined to.
    for (place, code, count) in &mut left {
        let (at, bare) = &mut lost[*place];
        let near: Vec<usize> = match stands[*at] {
            Some(to) => vec![to],
            None => was[*at]
                .beside
                .iter()
                .flatten()
                .filter_map(|at| stands[*at])
                .collect(),
        };
        let gone = stands[*at].is_none();
        *bare |= gone
            && near
                .iter()
                .any(|to| !strays.at(&key(*to, code))[1].is_empty());
        let beside = near.iter().flat_map(|to| now[*to].beside).flatten();
        for to in near.iter().copied().chain(beside) {
            while *count > 0 && strays.at(&key(to, code))[0].pop().is_some() {
                strays.at(code)[1].pop();
                *count -= 1;
                *bare = true;
            }
        }
    }
    // Of the rest it cannot be told which are deleted and which stand elsewhere.
    for (place, code, count) in left {
        lost[place].1 |= count > 0 && !strays.at(code)[1].is_empty();
    }
    lost
}

/// `xml` with each data in its mark. A carriage return, which a reader takes for a line feed, is
/// written as one: elsewhere than between tags it would keep the next save from patching the part.
fn with_data(xml: &str, inserted: &[(&Mark<'_>, Data<'_>)]) -> String {
    let more: usize = inserted.iter().map(|(_, data)| data.text.len() + 80).sum();
    let mut output = String::with_capacity(xml.len() + more);
    let mut at = 0;
    for (mark, data) in inserted {
        let tag = &xml[mark.tag.clone()];
        let name = &tag[1..tag
            .find(|c: char| c.is_whitespace() || matches!(c, '/' | '>'))
            .unwrap_or(1)];
        let prefix = &name[..name.find(':').map_or(0, |colon| colon + 1)];
        output.push_str(&xml[at..mark.tag.start]);
        if mark.empty {
            output.push_str(tag.trim_end_matches('>').trim_end_matches('/').trim_end());
            output.push('>');
        } else {
            output.push_str(tag);
        }
        output.extend(["<", prefix, "fldData"]);
        if let Some(space) = data.space {
            output.extend([" xml:space=\"", space, "\""]);
        }
        output.push('>');
        output.push_str(&data.text.replace("\r\n", "\n").replace('\r', "\n"));
        output.extend(["</", prefix, "fldData>"]);
        if mark.empty {
            output.extend(["</", name, ">"]);
        }
        at = mark.tag.end;
    }
    output.push_str(&xml[at..]);
    output
}

#[cfg(test)]
mod tests {
    use super::*;

    const DATA: &str = "QUFBQUFB\r\nQkJCQkJC\r\n";
    const CITE: &str = "ADDIN EN.CITE";

    fn text(value: &str) -> String {
        format!("<w:r><w:t xml:space=\"preserve\">{value}</w:t></w:r>")
    }

    fn mark(kind: &str, data: &str) -> String {
        let open = format!("<w:r><w:fldChar w:fldCharType=\"{kind}\"");
        if data.is_empty() {
            format!("{open}/></w:r>")
        } else {
            format!("{open}><w:fldData xml:space=\"preserve\">{data}</w:fldData></w:fldChar></w:r>")
        }
    }

    fn code(value: &str) -> String {
        format!("<w:r><w:instrText xml:space=\"preserve\"> {value} </w:instrText></w:r>")
    }

    fn cite(shown: &str, data: &str) -> String {
        [
            mark("begin", data),
            code(CITE),
            mark("separate", ""),
            text(shown),
            mark("end", ""),
        ]
        .concat()
    }

    fn body(content: &str) -> String {
        format!(
            "<w:document xmlns:w=\"{}\" xmlns:w14=\"{}\"><w:body>{content}</w:body></w:document>",
            crate::xml::namespaces::W,
            crate::paragraph_identity::W14_NAMESPACE,
        )
    }

    /// A paragraph with its ID, or without one for 0.
    fn paragraph((id, content): &(u32, String)) -> String {
        match id {
            0 => format!("<w:p>{content}</w:p>"),
            id => format!("<w:p w14:paraId=\"{id:08X}\">{content}</w:p>"),
        }
    }

    fn part(paragraphs: &[(u32, String)]) -> String {
        body(&paragraphs.iter().map(paragraph).collect::<String>())
    }

    /// The part `restore` writes, and the ordinal of each source paragraph that lost data with
    /// whether a field stands bare there.
    fn saved(
        source: &str,
        written: &str,
        ordinals: Option<&[Option<u32>]>,
        edited: &[u32],
    ) -> (String, Vec<(u32, bool)>) {
        let edited = |ordinal| edited.contains(&ordinal);
        let Some(saved) = restore(source, written, &BTreeMap::new(), || ordinals, edited) else {
            return (written.to_owned(), Vec::new());
        };
        let lost = saved.lost.iter();
        let lost = lost
            .map(|lost| (lost.paragraph.ordinal, lost.bare))
            .collect();
        (saved.xml.unwrap_or(written.to_owned()), lost)
    }

    fn lines(data: [&str; 3]) -> [(u32, String); 5] {
        [
            (1, text("Plain")),
            (2, text("One ") + &cite("[1]", data[0])),
            (3, text("Two ") + &cite("[2]", data[1])),
            (4, text("Three ") + &cite("[3]", data[2])),
            (5, text("Last")),
        ]
    }

    #[test]
    fn data_goes_back_into_the_paragraphs_nobody_touched() {
        let source = part(&lines([DATA, "MjIy", "MzMz"]));
        let mut written = lines(["", "", ""]);
        written[4].1 = text("Last!");
        let mut expected = lines([&DATA.replace('\r', ""), "MjIy", "MzMz"]);
        expected[4].1 = text("Last!");
        let (xml, lost) = saved(&source, &part(&written), None, &[4]);
        assert_eq!((&xml, lost), (&part(&expected), vec![]));
        assert!(!crate::xml::reads_as_written(source.as_bytes()));
        assert!(crate::xml::reads_as_written(xml.as_bytes()));
        // Everything in the paragraph that was touched stays bare and is named.
        written[1].1 = text("Onex ") + &cite("[1]", "");
        expected[1].1 = written[1].1.clone();
        let (xml, lost) = saved(&source, &part(&written), None, &[1, 4]);
        assert_eq!((xml, lost), (part(&expected), vec![(1, true)]));
    }

    #[test]
    fn data_goes_back_into_nested_and_simple_fields_and_look_alikes() {
        let content = |data: [&str; 5]| {
            let simple = |data: &str| match data {
                "" => String::new(),
                data => format!("<w:fldData>{data}</w:fldData>"),
            };
            [
                mark("begin", data[0]),
                code(CITE),
                mark("begin", data[1]),
                code("ADDIN EN.CITE.DATA"),
                // A save writes a separator here.
                if data[1].is_empty() {
                    mark("separate", "")
                } else {
                    String::new()
                },
                mark("end", ""),
                mark("separate", ""),
                text("(Doe)"),
                mark("end", ""),
                format!("<w:fldSimple w:instr=\" SEQ x \">{}", simple(data[2])),
                text("1"),
                "</w:fldSimple>".to_owned(),
                cite("(Doe)", data[3]),
                cite("(Doe)", data[4]),
            ]
            .concat()
        };
        let source = [(1, content(["MTEx", "MjIy", "MzMz", "NDQ0", "NTU1"]))];
        let written = part(&[(1, content([""; 5]))]);
        let (xml, lost) = saved(&part(&source), &written, None, &[]);
        let data: Vec<_> = paragraphs(&xml).unwrap()[0]
            .data()
            .map(|data| data.text.to_owned())
            .collect();
        assert_eq!(
            (data.join(" "), lost),
            ("MTEx MjIy MzMz NDQ0 NTU1".to_owned(), vec![])
        );
    }

    #[test]
    fn data_goes_back_by_the_source_ordinal_where_there_is_no_id() {
        let nameless = |lines: &[(u32, String)]| {
            part(
                &lines
                    .iter()
                    .map(|line| (0, line.1.clone()))
                    .collect::<Vec<_>>(),
            )
        };
        let source = nameless(&lines(["MTEx", "MjIy", "MzMz"]));
        let mut written = lines(["", "", ""]).to_vec();
        written[4].1 = text("Last!");
        let all: Vec<_> = (0..5).map(Some).collect();
        let mut expected = lines(["MTEx", "MjIy", "MzMz"]).to_vec();
        expected[4].1 = text("Last!");
        let done = saved(&source, &nameless(&written), Some(&all), &[4]);
        assert_eq!(done, (nameless(&expected), vec![]));
        // Without them, or with another number of them, nothing is certain.
        for ordinals in [None, Some(&all[..4])] {
            let (xml, lost) = saved(&source, &nameless(&written), ordinals, &[4]);
            assert_eq!(xml, nameless(&written));
            assert_eq!(lost, [(1, true), (2, true), (3, true)]);
        }
        // A paragraph that came in between has no ordinal, and its neighbours are not as before.
        written.insert(2, (0, text("New ") + &cite("[9]", "")));
        let ordinals = [Some(0), Some(1), None, Some(2), Some(3), Some(4)];
        let (xml, lost) = saved(&source, &nameless(&written), Some(&ordinals), &[4]);
        assert_eq!(lost, [(1, true), (2, true)]);
        assert_eq!(xml.matches("</w:fldData>").count(), 1);
        assert!(xml.contains("MzMz"));
        // One that was taken out and put in again elsewhere is another paragraph.
        let mut moved = lines(["", "", ""]).to_vec();
        let line = moved.remove(1);
        moved.insert(3, line);
        let ordinals = [Some(0), Some(2), Some(3), None, Some(4)];
        let (xml, lost) = saved(&source, &nameless(&moved), Some(&ordinals), &[1]);
        assert_eq!(
            (xml, lost),
            (nameless(&moved), vec![(1, true), (2, true), (3, true)])
        );
    }

    #[test]
    fn source_ordinals_count_the_paragraphs_of_text_boxes_and_tables() {
        let boxed =
            |value: &str| format!("<w:txbxContent><w:p>{}</w:p></w:txbxContent>", text(value));
        let plain = format!("<w:r><w:pict>{}</w:pict></w:r>", boxed("In a box"));
        let twice = format!(
            "<w:r><mc:AlternateContent><mc:Choice>{0}</mc:Choice><mc:Fallback>{0}</mc:Fallback></mc:AlternateContent></w:r>",
            boxed("In a box")
        );
        let table = format!(
            "<w:tbl><w:tr><w:tc><w:p>{}</w:p></w:tc></w:tr></w:tbl>",
            text("Cell")
        );
        let list = |front: &str, data: [&str; 2], last: &str| {
            let line = |content: &str| format!("<w:p>{content}</w:p>");
            let cited = data.map(|data| line(&cite("[1]", data))).concat();
            body(&format!(
                "{front}{}{cited}{}",
                line(&text("Plain")),
                line(&text(last))
            ))
        };
        for (front, ordinals, last) in [
            (format!("<w:p>{plain}</w:p>"), vec![0, 2, 3, 4, 5], 5),
            (format!("<w:p>{twice}</w:p>"), vec![0, 3, 4, 5, 6], 6),
            (table, vec![0, 1, 2, 3, 4], 4),
        ] {
            let ordinals: Vec<_> = ordinals.into_iter().map(Some).collect();
            let source = list(&front, ["MTEx", "MjIy"], "Last");
            let written = list(&front, ["", ""], "Last!");
            let expected = list(&front, ["MTEx", "MjIy"], "Last!");
            assert_eq!(
                saved(&source, &written, Some(&ordinals), &[last]),
                (expected, vec![])
            );
            // One line off, though as many, is seen in the lines beside it.
            let mut shifted = ordinals.clone();
            shifted.rotate_left(1);
            assert_eq!(saved(&source, &written, Some(&shifted), &[last]).0, written);
        }
    }

    #[test]
    fn an_id_that_another_paragraph_got_takes_no_data() {
        let list = |lines: &[(u32, &str, &str)]| -> Vec<(u32, String)> {
            lines
                .iter()
                .map(|(id, shown, data)| (*id, cite(shown, data)))
                .collect()
        };
        let source = part(&list(&[
            (1, "[1]", "MTEx"),
            (2, "[2]", "MjIy"),
            (3, "[3]", "MzMz"),
            (4, "[4]", "NDQ0"),
        ]));
        for (name, written, edited) in [
            (
                "the first deleted with its line end, the rest renumbered",
                list(&[(1, "[1]", ""), (3, "[2]", ""), (4, "[3]", "")]),
                vec![1, 2, 3],
            ),
            (
                "the first joined to the second, which kept its ID, and its citation deleted",
                list(&[(2, "[2]", ""), (3, "[3]", "")]),
                vec![],
            ),
            (
                "two lines swapped, with the numbers in the new order",
                list(&[(2, "[1]", ""), (1, "[2]", "")]),
                vec![],
            ),
        ] {
            let written = part(&written);
            let (xml, lost) = saved(&source, &written, None, &edited);
            assert_eq!(xml, written, "{name}");
            assert!(lost.iter().any(|(_, bare)| *bare), "{name}");
        }
        // An ID that stands twice names neither, nor a neighbour.
        let twice = part(&list(&[
            (1, "[1]", "MTEx"),
            (2, "[2]", "MjIy"),
            (2, "[3]", "MzMz"),
            (4, "[4]", "NDQ0"),
        ]));
        let written = part(&list(&[
            (1, "[1]", ""),
            (2, "[2]", ""),
            (2, "[3]", ""),
            (4, "[4]", ""),
        ]));
        assert_eq!(saved(&twice, &written, None, &[]).0, written);
    }

    #[test]
    fn a_text_or_a_nested_field_like_another_takes_no_data() {
        let table = |id: u32, number: u32, data: &str| {
            (
                id,
                text(&format!("See Table {number} ")) + &cite("(Doe, 2020)", data) + &text("."),
            )
        };
        let source = part(&[table(1, 1, "MTEx"), table(2, 2, "MjIy")]);
        let written = part(&[table(1, 2, ""), table(2, 3, "")]);
        let lost = vec![(0, true), (1, true)];
        assert_eq!(saved(&source, &written, None, &[]), (written, lost));
        let quote = |shown: [&str; 2], data: [&str; 2]| {
            [
                mark("begin", ""),
                code("QUOTE"),
                mark("separate", ""),
                text("A long text that was reported by "),
                cite(shown[0], data[0]),
                text(" and "),
                cite(shown[1], data[1]),
                mark("end", ""),
            ]
            .concat()
        };
        let source = part(&[(1, quote(["(Doe)", "(Roe)"], ["MTEx", "MjIy"]))]);
        let written = part(&[(1, quote(["(Roe)", "(Doe)"], ["", ""]))]);
        assert_eq!(
            saved(&source, &written, None, &[]),
            (written, vec![(0, true)])
        );
    }

    #[test]
    fn the_paragraphs_beside_it_are_those_of_its_own_cell() {
        let table = |cells: &[&[(u32, String)]]| {
            let cell = |cell: &&[(u32, String)]| {
                format!(
                    "<w:tc>{}</w:tc>",
                    cell.iter().map(paragraph).collect::<String>()
                )
            };
            let cells: String = cells.iter().map(cell).collect();
            body(&format!("<w:tbl><w:tr>{cells}</w:tr></w:tbl>"))
        };
        let line = |id: u32, shown: &str, data: &str| (id, cite(shown, data));
        let source = table(&[
            &[line(1, "[1]", "MTEx"), line(2, "[2]", "MjIy")],
            &[line(3, "[3]", "MzMz")],
        ]);
        // The last line of the first cell is gone: what stood beside it is not certain, the
        // paragraph of the next cell is.
        let written = table(&[&[line(1, "[1]", "")], &[line(3, "[3]", "")]]);
        let expected = table(&[&[line(1, "[1]", "")], &[line(3, "[3]", "MzMz")]]);
        let lost = vec![(0, true), (1, false)];
        assert_eq!(saved(&source, &written, None, &[1]), (expected, lost));
    }

    #[test]
    fn what_an_edit_took_away_or_what_still_stands_is_not_bare() {
        let source = part(&[
            (1, text("In ") + &cite("1", "MTEx")),
            (2, cite("(Doe)", "MTEx")),
        ]);
        for data in ["MTEx", ""] {
            let written = part(&[(1, text("In 2021")), (2, cite("(Doe)", data))]);
            let expected = part(&[(1, text("In 2021")), (2, cite("(Doe)", "MTEx"))]);
            assert_eq!(
                saved(&source, &written, None, &[0]),
                (expected, vec![(0, false)])
            );
        }
    }

    #[test]
    fn a_citation_that_stands_bare_in_another_paragraph_is_named() {
        let source = part(&[
            (1, text("One ")),
            (2, text("Two ") + &cite("[1]", "MTEx")),
            (3, text("Last")),
        ]);
        let joined = vec![(1, text("One Two ") + &cite("[1]", "")), (3, text("Last"))];
        let split = vec![
            (1, text("One ")),
            (2, text("Two ")),
            (9, cite("[1]", "")),
            (3, text("Last")),
        ];
        for written in [part(&joined), part(&split)] {
            let lost = vec![(1, true)];
            assert_eq!(
                saved(&source, &written, None, &[0, 1]),
                (written.clone(), lost)
            );
        }
    }

    #[test]
    fn a_citation_that_takes_the_place_of_a_bare_one_is_named() {
        let source = part(&[
            (1, text("One ") + &cite("[1]", "") + &cite("[2]", "MjIy")),
            (2, text("Last")),
        ]);
        let written = part(&[(1, text("One ") + &cite("[2]", "")), (2, text("Last"))]);
        let lost = vec![(0, true)];
        assert_eq!(
            saved(&source, &written, None, &[0]),
            (written.clone(), lost)
        );
        // It came from the next paragraph, which was joined to this one.
        let source = part(&[
            (1, text("One ") + &cite("[1]", "")),
            (3, cite("[2]", "MjIy")),
            (2, text("Last")),
        ]);
        let lost = vec![(1, true)];
        assert_eq!(saved(&source, &written, None, &[0, 1]), (written, lost));
    }

    #[test]
    fn data_that_is_all_there_is_not_looked_for() {
        let (one, two) = (cite("[1]", "MTEx"), cite("[2]", "MjIy"));
        let source = part(&[(1, one.clone()), (2, two.clone()), (3, text("Three"))]);
        let written = |lines: &[(u32, String)]| all_there(&source, &part(lines));
        assert!(written(&[
            (1, one.clone()),
            (2, two.clone()),
            (3, text("Threex"))
        ]));
        // One stands bare, two changed places, and a copy makes up for the one that is bare.
        assert!(!written(&[(1, one.clone()), (2, cite("[2]", ""))]));
        assert!(!written(&[(1, two.clone()), (2, one.clone())]));
        assert!(!written(&[(1, one), (2, cite("[2]", "")), (4, two)]));

        // A copy with the same data takes the place of a page number, and the first is bare.
        let simple = |code: &str, data: &str| {
            format!(r#"<w:fldSimple w:instr="{code}">{data}<w:r><w:t>1</w:t></w:r></w:fldSimple>"#)
        };
        let whole = simple(CITE, "<w:fldData>MTEx</w:fldData>");
        let source = part(&[(1, whole.clone()), (2, whole.clone() + &simple("PAGE", ""))]);
        let written = part(&[(1, simple(CITE, "")), (2, whole.clone() + &whole)]);
        assert!(!all_there(&source, &written));
        // The page number in front of it is deleted, and a copy stands behind the bare one.
        let source = part(&[
            (1, simple("PAGE", "")),
            (2, whole.clone()),
            (3, text("Three")),
        ]);
        let written = part(&[(1, text("One")), (2, simple(CITE, "")), (3, whole.clone())]);
        assert!(!all_there(&source, &written));
        // The copy stands right behind the text box that holds the bare one.
        let boxed = |inside: &str, behind: &str| {
            let inner = paragraph(&(2, inside.to_owned()));
            let content = format!("<w:txbxContent>{inner}</w:txbxContent>{behind}");
            part(&[(1, content)])
        };
        let page = simple("PAGE", "");
        let written = boxed(&simple(CITE, ""), &whole);
        assert!(!all_there(&boxed(&format!("{page}{whole}"), ""), &written));
        for text in [format!("<!--{page}-->"), format!("<![CDATA[{page}]]>")] {
            let source = boxed(&format!("{text}{whole}"), "");
            assert!(!all_there(&source, &written) && !all_there(&source, &source));
        }
        // Without IDs a paragraph may be another one.
        let source = part(&[(1, whole.clone()), (2, whole)]);
        let nameless = source.replace("w14:paraId", "w:rsidR");
        assert!(all_there(&source, &source) && !all_there(&nameless, &nameless));
    }

    #[test]
    fn a_bare_citation_is_named_before_one_that_is_gone() {
        // The second paragraph was joined to the first, and the save left two citations out.
        let source = part(&[
            (1, cite("[1]", "MTEx")),
            (1, text("Two ") + &cite("[2]", "MjIy")),
            (3, text("Three ") + &cite("[3]", "MzMz")),
        ]);
        let joined = cite("[1]", "") + &text("Two ");
        let written = part(&[(1, joined), (3, text("Three "))]);
        let (_, lost) = saved(&source, &written, None, &[0, 1]);
        assert!(lost.iter().any(|(at, bare)| *at < 2 && *bare), "{lost:?}");
    }

    #[test]
    fn of_two_equal_citations_the_edited_one_is_named() {
        let line = |data| format!("<w:p>{}</w:p>", cite("[1]", data));
        let source = body(&["MTEx", "MTEx"].map(line).concat());
        let written = body(&["", "MTEx"].map(line).concat());
        let lost = vec![(0, true)];
        assert_eq!(saved(&source, &written, None, &[0]), (written, lost));
    }

    #[test]
    fn a_deleted_citation_is_not_named_for_one_that_was_split_off() {
        let source = part(&[
            (1, text("One ") + &cite("[1]", "MTEx")),
            (2, text("Two ") + &cite("[2]", "MjIy")),
            (3, text("Last")),
        ]);
        let written = part(&[
            (1, text("One ")),
            (2, text("Two ")),
            (9, cite("[2]", "")),
            (3, text("Last")),
        ]);
        let lost = vec![(0, false), (1, true)];
        assert_eq!(saved(&source, &written, None, &[0, 1]), (written, lost));
    }

    #[test]
    fn a_copied_text_box_with_data_hides_no_loss() {
        let boxed = format!(
            "<w:txbxContent><w:p>{}</w:p></w:txbxContent>",
            cite("(Doe)", "MTEx")
        );
        let list = |data: &str, last: &str| {
            part(&[
                (1, boxed.clone()),
                (2, cite("[1]", data)),
                (3, last.to_owned()),
            ])
        };
        let source = list("MjIy", "");
        let done = saved(&source, &list("", &boxed), None, &[3]);
        assert_eq!(done, (list("MjIy", &boxed), vec![]));
    }

    #[test]
    fn two_separators_and_fields_without_an_end_are_left_alone() {
        let twice = mark("separate", "MTEx") + &mark("separate", "MTEx") + &text("(Doe)");
        let source = part(&[
            (1, mark("begin", "MTEx") + &code(CITE) + &twice),
            (2, text("Plain")),
        ]);
        let once = mark("begin", "") + &code(CITE) + &mark("separate", "") + &text("(Doe)");
        let written = part(&[(1, once), (2, text("Plain!"))]);
        assert_eq!(
            saved(&source, &written, None, &[1]),
            (written, vec![(0, true)])
        );
    }

    #[derive(Clone)]
    enum Item {
        Text(String),
        Cite(usize, String),
    }
    type Lines = Vec<(u32, Vec<Item>)>;

    const TEXTS: [&str; 10] = [
        "",
        " ",
        ", ",
        "; ",
        " and ",
        ". ",
        "See ",
        "See Table 1 ",
        "See Table 2 ",
        "Li found it ",
    ];

    /// Citations and texts are moved, edited, renumbered and deleted, and paragraphs joined,
    /// split, moved, deleted and written like another, at random. A citation that holds data after
    /// that holds its own, unless it stands at the place of the one the data came from, in a
    /// paragraph that reads as before between two that do, which no one could tell from the
    /// document.
    #[test]
    fn random_edits_never_give_data_to_another_citation() {
        let mut state = 0x9E37_79B9_7F4A_7C15_u64;
        let mut below = |limit: usize| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            (state >> 33) as usize % limit
        };
        let render = |lines: &Lines, data: &dyn Fn(usize) -> String| {
            let line = |(id, items): &(u32, Vec<Item>)| {
                let item = |item: &Item| match item {
                    Item::Text(value) => text(value),
                    Item::Cite(which, shown) => cite(shown, &data(*which)),
                };
                (*id, items.iter().map(item).collect::<String>())
            };
            part(&lines.iter().map(line).collect::<Vec<_>>())
        };
        // A line and the ones beside it, with their IDs, as they read.
        let reads = |lines: &Lines, at: usize| -> [Option<(u32, String)>; 3] {
            let item = |item: &Item| match item {
                Item::Text(value) => value.clone(),
                Item::Cite(_, shown) => format!("\0{shown}\0"),
            };
            [at.checked_sub(1), Some(at), Some(at + 1)].map(|at| {
                let (id, items) = lines.get(at?)?;
                Some((*id, items.iter().map(item).collect()))
            })
        };
        let cited = |items: &[Item]| -> Vec<usize> {
            let which = items.iter().filter_map(|item| match item {
                Item::Cite(which, _) => Some(*which),
                Item::Text(_) => None,
            });
            which.collect()
        };
        let (mut restored, mut bare, mut alike) = (0, 0, 0);
        for _ in 0..CASES {
            let numbered = below(2) == 0;
            let mut count = 0;
            let mut source: Lines = Vec::new();
            for id in 1..=3 + below(4) as u32 {
                let mut items = Vec::new();
                for turn in 0..=below(3) {
                    if turn > 0 {
                        count += 1;
                        let shown = match numbered {
                            true => format!("[{count}]"),
                            false => format!("(Doe, {})", 2018 + below(4)),
                        };
                        items.push(Item::Cite(count, shown));
                    }
                    items.push(Item::Text(TEXTS[below(TEXTS.len())].to_owned()));
                }
                source.push((id, items));
            }
            let data = |which: usize| format!("Q{which}");
            let mut written = source.clone();
            for _ in 0..below(5) {
                let at = below(written.len());
                let items = written[at].1.len();
                let to = below(written.len());
                match below(13) {
                    0 | 1 if items > 0 => {
                        let from = below(items);
                        let until = (from + 1 + below(2)).min(items);
                        let moved: Vec<Item> = written[at].1.drain(from..until).collect();
                        let place = below(written[to].1.len() + 1);
                        written[to].1.splice(place..place, moved);
                    }
                    2 | 3 if items > 0 => match &mut written[at].1[below(items)] {
                        Item::Text(value) => *value = TEXTS[below(TEXTS.len())].to_owned(),
                        Item::Cite(_, shown) if numbered => *shown = format!("[{}]", below(6) + 1),
                        Item::Cite(_, shown) => *shown = format!("(Doe, {})", 2018 + below(4)),
                    },
                    4 | 5 if items > 0 => {
                        let from = below(items);
                        written[at].1.drain(from..(from + 1 + below(2)).min(items));
                    }
                    6 if at + 1 < written.len() => {
                        let next = written.remove(at + 1);
                        written[at].1.extend(next.1);
                        if below(2) == 0 {
                            written[at].0 = next.0;
                        }
                    }
                    7 => {
                        let rest = written[at].1.split_off(below(items + 1));
                        written.insert(at + 1, (100 + below(1 << 20) as u32, rest));
                    }
                    8 | 9 if written.len() > 1 => {
                        let gone = written.remove(at);
                        if let Some(next) = written.get_mut(at)
                            && below(2) == 0
                        {
                            next.0 = gone.0;
                        }
                    }
                    10 | 11 if numbered => {
                        let mut next = 0;
                        for item in written.iter_mut().flat_map(|line| &mut line.1) {
                            if let Item::Cite(_, shown) = item {
                                next += 1;
                                *shown = format!("[{next}]");
                            }
                        }
                    }
                    _ => written.swap(at, to),
                }
            }
            let (before, after) = (render(&source, &data), render(&written, &|_| String::new()));
            let (xml, lost) = saved(&before, &after, None, &[]);
            let mut fields = xml.split("fldCharType=\"begin\"").skip(1);
            for (at, line) in written.iter().enumerate() {
                let mut place = 0;
                for item in &line.1 {
                    let Item::Cite(which, shown) = item else {
                        continue;
                    };
                    place += 1;
                    let field = fields.next().expect("a field for each citation");
                    let field = field.split("</w:r>").next().unwrap_or_default();
                    let held = field
                        .split('>')
                        .nth(2)
                        .filter(|_| field.contains("fldData"));
                    let Some(held) = held.map(|held| held.trim_end_matches("</w:fldData")) else {
                        bare += 1;
                        assert!(lost.iter().any(|(_, bare)| *bare), "{before}\n{after}");
                        continue;
                    };
                    restored += 1;
                    if held != data(*which) {
                        alike += 1;
                        let from = source.iter().position(|from| from.0 == line.0);
                        let same = from.is_some_and(|from| {
                            let other = cited(&source[from].1).get(place - 1).copied();
                            reads(&source, from) == reads(&written, at)
                                && other.is_some_and(|other| data(other) == held)
                        });
                        assert!(same, "{shown} holds {held}\n{before}\n{after}");
                    }
                }
            }
        }
        assert!(
            restored > CASES && bare > CASES && alike * 200 < restored,
            "{restored} {bare} {alike}"
        );
    }

    const CASES: usize = 4000;
}
