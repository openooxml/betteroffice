//! Field data (`w:fldData`), which the model does not hold: put back after a save into the
//! paragraphs that read as before.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use serde::{Deserialize, Serialize};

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
    /// Whether one of those in this line does.
    holds_here: bool,
    within: Within,
}

/// What a field character or simple field stands in within its paragraph.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
enum Within {
    #[default]
    Paragraph,
    /// A tracked change.
    Change,
    /// A content control or a link.
    Other,
    /// A field that begins or ends in another line.
    Lines,
}

/// Which fields of the opened file those of a line are, as a session knows them: the ordinal of the
/// line each was opened in, its rank there and how many that line had.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct FieldOrigins {
    pub part: String,
    #[hyperfly(via = "FieldRanks")]
    pub fields: Vec<(u32, u32, u32)>,
}

/// The fields of [`FieldOrigins`] for a message, whose lists hold one type.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct FieldRanks(Vec<[u32; 3]>);

impl From<Vec<(u32, u32, u32)>> for FieldRanks {
    fn from(fields: Vec<(u32, u32, u32)>) -> Self {
        Self(fields.into_iter().map(Into::into).collect())
    }
}

impl From<FieldRanks> for Vec<(u32, u32, u32)> {
    fn from(FieldRanks(fields): FieldRanks) -> Self {
        fields.into_iter().map(Into::into).collect()
    }
}

/// The data one field holds: the code of the field, and the data at each of its marks.
#[derive(Clone, Debug, PartialEq)]
pub(super) struct HeldData {
    code: String,
    marks: Vec<Option<(Option<String>, String)>>,
}

/// The fields of each line of a part that has any, by the ordinal of the line.
#[derive(Clone, Debug, Default)]
pub(super) struct OpenedFields(BTreeMap<u32, OpenedLine>);

#[derive(Clone, Debug)]
struct OpenedLine {
    holds_data: bool,
    fields: Vec<OpenedField>,
}

#[derive(Clone, Debug)]
struct OpenedField {
    code: String,
    within: Within,
    /// Whether it ends in a later line.
    open: bool,
    held: Option<HeldData>,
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

/// A text between two tags as the parser reads it: without the comments in it, CDATA as text.
pub(super) fn text_in(mut xml: &str) -> String {
    let mut text = String::new();
    loop {
        let (plain, other) = xml.split_at(xml.find('<').unwrap_or(xml.len()));
        text.push_str(&unescaped(plain, 0..plain.len()).unwrap_or_default());
        let close = match other {
            "" => return text,
            other if other.starts_with("<!--") => "-->",
            other if other.starts_with("<![CDATA[") => "]]>",
            _ => "?>",
        };
        let (inside, rest) = other.split_once(close).unwrap_or((other, ""));
        text.push_str(inside.strip_prefix("<![CDATA[").unwrap_or_default());
        xml = rest;
    }
}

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
    /// The marks of its [`outer_fields`](Self::outer_fields) as they begin, and whether each ends
    /// in a later line.
    fn fields_in_order(&self) -> Vec<(Range<usize>, bool)> {
        let fields = self.outer_fields().into_iter().map(|(reads, marks)| {
            let count = |marks: [char; 2]| reads.matches(marks).count();
            (marks, count([BEGIN, SIMPLE]) != count([END, CLOSE]))
        });
        let mut fields: Vec<_> = fields.collect();
        fields.sort_unstable_by_key(|(marks, _)| marks.start);
        fields
    }

    fn code(&self, (marks, _): &(Range<usize>, bool)) -> Option<&str> {
        let (code, _) = self.marks[marks.start].begins.as_ref()?;
        Some(code)
    }

    /// The fields behind the begin of one that ends in a later line, without those it shows there.
    /// They stand right behind it and are told by their codes: some of what it had `shown` when it
    /// was opened, in that order, or all of it if one the plan names `may_have` such a code.
    fn not_shown(
        &self,
        mut behind: Vec<(Range<usize>, bool)>,
        shown: &[OpenedField],
        may_have: impl Fn(&str) -> bool,
    ) -> Option<Vec<(Range<usize>, bool)>> {
        let mut codes = behind.iter().map(|field| self.code(field));
        let (mut count, mut left) = (0, shown.iter());
        if shown.iter().any(|was| may_have(&was.code)) {
            let same = left.all(|was| codes.next() == Some(Some(&*was.code)));
            same.then_some(())?;
            count = shown.len();
        } else {
            let shows = |code: &Option<&str>| shown.iter().any(|was| Some(&*was.code) == *code);
            for code in codes.take_while(shows) {
                left.find(|was| Some(&*was.code) == code)?;
                count += 1;
            }
        }
        Some(behind.split_off(count))
    }

    /// What a field stands in. One that ends in a later line is sure only if it holds no data here.
    fn within(&self, (marks, open): &(Range<usize>, bool)) -> Within {
        let begin = &self.marks[marks.start];
        if *open && begin.holds_here {
            Within::Lines
        } else {
            begin.within
        }
    }

    fn data(&self) -> impl Iterator<Item = Data<'_>> {
        self.marks.iter().filter_map(|mark| mark.data)
    }

    /// Its fields that stand in no other one which ends here too, each by its letters and digits,
    /// with its marks. A save may write what is between those in another way. One that ends in a
    /// later paragraph reads to the end of this one.
    fn outer_fields(&self) -> Vec<(String, Range<usize>)> {
        self.outer_fields_by(char::is_alphanumeric)
    }

    /// The same by the letters that `counts` says yes to.
    fn outer_fields_by(&self, counts: fn(char) -> bool) -> Vec<(String, Range<usize>)> {
        // The first letter and the first mark of each open field, and all four of each whole one.
        let mut open: Vec<(usize, usize)> = Vec::new();
        let mut whole: Vec<(Range<usize>, Range<usize>)> = Vec::new();
        let mut next = 0;
        for (at, letter) in self.reads.char_indices() {
            if matches!(letter, BEGIN | SIMPLE) {
                open.push((at, next));
            }
            next += usize::from(matches!(letter, BEGIN | SEPARATE | END | SIMPLE));
            if matches!(letter, END | CLOSE)
                && let Some((start, first)) = open.pop()
            {
                // Those in it leave their paragraph only with it.
                while whole.pop_if(|(letters, _)| letters.start > start).is_some() {}
                whole.push((start..at + 1, first..next));
            }
        }
        let open = open.into_iter();
        whole.extend(open.map(|(start, first)| (start..self.reads.len(), first..next)));
        let read = |letters: Range<usize>| {
            let letters = self.reads[letters].chars();
            letters
                .filter(|letter| *letter <= CLOSE || counts(*letter))
                .collect()
        };
        let fields = whole.into_iter();
        fields
            .map(|(letters, marks)| (read(letters), marks))
            .collect()
    }

    /// The data of each of some of its marks, as a save writes it.
    fn data_of(&self, marks: Range<usize>) -> Vec<Option<Cow<'_, str>>> {
        let marks = self.marks.get(marks).unwrap_or_default().iter();
        marks
            .map(|mark| mark.data.map(|data| line_feeds(data.text)))
            .collect()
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
    // The paragraph of each open content control and link in one.
    let mut around: Vec<(usize, Within)> = Vec::new();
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
        let within = match name {
            "sdt" | "hyperlink" => Within::Other,
            "ins" | "del" | "moveFrom" | "moveTo" => Within::Change,
            _ => Within::Paragraph,
        };
        if within != Within::Paragraph && !tag.empty {
            if tag.end {
                around.pop();
            } else {
                around.push((paragraph, within));
            }
        }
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
                let text = text_in(&xml[tag.range.end..next]);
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
        // A save writes a simple field in one tag as two.
        if mark == SIMPLE && tag.empty {
            all[paragraph].reads.push(CLOSE);
        }
        if mark != CLOSE {
            let data = data_in(xml, &tags, at);
            let holds = |kind| around.contains(&(paragraph, kind));
            let kinds = [Within::Other, Within::Change];
            let within = kinds.into_iter().find(|kind| holds(*kind));
            all[paragraph].marks.push(Mark {
                tag: tag.range.clone(),
                empty: tag.empty,
                data,
                begins: begins.then_some((code, false)),
                holds_here: false,
                within: within.unwrap_or_default(),
            });
            if data.is_some()
                && let Some(&(line, mark)) = open.last()
                && let begin = &mut all[line].marks[mark]
                && let Some((_, holds)) = &mut begin.begins
            {
                *holds = true;
                begin.holds_here |= line == paragraph;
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

/// A field: the ordinal of its paragraph, how many fields that one has, and which of them it is.
#[doc(hidden)]
pub type FieldAt = (u32, usize, usize);

/// A field, with a number that all with the same data share, or `None` for one without data.
pub type HeldAt = (FieldAt, Option<usize>);

/// The fields that read alike in a paragraph of `source` that stays and in the `removed` ones it is
/// the nearest to on either side: its own, in order, and theirs. Only where one of its own holds
/// data and one of theirs other data or none. Deleting from one into the other leaves the words of
/// either under the ID of the first, or of the second where a suggestion was accepted, and only the
/// data tells the two apart.
#[doc(hidden)]
pub fn like_ones_beside(source: &str, removed: &[u32]) -> Vec<[Vec<HeldAt>; 2]> {
    if removed.is_empty() || !source.contains("fldData") {
        return Vec::new();
    }
    let Some(paragraphs) = paragraphs(source) else {
        return Vec::new();
    };
    // The plan takes a letter for the element that stands for it, as a hyphen that does not break.
    let counts = |letter: char| letter.is_alphanumeric() || letter.is_ascii_punctuation();
    let mut numbers = HashMap::new();
    let mut fields = |at: usize| -> Vec<(String, Option<usize>)> {
        let fields = paragraphs[at].outer_fields_by(counts).into_iter();
        fields
            .map(|(reads, marks)| {
                let data = paragraphs[at].data_of(marks);
                let next = numbers.len();
                let held = data.iter().any(Option::is_some);
                (reads, held.then(|| *numbers.entry(data).or_insert(next)))
            })
            .collect()
    };
    let removed: BTreeSet<usize> = removed
        .iter()
        .map(|ordinal| *ordinal as usize)
        .filter(|at| *at < paragraphs.len())
        .collect();
    // The next one that stays, over those that go too: each asks only the one beside it.
    let mut near = [HashMap::new(), HashMap::new()];
    let mut ask = |side: usize, at: usize| {
        let beside = paragraphs[at].beside[side];
        let stays = beside.filter(|beside| !removed.contains(beside));
        let stays = stays.or_else(|| near[side].get(&beside?).copied().flatten());
        near[side].insert(at, stays);
    };
    removed.iter().for_each(|&at| ask(0, at));
    removed.iter().rev().for_each(|&at| ask(1, at));
    let mut alike = BTreeMap::<usize, BTreeMap<String, [Vec<HeldAt>; 2]>>::new();
    for &gone in &removed {
        if paragraphs[gone].marks.is_empty() {
            continue;
        }
        let gone_fields = fields(gone);
        for stays in near.iter().filter_map(|near| *near.get(&gone)?) {
            let like = alike.entry(stays).or_insert_with(|| {
                let mut like = BTreeMap::<_, [Vec<_>; 2]>::new();
                let own = fields(stays);
                let of = own.len();
                for (at, (reads, data)) in own.into_iter().enumerate() {
                    like.entry(reads).or_default()[0].push(((stays as u32, of, at), data));
                }
                like
            });
            for (at, (reads, data)) in gone_fields.iter().enumerate() {
                if let Some([_, theirs]) = like.get_mut(reads) {
                    theirs.push(((gone as u32, gone_fields.len(), at), *data));
                }
            }
        }
    }
    let mut alike: Vec<_> = alike
        .into_values()
        .flat_map(BTreeMap::into_values)
        .collect();
    alike.retain(|[own, theirs]| {
        let Some((_, first)) = theirs.first() else {
            return false;
        };
        let mixed = theirs.iter().any(|(_, data)| data != first);
        let mut own = own.iter();
        own.any(|(_, data)| data.is_some() && (mixed || data != first))
    });
    alike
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
/// leave its ID to the next. A field stays bare if it could be another one: see [`unsure`].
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

    let as_before = |at: usize| {
        stands[at]
            .is_some_and(|to: usize| !edited(before[at].ordinal) && now[to].reads == was[at].reads)
    };
    let unsure = unsure(&was, as_before);
    let mut inserted: Vec<(&Mark<'_>, Data<'_>)> = Vec::new();
    let mut open = Vec::new();
    for (at, paragraph) in was.iter().enumerate() {
        if paragraph.data().next().is_none() {
            continue;
        }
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
        let mut bare = false;
        for (nth, (was, now)) in paragraph.marks.iter().zip(&same.marks).enumerate() {
            if let Some(data) = was.data.filter(|_| now.data.is_none()) {
                if unsure.contains(&(at, nth)) {
                    bare = true;
                } else {
                    inserted.push((now, data));
                }
            }
        }
        if bare {
            open.push(at);
        }
    }
    crate::sort::sort_by_key(&mut inserted, &|(mark, _)| mark.tag.start);

    // The data that is still there belongs to a paragraph nobody edited before any other.
    crate::sort::sort_by_key(&mut open, &|at| edited(before[*at].ordinal));
    let mut lost = lost(&was, &now, &stands, &placed, &open);
    crate::sort::sort(&mut lost);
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

/// The source paragraphs and marks of the fields that could be another one now, with other data.
/// Text does not tell fields apart that read the same, and one may stand in the paragraph of
/// another, which then reads as before. So it is only certain if all of them held the same data,
/// or if every paragraph that held one stands `as_before`.
fn unsure(was: &[Paragraph<'_>], as_before: impl Fn(usize) -> bool) -> HashSet<(usize, usize)> {
    // The data of the first field that reads so, and whether another held other data.
    let mut held = HashMap::new();
    for paragraph in was {
        for (reads, marks) in paragraph.outer_fields() {
            let data = paragraph.data_of(marks);
            let (first, mixed) = held.entry(reads).or_insert_with(|| (data.clone(), false));
            *mixed |= *first != data;
        }
    }
    held.retain(|_, (_, mixed)| *mixed);
    if held.is_empty() {
        return HashSet::new();
    }
    // Of those, the ones that stood in a paragraph which does not stand as before.
    let mut moved = HashSet::new();
    let of = |at: usize| was[at].outer_fields().into_iter();
    for at in (0..was.len()).filter(|at| !was[*at].marks.is_empty() && !as_before(*at)) {
        moved.extend(
            of(at)
                .map(|(reads, _)| reads)
                .filter(|reads| held.contains_key(reads)),
        );
    }
    let fields = (0..was.len()).flat_map(|at| of(at).map(move |(reads, marks)| (at, reads, marks)));
    let fields = fields.filter(|(_, reads, _)| moved.contains(reads));
    fields
        .flat_map(|(at, _, marks)| marks.map(move |mark| (at, mark)))
        .collect()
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
    crate::sort::sort_by_key(&mut left, &|(place, ..)| lost[*place].0);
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

/// A data with line feeds for its carriage returns, as a reader takes them: elsewhere than between
/// tags one would keep the next save from patching the part.
fn line_feeds(data: &str) -> Cow<'_, str> {
    if data.contains('\r') {
        Cow::Owned(data.replace("\r\n", "\n").replace('\r', "\n"))
    } else {
        Cow::Borrowed(data)
    }
}

/// Leaves of the `lines` of a part, by their ordinals, those whose fields held anything else than
/// the ones at their places in `source`. It has to be certain what they held; where it is not for
/// those places, the line counts as one with other data.
#[doc(hidden)]
pub fn with_other_field_data(source: &str, lines: &mut Vec<(u32, FieldOrigins)>) {
    let opened = OpenedFields::new(source);
    lines.retain(|(ordinal, origins)| {
        let held = |field| opened.as_ref()?.held(field);
        let count = origins.fields.len() as u32;
        let mut fields = (0..).zip(&origins.fields);
        origins.fields.iter().all(|field| held(*field).is_some())
            && fields.any(|(rank, field)| held(*field) != held((*ordinal, rank, count)))
    });
}

impl OpenedFields {
    pub(super) fn new(xml: &str) -> Option<Self> {
        let (lines, places) = (paragraphs(xml)?, paragraph_occurrences(xml)?);
        let read = |line: &Paragraph<'_>, field: (Range<usize>, bool)| {
            let code = line.code(&field)?.to_owned();
            let within = line.within(&field);
            let (marks, open) = field;
            let marks = line.marks[marks].iter().map(|mark| {
                let data = mark.data?;
                Some((data.space.map(str::to_owned), data.text.to_owned()))
            });
            let marks: Vec<_> = marks.collect();
            // One that ends in a later line has marks there, too.
            let held = !open && marks.iter().any(Option::is_some);
            let held = held.then(|| HeldData {
                code: code.clone(),
                marks,
            });
            Some(OpenedField {
                code,
                within,
                open,
                held,
            })
        };
        let of = |line: &Paragraph<'_>| {
            let fields = line.fields_in_order().into_iter();
            Some(OpenedLine {
                holds_data: line.data().next().is_some(),
                fields: fields
                    .map(|field| read(line, field))
                    .collect::<Option<_>>()?,
            })
        };
        if lines.len() != places.len() {
            return None;
        }
        let lines = lines.iter().zip(&places);
        let lines = lines.filter(|(line, _)| !line.marks.is_empty());
        let lines = lines.map(|(line, place)| Some((place.ordinal, of(line)?)));
        Some(Self(lines.collect::<Option<_>>()?))
    }

    /// The opened field a plan names, and those that it shows behind its begin if it ends in a
    /// later line: they stand in it, and no plan names them. `None` if its line reads in another
    /// way here. Nobody sees more fields than there are, but not every session looks into a
    /// change, and a control or a link shows some of its fields as words. So beside one in those
    /// nothing is certain.
    fn named(&self, at: (u32, u32, u32)) -> Option<(&OpenedField, &[OpenedField])> {
        let (line, rank, count) = at;
        let fields = &self.0.get(&line)?.fields;
        let open = fields.iter().position(|field| field.open);
        let (fields, shown) = fields.split_at(open.map_or(fields.len(), |open| open + 1));
        // Suggested fields of a line with an open one may be written in front of its begin.
        let change = open.is_none();
        let seen = |field: &OpenedField| match field.within {
            Within::Paragraph => true,
            Within::Change => change,
            _ => false,
        };
        (fields.len() == count as usize && fields.iter().all(seen)).then_some(())?;
        let field = fields.get(rank as usize)?;
        Some((field, if field.open { shown } else { &[] }))
    }

    fn holds_data(&self, line: u32) -> bool {
        self.0.get(&line).is_some_and(|line| line.holds_data)
    }

    /// What an opened field held, if anything. `None` if its line reads in another way here.
    fn held(&self, at: (u32, u32, u32)) -> Option<Option<&HeldData>> {
        if !self.holds_data(at.0) {
            return Some(None);
        }
        Some(self.named(at)?.0.held.as_ref())
    }

    /// The written `line` with what its fields held, if there is anything to put into it, and if it
    /// is certain of each of them.
    pub(super) fn put_back(&self, line: &str, origins: &FieldOrigins) -> Option<String> {
        let lines = paragraphs(line)?;
        let line_read = lines.first()?;
        let mut fields = line_read.fields_in_order();
        let mut open = (0..fields.len()).filter(|at| fields[*at].1);
        // One that ends in a later line, as a table of contents does, has to stand where the plan
        // names it, and each of the others has to be the one it names. Of a line that held no data
        // it may be unsure which one that is: then it must not look like one that did.
        if let Some(at) = open.next() {
            open.next().is_none().then_some(())?;
            let named = origins.fields.iter().map(|origin| {
                let named = self.named(*origin);
                (named.is_some() || !self.holds_data(origin.0)).then_some(named)
            });
            let named = named.collect::<Option<Vec<_>>>()?;
            let (list, shown) = (*named.get(at)?)?;
            list.open.then_some(())?;
            let sure = || named.iter().flatten().map(|(field, _)| *field);
            let unsure = named.iter().any(Option::is_none);
            let may_have = |code: &str| unsure || sure().any(|field| field.code == code);
            let behind = fields.split_off(at + 1);
            fields.extend(line_read.not_shown(behind, shown, may_have)?);
            let is = |now, field: &OpenedField| line_read.code(now) == Some(&*field.code);
            let mut pairs = fields.iter().zip(&named);
            let same = pairs.all(|(now, was)| match was {
                Some((field, _)) => is(now, field),
                None => !sure().any(|field| field.held.is_some() && is(now, field)),
            });
            same.then_some(())?;
        }
        // One that is named may have been written as words, and another one stand there.
        let free = fields
            .iter()
            .all(|field| line_read.within(field) == Within::Paragraph);
        (free && fields.len() == origins.fields.len()).then_some(())?;
        let mut inserted = Vec::new();
        for (field, origin) in fields.iter().zip(&origins.fields) {
            let Some(held) = self.held(*origin)? else {
                continue;
            };
            let marks = &line_read.marks[field.0.clone()];
            (marks.len() == held.marks.len() && line_read.code(field)? == held.code)
                .then_some(())?;
            for (mark, held) in marks.iter().zip(&held.marks) {
                if let Some((space, text)) = held.as_ref().filter(|_| mark.data.is_none()) {
                    let space = space.as_deref();
                    inserted.push((mark, Data { space, text }));
                }
            }
        }
        (!inserted.is_empty()).then(|| with_data(line, &inserted))
    }
}

/// `xml` with each data in its mark.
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
        output.push_str(&line_feeds(data.text));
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

    fn other_ones(source: &str, removed: &[u32]) -> Vec<(FieldAt, FieldAt)> {
        let mut others = Vec::new();
        for [own, theirs] in like_ones_beside(source, removed) {
            for (stays, held) in own.iter().filter(|(_, held)| held.is_some()) {
                let theirs = theirs.iter().filter(|(_, data)| data != held);
                others.extend(theirs.map(|(gone, _)| (*stays, *gone)));
            }
        }
        others
    }

    fn lines_beside(source: &str, removed: &[u32]) -> Vec<u32> {
        let mut lines: Vec<u32> = other_ones(source, removed)
            .iter()
            .map(|(stays, _)| stays.0)
            .collect();
        lines.sort_unstable();
        lines.dedup();
        lines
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
        assert!(crate::xml::reads_as_written(source.as_bytes()));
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
    fn a_look_alike_with_other_data_that_left_a_line_near_it_leaves_a_line_bare() {
        let (one, two) = (cite("(1)", "MTEx"), cite("(1)", "MjIy"));
        let bare = cite("(1)", "");
        // The second citation was deleted and the first one brought to its place by Enter and by
        // joins that keep the ID of the second line: also over an empty line, and over one whose
        // words were typed anew.
        for (between, typed) in [
            (None, None),
            (Some(""), Some("")),
            (Some("Old"), Some("New")),
        ] {
            let line = |words: Option<&str>| words.map(|words| (5, text(words)));
            let lines = |first: String, words: Option<&str>, second: &str| {
                let lines = [Some((1, first)), line(words), Some((2, second.to_owned()))];
                let end = Some((3, text("End")));
                part(&lines.into_iter().chain([end]).flatten().collect::<Vec<_>>())
            };
            let source = lines(text("One ") + &one, between, &two);
            let edited: &[u32] = if between == typed { &[0] } else { &[0, 1] };
            let written = lines(text("One "), typed, &bare);
            let (xml, named) = saved(&source, &written, None, edited);
            assert!(!xml.contains("MTEx") && !xml.contains("MjIy"), "{xml}");
            assert!(
                named.contains(&(if between.is_some() { 2 } else { 1 }, true)),
                "{named:?}"
            );
        }
    }

    #[test]
    fn a_citation_gets_data_back_where_it_does_not_matter_which_it_is() {
        let bare = cite("(1)", "");
        let lines = |first: &str, second: &str| {
            part(&[
                (1, text("One ") + first),
                (2, second.to_owned()),
                (3, text("End")),
            ])
        };
        // The first one is deleted: the other citation of the next line gets its data back.
        let next = |data: [&str; 2]| cite("(1)", data[0]) + &cite("(2)", data[1]);
        let source = lines(&cite("(1)", "MTEx"), &next(["MjIy", "MzMz"]));
        let (xml, named) = saved(&source, &lines("", &next(["", ""])), None, &[0]);
        let expected = lines("", &next(["", "MzMz"]));
        assert_eq!((xml, named), (expected, vec![(0, false), (1, true)]));
        // The same data with other line ends is no other data.
        let source = lines(&cite("(1)", "MTEx\r\nMTEx"), &cite("(1)", "MTEx\nMTEx"));
        let (xml, _) = saved(&source, &lines("", &bare), None, &[0]);
        assert_eq!(xml, lines("", &cite("(1)", "MTEx\nMTEx")));
        // An edited line that holds one may have given its own away for it.
        let source = lines(&cite("(1)", "MTEx"), &cite("(1)", "MjIy"));
        let (xml, named) = saved(&source, &lines(&bare, &bare), None, &[0]);
        assert_eq!(
            (xml, named),
            (lines(&bare, &bare), vec![(0, true), (1, true)])
        );
        // The field that EndNote puts in each citation reads the same in all of them.
        let endnote = |shown: &str, data: &str| {
            let inner = mark("begin", data) + &code("ADDIN EN.CITE.DATA") + &mark("end", "");
            let begin = mark("begin", data) + &code(CITE) + &inner;
            begin + &mark("separate", "") + &text(shown) + &mark("end", "")
        };
        let source = lines(&endnote("(1)", "MTEx"), &endnote("(2)", "MjIy"));
        let bare_ones = [endnote("(1)", ""), endnote("(2)", "")];
        let (xml, named) = saved(&source, &lines(&bare_ones[0], &bare_ones[1]), None, &[0]);
        let expected = lines(&bare_ones[0], &endnote("(2)", "MjIy"));
        assert_eq!((xml, named), (expected, vec![(0, true)]));
        // A line end in the text of one is a space after a save.
        let doe = |space: &str, data: &str| cite(&format!("(Doe,{space}2020)"), data);
        let source = lines(&doe("\n", "MTEx"), &doe(" ", "MjIy"));
        let written = lines("", &doe(" ", ""));
        assert_eq!(saved(&source, &written, None, &[0]).0, written);
        // A save leaves out the comment in a text and writes CDATA as text.
        let source = lines(
            &cite("(<!--x--><![CDATA[1]]>)", "MTEx"),
            &cite("(1)", "MjIy"),
        );
        let written = lines("", &bare);
        assert_eq!(saved(&source, &written, None, &[0]).0, written);
        // One in a field over several lines is a look-alike too.
        let quote = mark("begin", "") + &code("QUOTE") + &mark("separate", "");
        let quote = quote + &cite("(1)", "MTEx");
        let written = lines("", &bare);
        let source = lines(&quote, &cite("(1)", "MjIy"));
        assert_eq!(saved(&source, &written, None, &[0]).0, written);
        // It may be carried past any line, and only a line that held one matters.
        let far = |first: &str, second: &str, words: &str| {
            let cited = [(1, text("One ") + first), (2, text("Between"))];
            let end = [(3, second.to_owned()), (4, text(words))];
            part(&cited.into_iter().chain(end).collect::<Vec<_>>())
        };
        let cited = |words: &str| far(&cite("(1)", "MTEx"), &cite("(1)", "MjIy"), words);
        let written = far("", &bare, "End");
        assert_eq!(saved(&cited("End"), &written, None, &[0]).0, written);
        let (xml, named) = saved(&cited("End"), &far(&bare, &bare, "New"), None, &[3]);
        assert_eq!((xml, named), (cited("New"), vec![]));
    }

    /// Three lines of up to three citations that read the same, with one of two data, and words, in
    /// every state that splits, joins and deletions in any row can bring them to. None gets the
    /// data of another one, and all keep their own while the lines are those of the source.
    #[test]
    fn no_row_of_splits_and_joins_gives_a_citation_the_data_of_another() {
        const MOST: usize = 3;
        // All of them take minutes.
        const EVERY: usize = 23;
        // The data of citations, the last one in a field of its own, then words and a field that
        // is one tag, which a save writes as two.
        const ITEMS: [&str; 6] = ["MTEx", "MjIy", "MzMz", "one", "two", "XE"];
        type State = Vec<(u32, Vec<usize>)>;
        let is_word = |item: usize| item > 2;
        // The source lines, each a row of items.
        let mut rows = vec![Vec::new()];
        for from in 0..2 {
            let longer: Vec<Vec<usize>> = rows
                .iter()
                .filter(|row: &&Vec<usize>| row.len() == from)
                .flat_map(|row| (0..ITEMS.len()).map(|item| [row.as_slice(), &[item]].concat()))
                .collect();
            rows.extend(longer);
        }
        let (mut documents, mut states) = (0_usize, 0_usize);
        let (mut kept, mut bare) = (0_usize, 0_usize);
        for nth in 0..rows.len().pow(3) {
            let lines = [0, 1, 2].map(|line| &rows[nth / rows.len().pow(line) % rows.len()]);
            let items: Vec<usize> = lines.into_iter().flatten().copied().collect();
            let cited = items.iter().filter(|item| !is_word(**item)).count();
            if items.len() > MOST || cited < 2 {
                continue;
            }
            documents += 1;
            if documents % EVERY != 0 {
                continue;
            }
            let mut place = 0..;
            let source: State = (1..)
                .zip(lines.map(|line| place.by_ref().take(line.len()).collect()))
                .collect();
            let render = |lines: &State, data: bool| {
                let item = |place: &usize| match items[*place] {
                    5 if data => "<w:fldSimple w:instr=\"XE\"/>".to_owned(),
                    5 => "<w:fldSimple w:instr=\"XE\"></w:fldSimple>".to_owned(),
                    item if is_word(item) => text(ITEMS[item]),
                    item => {
                        let cite = cite("(1)", if data { ITEMS[item] } else { "" });
                        let quote = mark("begin", "") + &code("QUOTE") + &mark("separate", "");
                        if item == 2 {
                            quote + &cite + &mark("end", "")
                        } else {
                            cite
                        }
                    }
                };
                let line =
                    |(id, row): &(u32, Vec<usize>)| (*id, row.iter().map(item).collect::<String>());
                part(&lines.iter().map(line).collect::<Vec<_>>())
            };
            let reads = |row: &Vec<usize>| -> Vec<Option<usize>> {
                let word = |place: &usize| Some(items[*place]).filter(|item| is_word(*item));
                row.iter().map(word).collect()
            };
            let before = render(&source, true);
            let (mut seen, mut next) = (HashSet::from([source.clone()]), vec![source.clone()]);
            while let Some(state) = next.pop() {
                let edited: Vec<u32> = (0..3)
                    .filter(|line| {
                        let was = &source[*line as usize];
                        let same = |now: &&(u32, Vec<usize>)| {
                            now.0 == was.0 && reads(&now.1) == reads(&was.1)
                        };
                        !state.iter().any(|now| same(&now))
                    })
                    .collect();
                let (xml, _) = saved(&before, &render(&state, false), None, &edited);
                let mut fields = xml.split("fldCharType=\"begin\"").skip(1);
                for place in state.iter().flat_map(|(_, row)| row) {
                    if is_word(items[*place]) {
                        continue;
                    }
                    let field = fields.nth(usize::from(items[*place] == 2));
                    let field = field.expect("a field for each citation");
                    let field = field.split("</w:r>").next().unwrap_or_default();
                    let own = field.contains(ITEMS[items[*place]]);
                    let stands = edited.is_empty() && state.len() == source.len();
                    let none = !field.contains("fldData") && !stands;
                    assert!(own || none, "{items:?} {source:?} {state:?}\n{xml}");
                    kept += usize::from(own);
                    bare += usize::from(none);
                }
                states += 1;
                let mut reach = |mut state: State| {
                    // A line that Enter made has an ID of its own, whichever it is.
                    for (id, (own, _)) in (91..).zip(&mut state) {
                        *own = if *own > 3 { id } else { *own };
                    }
                    if state.len() <= 4 && seen.insert(state.clone()) {
                        next.push(state);
                    }
                };
                for (at, (_, row)) in state.iter().enumerate() {
                    for cut in 0..=row.len() {
                        let mut split = state.clone();
                        let rest = split[at].1.split_off(cut);
                        split.insert(at + 1, (90, rest));
                        reach(split);
                    }
                    for gone in 0..row.len() {
                        let mut less = state.clone();
                        less[at].1.remove(gone);
                        reach(less);
                    }
                    for id in [at, at + 1].into_iter().filter(|_| at + 1 < state.len()) {
                        let mut joined = state.clone();
                        let (_, rest) = joined.remove(at + 1);
                        joined[at].1.extend(rest);
                        joined[at].0 = state[id].0;
                        reach(joined);
                    }
                }
            }
        }
        assert!(kept > 100 && states > 10_000, "{kept} {bare} of {states}");
    }

    #[test]
    fn a_line_beside_one_that_goes_is_named_where_it_reads_like_it_with_other_data() {
        let simple = |shown: &str, data: &str| {
            let data = match data {
                "" => String::new(),
                data => format!("<w:fldData>{data}</w:fldData>"),
            };
            let shown = text(shown);
            format!("<w:fldSimple w:instr=\" X \">{data}{shown}</w:fldSimple>")
        };
        let lines = |lines: &[&String]| {
            let lines = lines.iter().zip(1..);
            part(
                &lines
                    .map(|(line, id)| (id, (*line).clone()))
                    .collect::<Vec<_>>(),
            )
        };
        let none: [u32; 0] = [];
        for [one, two, bare] in [
            [cite("(1)", "MTEx"), cite("(1)", "MjIy"), cite("(1)", "")],
            [
                simple("(1)", "MTEx"),
                simple("(1)", "MjIy"),
                simple("(1)", ""),
            ],
        ] {
            // Whatever else stands in the two lines, and over others that go.
            let (first, last) = (text("A ") + &one, two.clone() + &text(" b"));
            let source = lines(&[&first, &last]);
            assert_eq!(lines_beside(&source, &[0]), [1]);
            assert_eq!(lines_beside(&source, &[1]), [0]);
            let (middle, end) = (text("Mid"), text("End"));
            let source = lines(&[&first, &middle, &last, &end]);
            assert_eq!(lines_beside(&source, &[1, 2]), [0]);
            assert_eq!(lines_beside(&source, &[0, 1]), [2]);
            // A line between them that stays keeps the two apart.
            assert_eq!(lines_beside(&source, &[0]), none);
            assert_eq!(lines_beside(&source, &[2]), none);
            assert_eq!(lines_beside(&source, &[]), none);
            // The same data is the right one.
            assert_eq!(lines_beside(&lines(&[&one, &one]), &[1]), none);
            // One that held none must not get any, and one that is left bare shows none.
            let source = lines(&[&bare, &one]);
            assert_eq!(lines_beside(&source, &[0]), [1]);
            assert_eq!(lines_beside(&source, &[1]), none);
        }
        // Another number, another code and other marks around it.
        for other in [
            simple("(2)", "MjIy"),
            cite("(1)", "MjIy"),
            simple("[1]", "MjIy"),
        ] {
            let source = lines(&[&simple("(1)", "MTEx"), &other]);
            assert_eq!(lines_beside(&source, &[0]), none, "{source}");
        }
        // Of two fields in each line only the one whose data is other.
        let [same, two] = ["MTEx", "MjIy"].map(|data| simple("(1)", data));
        let source = lines(&[
            &(same.clone() + &simple("(2)", "Mw==")),
            &(two + &simple("(2)", "Mw==")),
        ]);
        assert_eq!(other_ones(&source, &[1]), [((0, 2, 0), (1, 2, 0))]);
        // The same data in the line between is no reason, the one behind it is.
        let source = lines(&[&same, &same, &simple("(1)", "MjIy")]);
        assert_eq!(other_ones(&source, &[1, 2]), [((0, 1, 0), (2, 1, 0))]);
        // A cell keeps its own lines.
        let cells = [simple("(1)", "MTEx"), simple("(1)", "MjIy")];
        let cells = cells.map(|cell| format!("<w:tc>{}</w:tc>", paragraph(&(0, cell))));
        let source = body(&format!("<w:tbl><w:tr>{}</w:tr></w:tbl>", cells.concat()));
        assert_eq!(lines_beside(&source, &[1]), none);
    }

    #[test]
    fn a_line_takes_what_its_fields_held() {
        let endnote = |shown: &str, data: &str| {
            let inner = mark("begin", data) + &code("ADDIN EN.CITE.DATA") + &mark("end", "");
            let begin = mark("begin", data) + &code(CITE) + &inner;
            begin + &mark("separate", "") + &text(shown) + &mark("end", "")
        };
        let simple = |data: &str| {
            let data = match data {
                "" => String::new(),
                data => format!(r#"<w:fldData xml:space="preserve">{data}</w:fldData>"#),
            };
            let shown = text("(1)");
            format!(r#"<w:fldSimple w:instr=" {CITE} ">{data}{shown}</w:fldSimple>"#)
        };
        // Two kinds in one line, and a field without data.
        let opened = OpenedFields::new(&part(&[
            (1, text("One ") + &endnote("(1)", "MTEx") + &simple("MjIy")),
            (2, text("Two") + &cite("(3)", "")),
            (3, cite("(1)", "MzMz") + &cite("(3)", "")),
        ]));
        let opened = opened.unwrap();
        let line = |data: [&str; 2], shown: &str| {
            let words = text("Onex ") + &endnote(shown, data[0]) + &simple(data[1]);
            format!("<w:p>{words}</w:p>")
        };
        let bare = line(["", ""], "(9)");
        let put = |line: &str, fields: &[(u32, u32, u32)]| {
            let (part, fields) = (String::new(), fields.to_vec());
            opened.put_back(line, &FieldOrigins { part, fields })
        };
        let [one, two] = [(0, 0, 2), (0, 1, 2)];
        // What they show does not matter, nor what stands around them.
        let whole = Some(line(["MTEx", "MjIy"], "(9)"));
        assert_eq!(put(&bare, &[one, two]), whole);
        // One that holds data keeps its own.
        assert_eq!(put(&line(["QUFB", "QkJC"], "(1)"), &[one, two]), None);
        // Beside a field in a content control, a link or a change nothing is certain.
        let page = mark("begin", "") + &code("PAGE") + &mark("separate", "") + &mark("end", "");
        for around in [
            ["<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"],
            [r#"<w:hyperlink w:anchor="x">"#, "</w:hyperlink>"],
            [r#"<w:ins w:id="1">"#, "</w:ins>"],
        ] {
            let beside = format!("{}</w:p>", around.join(&page));
            let line = bare.replace("</w:p>", &beside);
            assert_eq!(put(&line, &[one, two]), None, "{around:?}");
            assert_eq!(put(&line, &[one, two, (1, 0, 1)]), None, "{around:?}");
        }
        // Another number of fields here or there, or another kind: nothing is put in.
        for other in [
            &[one][..],
            &[two, one],
            &[(0, 0, 3), two],
            &[(2, 0, 2), two],
        ] {
            assert_eq!(put(&bare, other), None, "{other:?}");
        }
        // One opened in a change is told where each field of its line is named.
        let change = format!(r#"<w:ins w:id="1">{}</w:ins>"#, cite("(1)", "MTEx"));
        let opened = OpenedFields::new(&part(&[(1, change + &cite("(1)", "MjIy"))])).unwrap();
        let held = |rank, count| opened.held((0, rank, count)).flatten().is_some();
        assert!(held(0, 2) && held(1, 2) && !held(0, 1));
    }

    #[test]
    fn a_citation_takes_its_data_beside_a_table_of_contents() {
        let begin = mark("begin", "") + &code("TOC") + &mark("separate", "");
        let page = mark("begin", "") + &code("PAGEREF") + &mark("separate", "") + &text("1");
        let page = text("First") + &page + &mark("end", "");
        let linked = format!(r#"<w:hyperlink w:anchor="a">{page}</w:hyperlink>"#);
        let end = (9, text("Last") + &mark("end", ""));
        let opened = |lines: &[&str]| {
            let lines = (1..).zip(lines).map(|(id, line)| (id, line.to_string()));
            OpenedFields::new(&part(&lines.chain([end.clone()]).collect::<Vec<_>>())).unwrap()
        };
        let line = |of: &[&str]| format!("<w:p>{}</w:p>", of.concat());
        let put = |opened: &OpenedFields, of: &[&str], fields: &[(u32, u32, u32)]| {
            let (part, fields) = (String::new(), fields.to_vec());
            opened.put_back(&line(of), &FieldOrigins { part, fields })
        };
        let [one, two, bare] = ["MTEx", "MjIy", ""].map(|data| cite("(1)", data));
        let (one, two, bare) = (one.as_str(), two.as_str(), bare.as_str());
        // What the first entry shows: words, its page number, both in a link, a citation beside it.
        for entry in [text("First"), page.clone(), linked, two.to_owned() + &page] {
            let list = &*(begin.clone() + &entry);
            let apart = opened(&[one, two, list, bare, &page]);
            let [c1, c2, toc, none] = [(0, 0, 1), (1, 0, 1), (2, 0, 1), (3, 0, 1)];
            // Joined to the line in front of it, to the one behind it, and to both.
            assert_eq!(
                put(&apart, &[bare, list], &[c1, toc]),
                Some(line(&[one, list]))
            );
            assert_eq!(
                put(&apart, &[list, bare], &[toc, c1]),
                Some(line(&[list, one]))
            );
            let both = put(&apart, &[bare, list, bare], &[c1, toc, c2]);
            assert_eq!(both, Some(line(&[one, list, two])));
            // One that held none stays as it is, and the one behind it takes its own.
            let both = put(&apart, &[bare, bare, list], &[none, c2, toc]);
            assert_eq!(both, Some(line(&[bare, two, list])));
            // Opened in one line.
            let together = opened(&[&(one.to_owned() + list)]);
            let fields = [(0, 0, 2), (0, 1, 2)];
            assert_eq!(
                put(&together, &["x", bare, list], &fields),
                Some(line(&["x", one, list]))
            );
            // The list elsewhere than the plan names it, one that is not named, and two lists.
            assert_eq!(put(&apart, &[list, bare, bare], &[none, c2, toc]), None);
            assert_eq!(put(&apart, &[bare, list], &[c1]), None);
            assert_eq!(put(&apart, &[bare, list, bare], &[c1, toc]), None);
            assert_eq!(put(&apart, &[bare, list, list], &[c1, toc, toc]), None);
            // A page number the plan names is words now, and a citation stands in its place.
            let other = put(&apart, &[bare, bare, list], &[(4, 0, 1), c2, toc]);
            assert_eq!(other, None);
            // It holds data of its own in this line, or only in a later one.
            for kind in ["begin", "separate", "end"] {
                let own = |of: &str| of.replacen(&mark(kind, ""), &mark(kind, "MzMz"), 1);
                let later = kind == "end";
                let last = if later { own(&end.1) } else { end.1.clone() };
                let first = if later { list.to_owned() } else { own(list) };
                let lines = [(1, one.to_owned()), (2, first), (9, last)];
                let opened = OpenedFields::new(&part(&lines)).unwrap();
                let put = put(&opened, &[bare, list], &[c1, (1, 0, 1)]);
                assert_eq!(put, later.then(|| line(&[one, list])), "{kind}");
            }
        }
    }

    #[test]
    fn a_citation_beside_a_table_of_contents_never_takes_the_data_of_another() {
        type Rows<'a> = &'a [(&'a [&'a str], &'a [(u32, u32, u32)])];
        let begin = mark("begin", "") + &code("TOC") + &mark("separate", "");
        let field = |name: &str| cite("1", "").replace(CITE, name);
        let [one, two, three, bare] = ["MTEx", "MjIy", "MzMz", ""].map(|data| cite("(1)", data));
        let (page, other) = (field("PAGEREF"), field("REF"));
        let linked = format!(r#"<w:hyperlink w:anchor="a">{page}</w:hyperlink>"#);
        let end = mark("end", "");
        let opened = |lines: &[&str]| {
            let lines = (1..).zip(lines).map(|(id, line)| (id, line.to_string()));
            OpenedFields::new(&part(&lines.collect::<Vec<_>>())).unwrap()
        };
        let line = |of: &[&str]| format!("<w:p>{}</w:p>", of.concat());
        let put = |opened: &OpenedFields, of: &[&str], fields: &[(u32, u32, u32)]| {
            let (part, fields) = (String::new(), fields.to_vec());
            opened.put_back(&line(of), &FieldOrigins { part, fields })
        };
        let [c1, toc, c3, none, pages] = [0, 1, 2, 3, 4].map(|line| (line, 0, 1));
        let (b, t, p) = (&*bare, &*begin, &*page);

        // The first entry shows a citation too, with data of its own.
        let entry = begin.clone() + &two + &page;
        let cited = opened(&[&one, &entry, &three, &bare, &page, &end]);
        assert_eq!(
            put(&cited, &[t, b, p, b], &[toc, c1]),
            Some(line(&[t, b, p, &one]))
        );
        assert_eq!(
            put(&cited, &[b, t, b, p], &[c1, toc]),
            Some(line(&[&one, t, b, p]))
        );
        let nothing: Rows<'_> = &[
            // It is gone, and the one behind the table stands in its place, or the other way round.
            (&[t, p, b], &[toc, c1]),
            (&[t, b], &[toc, c1]),
            (&[t, b, p], &[toc, c1]),
            (&[t, p, b, b], &[toc, c1, c3]),
            (&[t, p, b, b], &[toc, none, c1]),
            (&[t, b, b], &[toc, c1, c3]),
            // Only the page number is gone, with one on either side of the table.
            (&[b, t, b, b], &[c1, toc, c3]),
            // A copy of it in the entry, on either side of it, and the two in another order.
            (&[t, b, b, p, b], &[toc, c1]),
            (&[t, b, p, b, b], &[toc, c1]),
            (&[t, p, b, b], &[toc, c1]),
            // It is written in front of the table, as a suggested one is.
            (&[b, t, p], &[c1, toc]),
            (&[b, t, p], &[toc, c1]),
            // Two tables begin in the line.
            (&[t, b, p, t, b], &[toc, toc, c1]),
        ];
        for (of, fields) in nothing {
            assert_eq!(put(&cited, of, fields), None, "{of:?} {fields:?}");
        }

        // It shows a page number: whatever is left of that, no citation stands in it.
        let entry = begin.clone() + &page;
        let paged = opened(&[&one, &entry, &three, &bare, &page, &end]);
        for shows in ["", p] {
            let behind = put(&paged, &[t, shows, b], &[toc, c1]);
            assert_eq!(behind, Some(line(&[t, shows, &one])));
            let both = put(&paged, &[b, t, shows, b], &[c1, toc, c3]);
            assert_eq!(both, Some(line(&[&one, t, shows, &three])));
        }
        // One of the same code that the plan names stands behind the table.
        let named = put(&paged, &[t, p, p, b], &[toc, pages, c1]);
        assert_eq!(named, Some(line(&[t, p, p, &one])));
        let nothing: Rows<'_> = &[
            (&[t, p, b], &[toc, pages, c1]),
            // More than it showed, one further along the line, and one that nobody names.
            (&[t, p, p, b], &[toc, c1]),
            (&[t, b, p], &[toc, c1]),
            (&[t, p, b, b], &[toc, c1]),
            (&[t, p, &other], &[toc, c1]),
        ];
        for (of, fields) in nothing {
            assert_eq!(put(&paged, of, fields), None, "{of:?} {fields:?}");
        }

        // Of a line without data it may be unsure which field is which: the plan names one of two.
        let unsure = opened(&[&one, &entry, &(other.clone() + &linked), &end]);
        let beside = put(&unsure, &[b, &other, t, p], &[c1, c3, toc]);
        assert_eq!(beside, Some(line(&[&one, &other, t, p])));
        assert_eq!(put(&unsure, &[b, b, t, p], &[c1, c3, toc]), None);
        assert_eq!(put(&unsure, &[b, &other, t], &[c1, c3, toc]), None);

        // Opened beside the table, and alone now. With a suggested one there it is unsure.
        let together = opened(&[&(one.clone() + &entry), &end]);
        assert_eq!(put(&together, &[b], &[(0, 0, 2)]), Some(line(&[&one])));
        let change = format!(r#"<w:ins w:id="1">{two}</w:ins>"#);
        let together = opened(&[&(change + &one + &entry), &end]);
        assert_eq!(put(&together, &[b], &[(0, 1, 3)]), None);
    }

    #[test]
    fn a_field_with_data_over_several_lines_is_left_alone_where_it_holds_it() {
        let begin = |data: &str| mark("begin", data) + &code(CITE);
        let [one, bare] = ["MTEx", ""].map(|data| cite("(1)", data));
        let put = |lines: &[String], of: String| {
            let lines = (1..).zip(lines.iter().cloned()).collect::<Vec<_>>();
            let (part, opened) = (String::new(), OpenedFields::new(&part(&lines)).unwrap());
            let fields = vec![(0, 0, 1), (1, 0, 1)];
            opened.put_back(&format!("<w:p>{of}</w:p>"), &FieldOrigins { part, fields })
        };
        let [separate, end] = ["separate", "end"].map(|kind| move |data: &str| mark(kind, data));
        let whole = |line: &str| Some(format!("<w:p>{one}{line}</w:p>"));
        // Another citation that runs over two lines, by where it holds its data.
        let open = begin("") + &separate("") + &text("(2)");
        for (first, last, sure) in [
            (begin("MjIy") + &separate(""), end(""), false),
            (begin("") + &separate("MjIy"), end(""), false),
            (begin(""), separate("MjIy") + &end(""), true),
            (begin("") + &separate(""), end("MjIy"), true),
        ] {
            let written = put(&[one.clone(), first, last], bare.clone() + &open);
            assert_eq!(written, whole(&open).filter(|_| sure));
        }
        // The one of a closed one is not its own, and it stays without any where it is closed now.
        let lines = [
            one.clone(),
            begin("") + &separate("") + &cite("(3)", "MzMz"),
            end(""),
        ];
        let closed = begin("") + &separate("") + &cite("(3)", "") + &end("");
        assert_eq!(put(&lines, bare.clone() + &closed), whole(&closed));
        // The plan names closed ones, and one that goes on stands there with as many marks.
        let goes_on = begin("") + &separate("") + &separate("");
        assert_eq!(put(&[bare.clone(), one], bare + &goes_on), None);
    }

    #[test]
    fn a_line_holds_other_data_only_where_it_is_certain() {
        let control = format!(
            "<w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>",
            cite("(1)", "MzMz")
        );
        let source = part(&[
            (1, cite("(1)", "MTEx")),
            (2, cite("(1)", "MjIy")),
            (3, cite("(1)", "MTEx")),
            (4, control + &cite("(1)", "NDQ0")),
        ]);
        let other = |line: u32, fields: &[(u32, u32, u32)]| {
            let (part, fields) = (String::new(), fields.to_vec());
            let mut lines = vec![(line, FieldOrigins { part, fields })];
            with_other_field_data(&source, &mut lines);
            !lines.is_empty()
        };
        assert!(other(0, &[(1, 0, 1)]) && other(0, &[(0, 0, 1), (1, 0, 1)]));
        assert!(!other(0, &[(0, 0, 1)]) && !other(0, &[(2, 0, 1)]));
        assert!(!other(0, &[(3, 1, 2)]) && !other(0, &[(3, 0, 1)]));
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
