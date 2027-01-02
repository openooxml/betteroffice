//! Tracked changes in the result of a field, such as a page number in a table of contents that was
//! updated while changes were tracked. The model holds one in front of its field, and one in a field
//! of a link not at all. A save puts each back at its place in the field, unless somebody decided it
//! or typed in it, and the whole field into a link that lost it because it shows nothing else.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Range;

use crate::paragraph_identity::{Tag, attribute, paragraph_occurrences, tags, unescaped};

use super::context::RecordedParagraphs;
use super::paragraph_ids::{S13SplicedPart, S13WrittenParagraph};
use super::paragraph_settings::replaced;
use super::permissions::has_markers;
use super::splice::{
    paragraph_elements, paragraph_span, required_prefixes, root_binds, top_level_elements,
};

const CHANGES: [&str; 4] = ["w:ins", "w:del", "w:moveFrom", "w:moveTo"];

/// What stands between the runs of a field and is kept by other means.
const MARKS: [&str; 7] = [
    "w:bookmarkStart",
    "w:bookmarkEnd",
    "w:proofErr",
    "w:commentRangeStart",
    "w:commentRangeEnd",
    "w:permStart",
    "w:permEnd",
];

/// What a change nobody was shown may hold to be put back: letters and their look.
const LETTERS: [&str; 5] = ["w:r", "w:t", "w:delText", "w:tab", "w:noBreakHyphen"];

/// Puts the changes in the fields of each paragraph of `source` back into what `recorded` holds for
/// it, or for the new paragraphs beside it, and into `serialized`, the whole part those were written
/// in. No whole field comes back where the marks of a passage only some may edit are about to be
/// placed in joined lines by their letters, as it is one the shared document does not know.
pub(super) fn put_back(
    source: &str,
    part: &S13SplicedPart,
    recorded: &mut RecordedParagraphs,
    serialized: &mut String,
) {
    let holds_field = |xml: &str| xml.contains("<w:fldChar");
    let holds_change = |xml: &str| CHANGES.iter().any(|name| xml.contains(name));
    if recorded.conflict || !holds_field(source) || !holds_change(source) {
        return;
    }
    let may_hold_one = |xml: &str| holds_field(xml) || xml.contains("<w:hyperlink");
    let mut beside: BTreeMap<u32, Vec<usize>> = BTreeMap::new();
    for (&ordinal, xml) in &recorded.written {
        if may_hold_one(xml) {
            beside.insert(ordinal, Vec::new());
        }
    }
    if recorded.inserted.len() == part.inserted.len() {
        for (at, (xml, anchor)) in recorded.inserted.iter().zip(&part.inserted).enumerate() {
            if may_hold_one(xml) {
                beside.entry(anchor.ordinal()).or_default().push(at);
            }
        }
    }
    if beside.is_empty() {
        return;
    }
    let Some(occurrences) = paragraph_occurrences(source) else {
        return;
    };
    let bound = |xml: &str| {
        required_prefixes(xml)
            .and_then(|prefixes| root_binds(serialized, source, &prefixes, false))
            .unwrap_or_default()
    };
    let joined = part.stayed.iter();
    let joined = joined.filter(|line| line.joined_ahead || line.joined_behind);
    let whole_fields = joined.count() == 0 || !has_markers(source);
    let (mut kept, mut inserted) = (HashMap::new(), HashMap::new());
    let line_of = |ordinal: u32| {
        let span = paragraph_span(source, occurrences.get(ordinal as usize)?)?;
        Some(&source[span])
    };
    // One that closes a section, joined with others, holds the fields of those whose words it took,
    // or the new paragraphs beside it do.
    let mut sources: BTreeMap<u32, BTreeSet<u32>> = BTreeMap::new();
    for (joined, front) in super::splice::fronts(part) {
        sources.entry(joined).or_default().insert(front);
    }
    for line in part.stayed.iter().filter(|line| !line.markers_only) {
        for run in &line.runs {
            let at = match run.paragraph {
                S13WrittenParagraph::Source(at) => Some(at),
                S13WrittenParagraph::Inserted(at) => {
                    (part.inserted.get(at as usize)).map(|anchor| anchor.ordinal())
                }
            };
            if let Some(at) = at.filter(|at| *at != line.ordinal) {
                sources.entry(at).or_default().insert(line.ordinal);
            }
        }
    }
    sources.retain(|ordinal, _| {
        beside.contains_key(ordinal)
            && line_of(*ordinal).is_some_and(|line| line.contains("<w:sectPr"))
    });
    let lines = beside.iter().flat_map(|(&ordinal, new)| {
        let from = sources.get(&ordinal).into_iter().flatten().copied();
        let from = from.chain([ordinal]);
        from.map(move |from| (ordinal, from, new))
    });
    for (ordinal, from, new) in lines {
        let Some(line) = line_of(from).filter(|line| holds_field(line) && holds_change(line))
        else {
            continue;
        };
        let written = recorded.written.get(&ordinal);
        // What `line` itself is written as, where that is another paragraph.
        let there = kept.get(&from).or(recorded.written.get(&from));
        let there = there.filter(|_| from != ordinal).cloned();
        let stands_there =
            |change: &Change| there.as_ref().is_some_and(|xml| change.stands_in(xml));
        let own = kept.get(&ordinal).or(written);
        if let Some(whole) = own.and_then(|xml| with_changes(line, xml, stands_there, bound)) {
            kept.insert(ordinal, whole);
        }
        for &at in new {
            // The line itself is looked at first: it holds what its copies would take.
            let elsewhere = |change: &Change| {
                let others = new.iter().filter(|other| **other != at);
                let others = others.map(|at| inserted.get(at).unwrap_or(&recorded.inserted[*at]));
                let mut others = kept.get(&ordinal).or(written).into_iter().chain(others);
                stands_there(change) || others.any(|xml| change.stands_in(xml))
            };
            let xml = inserted.get(&at).unwrap_or(&recorded.inserted[at]);
            if let Some(whole) = with_changes(line, xml, elsewhere, bound) {
                inserted.insert(at, whole);
            }
        }
        // The line itself, then the new ones beside it.
        loop {
            let own = kept.get(&ordinal).or(written);
            let others = new
                .iter()
                .map(|at| inserted.get(at).unwrap_or(&recorded.inserted[*at]));
            let lines = own.into_iter().chain(others).chain(&there);
            let lines: Vec<&str> = lines.map(String::as_str).collect();
            let hidden = whole_fields.then(|| with_hidden_field(line, &lines, bound));
            let Some((at, whole)) = hidden.flatten() else {
                break;
            };
            match at.checked_sub(usize::from(own.is_some())) {
                Some(at) if at == new.len() => break,
                Some(at) => inserted.insert(new[at], whole),
                None => kept.insert(ordinal, whole),
            };
        }
    }
    if kept.is_empty() && inserted.is_empty() {
        return;
    }
    if let Some(whole) = replaced(serialized, recorded, &kept, &inserted) {
        *serialized = whole;
        recorded.written.extend(kept);
        for (at, xml) in inserted {
            recorded.inserted[at] = xml;
        }
    }
}

/// Elements beside each other, directly in a paragraph or in a link of it.
struct Level<'t, 'a> {
    xml: &'a str,
    /// Where the link leads.
    target: Option<&'a str>,
    elements: Vec<&'t [Tag<'a>]>,
}

/// A field that begins and ends in one [`Level`], in no other field that does.
#[derive(Clone)]
struct Field {
    /// The place of its [`Level`] among the links of the paragraph.
    link: usize,
    span: Range<usize>,
    /// The places of what it holds beside the changes, and what each says.
    plain: Vec<(usize, String)>,
    /// The places of the changes in its result, or in that of a field inside it.
    changes: Vec<usize>,
    /// Whether the mark of a bookmark, a comment or a passage stands in it.
    marked: bool,
}

impl Field {
    /// Whether both say the same beside the changes.
    fn says_as(&self, other: &Field) -> bool {
        let others = other.plain.iter().map(|(_, says)| says);
        self.plain.iter().map(|(_, says)| says).eq(others)
    }
}

/// A change, in one part or in several with nothing between them.
struct Change {
    stamp: [Option<String>; 4],
    says: String,
    parts: Vec<usize>,
}

impl Change {
    fn is(&self, other: &Change) -> bool {
        self.stamp == other.stamp && self.says == other.says
    }

    /// Whether the paragraph `xml` holds a part of it, or is not understood.
    fn stands_in(&self, xml: &str) -> bool {
        let opens = |tag: &Tag<'_>| {
            !tag.end && CHANGES.contains(&tag.name) && stamp(xml, tag) == self.stamp
        };
        tags(xml).is_none_or(|tags| tags.iter().any(opens))
    }
}

/// The kind of the change `tag` opens, with its number, author and date.
fn stamp(xml: &str, tag: &Tag<'_>) -> [Option<String>; 4] {
    let value = |name| attribute(tag, name).and_then(|range| unescaped(xml, range));
    let kind = Some(tag.name.to_owned());
    [kind, value("w:id"), value("w:author"), value("w:date")]
}

/// `written`, one paragraph written for the paragraph `line`, with the changes in the fields of
/// `line` back in those fields: one that stands right ahead of its field as it was is moved, and one
/// in a link, which nobody was shown, is taken from `line` when its prefixes are `bound` and it does
/// not stand `elsewhere`, in another paragraph written for `line`. `None` where nothing comes back.
fn with_changes(
    line: &str,
    written: &str,
    elsewhere: impl Fn(&Change) -> bool,
    bound: impl Fn(&str) -> bool,
) -> Option<String> {
    let (line_tags, written_tags) = (tags(line)?, tags(written)?);
    let (from, from_links) = levels(line, &line_tags)?;
    let (to, to_links) = levels(written, &written_tags)?;
    let mut edits: Vec<(Range<usize>, &str)> = Vec::new();

    let (fields, others) = (from.fields(0)?, to.fields(0)?);
    let mut standing = to.changes(&to.outside(&others));
    let in_front = from.changes(&from.outside(&fields));
    for (field, other) in pairs(&fields, &others) {
        let changes = from.changes(&field.changes);
        let found: Option<Vec<usize>> = changes
            .iter()
            .map(|change| {
                let mut alike = (0..standing.len()).filter(|&at| standing[at].is(change));
                let only = alike.next().filter(|_| alike.next().is_none());
                only.filter(|_| !in_front.iter().any(|other| other.is(change)))
            })
            .collect();
        let Some(found) = found else {
            continue;
        };
        let parts: Vec<usize> =
            (found.iter().flat_map(|&at| &standing[at].parts).copied()).collect();
        let first = parts.iter().copied().min()?;
        // Nobody typed between them and the field: what stands there shows nothing.
        let beside = |at| {
            parts.contains(&at)
                || (!to.shows(at) && !others.iter().any(|one| one.span.contains(&at)))
        };
        if first >= other.span.start || !(first..other.span.start).all(beside) {
            continue;
        }
        for (change, &at) in changes.iter().zip(&found) {
            let at_end = to.place(field, other, change)?;
            for &part in &standing[at].parts {
                let span = to.span(part);
                edits.push((at_end..at_end, &written[span.clone()]));
                edits.push((span, ""));
            }
        }
        standing = standing
            .into_iter()
            .enumerate()
            .filter_map(|(at, change)| (!found.contains(&at)).then_some(change))
            .collect();
    }

    let fields_of = |links: &[Level<'_, '_>]| {
        let links = links.iter().enumerate();
        let fields = links.map(|(at, link)| link.fields(at));
        Some(fields.collect::<Option<Vec<_>>>()?.concat())
    };
    let (fields, others) = (fields_of(&from_links)?, fields_of(&to_links)?);
    for (field, other) in pairs(&fields, &others) {
        let (from, to) = (&from_links[field.link], &to_links[other.link]);
        let changes = from.changes(&field.changes);
        let taken: Option<Vec<_>> = changes
            .iter()
            .map(|change| {
                let parts = change.parts.iter().map(|&part| from.span(part));
                let all_letters = change.parts.iter().all(|&part| from.only_letters(part));
                let shown = standing.iter().any(|other| other.is(change));
                let spans: Vec<_> = parts.collect();
                let whole = all_letters && spans.iter().all(|span| bound(&line[span.clone()]));
                (whole && !shown && !elsewhere(change))
                    .then_some((to.place(field, other, change)?, spans))
            })
            .collect();
        for (at, spans) in taken.into_iter().flatten() {
            edits.extend(spans.into_iter().map(|span| (at..at, &line[span])));
        }
    }

    if edits.is_empty() {
        return None;
    }
    edits.sort_by_key(|(span, _)| (span.start, span.end));
    let mut whole = String::with_capacity(line.len().max(written.len()));
    let mut cursor = 0;
    for (span, xml) in edits {
        whole.push_str(written.get(cursor..span.start)?);
        whole.push_str(xml);
        cursor = span.end;
    }
    whole.push_str(&written[cursor..]);
    Some(whole)
}

/// One of `written`, the paragraphs written for the paragraph `line`, by its place, with a field of a
/// link of `line` that shows nothing but changes, which the editor leaves out: at the end or the
/// start of that link, as in `line`, where the link stands once and without a field.
fn with_hidden_field(
    line: &str,
    written: &[&str],
    bound: impl Fn(&str) -> bool,
) -> Option<(usize, String)> {
    let line_tags = tags(line)?;
    let (_, links) = levels(line, &line_tags)?;
    links.iter().enumerate().find_map(|(at, link)| {
        let fields = link.fields(at)?;
        let [field] = fields.as_slice() else {
            return None;
        };
        let target = link.target?;
        let alone = links
            .iter()
            .filter(|other| other.target == Some(target))
            .count()
            == 1;
        let ends = field.span.end == link.elements.len();
        if !alone || !(ends || field.span.start == 0) || !link.shows_only_changes(field) {
            return None;
        }
        let source = &line[link.span(field.span.start).start..link.span(field.span.end - 1).end];
        if !bound(source) {
            return None;
        }
        let mut places = Vec::new();
        for (at, xml) in written.iter().enumerate() {
            let written_tags = tags(xml)?;
            let (_, links) = levels(xml, &written_tags)?;
            for link in links.iter().filter(|link| link.target == Some(target)) {
                let last = link.elements.len().checked_sub(1)?;
                let bare =
                    (0..=last).all(|at| link.characters(at).is_some_and(|all| all.is_empty()));
                let place = match ends {
                    true => link.span(last).end,
                    false => link.span(0).start,
                };
                places.push((at, bare.then_some(place)));
            }
        }
        let [(at, Some(place))] = places.as_slice() else {
            return None;
        };
        let (ahead, behind) = written[*at].split_at(*place);
        Some((*at, format!("{ahead}{source}{behind}")))
    })
}

/// Each of `fields` that holds changes with the one of `others` that says the same without them: the
/// one at the same place among those that do, when there are as many.
fn pairs<'f>(fields: &'f [Field], others: &'f [Field]) -> Vec<(&'f Field, &'f Field)> {
    let mut pairs = Vec::new();
    for (at, field) in fields.iter().enumerate() {
        if field.changes.is_empty() {
            continue;
        }
        let alike = |fields: &'f [Field]| -> Vec<&'f Field> {
            fields.iter().filter(|one| one.says_as(field)).collect()
        };
        let (here, there) = (alike(fields), alike(others));
        let before = alike(&fields[..at]).len();
        let bare = |other: &Field| other.changes.is_empty() && !other.marked;
        if here.len() == there.len() && !field.marked && bare(there[before]) {
            pairs.push((field, there[before]));
        }
    }
    pairs
}

/// What stands directly in the paragraph `xml`, and in each link directly in it.
fn levels<'t, 'a>(
    xml: &'a str,
    tags: &'t [Tag<'a>],
) -> Option<(Level<'t, 'a>, Vec<Level<'t, 'a>>)> {
    let level = |target, tags: &'t [Tag<'a>], elements: Vec<Range<usize>>| Level {
        xml,
        target,
        elements: elements.into_iter().map(|at| &tags[at]).collect(),
    };
    let (inner, elements) = paragraph_elements(tags)?;
    let line = level(None, inner, elements);
    let links = line.elements.iter().filter_map(|element| match element {
        [open, held @ .., _] if open.name == "w:hyperlink" => {
            let target = attribute(open, "w:anchor").or_else(|| attribute(open, "r:id"));
            let target = target.map(|range| &xml[range]);
            Some(top_level_elements(held).map(|elements| level(target, held, elements)))
        }
        _ => None,
    });
    let links = links.collect::<Option<Vec<_>>>()?;
    Some((line, links))
}

impl Level<'_, '_> {
    fn is_change(&self, at: usize) -> bool {
        CHANGES.contains(&self.elements[at][0].name)
    }

    fn span(&self, at: usize) -> Range<usize> {
        let element = self.elements[at];
        element[0].range.start..element[element.len() - 1].range.end
    }

    /// The kinds of the field characters in the element at `at`; `None` for one of no known kind.
    fn characters(&self, at: usize) -> Option<Vec<String>> {
        let tags = self.elements[at].iter();
        tags.filter(|tag| tag.name == "w:fldChar" && !tag.end)
            .map(|tag| {
                let kind = unescaped(self.xml, attribute(tag, "w:fldCharType")?)?;
                ["begin", "separate", "end"]
                    .contains(&&*kind)
                    .then_some(kind)
            })
            .collect()
    }

    /// The fields here, in order. `None` where a change begins or ends one of them, or a run ends one
    /// and begins the next. A change that holds nothing but marks of a field that goes on in another
    /// paragraph, such as a table of contents, says nothing of those here.
    fn fields(&self, link: usize) -> Option<Vec<Field>> {
        // Where each open field begins, and whether its result has begun.
        let mut open: Vec<(usize, bool)> = Vec::new();
        let mut found: Vec<Range<usize>> = Vec::new();
        let mut changes: Vec<(usize, bool)> = Vec::new();
        // How many fields a change began that no change or run has ended so far.
        let mut going_on = 0usize;
        for at in 0..self.elements.len() {
            let characters = self.characters(at)?;
            if self.is_change(at) {
                let of = |kind: &str| characters.iter().filter(|one| *one == kind).count();
                let (begins, ends) = (of("begin"), of("end"));
                if begins != ends {
                    let alone = open.is_empty() && self.holds_marks_alone(at);
                    (alone && (begins > ends || going_on == 0)).then_some(())?;
                    going_on += begins.saturating_sub(ends);
                }
                let in_results = open.iter().all(|(_, result)| *result);
                changes.push((at, in_results && characters.is_empty()));
                continue;
            }
            for kind in characters {
                match &*kind {
                    "begin" => open.push((at, false)),
                    "separate" if open.is_empty() && going_on > 0 => {}
                    "separate" => open.last_mut()?.1 = true,
                    _ => {
                        // One that began before this paragraph ends here too.
                        let Some((begin, _)) = open.pop() else {
                            (going_on == 0).then_some(())?;
                            continue;
                        };
                        found.retain(|inside| inside.start < begin);
                        found.push(begin..at + 1);
                    }
                }
            }
        }
        if found.windows(2).any(|pair| pair[0].end > pair[1].start) {
            return None;
        }
        let fields = found.into_iter().map(|span| {
            let held = changes.iter().filter(|(at, _)| span.contains(at));
            let changes = match held.clone().all(|(_, movable)| *movable) {
                true => held.map(|(at, _)| *at).collect(),
                false => Vec::new(),
            };
            let plain = span
                .clone()
                .filter(|&at| !self.is_change(at) && !MARKS.contains(&self.elements[at][0].name))
                .map(|at| Some((at, self.says(at)?)))
                .collect::<Option<Vec<_>>>()?;
            let marked = (span.clone()).any(|at| {
                let name = self.elements[at][0].name;
                MARKS.contains(&name) && name != "w:proofErr"
            });
            Some(Field {
                link,
                span,
                plain,
                changes,
                marked,
            })
        });
        fields.collect()
    }

    /// Whether the change at `at` holds field characters and code and nothing else.
    fn holds_marks_alone(&self, at: usize) -> bool {
        let mut look = 0usize;
        self.elements[at].iter().all(|tag| match tag.name {
            "w:rPr" if tag.empty => true,
            "w:rPr" => {
                look = if tag.end { look - 1 } else { look + 1 };
                true
            }
            "w:r" | "w:fldChar" | "w:instrText" | "w:delInstrText" => true,
            name => look > 0 || CHANGES.contains(&name),
        })
    }

    /// The places of the changes in none of `fields`.
    fn outside(&self, fields: &[Field]) -> Vec<usize> {
        (0..self.elements.len())
            .filter(|&at| {
                self.is_change(at) && !fields.iter().any(|field| field.span.contains(&at))
            })
            .collect()
    }

    /// The changes at `places`, parts of one with nothing between them together.
    fn changes(&self, places: &[usize]) -> Vec<Change> {
        let mut changes: Vec<Change> = Vec::new();
        for &at in places {
            let tag = &self.elements[at][0];
            let stamp = stamp(self.xml, tag);
            let says = self.says(at).unwrap_or_default();
            match changes.last_mut() {
                Some(last) if last.stamp == stamp && last.parts.last() == Some(&(at - 1)) => {
                    last.says.push_str(&says);
                    last.parts.push(at);
                }
                _ => changes.push(Change {
                    stamp,
                    says,
                    parts: vec![at],
                }),
            }
        }
        changes
    }

    /// The letters and objects of the element at `at`, without their look and how they are cut into
    /// runs.
    fn says(&self, at: usize) -> Option<String> {
        let element = self.elements[at];
        let mut says = String::new();
        let mut look = 0usize;
        for (index, tag) in element.iter().enumerate() {
            match tag.name {
                "w:rPr" if tag.empty => {}
                "w:rPr" if tag.end => look -= 1,
                "w:rPr" => look += 1,
                "w:r" | "w:lastRenderedPageBreak" => {}
                name if look > 0 || tag.end || CHANGES.contains(&name) => {}
                "w:t" | "w:delText" | "w:instrText" | "w:delInstrText" => {
                    if !tag.empty {
                        let end = element.get(index + 1)?.range.start;
                        says.push_str(&unescaped(self.xml, tag.range.end..end)?);
                    }
                }
                name => {
                    says.push('<');
                    says.push_str(name);
                    says.push('>');
                    if name == "w:fldChar" {
                        says.push_str(&self.xml[attribute(tag, "w:fldCharType")?]);
                    }
                }
            }
        }
        Some(says)
    }

    /// Whether the element at `at` is more than a run without letters and objects, such as one of a
    /// field that ends in a later paragraph.
    fn shows(&self, at: usize) -> bool {
        let element = self.elements[at];
        let mut look = 0usize;
        element
            .iter()
            .enumerate()
            .any(|(index, tag)| match tag.name {
                "w:rPr" if tag.empty => false,
                "w:rPr" => {
                    look = if tag.end { look - 1 } else { look + 1 };
                    false
                }
                "w:r" | "w:fldChar" | "w:instrText" | "w:lastRenderedPageBreak" | "w:proofErr" => {
                    false
                }
                "w:t" => {
                    let next = element.get(index + 1).map(|next| next.range.start);
                    !tag.end && !tag.empty && next != Some(tag.range.end)
                }
                _ => look == 0 && !tag.end,
            })
    }

    /// Whether `field` is made of runs, and its result of changes to letters alone.
    fn shows_only_changes(&self, field: &Field) -> bool {
        let runs = field.plain.iter().all(|(at, says)| {
            let code = says.is_empty() || says.starts_with("<w:fldChar>");
            self.elements[*at][0].name == "w:r" && (code || !self.in_result(field, *at))
        });
        let marks = field.plain.len() + field.changes.len() < field.span.len();
        let letters = field.changes.iter().all(|&at| self.only_letters(at));
        runs && !marks && letters && !field.changes.is_empty()
    }

    /// Whether the element at `at` of `field` stands behind the separator.
    fn in_result(&self, field: &Field, at: usize) -> bool {
        let mut ahead = (field.span.start..=at).filter_map(|at| self.characters(at));
        ahead.any(|kinds| kinds.iter().any(|kind| kind == "separate"))
    }

    fn only_letters(&self, at: usize) -> bool {
        let mut look = 0usize;
        self.elements[at].iter().skip(1).all(|tag| {
            if tag.name == "w:rPr" && !tag.empty {
                look = if tag.end { look - 1 } else { look + 1 };
                return true;
            }
            look > 0
                || tag.name == "w:rPr"
                || LETTERS.contains(&tag.name)
                || (tag.end && CHANGES.contains(&tag.name))
        })
    }

    /// Where in `other`, a field here, `change` goes that stands in `field`: behind what it stands
    /// behind there.
    fn place(&self, field: &Field, other: &Field, change: &Change) -> Option<usize> {
        let first = change.parts.first()?;
        let ahead = field.plain.iter().filter(|(at, _)| at < first).count();
        let (behind, _) = other.plain.get(ahead.checked_sub(1)?)?;
        Some(self.span(*behind).end)
    }
}

#[cfg(test)]
mod tests {
    use super::{with_changes, with_hidden_field};

    const STAMP: &str = r#"w:author="Ada" w:date="2026-01-01T00:00:00Z""#;

    fn text(value: &str) -> String {
        format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
    }

    fn character(kind: &str) -> String {
        format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#)
    }

    fn field(code: &str, result: &str) -> String {
        let code = format!("<w:r><w:instrText> {code} </w:instrText></w:r>");
        let (begin, separate, end) = (character("begin"), character("separate"), character("end"));
        format!("{begin}{code}{separate}{result}{end}")
    }

    fn inserted(id: u32, value: &str) -> String {
        format!(r#"<w:ins w:id="{id}" {STAMP}>{}</w:ins>"#, text(value))
    }

    fn deleted(id: u32, value: &str) -> String {
        let run = text(value).replace("w:t", "w:delText");
        format!(r#"<w:del w:id="{id}" {STAMP}>{run}</w:del>"#)
    }

    fn line(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    fn link(content: &str) -> String {
        format!(r#"<w:hyperlink w:anchor="a">{content}</w:hyperlink>"#)
    }

    fn back(source: &str, written: &str) -> Option<String> {
        with_changes(&line(source), &line(written), |_| false, |_| true)
    }

    fn number() -> String {
        format!("{}{}", inserted(1, "12"), deleted(2, "22"))
    }

    #[test]
    fn a_change_in_front_of_its_field_goes_back_into_the_result() {
        let page = |held: &str| field("PAGEREF a", held);
        let entry = |held: &str| {
            let title = format!("{}<w:r><w:tab/></w:r>", text("Title"));
            field("HYPERLINK b", &format!("{title}{}", page(held)))
        };
        let number = number();
        for (source, empty) in [(page(&number), page("")), (entry(&number), entry(""))] {
            for (before, after) in [("", ""), ("X", ""), ("", "X"), ("See ", " now")] {
                let (before, after) = (text(before), text(after));
                assert_eq!(
                    back(&source, &format!("{before}{number}{empty}{after}")),
                    Some(line(&format!("{before}{source}{after}")))
                );
            }
        }
    }

    #[test]
    fn a_change_goes_back_between_the_words_it_stood_between() {
        let held = |change: &str| {
            field(
                "HYPERLINK b",
                &format!("{}{change}{}", text("the old"), text(" part")),
            )
        };
        let change = inserted(3, " new");
        assert_eq!(
            back(&held(&change), &format!("{change}{}", held(""))),
            Some(line(&held(&change)))
        );
        // In the first line of a table of contents a field begins that ends in a later one.
        let contents = format!(
            "{}<w:r><w:instrText> TOC </w:instrText></w:r>{}",
            character("begin"),
            character("separate")
        );
        assert_eq!(
            back(
                &format!("{contents}{}", held(&change)),
                &format!("{change}{contents}{}", held(""))
            ),
            Some(line(&format!("{contents}{}", held(&change))))
        );
    }

    #[test]
    fn keeps_the_written_look_and_the_parts_a_change_was_cut_into() {
        let bold = |xml: String| xml.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
        let source = field("PAGEREF a", &inserted(1, "12"));
        let parts = bold(format!("{}{}", inserted(1, "1"), inserted(1, "2")));
        let empty = bold(field("PAGEREF a", ""));
        let wanted = bold(field("PAGEREF a", "|")).replace('|', &parts);
        assert_eq!(
            back(&source, &format!("{parts}{empty}")),
            Some(line(&wanted))
        );
    }

    #[test]
    fn a_change_somebody_decided_or_typed_in_stays_where_it_is() {
        let source = field("PAGEREF a", &number());
        let empty = field("PAGEREF a", "");
        let (ins, del) = (inserted(1, "12"), deleted(2, "22"));
        for front in [
            String::new(),
            text("12"),
            format!("{}{del}", text("12")),
            ins.clone(),
            format!("{}{}{}{del}", inserted(1, "1"), text("X"), inserted(1, "2")),
            format!("{}{del}", inserted(1, "1X2")),
            format!("{ins}{ins}{del}"),
        ] {
            assert_eq!(back(&source, &format!("{front}{empty}")), None, "{front}");
        }
        // Another field, one whose words changed, and a change in a field's code.
        let front = format!("{ins}{del}");
        for other in [
            field("PAGEREF b", ""),
            field("PAGEREF a", &text("7")),
            text("no field"),
        ] {
            assert_eq!(back(&source, &format!("{front}{other}")), None, "{other}");
        }
        let code = format!("{}{ins}{}", character("begin"), character("end"));
        let plain = format!("{}{}", character("begin"), character("end"));
        assert_eq!(back(&code, &format!("{ins}{plain}")), None);
    }

    #[test]
    fn a_change_with_something_between_it_and_its_field_stays_where_it_is() {
        let (source, empty) = (field("PAGEREF a", &number()), field("PAGEREF a", ""));
        let (ins, del) = (inserted(1, "12"), deleted(2, "22"));
        let comment = r#"<w:commentRangeEnd w:id="0"/>"#;
        for written in [
            format!("{ins}{del}{}{empty}", text(".")),
            format!("{ins}{}{del}{empty}", text(".")),
            format!("{ins}{del}{}{empty}", inserted(3, ".")),
            format!("{ins}{del}<w:r><w:tab/></w:r>{empty}"),
            format!("{ins}{del}{}{empty}", field("PAGEREF b", "")),
            format!("{ins}{del}{comment}{empty}"),
            format!("{empty}{ins}{del}"),
        ] {
            assert_eq!(back(&source, &written), None, "{written}");
        }
        let spelling = r#"<w:proofErr w:type="spellEnd"/>"#;
        let written = format!("{ins}{del}{spelling}{}{empty}", text(""));
        let wanted = format!("{spelling}{}{source}", text(""));
        assert_eq!(back(&source, &written), Some(line(&wanted)));
    }

    #[test]
    fn a_change_that_stands_outside_a_field_too_or_beside_a_mark_in_it_stays() {
        let (ins, empty) = (inserted(1, "12"), field("PAGEREF a", ""));
        let twice = format!("{ins}{}{}", text("X"), field("PAGEREF a", &ins));
        let written = format!("{}{ins}{empty}", text("X"));
        assert_eq!(back(&twice, &written), None);
        let marked = |held: &str| {
            let (start, end) = (
                r#"<w:bookmarkStart w:id="1" w:name="b"/>"#,
                r#"<w:bookmarkEnd w:id="1"/>"#,
            );
            field("PAGEREF a", &format!("{start}{held}{end}"))
        };
        assert_eq!(back(&marked(&ins), &format!("{ins}{}", marked(""))), None);
        assert_eq!(back(&marked(&ins), &format!("{ins}{empty}")), None);
        assert_eq!(
            back(&field("PAGEREF a", &ins), &format!("{ins}{}", marked(""))),
            None
        );
    }

    #[test]
    fn a_change_nobody_was_shown_in_a_link_comes_from_the_source() {
        let held = |change: &str| {
            link(&format!(
                "{}<w:r><w:tab/></w:r>{}",
                text("Title"),
                field("PAGEREF a", change)
            ))
        };
        let source = held(&number());
        for (before, after) in [("X", ""), ("", "X")] {
            assert_eq!(
                back(&source, &format!("{before}{}{after}", held(""))),
                Some(line(&format!("{before}{source}{after}")))
            );
        }
        let (whole, bare) = (line(&source), line(&held("")));
        assert_eq!(with_changes(&whole, &bare, |_| false, |_| false), None);
        // A copy of the line leaves it to the line.
        assert_eq!(
            with_changes(&whole, &bare, |change| change.stands_in(&whole), |_| true),
            None
        );
        let again = with_changes(&whole, &bare, |change| change.stands_in(&bare), |_| true);
        assert_eq!(again, Some(whole));
        let object = number().replace("<w:t ", "<w:object/><w:t ");
        assert_eq!(back(&held(&object), &held("")), None);
        assert_eq!(back(&source, &text("Title")), None);
    }

    #[test]
    fn a_field_that_showed_nothing_comes_back_whole_into_its_link() {
        let held = |field: &str| link(&format!("{}{field}", text("Title")));
        let source = line(&held(&field("PAGEREF a", &number())));
        let (bare, other) = (line(&held("")), line(&text("X")));
        let back = |written: &[&str]| with_hidden_field(&source, written, |_| true);
        assert_eq!(back(&[&bare]), Some((0, source.clone())));
        // At the start of its link.
        let first = |field: &str| line(&link(&format!("{field}{}", text("Title"))));
        let (whole, left) = (first(&field("PAGEREF a", &number())), first(""));
        let put = with_hidden_field(&whole, &[&left], |_| true);
        assert_eq!(put, Some((0, whole)));
        assert_eq!(back(&[&other, &bare]), Some((1, source.clone())));
        // The link twice, one that kept the field, none, and a field that shows more.
        assert_eq!(back(&[&bare, &bare]), None);
        assert_eq!(back(&[&source]), None);
        assert_eq!(back(&[&other]), None);
        let shown = line(&held(&field(
            "PAGEREF a",
            &format!("{}{}", text("12"), number()),
        )));
        assert_eq!(with_hidden_field(&shown, &[&bare], |_| true), None);
        assert_eq!(with_hidden_field(&source, &[&bare], |_| false), None);
    }

    #[test]
    fn the_marks_of_a_list_that_was_put_in_as_a_change_say_nothing_of_the_fields_beside_them() {
        let code = "<w:r><w:instrText> TOC </w:instrText></w:r>";
        let change = |inner: &str| format!(r#"<w:ins w:id="9" {STAMP}>{inner}</w:ins>"#);
        let begins = change(&format!("{}{code}", character("begin")));
        let begins = [
            format!("{begins}{}", character("separate")),
            change(&format!(
                "{}{code}{}",
                character("begin"),
                character("separate")
            )),
        ];
        let ends = change(&character("end"));
        let page = |held: &str| field("PAGEREF a", held);
        let (number, one) = (number(), inserted(3, "One"));
        for begins in &begins {
            // A line joined to the first one of the list, and that line itself.
            let list = format!("{begins}{one}");
            let joined = format!("See {}{list}", page(&number)).replace("See ", &text("See "));
            let source = format!("{}{}", text("See "), page(&number));
            let written = format!("{}{number}{}{list}", text("See "), page(""));
            assert_eq!(back(&source, &written), Some(line(&joined)));
            let source = format!("{list}{}", page(&number));
            let written = format!("{}{list}{number}{}", text("X"), page(""));
            let wanted = format!("{}{source}", text("X"));
            assert_eq!(back(&source, &written), Some(line(&wanted)));
            // A field of this line whose marks stand in changes of their own, and words beside one.
            for end in [&ends, &character("end")] {
                let broken = format!("{begins}{one}{end}{}", page(&number));
                let written = format!("{begins}{one}{end}{number}{}", page(""));
                assert_eq!(back(&broken, &written), None);
            }
            let words = begins.replace(code, &format!("{code}{}", text("x")));
            assert_eq!(back(&format!("{words}{}", page(&number)), &written), None);
        }
        let source = format!("{one}{ends}{}", page(&number));
        let written = format!("{}{one}{ends}{number}{}", text("X"), page(""));
        let wanted = format!("{}{source}", text("X"));
        assert_eq!(back(&source, &written), Some(line(&wanted)));
    }

    #[test]
    fn fields_alike_take_their_changes_in_order_or_none() {
        let page = |held: &str| field("PAGEREF a", held);
        let (one, two) = (inserted(1, "3"), inserted(2, "4"));
        let source = format!("{}{}{}", page(&one), text(" and "), page(&two));
        let written = format!("{one}{}{}{two}{}", page(""), text(" and "), page(""));
        assert_eq!(back(&source, &written), Some(line(&source)));
        assert_eq!(back(&source, &format!("{one}{two}{}", page(""))), None);
    }
}
